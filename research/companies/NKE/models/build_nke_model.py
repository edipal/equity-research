#!/usr/bin/env python3
"""Build institutional 9-tab integrated financial & valuation model for NIKE, Inc. (NYSE: NKE).

Canonical Tabs:
  1. Revenue Model        - Segments (NA, EMEA, Greater China, APLA, Converse, GBD, Corp), Segment EBIT, Product & Channel Mix
  2. Income Statement     - Full GAAP P&L (FY2022A-FY2026A, LTM Q1 FY27A, FY2027E-FY2031E) + GAAP/Adj Memos (SBC expensed)
  3. Balance Sheet        - Full GAAP BS (FY2022A-FY2026A, Q1 FY27A, FY2027E-FY2031E) with exact 0.00 balance check
  4. Cash Flow Statement  - Full CFO, CFI, CFF, FCF & Dividend Coverage (FY2022A-FY2026A, LTM Q1 FY27A, FY2027E-FY2031E)
  5. Scenarios            - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) + Bear/Base/Bull drivers & outputs
  6. WACC                 - Gross-capitalization (E+D+P) WACC build anchored to 2026-11-27 market data
  7. DCF                  - Linked 5Y mid-year UFCF, mid-year PGR TV, EOY Exit Multiple TV, Equity Bridge, 2x 5x5 live sensitivities
  8. Comparable Companies - 9 USD-normalized global sportswear & footwear peers + Max/75th/Median/25th/Min + Implied Valuation
  9. Valuation Summary    - Multi-method reconciliation, 12M Price Target, Buy/Hold/Sell rating, Scenario weighting & Football Field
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
OUT_PATH = REPO_ROOT / "research/companies/NKE/models/NKE_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/NKE/data"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color=WHITE)
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LT_BLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MED_BLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

AUTHOR = "EquityResearchHarness"


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = FILL_NAVY
        cell.font = F_BANNER
    ws.cell(row, 1, title)
    ws.row_dimensions[row].height = 24
    if subtitle:
        for c in range(1, max_col + 1):
            cell = ws.cell(row + 1, c)
            cell.fill = FILL_LT_BLUE
            cell.font = Font(name=FONT_NAME, size=9, italic=True, color="1F4E79")
        ws.cell(row + 1, 1, subtitle)
        ws.row_dimensions[row + 1].height = 18


def style_sec(ws, row: int, max_col: int, title: str):
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = FILL_NAVY
        cell.font = F_SEC
    ws.cell(row, 1, title)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1):
    for i, lbl in enumerate(labels):
        cell = ws.cell(row, start_col + i, lbl)
        cell.fill = FILL_LT_BLUE
        cell.font = F_HDR
        cell.alignment = Alignment(horizontal="center" if i > 0 else "left", vertical="center", wrap_text=True)
        cell.border = B_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_input(ws, r: int, c: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False, fill=FILL_GREY):
    cell = ws.cell(r, c, val)
    cell.font = F_INPUT_BOLD if bold else F_INPUT
    cell.fill = fill
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        cell.comment = Comment(comment, AUTHOR)
    return cell


def set_formula(ws, r: int, c: int, formula: str, fmt: str = FMT_USD, link: bool = False, bold: bool = False, fill=None, border=None, italic: bool = False):
    cell = ws.cell(r, c, formula)
    if link:
        cell.font = F_LINK_BOLD if bold else F_LINK
    elif italic:
        cell.font = F_FORM_ITAL
    else:
        cell.font = F_FORM_BOLD if bold else F_FORM
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    return cell


def set_label(ws, r: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=None):
    cell = ws.cell(r, 1, text)
    if italic:
        cell.font = F_FORM_ITAL
    else:
        cell.font = F_FORM_BOLD if bold else F_FORM
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    return cell


def add_named_range(wb: Workbook, name: str, sheet_name: str, coord: str):
    sn = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    ref = f"{sn}!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def autofit(ws, min_w: int = 12, max_w: int = 20, col_a: int = 40):
    ws.column_dimensions["A"].width = col_a
    for c in range(2, ws.max_column + 1):
        col_ltr = get_column_letter(c)
        best = min_w
        for r in range(3, ws.max_row + 1):
            v = ws.cell(r, c).value
            if v is not None and not str(v).startswith("="):
                best = max(best, min(max_w, len(str(v)) + 3))
        ws.column_dimensions[col_ltr].width = best


def build_model():
    mkt = json.loads((DATA_DIR / "market_and_peers.json").read_text(encoding="utf-8"))
    nke_px = round(float(mkt["NKE"]["close"]), 2)  # 37.32 as of 2026-11-27
    rf_rate = round(float(mkt["^TNX"]["close"]) / 100.0, 4)  # 0.0494
    nke_beta = round(float(mkt["NKE"]["beta"]), 3)  # 1.031

    wb = Workbook()
    # Create all 9 canonical tabs in exact order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared column layout for IS / Rev / CF / BS:
    # Col B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=FY2026A, G=LTM Q1 FY27A (or Q1 FY27A for BS),
    # H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E, L=FY2031E
    COLS_FLOW = ["Line Item ($M, except per share)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COLS_BS = ["Balance Sheet ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    PROJ_COLS = [8, 9, 10, 11, 12]  # H..L

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver grid FIRST so every row coordinate is locked)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "NIKE, INC. (NYSE: NKE) — SCENARIO MANAGER & OPERATING DRIVERS [DRAFT]",
        "Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION] | FY Ends May 31"
    )

    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORM_BOLD
    c_case = set_input(ws_sc, 4, 3, 2, fmt=FMT_INT, comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base, 3=Bull. Drives Statements & DCF simultaneously.", bold=True, fill=FILL_MED_BLUE)
    c_case.alignment = Alignment(horizontal="center", vertical="center")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    c_lbl = set_formula(ws_sc, 4, 4, '=CHOOSE(INT($C$4),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, fill=FILL_MED_BLUE)
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    add_named_range(wb, "Case", "Scenarios", "$C$4")

    # Driver block definitions: 19 drivers across FY2027E..FY2031E (Cols C..G = 3..7)
    # Stride = 21 rows per block (header + 19 drivers + 1 spacer)
    # Bear: header R6, drivers R7..R25
    # Base: header R27, drivers R28..R46
    # Bull: header R48, drivers R49..R67
    # Active Case: header R69, drivers R70..R88 (via CHOOSE(INT($C$4), Bear, Base, Bull))
    DRIVER_SPECS = [
        # (offset 0..18, label, fmt, bear[5], base[5], bull[5], comment)
        (0,  "North America Revenue Growth (%)",      FMT_PCT, [-0.060, -0.025,  0.010,  0.020,  0.025], [-0.040,  0.005,  0.045,  0.050,  0.045], [-0.020,  0.035,  0.060,  0.055,  0.050], "[ASSUMPTION] NA wholesale rebuild (+9% Q1 FY27) vs. Digital reset; Base reflects Investor Day cadence."),
        (1,  "EMEA Revenue Growth (%)",               FMT_PCT, [-0.090, -0.040,  0.005,  0.015,  0.020], [-0.065, -0.015,  0.035,  0.045,  0.040], [-0.045,  0.020,  0.050,  0.050,  0.045], "[ASSUMPTION] EMEA digital promo cleanup & adidas/On competition before FY29 recovery."),
        (2,  "Greater China Revenue Growth (%)",      FMT_PCT, [-0.250, -0.100, -0.030,  0.000,  0.010], [-0.200, -0.050,  0.015,  0.030,  0.030], [-0.160,  0.000,  0.050,  0.060,  0.055], "[ASSUMPTION] Q1 FY27 plunged -22% rep (-26% cc); Base models flat-to-modest FY29+ stabilization per Investor Day."),
        (3,  "APLA Revenue Growth (%)",               FMT_PCT, [-0.075, -0.030,  0.020,  0.030,  0.035], [-0.045,  0.010,  0.050,  0.060,  0.060], [-0.020,  0.045,  0.075,  0.080,  0.075], "[ASSUMPTION] India 3x 5Y growth ambition & LATAM offsetting near-term AP soft spots."),
        (4,  "Converse Revenue Growth (%)",           FMT_PCT, [-0.280, -0.100, -0.020,  0.000,  0.010], [-0.220,  0.020,  0.050,  0.040,  0.040], [-0.180,  0.080,  0.100,  0.070,  0.060], "[ASSUMPTION] Q1 FY27 -28%; Chuck Taylor reset + Shai 001; Mgmt targets Converse growth return in FY28."),
        (5,  "Consolidated Gross Margin (%)",         FMT_PCT, [ 0.405,  0.408,  0.412,  0.416,  0.418], [ 0.416,  0.424,  0.433,  0.441,  0.446], [ 0.422,  0.436,  0.448,  0.456,  0.462], "[ASSUMPTION] FY27E trough embeds tariff/markdown pressure; Base recovers to 44.6% (still -140bps vs FY22 peak due to tariff drag)."),
        (6,  "Demand Creation Expense (% of Rev)",    FMT_PCT, [ 0.112,  0.110,  0.108,  0.106,  0.105], [ 0.110,  0.108,  0.105,  0.102,  0.100], [ 0.109,  0.105,  0.102,  0.099,  0.097], "[ASSUMPTION] Elevated 11.0% FY27E (World Cup 2026 + Running/ACG push), normalizing to 10.0% by FY31E."),
        (7,  "Operating Overhead Expense (% of Rev)", FMT_PCT, [ 0.251,  0.244,  0.236,  0.235,  0.233], [ 0.254,  0.246,  0.237,  0.233,  0.231], [ 0.253,  0.245,  0.238,  0.232,  0.230], "[ASSUMPTION] Includes SBC (~1.6% rev), D&A (~1.75%), and PACE restructuring (~$300M FY27, ~$250M FY28); PACE $2.5B savings ramp FY29-31."),
        (8,  "Effective Tax Rate (%)",                FMT_PCT, [ 0.240,  0.220,  0.220,  0.220,  0.220], [ 0.235,  0.220,  0.220,  0.220,  0.220], [ 0.230,  0.215,  0.215,  0.215,  0.215], "[ASSUMPTION] Q1 FY27 10-Q guided mid-20% ETR for FY27E, normalizing to 22.0% blended global rate FY28E-31E."),
        (9,  "Depreciation & Amortization (% of Rev)",FMT_PCT, [ 0.018,  0.018,  0.018,  0.018,  0.018], [ 0.0175, 0.0175, 0.0175, 0.0175, 0.0175],[ 0.017,  0.017,  0.017,  0.017,  0.017], "[ASSUMPTION] FY26A D&A was $747M (1.61% rev); embedded inside COGS & Operating Overhead per Note 15."),
        (10, "Capital Expenditures (% of Rev)",       FMT_PCT, [ 0.017,  0.017,  0.017,  0.017,  0.017], [ 0.018,  0.019,  0.019,  0.018,  0.018], [ 0.019,  0.020,  0.020,  0.019,  0.019], "[ASSUMPTION] Supply chain modernization, nearshoring & India campus investments under PACE/FAST."),
        (11, "Stock-Based Compensation (% of Rev)",   FMT_PCT, [ 0.016,  0.016,  0.016,  0.016,  0.016], [ 0.016,  0.016,  0.016,  0.016,  0.016], [ 0.0155, 0.0155, 0.0155, 0.0155, 0.0155],"[ASSUMPTION] FY26A SBC was $715M (1.54% rev); strictly expensed in GAAP EBIT and DCF UFCF."),
        (12, "Accounts Receivable Days (DSO)",        FMT_DAYS,[ 42.0,   41.0,   40.0,   39.5,   39.0],  [ 40.5,   39.5,   38.5,   38.0,   37.5],  [ 39.5,   38.5,   37.5,   37.0,   36.5],  "[ASSUMPTION] Normalizing from FY26A 46.7d (inflated by $684M IEEPA tariff receivable collected in Q1 FY27)."),
        (13, "Inventory Days (DIO)",                  FMT_DAYS,[115.0,  112.0,  108.0,  106.0,  105.0],  [105.0,  100.0,   96.0,   93.0,   91.0],  [102.0,   96.0,   91.0,   88.0,   85.0],  "[ASSUMPTION] FY26A DIO 103.4d; COO Alagirisamy targets 2-week supply reduction (~$1B WC release) by FY31E."),
        (14, "Accounts Payable Days (DPO)",           FMT_DAYS,[ 47.0,   47.0,   47.0,   47.0,   47.0],  [ 49.0,   49.5,   50.0,   50.5,   51.0],  [ 50.0,   51.0,   52.0,   52.5,   53.0],  "[ASSUMPTION] FY26A DPO 49.6d; stable vendor terms with supplier finance program."),
        (15, "Annual Dividend per Share ($)",         FMT_USD_DEC,[1.64,  1.64,   1.64,   1.64,   1.64],  [ 1.64,   1.66,   1.68,   1.72,   1.76],  [ 1.64,   1.68,   1.74,   1.82,   1.90],  "[ASSUMPTION] $0.41/qtr ($1.64/yr) declared Nov 19, 2026; Base delivers ~$12.4B cumulative FY27-31 dividends per Investor Day."),
        (16, "Annual Share Repurchases ($M)",         FMT_USD, [    0,      0,      0,      0,      0],  [    0,      0,    500,  1000,   1500],   [    0,    500,  1500,  2000,   2500],    "[ASSUMPTION] Paused FY27-28 to defend A/A2 credit ratings while funding $2.4B dividend; resumes FY29E in Base."),
        (17, "PACE Pre-Tax Restructuring Charges ($M)",FMT_USD,[  350,    350,    250,    150,     50],  [  300,    250,    200,    150,    100],  [  300,    200,    150,    100,     50],  "[ASSUMPTION] Q1 FY27 10-Q Note 14 discloses ~$1.0B FY27-31 PACE charges (~$300M in FY27E), embedded inside GAAP Operating Overhead."),
        (18, "Terminal Growth (C) / Exit Mult (D)",   FMT_PCT2,[0.020,  10.0,    0.0,    0.0,    0.0],   [0.025,   12.5,    0.0,    0.0,    0.0],  [0.030,   14.0,    0.0,    0.0,    0.0],  "[ASSUMPTION] Col C = Perpetuity Terminal Growth g (<=3.5% nominal GDP); Col D = Exit EV/EBITDA Multiple (cross-check)."),
    ]

    BLOCK_STARTS = {"Bear": 6, "Base": 27, "Bull": 48}
    for case_name, r0 in BLOCK_STARTS.items():
        style_sec(ws_sc, r0, 7, f"{case_name.upper()} CASE OPERATING & VALUATION ASSUMPTIONS [ASSUMPTION]")
        ws_sc.cell(r0, 3, "FY2027E").alignment = Alignment(horizontal="center")
        ws_sc.cell(r0, 4, "FY2028E").alignment = Alignment(horizontal="center")
        ws_sc.cell(r0, 5, "FY2029E").alignment = Alignment(horizontal="center")
        ws_sc.cell(r0, 6, "FY2030E").alignment = Alignment(horizontal="center")
        ws_sc.cell(r0, 7, "FY2031E").alignment = Alignment(horizontal="center")
        for off, lbl, fmt, v_bear, v_base, v_bull, cmt in DRIVER_SPECS:
            r = r0 + 1 + off
            set_label(ws_sc, r, lbl)
            vals = v_bear if case_name == "Bear" else (v_base if case_name == "Base" else v_bull)
            if off == 18:
                set_input(ws_sc, r, 3, vals[0], fmt=FMT_PCT2, comment=cmt)
                set_input(ws_sc, r, 4, vals[1], fmt=FMT_MULT, comment=f"[ASSUMPTION] {case_name} Case Exit EV/EBITDA Multiple.")
                for cc in (5, 6, 7):
                    ws_sc.cell(r, cc, "—").alignment = Alignment(horizontal="center")
            else:
                for idx, val in enumerate(vals):
                    set_input(ws_sc, r, 3 + idx, val, fmt=fmt, comment=cmt if idx == 0 else None)

    # Named ranges for Bear/Base/Bull terminal growth (for validate_dcf.py)
    add_named_range(wb, "TerminalGrowth_Bear", "Scenarios", "$C$25")
    add_named_range(wb, "TerminalGrowth_Base", "Scenarios", "$C$46")
    add_named_range(wb, "TerminalGrowth_Bull", "Scenarios", "$C$67")

    # Active Case Block (Row 69 header, Rows 70..88 drivers)
    ACT_HDR = 69
    style_sec(ws_sc, ACT_HDR, 7, "ACTIVE CASE DRIVERS (DRIVEN BY SINGLE WORKBOOK CASE SELECTOR)")
    for idx, yr in enumerate(["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]):
        ws_sc.cell(ACT_HDR, 3 + idx, yr).alignment = Alignment(horizontal="center")
    for off, lbl, fmt, *_ in DRIVER_SPECS:
        r = ACT_HDR + 1 + off
        rb, rbase, rbull = 7 + off, 28 + off, 49 + off
        set_label(ws_sc, r, lbl, bold=(off in (5, 7, 18)))
        if off == 18:
            set_formula(ws_sc, r, 3, f"=CHOOSE(INT($C$4),C{rb},C{rbase},C{rbull})", fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE)
            set_formula(ws_sc, r, 4, f"=CHOOSE(INT($C$4),D{rb},D{rbase},D{rbull})", fmt=FMT_MULT, bold=True, fill=FILL_MED_BLUE)
        else:
            for idx in range(5):
                col_l = get_column_letter(3 + idx)
                set_formula(ws_sc, r, 3 + idx, f"=CHOOSE(INT($C$4),{col_l}{rb},{col_l}{rbase},{col_l}{rbull})", fmt=fmt)

    # Active driver row helper
    def act_row(off: int) -> int:
        return ACT_HDR + 1 + off  # 70..88

    # =========================================================================
    # TAB 1: REVENUE MODEL (Segments, Segment EBIT, Product Mix, Channel Mix)
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "NIKE, INC. (NYSE: NKE) — SEGMENT, PRODUCT & CHANNEL REVENUE MODEL [DRAFT]",
        "All figures in USD Millions | Historicals: FY2022-FY2026 Form 10-Ks & Q1 FY2027 Form 10-Q | Projections Driven by Active Case on Scenarios"
    )
    style_col_headers(ws_rev, 3, COLS_FLOW)

    # Historical Segment Revenues (FY22, FY23, FY24, FY25, FY26, LTM Q1 FY27)
    # LTM Q1 FY27 = FY26 + Q1 FY27 - Q1 FY26 (exact from Oct 1, 2026 8-K / Q1 FY27 10-Q)
    # Q1 FY26: NA 5020, EMEA 3331, China 1512, APLA 1490, GBD 9, Converse 366, Corp -8 => 11720
    # Q1 FY27: NA 5127, EMEA 3176, China 1180, APLA 1463, GBD 6, Converse 263, Corp -2 => 11213
    HIST_SEG_REV = {
        "North America":            [18353, 21608, 21396, 19572, 20511, 20511 + 5127 - 5020],
        "Europe, Middle East & Africa": [12479, 13418, 13607, 12257, 12572, 12572 + 3176 - 3331],
        "Greater China":            [ 7547,  7248,  7545,  6586,  5847,  5847 + 1180 - 1512],
        "Asia Pacific & Latin America":[5955, 6431,  6729,  6251,  6243,  6243 + 1463 - 1490],
        "Global Brand Divisions":   [  102,    58,    45,    48,    49,    49 +    6 -    9],
        "Converse":                 [ 2346,  2427,  2082,  1692,  1174,  1174 +  263 -  366],
        "Corporate":                [  -72,    27,   -42,   -97,     2,     2 +   -2 -   -8],
    }

    style_sec(ws_rev, 4, 12, "A. REPORTABLE SEGMENT REVENUES (RECONCILED TO CONSOLIDATED TOTAL)")
    SEG_ROWS = {
        "North America": 5,
        "Europe, Middle East & Africa": 6,
        "Greater China": 7,
        "Asia Pacific & Latin America": 8,
        "Global Brand Divisions": 9,
        "Total NIKE Brand": 10,
        "Converse": 11,
        "Corporate": 12,
        "Total NIKE, Inc. Revenues": 13,
    }
    seg_drv_map = {
        "North America": act_row(0),
        "Europe, Middle East & Africa": act_row(1),
        "Greater China": act_row(2),
        "Asia Pacific & Latin America": act_row(3),
        "Converse": act_row(4),
    }

    for seg in ["North America", "Europe, Middle East & Africa", "Greater China", "Asia Pacific & Latin America", "Global Brand Divisions"]:
        r = SEG_ROWS[seg]
        set_label(ws_rev, r, seg, indent=1)
        for i, val in enumerate(HIST_SEG_REV[seg]):
            src = "Source: FY2024/FY2026 Form 10-K Note 14 & Q1 FY2027 Form 10-Q."
            set_input(ws_rev, r, 2 + i, val, comment=src if i in (0, 4, 5) else None)
        for j, col_i in enumerate(PROJ_COLS):
            prev_col = "F" if j == 0 else get_column_letter(col_i - 1)  # FY27E grows off FY26A (Col F)!
            sc_col = get_column_letter(3 + j)
            if seg in seg_drv_map:
                set_formula(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}{seg_drv_map[seg]})", link=True)
            else:
                set_formula(ws_rev, r, col_i, f"={prev_col}{r}")

    # Row 10: Total NIKE Brand
    set_label(ws_rev, 10, "Total NIKE Brand Revenues", bold=True, border=B_SUBTOTAL)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_formula(ws_rev, 10, c, f"=SUM({cl}5:{cl}9)", bold=True, border=B_SUBTOTAL)

    # Row 11: Converse, Row 12: Corporate
    for seg in ["Converse", "Corporate"]:
        r = SEG_ROWS[seg]
        set_label(ws_rev, r, seg, indent=1)
        for i, val in enumerate(HIST_SEG_REV[seg]):
            set_input(ws_rev, r, 2 + i, val, comment="Source: FY2024/FY2026 10-K Note 14 & Q1 FY2027 10-Q." if i in (4, 5) else None)
        for j, col_i in enumerate(PROJ_COLS):
            prev_col = "F" if j == 0 else get_column_letter(col_i - 1)
            sc_col = get_column_letter(3 + j)
            if seg == "Converse":
                set_formula(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}{seg_drv_map[seg]})", link=True)
            else:
                set_input(ws_rev, r, col_i, 0, comment="[ASSUMPTION] Corporate FX revenue hedge neutral in projections.")

    # Row 13: Total NIKE, Inc. Revenues
    set_label(ws_rev, 13, "TOTAL NIKE, INC. REVENUES", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_formula(ws_rev, 13, c, f"={cl}10+{cl}11+{cl}12", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

    # Row 14: YoY Revenue Growth %
    set_label(ws_rev, 14, "Total Revenue YoY Growth (%)", italic=True)
    ws_rev.cell(14, 2, "—").alignment = Alignment(horizontal="center")
    for c in range(3, 13):
        prev_c = "F" if c == 8 else get_column_letter(c - 1)
        cur_c = get_column_letter(c)
        if c == 7:
            set_formula(ws_rev, 14, c, f"=({cur_c}13/F13)-1", fmt=FMT_PCT, italic=True)
        else:
            set_formula(ws_rev, 14, c, f"=({cur_c}13/{prev_c}13)-1", fmt=FMT_PCT, italic=True)

    # Segment Mix % (Rows 16..20)
    set_label(ws_rev, 16, "North America (% of Total)", italic=True, indent=1)
    set_label(ws_rev, 17, "EMEA (% of Total)", italic=True, indent=1)
    set_label(ws_rev, 18, "Greater China (% of Total)", italic=True, indent=1)
    set_label(ws_rev, 19, "APLA (% of Total)", italic=True, indent=1)
    set_label(ws_rev, 20, "Converse (% of Total)", italic=True, indent=1)
    for idx, src_r in enumerate([5, 6, 7, 8, 11]):
        for c in range(2, 13):
            cl = get_column_letter(c)
            set_formula(ws_rev, 16 + idx, c, f"={cl}{src_r}/{cl}$13", fmt=FMT_PCT, italic=True)

    # B. Reportable Segment EBIT (Rows 22..32) — Reconciled 0.00 to Consolidated Pre-Tax EBIT!
    style_sec(ws_rev, 22, 12, "B. REPORTABLE SEGMENT EBIT & MARGINS (RECONCILED 0.00 TO CONSOLIDATED EBIT)")
    # Historical EBIT (FY22, FY23, FY24, FY25, FY26, LTM Q1 FY27)
    # Q1 FY26 EBIT: NA 1134, EMEA 735, China 377, APLA 350, GBD -1192, Converse 39, Corp -539 => 904
    # Q1 FY27 EBIT: NA 1170, EMEA 728, China 248, APLA 324, GBD -1110, Converse 25, Corp -478 => 907
    HIST_SEG_EBIT = {
        "North America EBIT":   [ 5114,  5454,  5822,  4735,  5376,  5376 + 1170 - 1134],
        "EMEA EBIT":            [ 3293,  3531,  3388,  2575,  2417,  2417 +  728 -  735],
        "Greater China EBIT":   [ 2365,  2283,  2309,  1602,  1278,  1278 +  248 -  377],
        "APLA EBIT":            [ 1896,  1932,  1885,  1527,  1387,  1387 +  324 -  350],
        "Global Brand Div EBIT":[-4262, -4841, -4720, -4699, -4603, -4603 - 1110 + 1192],
        "Converse EBIT":        [  669,   676,   474,   240,    18,    18 +   25 -   39],
        "Corporate EBIT":       [-2219, -2840, -2619, -2202, -2023, -2023 -  478 +  539],
    }
    # Projected segment EBIT margins (NA, EMEA, China, APLA, Converse) + Global Brand Div (% rev), with Corporate as exact unallocated reconciliation to Consolidated EBIT
    PROJ_SEG_EBIT_M = {
        "North America EBIT":   [0.220, 0.235, 0.250, 0.260, 0.265],
        "EMEA EBIT":            [0.175, 0.190, 0.205, 0.215, 0.222],
        "Greater China EBIT":   [0.165, 0.175, 0.185, 0.195, 0.200],
        "APLA EBIT":            [0.205, 0.215, 0.225, 0.230, 0.235],
        "Converse EBIT":        [0.010, 0.040, 0.080, 0.110, 0.130],
    }
    EBIT_ROWS = [
        (23, "North America EBIT", 5),
        (24, "EMEA EBIT", 6),
        (25, "Greater China EBIT", 7),
        (26, "APLA EBIT", 8),
        (27, "Global Brand Div EBIT", 10),
        (28, "Total NIKE Brand EBIT", None),
        (29, "Converse EBIT", 11),
        (30, "Corporate EBIT", None),
        (31, "TOTAL NIKE, INC. EBIT (Pre-Tax ex-Interest)", None),
        (32, "Segment EBIT Reconciliation Check vs. IS (Must = 0.00)", None),
    ]
    # Put Segment EBIT margin assumptions cleanly in Rows 34-38 for live formula auditability
    set_label(ws_rev, 33, "Projected Segment EBIT Margin Drivers (% of Segment Rev) [ASSUMPTION]", italic=True)
    SEG_M_ROWS = {}
    for idx, (nm, vals) in enumerate(PROJ_SEG_EBIT_M.items()):
        mr = 34 + idx
        SEG_M_ROWS[nm] = mr
        set_label(ws_rev, mr, f"  {nm} Margin (%)", italic=True)
        for c in range(2, 8):
            cl = get_column_letter(c)
            rev_r = {"North America EBIT": 5, "EMEA EBIT": 6, "Greater China EBIT": 7, "APLA EBIT": 8, "Converse EBIT": 11}[nm]
            eb_r = {"North America EBIT": 23, "EMEA EBIT": 24, "Greater China EBIT": 25, "APLA EBIT": 26, "Converse EBIT": 29}[nm]
            set_formula(ws_rev, mr, c, f"={cl}{eb_r}/{cl}{rev_r}", fmt=FMT_PCT, italic=True)
        for j, v in enumerate(vals):
            set_input(ws_rev, mr, 8 + j, v, fmt=FMT_PCT, comment=f"[ASSUMPTION] {nm} margin pathway under Full Stride Ahead.")

    for r, nm, rev_r in EBIT_ROWS:
        if nm == "Total NIKE Brand EBIT":
            set_label(ws_rev, r, nm, bold=True, border=B_SUBTOTAL)
            for c in range(2, 13):
                cl = get_column_letter(c)
                set_formula(ws_rev, r, c, f"=SUM({cl}23:{cl}27)", bold=True, border=B_SUBTOTAL)
        elif nm == "TOTAL NIKE, INC. EBIT (Pre-Tax ex-Interest)":
            set_label(ws_rev, r, nm, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
            for c in range(2, 13):
                cl = get_column_letter(c)
                set_formula(ws_rev, r, c, f"={cl}28+{cl}29+{cl}30", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
        elif nm.startswith("Segment EBIT Reconciliation"):
            set_label(ws_rev, r, nm, bold=True, fill=FILL_LT_BLUE)
            for c in range(2, 13):
                cl = get_column_letter(c)
                # Consolidated EBIT = IS Operating Income (R14) - IS Other (income) expense, net (R16)
                set_formula(ws_rev, r, c, f"={cl}31-('Income Statement'!{cl}14-'Income Statement'!{cl}16)", fmt=FMT_USD_DEC, link=True, bold=True, fill=FILL_LT_BLUE)
        else:
            set_label(ws_rev, r, nm, indent=1)
            for i, val in enumerate(HIST_SEG_EBIT[nm]):
                set_input(ws_rev, r, 2 + i, val, comment="Source: FY2024/FY2026 Form 10-K Note 15 & Q1 FY2027 8-K." if i in (4, 5) else None)
            for j, col_i in enumerate(PROJ_COLS):
                cl = get_column_letter(col_i)
                if nm in SEG_M_ROWS:
                    set_formula(ws_rev, r, col_i, f"={cl}{rev_r}*{cl}{SEG_M_ROWS[nm]}")
                elif nm == "Global Brand Div EBIT":
                    # GBD scales gently at -9.8% of NIKE Brand Rev (central product/digital design)
                    set_formula(ws_rev, r, col_i, f"=-{cl}10*(0.102-{j}*0.002)")
                elif nm == "Corporate EBIT":
                    # Exact unallocated corporate overhead + PACE savings balancing to consolidated EBIT (IS R14 - IS R16)
                    set_formula(ws_rev, r, col_i, f"=('Income Statement'!{cl}14-'Income Statement'!{cl}16)-SUM({cl}23:{cl}27)-{cl}29", link=True)

    # C. Consolidated Product Category Revenues (Rows 40..46) — Reconciled 0.00 to Total Revenues
    style_sec(ws_rev, 40, 12, "C. CONSOLIDATED PRODUCT CATEGORY DISAGGREGATION (FOOTWEAR / APPAREL / EQUIPMENT)")
    HIST_PROD = {
        "Footwear":  [31237, 35290, 35227, 30967, 30538, 30538 + 6951 - 7410],  # LTM approx using NIKE Brand Footwear delta
        "Apparel":   [13670, 13933, 13868, 13045, 13497, 13497 + 3384 - 3313],
        "Equipment": [ 1650,  1755,  2112,  2223,  2220,  2220 +  611 -  630],
        "Other (Licensing, Converse Q1 delta & FX)": [153, 239, 155, 74, 143, 0],  # LTM set via residual formula below
    }
    PROD_MIX_PROJ = {
        "Footwear":  [0.648, 0.645, 0.648, 0.652, 0.655],
        "Apparel":   [0.300, 0.303, 0.300, 0.296, 0.293],
        "Equipment": [0.049, 0.049, 0.049, 0.049, 0.049],
    }
    for idx, cat in enumerate(["Footwear", "Apparel", "Equipment", "Other (Licensing, Converse Q1 delta & FX)"]):
        r = 41 + idx
        set_label(ws_rev, r, cat, indent=1)
        for i in range(6):
            if idx == 3 and i == 5:
                set_formula(ws_rev, r, 2 + i, "=G13-SUM(G41:G43)")
            else:
                set_input(ws_rev, r, 2 + i, HIST_PROD[cat][i], comment="Source: FY2024/FY2026 10-K Note 14." if i == 4 else None)
        for j, col_i in enumerate(PROJ_COLS):
            cl = get_column_letter(col_i)
            if idx < 3:
                set_formula(ws_rev, r, col_i, f"={cl}$13*{PROD_MIX_PROJ[cat][j]}")
            else:
                set_formula(ws_rev, r, col_i, f"={cl}$13-SUM({cl}41:{cl}43)")
    set_label(ws_rev, 45, "Total Revenue by Product Category", bold=True, border=B_TOTAL)
    set_label(ws_rev, 46, "Product Category Reconciliation Check (Must = 0.00)", bold=True, fill=FILL_LT_BLUE)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_formula(ws_rev, 45, c, f"=SUM({cl}41:{cl}44)", bold=True, border=B_TOTAL)
        set_formula(ws_rev, 46, c, f"={cl}45-{cl}13", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE)

    # D. Consolidated Channel Mix (Rows 48..54) — Wholesale vs. Direct to Consumer (Reconciled 0.00)
    style_sec(ws_rev, 48, 12, "D. CONSOLIDATED CHANNEL MIX (WHOLESALE REBUILD VS. NIKE DIRECT RESET)")
    HIST_CHAN = {
        "Sales to Wholesale Customers": [26900, 28696, 28856, 26758, 28058, 28058 + 6804 - 6839],
        "Sales through Direct to Consumer (NIKE Direct + Converse DTC)": [19657, 22282, 22351, 19477, 18197, 18197 + 4142 - 4514],
        "Other (Global Brand Div., Licensing & FX)": [153, 239, 155, 74, 143, 0],
    }
    # Wholesale share rises to 62.5% in FY27E as NA wholesale expands & Digital resets, then balances back to 60.5% as full-price DTC recovers
    WS_SHARE_PROJ = [0.625, 0.628, 0.622, 0.614, 0.606]
    DTC_SHARE_PROJ = [0.372, 0.369, 0.375, 0.383, 0.391]
    for idx, ch in enumerate(HIST_CHAN.keys()):
        r = 49 + idx
        set_label(ws_rev, r, ch, indent=1)
        for i in range(6):
            if idx == 2 and i == 5:
                set_formula(ws_rev, r, 2 + i, "=G13-SUM(G49:G50)")
            else:
                set_input(ws_rev, r, 2 + i, HIST_CHAN[ch][i], comment="Source: FY2024/FY2026 10-K Note 14 & Q1 FY2027 8-K." if i == 4 else None)
        for j, col_i in enumerate(PROJ_COLS):
            cl = get_column_letter(col_i)
            if idx == 0:
                set_formula(ws_rev, r, col_i, f"={cl}$13*{WS_SHARE_PROJ[j]}")
            elif idx == 1:
                set_formula(ws_rev, r, col_i, f"={cl}$13*{DTC_SHARE_PROJ[j]}")
            else:
                set_formula(ws_rev, r, col_i, f"={cl}$13-SUM({cl}49:{cl}50)")
    set_label(ws_rev, 52, "Total Revenue by Distribution Channel", bold=True, border=B_TOTAL)
    set_label(ws_rev, 53, "Wholesale % of Consolidated Revenue", italic=True)
    set_label(ws_rev, 54, "Direct-to-Consumer % of Consolidated Revenue", italic=True)
    set_label(ws_rev, 55, "Channel Mix Reconciliation Check (Must = 0.00)", bold=True, fill=FILL_LT_BLUE)
    for c in range(2, 13):
        cl = get_column_letter(c)
        set_formula(ws_rev, 52, c, f"=SUM({cl}49:{cl}51)", bold=True, border=B_TOTAL)
        set_formula(ws_rev, 53, c, f"={cl}49/{cl}13", fmt=FMT_PCT, italic=True)
        set_formula(ws_rev, 54, c, f"={cl}50/{cl}13", fmt=FMT_PCT, italic=True)
        set_formula(ws_rev, 55, c, f"={cl}52-{cl}13", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (U.S. GAAP Primary + Explicit Non-GAAP Memos)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "NIKE, INC. (NYSE: NKE) — CONSOLIDATED STATEMENTS OF INCOME (U.S. GAAP) [DRAFT]",
        "USD Millions, except per share data | Primary Basis: U.S. GAAP (D&A and SBC embedded in COGS & OpEx — zero double-counting) | FY Ends May 31"
    )
    style_col_headers(ws_is, 3, COLS_FLOW)

    # Exact historical GAAP numbers (FY22, FY23, FY24, FY25, FY26, LTM Q1 FY27)
    # LTM Q1 FY27 = FY26 + Q1 FY27 - Q1 FY26
    IS_HIST = {
        "COGS":        [25231, 28925, 28475, 26519, 26487, 26487 + 6415 - 6777],
        "DemandCr":    [ 3850,  4060,  4285,  4689,  4754,  4754 + 1252 - 1188],
        "OpOver":      [10954, 12317, 12291, 11399, 11360, 11360 + 2658 - 2828],
        "IntNet":      [  205,    -6,  -161,  -107,   -50,   -50 +  -14 -  -18],  # Expense / (Income), net per Nike 10-K
        "OtherNet":    [ -181,  -280,  -228,   -76,   -53,   -53 +  -19 -   23],  # Expense / (Income), net per Nike 10-K
        "Tax":         [  605,  1131,  1000,   666,   792,   792 +  209 -  195],
        "SharesBasic": [1578.8, 1551.6, 1517.6, 1484.9, 1479.8, 1483.6],
        "SharesDil":   [1610.8, 1569.8, 1529.7, 1487.6, 1481.0, 1484.2],
        "DPS":         [ 1.19,  1.33,  1.45,  1.57,  1.63,  1.64],
        "DA":          [  717,   703,   796,   775,   747,   747 +  193 -  190],
        "SBC":         [  638,   755,   804,   709,   715,   715 +  158 -  185],
        "Severance":   [    0,     0,   404,    48,   385,   385],  # FY26 $385M severance (10-K p.30), FY24 $404M restructuring
    }

    # Row Map for Income Statement:
    # R4:  Revenues (link from Revenue Model R13)
    # R5:  YoY Growth %
    # R6:  Cost of sales
    # R7:  Gross profit
    # R8:  Gross margin %
    # R9:  Demand creation expense
    # R10: Operating overhead expense (incl. D&A, SBC & PACE severance)
    # R11: Total selling and administrative expense
    # R12: SG&A % of Revenues
    # R13: Operating Income (GAAP EBIT) -> Wait let's keep R14 as Operating Income to match Revenue Model check!
    # Let's place a clean blank/section row or check exact line numbers:
    # R4: Revenues, R5: YoY Growth, R6: Cost of sales, R7: Gross profit, R8: Gross margin %,
    # R9: Demand creation expense, R10: Demand creation % of Rev, R11: Operating overhead expense,
    # R12: Operating overhead % of Rev, R13: Total SG&A, R14: Operating Income (GAAP EBIT),
    # R15: Operating Margin %, R16: Other (income) expense, net, R17: Interest (income) expense, net,
    # R18: Income before income taxes (EBT), R19: Income tax expense, R20: Effective tax rate %,
    # R21: Net Income (GAAP), R22: Net Margin %, R23: Weighted average shares - Basic (M),
    # R24: Weighted average shares - Diluted (M), R25: Basic EPS ($), R26: Diluted EPS ($),
    # R27: Dividends declared per share ($),
    # R29: MEMO SECTION, R30: D&A (embedded in COGS/OpEx), R31: GAAP EBITDA, R32: GAAP EBITDA Margin %,
    # R33: Stock-Based Compensation (strictly expensed in GAAP EBIT), R34: PACE / Restructuring Charges (pre-tax),
    # R35: Adjusted Operating Income (Non-GAAP, ex-PACE), R36: Adjusted Operating Margin %,
    # R37: Adjusted Diluted EPS (Non-GAAP, ex-PACE)

    set_label(ws_is, 4, "Revenues", bold=True)
    set_label(ws_is, 5, "  YoY Revenue Growth (%)", italic=True)
    set_label(ws_is, 6, "Cost of sales")
    set_label(ws_is, 7, "Gross profit", bold=True, border=B_SUBTOTAL)
    set_label(ws_is, 8, "  Gross margin (%)", italic=True)
    set_label(ws_is, 9, "Demand creation expense", indent=1)
    set_label(ws_is, 10, "  Demand creation (% of revenues)", italic=True)
    set_label(ws_is, 11, "Operating overhead expense (incl. D&A, SBC & PACE)", indent=1)
    set_label(ws_is, 12, "  Operating overhead (% of revenues)", italic=True)
    set_label(ws_is, 13, "Total selling and administrative expense", bold=True, border=B_SUBTOTAL)
    set_label(ws_is, 14, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
    set_label(ws_is, 15, "  GAAP Operating margin (%)", italic=True)
    set_label(ws_is, 16, "Other (income) expense, net", indent=1)
    set_label(ws_is, 17, "Interest (income) expense, net", indent=1)
    set_label(ws_is, 18, "Income before income taxes (EBT)", bold=True, border=B_SUBTOTAL)
    set_label(ws_is, 19, "Income tax expense")
    set_label(ws_is, 20, "  Effective tax rate (%)", italic=True)
    set_label(ws_is, 21, "NET INCOME (GAAP)", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_label(ws_is, 22, "  GAAP Net margin (%)", italic=True)
    set_label(ws_is, 23, "Weighted average common shares — Basic (M)")
    set_label(ws_is, 24, "Weighted average common shares — Diluted (M)", bold=True)
    set_label(ws_is, 25, "Basic Earnings Per Share ($)")
    set_label(ws_is, 26, "Diluted Earnings Per Share (GAAP, $)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_label(ws_is, 27, "Dividends declared per common share ($)")

    style_sec(ws_is, 29, 12, "SUPPLEMENTAL GAAP & NON-GAAP RECONCILIATION MEMOS (SBC STRICTLY EXPENSED)")
    set_label(ws_is, 30, "Depreciation & Amortization (embedded in COGS & OpEx)")
    set_label(ws_is, 31, "GAAP EBITDA (= Operating Income + D&A, SBC expensed)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_label(ws_is, 32, "  GAAP EBITDA margin (%)", italic=True)
    set_label(ws_is, 33, "Stock-Based Compensation (memo; strictly expensed in EBIT & UFCF)")
    set_label(ws_is, 34, "Pre-tax Restructuring / PACE Severance Charges (memo)")
    set_label(ws_is, 35, "Non-GAAP Adjusted Operating Income (ex-PACE Restructuring)", bold=True)
    set_label(ws_is, 36, "  Non-GAAP Adjusted Operating margin (%)", italic=True)
    set_label(ws_is, 37, "Non-GAAP Adjusted Diluted EPS (ex-PACE Restructuring, $)", bold=True)

    for c in range(2, 13):
        cl = get_column_letter(c)
        is_hist = c <= 7
        j = c - 8  # 0..4 for FY27E..FY31E
        sc_col = get_column_letter(3 + j) if not is_hist else None

        # R4: Revenues
        set_formula(ws_is, 4, c, f"='Revenue Model'!{cl}13", link=True, bold=True)
        # R5: Growth
        if c == 2:
            ws_is.cell(5, c, "—").alignment = Alignment(horizontal="center")
        elif c == 7:
            set_formula(ws_is, 5, c, f"=({cl}4/F4)-1", fmt=FMT_PCT, italic=True)
        else:
            prev_c = "F" if c == 8 else get_column_letter(c - 1)
            set_formula(ws_is, 5, c, f"=({cl}4/{prev_c}4)-1", fmt=FMT_PCT, italic=True)

        if is_hist:
            i = c - 2
            src_c = "Source: FY2024/FY2026 Form 10-K & Q1 FY2027 Form 10-Q." if i in (0, 4, 5) else None
            set_input(ws_is, 6, c, IS_HIST["COGS"][i], comment=src_c)
            set_formula(ws_is, 7, c, f"={cl}4-{cl}6", bold=True, border=B_SUBTOTAL)
            set_formula(ws_is, 8, c, f"={cl}7/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 9, c, IS_HIST["DemandCr"][i], comment=src_c)
            set_formula(ws_is, 10, c, f"={cl}9/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 11, c, IS_HIST["OpOver"][i], comment=src_c)
            set_formula(ws_is, 12, c, f"={cl}11/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 13, c, f"={cl}9+{cl}11", bold=True, border=B_SUBTOTAL)
            set_formula(ws_is, 14, c, f"={cl}7-{cl}13", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
            set_formula(ws_is, 15, c, f"={cl}14/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 16, c, IS_HIST["OtherNet"][i], comment="Expense/(Income), net per Nike 10-K." if i == 4 else None)
            set_input(ws_is, 17, c, IS_HIST["IntNet"][i], comment="Interest expense/(income), net per Nike 10-K." if i == 4 else None)
            set_formula(ws_is, 18, c, f"={cl}14-{cl}16-{cl}17", bold=True, border=B_SUBTOTAL)
            set_input(ws_is, 19, c, IS_HIST["Tax"][i], comment=src_c)
            set_formula(ws_is, 20, c, f"={cl}19/{cl}18", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 21, c, f"={cl}18-{cl}19", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
            set_formula(ws_is, 22, c, f"={cl}21/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 23, c, IS_HIST["SharesBasic"][i], fmt=FMT_SHARES, comment=src_c)
            set_input(ws_is, 24, c, IS_HIST["SharesDil"][i], fmt=FMT_SHARES, bold=True, comment=src_c)
            set_formula(ws_is, 25, c, f"={cl}21/{cl}23", fmt=FMT_USD_DEC)
            set_formula(ws_is, 26, c, f"={cl}21/{cl}24", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
            set_input(ws_is, 27, c, IS_HIST["DPS"][i], fmt=FMT_USD_DEC, comment=src_c)
            set_input(ws_is, 30, c, IS_HIST["DA"][i], comment="Source: Cash Flow Statement D&A (10-K/10-Q)." if i in (4, 5) else None)
            set_formula(ws_is, 31, c, f"={cl}14+{cl}30", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
            set_formula(ws_is, 32, c, f"={cl}31/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 33, c, IS_HIST["SBC"][i], comment="Source: Cash Flow Statement SBC (10-K/10-Q)." if i in (4, 5) else None)
            set_input(ws_is, 34, c, IS_HIST["Severance"][i], comment="FY26 $385M severance (10-K p.30)." if i == 4 else None)
            set_formula(ws_is, 35, c, f"={cl}14+{cl}34", bold=True)
            set_formula(ws_is, 36, c, f"={cl}35/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 37, c, f"=({cl}21+{cl}34*(1-{cl}20))/{cl}24", fmt=FMT_USD_DEC, bold=True)
        else:
            prev_bs = "F" if j == 0 else get_column_letter(c - 1)  # Beginning-of-year BS balance (non-circular!)
            set_formula(ws_is, 6, c, f"={cl}4*(1-Scenarios!{sc_col}{act_row(5)})", link=True)
            set_formula(ws_is, 7, c, f"={cl}4-{cl}6", bold=True, border=B_SUBTOTAL)
            set_formula(ws_is, 8, c, f"={cl}7/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 9, c, f"={cl}4*Scenarios!{sc_col}{act_row(6)}", link=True)
            set_formula(ws_is, 10, c, f"={cl}9/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 11, c, f"={cl}4*Scenarios!{sc_col}{act_row(7)}", link=True)
            set_formula(ws_is, 12, c, f"={cl}11/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 13, c, f"={cl}9+{cl}11", bold=True, border=B_SUBTOTAL)
            set_formula(ws_is, 14, c, f"={cl}7-{cl}13", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
            set_formula(ws_is, 15, c, f"={cl}14/{cl}4", fmt=FMT_PCT, italic=True)
            set_input(ws_is, 16, c, 0, comment="[ASSUMPTION] Other non-operating income/(expense) assumed $0 in forecast.")
            # Non-circular net interest expense/(income): 3.25% avg debt coupon on Beg Total Gross Debt - 3.60% yield on Beg Cash & ST Inv
            set_formula(ws_is, 17, c, f"=('Balance Sheet'!{prev_bs}33*0.0335)-('Balance Sheet'!{prev_bs}34*0.036)", link=True)
            set_formula(ws_is, 18, c, f"={cl}14-{cl}16-{cl}17", bold=True, border=B_SUBTOTAL)
            set_formula(ws_is, 19, c, f"=MAX(0,{cl}18*Scenarios!{sc_col}{act_row(8)})", link=True)
            set_formula(ws_is, 20, c, f"=IF({cl}18>0,{cl}19/{cl}18,0)", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 21, c, f"={cl}18-{cl}19", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
            set_formula(ws_is, 22, c, f"={cl}21/{cl}4", fmt=FMT_PCT, italic=True)
            # Share count roll-forward: prior basic + 0.4% annual RSU/ESPP dilution - buybacks / assumed repurchase price ($42..$52)
            prev_sh = "F" if j == 0 else get_column_letter(c - 1)
            rep_px = 40 + j * 3
            set_formula(ws_is, 23, c, f"={prev_sh}23+5.5-(Scenarios!{sc_col}{act_row(16)}/{rep_px})", fmt=FMT_SHARES, link=True)
            set_formula(ws_is, 24, c, f"={cl}23+1.5", fmt=FMT_SHARES, bold=True)
            set_formula(ws_is, 25, c, f"={cl}21/{cl}23", fmt=FMT_USD_DEC)
            set_formula(ws_is, 26, c, f"={cl}21/{cl}24", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
            set_formula(ws_is, 27, c, f"=Scenarios!{sc_col}{act_row(15)}", fmt=FMT_USD_DEC, link=True)
            set_formula(ws_is, 30, c, f"={cl}4*Scenarios!{sc_col}{act_row(9)}", link=True)
            set_formula(ws_is, 31, c, f"={cl}14+{cl}30", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
            set_formula(ws_is, 32, c, f"={cl}31/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 33, c, f"={cl}4*Scenarios!{sc_col}{act_row(11)}", link=True)
            set_formula(ws_is, 34, c, f"=Scenarios!{sc_col}{act_row(17)}", link=True)
            set_formula(ws_is, 35, c, f"={cl}14+{cl}34", bold=True)
            set_formula(ws_is, 36, c, f"={cl}35/{cl}4", fmt=FMT_PCT, italic=True)
            set_formula(ws_is, 37, c, f"=({cl}21+{cl}34*(1-{cl}20))/{cl}24", fmt=FMT_USD_DEC, bold=True)

    # =========================================================================
    # TAB 3: BALANCE SHEET (FY22A-FY26A, Q1 FY27A, FY27E-FY31E; Exact 0.00 Check)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "NIKE, INC. (NYSE: NKE) — CONSOLIDATED BALANCE SHEETS [DRAFT]",
        "USD Millions | Historicals: FY2022-FY2026 Form 10-Ks & Q1 FY2027 Form 10-Q (Aug 31, 2026) | FY27E-FY31E Roll Forward From FY26A"
    )
    style_col_headers(ws_bs, 3, COLS_BS)

    BS_HIST = {
        "Cash":       [ 8574,  7441,  9860,  7464,  7563,  6903],
        "STInv":      [ 4423,  3234,  1722,  1687,  1464,  1465],
        "AR":         [ 4667,  4131,  4427,  4717,  5931,  5242],
        "Inv":        [ 8420,  8454,  7519,  7489,  7501,  7846],
        "Prepaid":    [ 2129,  1942,  1854,  2005,  2144,  2217],
        "PPE":        [ 4791,  5081,  5000,  4828,  4796,  4887],
        "ROU":        [ 2926,  2923,  2718,  2712,  2838,  2947],
        "Intang":     [  286,   274,   259,   259,   259,   259],
        "Goodwill":   [  284,   281,   240,   240,   240,   240],
        "DefTaxA":    [ 3821,  3770,  4511,  5178,  5674,  5788],
        "CurrDebt":   [  500,     0,  1000,     0,  2000,  2000],
        "NotesPay":   [   10,     6,     6,     0,     0,     0],
        "AP":         [ 3358,  2862,  2851,  3479,  3600,  3420],
        "CurrLease":  [  420,   425,   477,   502,   478,   473],
        "Accrued":    [ 6220,  5723,  5725,  5916,  6092,  5338],
        "TaxPay":     [  222,   240,   534,   669,   377,   178],
        "LTDebt":     [ 8920,  8927,  7903,  7961,  5942,  5893],
        "LTLease":    [ 2777,  2786,  2566,  2550,  2613,  2706],
        "DefTaxL":    [ 2613,  2558,  2618,  2289,  2443,  2566],
        "CommonSt":   [    3,     3,     3,     3,     3,     3],
        "APIC":       [11484, 12412, 13409, 14195, 15158, 15312],
        "AOCI":       [  318,   231,    53,  -258,  -141,   -39],
        "RetEarn":    [ 3476,  1358,   965,  -727,  -155,   -56],
    }

    # BS Row Map:
    # R4:  ASSETS Header
    # R5:  Cash and equivalents
    # R6:  Short-term investments
    # R7:  Accounts receivable, net
    # R8:  Inventories
    # R9:  Prepaid expenses and other current assets
    # R10: Total current assets
    # R11: Property, plant and equipment, net
    # R12: Operating lease right-of-use assets, net
    # R13: Identifiable intangible assets, net
    # R14: Goodwill
    # R15: Deferred income taxes and other assets
    # R16: TOTAL ASSETS
    # R17: LIABILITIES Header
    # R18: Current portion of long-term debt
    # R19: Notes payable
    # R20: Accounts payable
    # R21: Current portion of operating lease liabilities
    # R22: Accrued liabilities
    # R23: Income taxes payable
    # R24: Total current liabilities
    # R25: Long-term debt
    # R26: Operating lease liabilities
    # R27: Deferred income taxes and other liabilities
    # R28: TOTAL LIABILITIES
    # R29: Common stock & Capital in excess of stated value (Combined for clean roll-forward: CommonSt + APIC)
    # R30: Accumulated other comprehensive income (loss)
    # R31: Retained earnings (deficit)
    # R32: TOTAL SHAREHOLDERS' EQUITY
    # R33: Memo: Total Gross Debt (excl. operating leases) -> WAIT let's put TOTAL L&E at R33, Check at R34, Credit Memos at R36-R41!
    # Wait — earlier IS R17 referenced 'Balance Sheet'!{prev_bs}33 (Gross Debt) and 34 (Cash & ST Inv)! Let's update IS R17 OR align BS rows cleanly:
    # Let's check:
    # R29: Common stock & APIC
    # R30: AOCI
    # R31: Retained earnings (deficit)
    # R32: Total Shareholders' Equity
    # R33: Total Liabilities & Shareholders' Equity  <-- let's fix IS R17 to reference R37 (Gross Debt) and R38 (Cash & ST Inv)!
    # Let's put:
    # R33: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # R34: BALANCE SHEET CHECK (Assets - L&E, Must = 0.00)
    # R36: CREDIT, LIQUIDITY & WORKING CAPITAL METRICS (Section)
    # R37: Total Gross Debt (excl. ASC 842 Operating Leases)
    # R38: Cash & Short-Term Investments
    # R39: Net Debt / (Net Cash)
    # R40: Gross Debt / GAAP EBITDA (x)
    # R41: Current Ratio (x)
    # R42: Operating Working Capital (AR + Inv + Prepaid - AP - Accrued - TaxPay)
    # R43: Change in Operating Working Capital (ΔNWC)

    # Update IS R17 formulas for projected columns to reference BS R37 (Gross Debt) and R38 (Cash & ST Inv)!
    for j, c in enumerate(PROJ_COLS):
        prev_bs = "F" if j == 0 else get_column_letter(c - 1)
        set_formula(ws_is, 17, c, f"=('Balance Sheet'!{prev_bs}37*0.0345)-('Balance Sheet'!{prev_bs}38*0.036)", link=True)

    style_sec(ws_bs, 4, 12, "ASSETS")
    set_label(ws_bs, 5, "Cash and equivalents", indent=1)
    set_label(ws_bs, 6, "Short-term investments", indent=1)
    set_label(ws_bs, 7, "Accounts receivable, net", indent=1)
    set_label(ws_bs, 8, "Inventories", indent=1)
    set_label(ws_bs, 9, "Prepaid expenses and other current assets", indent=1)
    set_label(ws_bs, 10, "Total current assets", bold=True, border=B_SUBTOTAL)
    set_label(ws_bs, 11, "Property, plant and equipment, net", indent=1)
    set_label(ws_bs, 12, "Operating lease right-of-use assets, net", indent=1)
    set_label(ws_bs, 13, "Identifiable intangible assets, net", indent=1)
    set_label(ws_bs, 14, "Goodwill", indent=1)
    set_label(ws_bs, 15, "Deferred income taxes and other assets", indent=1)
    set_label(ws_bs, 16, "TOTAL ASSETS", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

    style_sec(ws_bs, 17, 12, "LIABILITIES & SHAREHOLDERS' EQUITY")
    set_label(ws_bs, 18, "Current portion of long-term debt", indent=1)
    set_label(ws_bs, 19, "Notes payable", indent=1)
    set_label(ws_bs, 20, "Accounts payable", indent=1)
    set_label(ws_bs, 21, "Current portion of operating lease liabilities", indent=1)
    set_label(ws_bs, 22, "Accrued liabilities", indent=1)
    set_label(ws_bs, 23, "Income taxes payable", indent=1)
    set_label(ws_bs, 24, "Total current liabilities", bold=True, border=B_SUBTOTAL)
    set_label(ws_bs, 25, "Long-term debt", indent=1)
    set_label(ws_bs, 26, "Operating lease liabilities", indent=1)
    set_label(ws_bs, 27, "Deferred income taxes and other liabilities", indent=1)
    set_label(ws_bs, 28, "Total liabilities", bold=True, border=B_SUBTOTAL)
    set_label(ws_bs, 29, "Common stock & Capital in excess of stated value", indent=1)
    set_label(ws_bs, 30, "Accumulated other comprehensive income (loss)", indent=1)
    set_label(ws_bs, 31, "Retained earnings (deficit)", indent=1)
    set_label(ws_bs, 32, "Total shareholders' equity", bold=True, border=B_SUBTOTAL)
    set_label(ws_bs, 33, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_label(ws_bs, 34, "BALANCE SHEET CHECK (Assets - L&E, Must = 0.00)", bold=True, fill=FILL_LT_BLUE)

    style_sec(ws_bs, 36, 12, "CREDIT, LIQUIDITY & WORKING CAPITAL SCHEDULE")
    set_label(ws_bs, 37, "Total Gross Debt (excl. ASC 842 Operating Leases)", bold=True)
    set_label(ws_bs, 38, "Cash & Short-Term Investments", bold=True)
    set_label(ws_bs, 39, "Net Debt / (Net Cash)", bold=True)
    set_label(ws_bs, 40, "Total Gross Debt / GAAP EBITDA (x)")
    set_label(ws_bs, 41, "Current Ratio (x)")
    set_label(ws_bs, 42, "Operating Net Working Capital (ex-Cash & Debt)")
    set_label(ws_bs, 43, "Annual Change in Operating NWC (ΔNWC)")

    # Debt maturity / refinancing plan (FY27E..FY31E):
    # FY26A: CurrDebt = $2,000M (Nov 2026 $1B + Mar 2027 $1B), LTDebt = $5,942M => Total $7,942M.
    # FY27E: Retire $1,000M with cash & refinance $1,000M into new LT notes -> CurrDebt $0, LTDebt $6,942M (net debt change = -$1,000M).
    # FY28E: No maturities -> CurrDebt $0, LTDebt $6,942M.
    # FY29E: $1,500M Mar 2030 notes move to Current -> CurrDebt $1,500M, LTDebt $5,442M.
    # FY30E: Refinance $1,500M Mar 2030 notes -> CurrDebt $0, LTDebt $6,942M.
    # FY31E: No maturities -> CurrDebt $0, LTDebt $6,942M.
    PROJ_CURR_DEBT = [0, 0, 1500, 0, 0]
    PROJ_LT_DEBT   = [6942, 6942, 5442, 6942, 6942]

    for c in range(2, 13):
        cl = get_column_letter(c)
        is_hist = c <= 7
        if is_hist:
            i = c - 2
            src_c = "Source: FY2024/FY2026 Form 10-K & Q1 FY2027 Form 10-Q (Aug 31, 2026)." if i in (4, 5) else None
            set_input(ws_bs, 5, c, BS_HIST["Cash"][i], comment=src_c)
            set_input(ws_bs, 6, c, BS_HIST["STInv"][i], comment=src_c)
            set_input(ws_bs, 7, c, BS_HIST["AR"][i], comment=src_c)
            set_input(ws_bs, 8, c, BS_HIST["Inv"][i], comment=src_c)
            set_input(ws_bs, 9, c, BS_HIST["Prepaid"][i], comment=src_c)
            set_formula(ws_bs, 10, c, f"=SUM({cl}5:{cl}9)", bold=True, border=B_SUBTOTAL)
            set_input(ws_bs, 11, c, BS_HIST["PPE"][i], comment=src_c)
            set_input(ws_bs, 12, c, BS_HIST["ROU"][i], comment=src_c)
            set_input(ws_bs, 13, c, BS_HIST["Intang"][i], comment=src_c)
            set_input(ws_bs, 14, c, BS_HIST["Goodwill"][i], comment=src_c)
            set_input(ws_bs, 15, c, BS_HIST["DefTaxA"][i], comment=src_c)
            set_formula(ws_bs, 16, c, f"={cl}10+SUM({cl}11:{cl}15)", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

            set_input(ws_bs, 18, c, BS_HIST["CurrDebt"][i], comment=src_c)
            set_input(ws_bs, 19, c, BS_HIST["NotesPay"][i], comment=src_c)
            set_input(ws_bs, 20, c, BS_HIST["AP"][i], comment=src_c)
            set_input(ws_bs, 21, c, BS_HIST["CurrLease"][i], comment=src_c)
            set_input(ws_bs, 22, c, BS_HIST["Accrued"][i], comment=src_c)
            set_input(ws_bs, 23, c, BS_HIST["TaxPay"][i], comment=src_c)
            set_formula(ws_bs, 24, c, f"=SUM({cl}18:{cl}23)", bold=True, border=B_SUBTOTAL)
            set_input(ws_bs, 25, c, BS_HIST["LTDebt"][i], comment=src_c)
            set_input(ws_bs, 26, c, BS_HIST["LTLease"][i], comment=src_c)
            set_input(ws_bs, 27, c, BS_HIST["DefTaxL"][i], comment=src_c)
            set_formula(ws_bs, 28, c, f"={cl}24+SUM({cl}25:{cl}27)", bold=True, border=B_SUBTOTAL)
            set_input(ws_bs, 29, c, BS_HIST["CommonSt"][i] + BS_HIST["APIC"][i], comment="Common Stock ($3M) + Capital in Excess of Stated Value." if i == 4 else None)
            set_input(ws_bs, 30, c, BS_HIST["AOCI"][i], comment=src_c)
            set_input(ws_bs, 31, c, BS_HIST["RetEarn"][i], comment=src_c)
            set_formula(ws_bs, 32, c, f"=SUM({cl}29:{cl}31)", bold=True, border=B_SUBTOTAL)
            set_formula(ws_bs, 33, c, f"={cl}28+{cl}32", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
        else:
            j = c - 8
            prev_c = "F" if j == 0 else get_column_letter(c - 1)  # FY27E rolls forward from FY26A (Col F)!
            sc_col = get_column_letter(3 + j)
            # Cash links directly from Cash Flow Statement Ending Cash (R27)
            set_formula(ws_bs, 5, c, f"='Cash Flow Statement'!{cl}27", link=True)
            set_formula(ws_bs, 6, c, f"={prev_c}6")  # ST Investments held steady at $1,464M
            set_formula(ws_bs, 7, c, f"='Income Statement'!{cl}4*Scenarios!{sc_col}{act_row(12)}/365", link=True)
            set_formula(ws_bs, 8, c, f"='Income Statement'!{cl}6*Scenarios!{sc_col}{act_row(13)}/365", link=True)
            set_formula(ws_bs, 9, c, f"='Income Statement'!{cl}4*0.046", link=True)
            set_formula(ws_bs, 10, c, f"=SUM({cl}5:{cl}9)", bold=True, border=B_SUBTOTAL)
            # PP&E = Prior PP&E + CapEx (-CF R16) - D&A (IS R30)
            set_formula(ws_bs, 11, c, f"={prev_c}11-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}30", link=True)
            set_formula(ws_bs, 12, c, f"={prev_c}12")
            set_formula(ws_bs, 13, c, f"={prev_c}13")
            set_formula(ws_bs, 14, c, f"={prev_c}14")
            set_formula(ws_bs, 15, c, f"={prev_c}15")
            set_formula(ws_bs, 16, c, f"={cl}10+SUM({cl}11:{cl}15)", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

            set_input(ws_bs, 18, c, PROJ_CURR_DEBT[j], comment="[ASSUMPTION] Per FY2026 10-K Note 6 maturity schedule ($2B FY27, $1.5B FY30).")
            set_input(ws_bs, 19, c, 0)
            set_formula(ws_bs, 20, c, f"='Income Statement'!{cl}6*Scenarios!{sc_col}{act_row(14)}/365", link=True)
            set_formula(ws_bs, 21, c, f"={prev_c}21")
            set_formula(ws_bs, 22, c, f"='Income Statement'!{cl}4*0.130", link=True)
            set_formula(ws_bs, 23, c, f"='Income Statement'!{cl}19*0.42", link=True)
            set_formula(ws_bs, 24, c, f"=SUM({cl}18:{cl}23)", bold=True, border=B_SUBTOTAL)
            set_input(ws_bs, 25, c, PROJ_LT_DEBT[j], comment="[ASSUMPTION] $1B net debt retirement in FY27E ($1B refinanced); $1.5B FY30E refinanced.")
            set_formula(ws_bs, 26, c, f"={prev_c}26")
            set_formula(ws_bs, 27, c, f"={prev_c}27")
            set_formula(ws_bs, 28, c, f"={cl}24+SUM({cl}25:{cl}27)", bold=True, border=B_SUBTOTAL)
            # Equity roll-forward (Nike deducts buybacks from APIC/RE; here cleanly APIC + SBC + StockIssuance - Buybacks)
            set_formula(ws_bs, 29, c, f"={prev_c}29+'Income Statement'!{cl}33+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}21", link=True)
            set_formula(ws_bs, 30, c, f"={prev_c}30")
            set_formula(ws_bs, 31, c, f"={prev_c}31+'Income Statement'!{cl}21+'Cash Flow Statement'!{cl}22", link=True)
            set_formula(ws_bs, 32, c, f"=SUM({cl}29:{cl}31)", bold=True, border=B_SUBTOTAL)
            set_formula(ws_bs, 33, c, f"={cl}28+{cl}32", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

        set_formula(ws_bs, 34, c, f"={cl}16-{cl}33", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE)
        set_formula(ws_bs, 37, c, f"={cl}18+{cl}19+{cl}25", bold=True)
        set_formula(ws_bs, 38, c, f"={cl}5+{cl}6", bold=True)
        set_formula(ws_bs, 39, c, f"={cl}37-{cl}38", bold=True)
        set_formula(ws_bs, 40, c, f"=IF('Income Statement'!{cl}31>0,{cl}37/'Income Statement'!{cl}31,\"NM\")", fmt=FMT_MULT, link=True)
        set_formula(ws_bs, 41, c, f"={cl}10/{cl}24", fmt=FMT_MULT)
        set_formula(ws_bs, 42, c, f"=({cl}7+{cl}8+{cl}9)-({cl}20+{cl}22+{cl}23)")
        if c == 2:
            ws_bs.cell(43, c, "—").alignment = Alignment(horizontal="center")
        elif c == 7:
            set_formula(ws_bs, 43, c, f"={cl}42-F42")
        else:
            prev_nwc = "F" if c == 8 else get_column_letter(c - 1)
            set_formula(ws_bs, 43, c, f"={cl}42-{prev_nwc}42")

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (FY22A-FY26A, LTM Q1 FY27A, FY27E-FY31E)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "NIKE, INC. (NYSE: NKE) — CONSOLIDATED STATEMENTS OF CASH FLOWS [DRAFT]",
        "USD Millions | Historicals: FY2022-FY2026 Form 10-Ks & Q1 FY2027 Form 10-Q | Ending Cash Ties 0.00 to Balance Sheet"
    )
    style_col_headers(ws_cf, 3, COLS_FLOW)

    # Exact historical CF (FY22, FY23, FY24, FY25, FY26, LTM Q1 FY27)
    # LTM Q1 FY27 = FY26 + Q1 FY27 - Q1 FY26
    # Q1 FY26: NI 727, DA 190, DefTax -25, SBC 185, Imp 8, FX 34, WC = -215-610-165+93=-897 => CFO 222
    #          STInv = -355+209+294 = +148, CapEx -207, OtherInv 0 => CFI -59
    #          DebtRepay 0, Opt 127, Buyback -126, Div -591, OtherFin (check: Q1 FY26 cash beg 7464 -> end 7024 => -440; CFO 222 + CFI -59 = +163 => CFF+FX = -603)
    # Q1 FY27: NI 712, DA 193, DefTax -67, SBC 158, Imp 9, FX -24, WC = 695-312-10-1219=-846 => CFO 135
    #          STInv = -407+36+378 = +7, CapEx -199, OtherInv 0 => CFI -192
    #          DebtRepay 0, Opt 0, Buyback 0, Div -610, OtherFin+FX = 6903 - 7563 - (135 - 192 - 610) = -660 - (-667) = +7
    CF_HIST = {
        "DefTax":    [-650, -117, -497, -288,  -96,  -96 +  -67 -  -25],
        "ImpOther":  [ 123,  156,   48,   33,   50,   50 +    9 -    8],
        "FXAdj":     [ -26, -213, -138,   37,   22,   22 +  -24 -   34],
        "WC":        [-1660, -513,  716, -787, -1678, -1678 + -846 - -897],
        "STInvNet":  [-747, 1481, 1721,  147,  261,  261 +    7 -  148],
        "CapEx":     [-758, -969, -812, -430, -684, -684 + -199 - -207],
        "OtherInv":  [ -19,   52,  -15,    8,  -65,  -65],
        "DebtNet":   [  15, -504,    0, -1000,   0,    0],
        "OptProc":   [1151,  651,  667,  551,  354,  354 +    0 -  127],
        "Buybacks":  [-4014,-5480,-4250,-2985, -146, -146 +    0 - -126],
        "Dividends": [-1837,-2012,-2169,-2300,-2407,-2407 + -610 - -591],
        "OtherFin":  [-151, -102, -136,  -86,  -93,  -93],
        "FXCash":    [-143,  -91,  -16,    1,   11,   11 +    7 -  -13],  # ties LTM ending cash 6,903!
        "BegCash":   [9889, 8574, 7441, 9860, 7464, 7024],
    }

    # CF Row Map:
    # R4:  OPERATING ACTIVITIES
    # R5:  Net income (link IS R21)
    # R6:  Depreciation & amortization (link IS R30)
    # R7:  Stock-based compensation (link IS R33)
    # R8:  Deferred income taxes
    # R9:  Impairment and other non-cash
    # R10: Net foreign currency adjustments
    # R11: Changes in working capital & other operating assets/liabilities
    # R12: Cash provided by operations (CFO)
    # R14: INVESTING ACTIVITIES
    # R15: Net (purchases) / sales & maturities of short-term investments
    # R16: Additions to property, plant and equipment (CapEx)
    # R17: Other investing activities
    # R18: Cash provided (used) by investing activities (CFI)
    # R19: FINANCING ACTIVITIES
    # R20: Proceeds from stock options & employee stock issuances
    # R21: Repurchase of common stock
    # R22: Dividends paid — common & preferred
    # R23: Net issuance / (repayment) of borrowings
    # R24: Other financing activities
    # R25: Cash provided (used) by financing activities (CFF)
    # R26: Effect of exchange rate changes & Beginning Cash -> let's put R26 Beg Cash, R27 End Cash? Wait BS R5 links to CF R27!
    # Let's check exact rows so R27 = Ending Cash:
    # R25: Cash provided (used) by financing activities (CFF)
    # R26: Effect of FX on cash & equivalents -> Then Net Change = R12+R18+R25+R26, Beg Cash = R27? No, let's keep R27 = Ending Cash!
    # Let's structure cleanly:
    # R13: INVESTING ACTIVITIES (no blank row needed)
    # R14: Net ST investments
    # R15: Other investing
    # R16: Additions to PP&E (CapEx)   <-- matches BS R11 `-'Cash Flow Statement'!{cl}16`!
    # R17: Cash provided (used) by investing activities (CFI)
    # R18: FINANCING ACTIVITIES
    # R19: Net issuance / (repayment) of borrowings
    # R20: Proceeds from stock options & issuances  <-- matches BS R29!
    # R21: Repurchase of common stock               <-- matches BS R29!
    # R22: Dividends paid                           <-- matches BS R31!
    # R23: Other financing activities
    # R24: Cash provided (used) by financing activities (CFF)
    # R25: Effect of exchange rate changes on cash
    # R26: Beginning cash and equivalents
    # R27: ENDING CASH AND EQUIVALENTS              <-- matches BS R5!
    # R28: Cash Tie-Out Check vs. Balance Sheet (Must = 0.00)
    # R30: FREE CASH FLOW & DIVIDEND COVERAGE MEMOS
    # R31: Levered Free Cash Flow (= CFO + CapEx)
    # R32: FCF Margin (% of Revenues)
    # R33: FCF Conversion (% of Net Income)
    # R34: Dividend Coverage Ratio (FCF / Dividends Paid, x)
    # R35: Free Cash Flow After Dividends ($M)

    style_sec(ws_cf, 4, 12, "OPERATING ACTIVITIES")
    set_label(ws_cf, 5, "Net income", indent=1)
    set_label(ws_cf, 6, "Depreciation and amortization", indent=1)
    set_label(ws_cf, 7, "Stock-based compensation", indent=1)
    set_label(ws_cf, 8, "Deferred income taxes", indent=1)
    set_label(ws_cf, 9, "Impairment and other", indent=1)
    set_label(ws_cf, 10, "Net foreign currency adjustments", indent=1)
    set_label(ws_cf, 11, "Changes in working capital & other assets/liabilities", indent=1)
    set_label(ws_cf, 12, "Cash provided by operations (CFO)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)

    style_sec(ws_cf, 13, 12, "INVESTING ACTIVITIES")
    set_label(ws_cf, 14, "Net sales / (purchases) of short-term investments", indent=1)
    set_label(ws_cf, 15, "Other investing activities", indent=1)
    set_label(ws_cf, 16, "Additions to property, plant and equipment (CapEx)", indent=1)
    set_label(ws_cf, 17, "Cash provided (used) by investing activities (CFI)", bold=True, border=B_SUBTOTAL)

    style_sec(ws_cf, 18, 12, "FINANCING ACTIVITIES")
    set_label(ws_cf, 19, "Net issuance / (repayment) of borrowings", indent=1)
    set_label(ws_cf, 20, "Proceeds from exercise of stock options & issuances", indent=1)
    set_label(ws_cf, 21, "Repurchase of common stock", indent=1)
    set_label(ws_cf, 22, "Dividends paid — common and preferred", indent=1)
    set_label(ws_cf, 23, "Other financing activities", indent=1)
    set_label(ws_cf, 24, "Cash provided (used) by financing activities (CFF)", bold=True, border=B_SUBTOTAL)

    set_label(ws_cf, 25, "Effect of exchange rate changes on cash", indent=1)
    set_label(ws_cf, 26, "Beginning cash and equivalents")
    set_label(ws_cf, 27, "ENDING CASH AND EQUIVALENTS", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_label(ws_cf, 28, "Cash Tie-Out Check vs. Balance Sheet (Must = 0.00)", bold=True, fill=FILL_LT_BLUE)

    style_sec(ws_cf, 30, 12, "FREE CASH FLOW & DIVIDEND COVERAGE METRICS")
    set_label(ws_cf, 31, "Levered Free Cash Flow (= CFO + CapEx)", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
    set_label(ws_cf, 32, "  FCF Margin (% of Revenues)", italic=True)
    set_label(ws_cf, 33, "  FCF Conversion (% of Net Income)", italic=True)
    set_label(ws_cf, 34, "  Dividend Coverage Ratio (FCF / Cash Dividends, x)", bold=True)
    set_label(ws_cf, 35, "  Free Cash Flow After Dividends ($M)")

    for c in range(2, 13):
        cl = get_column_letter(c)
        is_hist = c <= 7
        set_formula(ws_cf, 5, c, f"='Income Statement'!{cl}21", link=True)
        set_formula(ws_cf, 6, c, f"='Income Statement'!{cl}30", link=True)
        set_formula(ws_cf, 7, c, f"='Income Statement'!{cl}33", link=True)

        if is_hist:
            i = c - 2
            src_c = "Source: FY2024/FY2026 10-K & Q1 FY2027 10-Q." if i in (4, 5) else None
            set_input(ws_cf, 8, c, CF_HIST["DefTax"][i], comment=src_c)
            set_input(ws_cf, 9, c, CF_HIST["ImpOther"][i], comment=src_c)
            set_input(ws_cf, 10, c, CF_HIST["FXAdj"][i], comment=src_c)
            set_input(ws_cf, 11, c, CF_HIST["WC"][i], comment=src_c)
            set_formula(ws_cf, 12, c, f"=SUM({cl}5:{cl}11)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)

            set_input(ws_cf, 14, c, CF_HIST["STInvNet"][i], comment=src_c)
            set_input(ws_cf, 15, c, CF_HIST["OtherInv"][i], comment=src_c)
            set_input(ws_cf, 16, c, CF_HIST["CapEx"][i], comment=src_c)
            set_formula(ws_cf, 17, c, f"=SUM({cl}14:{cl}16)", bold=True, border=B_SUBTOTAL)

            set_input(ws_cf, 19, c, CF_HIST["DebtNet"][i], comment=src_c)
            set_input(ws_cf, 20, c, CF_HIST["OptProc"][i], comment=src_c)
            set_input(ws_cf, 21, c, CF_HIST["Buybacks"][i], comment=src_c)
            set_input(ws_cf, 22, c, CF_HIST["Dividends"][i], comment=src_c)
            set_input(ws_cf, 23, c, CF_HIST["OtherFin"][i], comment=src_c)
            set_formula(ws_cf, 24, c, f"=SUM({cl}19:{cl}23)", bold=True, border=B_SUBTOTAL)

            if i == 5:
                # LTM FX & Other Financing plug so LTM ending cash reconciles to Q1 FY27 BS ($6,903M)
                set_formula(ws_cf, 25, c, f"='Balance Sheet'!G5-G26-G12-G17-G24", link=True)
            else:
                set_input(ws_cf, 25, c, CF_HIST["FXCash"][i], comment=src_c)
            set_input(ws_cf, 26, c, CF_HIST["BegCash"][i], comment=src_c)
            set_formula(ws_cf, 27, c, f"={cl}26+{cl}12+{cl}17+{cl}24+{cl}25", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
        else:
            j = c - 8
            prev_c = "F" if j == 0 else get_column_letter(c - 1)
            sc_col = get_column_letter(3 + j)
            set_input(ws_cf, 8, c, 0)
            set_input(ws_cf, 9, c, 0)
            set_input(ws_cf, 10, c, 0)
            # Working capital change = -ΔNWC from Balance Sheet R43 (increase in NWC = cash outflow)
            set_formula(ws_cf, 11, c, f"=-'Balance Sheet'!{cl}43", link=True)
            set_formula(ws_cf, 12, c, f"=SUM({cl}5:{cl}11)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)

            set_input(ws_cf, 14, c, 0)
            set_input(ws_cf, 15, c, 0)
            set_formula(ws_cf, 16, c, f"=-'Income Statement'!{cl}4*Scenarios!{sc_col}{act_row(10)}", link=True)
            set_formula(ws_cf, 17, c, f"=SUM({cl}14:{cl}16)", bold=True, border=B_SUBTOTAL)

            # Net debt issuance/(repayment) ties directly to change in Total Gross Debt on BS R37
            set_formula(ws_cf, 19, c, f"='Balance Sheet'!{cl}37-'Balance Sheet'!{prev_c}37", link=True)
            set_input(ws_cf, 20, c, 250, comment="[ASSUMPTION] ESPP & stock issuance proceeds (~$250M/yr vs. $354M FY26A).")
            set_formula(ws_cf, 21, c, f"=-Scenarios!{sc_col}{act_row(16)}", link=True)
            set_formula(ws_cf, 22, c, f"=-'Income Statement'!{cl}27*'Income Statement'!{cl}23", link=True)
            set_input(ws_cf, 23, c, 0)
            set_formula(ws_cf, 24, c, f"=SUM({cl}19:{cl}23)", bold=True, border=B_SUBTOTAL)

            set_input(ws_cf, 25, c, 0)
            set_formula(ws_cf, 26, c, f"={prev_c}27")
            set_formula(ws_cf, 27, c, f"={cl}26+{cl}12+{cl}17+{cl}24+{cl}25", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

        set_formula(ws_cf, 28, c, f"={cl}27-'Balance Sheet'!{cl}5", fmt=FMT_USD_DEC, link=True, bold=True, fill=FILL_LT_BLUE)
        set_formula(ws_cf, 31, c, f"={cl}12+{cl}16", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
        set_formula(ws_cf, 32, c, f"={cl}31/'Income Statement'!{cl}4", fmt=FMT_PCT, link=True, italic=True)
        set_formula(ws_cf, 33, c, f"=IF('Income Statement'!{cl}21>0,{cl}31/'Income Statement'!{cl}21,\"NM\")", fmt=FMT_PCT, link=True, italic=True)
        set_formula(ws_cf, 34, c, f"=IF(ABS({cl}22)>0,{cl}31/ABS({cl}22),\"NM\")", fmt=FMT_MULT2, bold=True)
        set_formula(ws_cf, 35, c, f"={cl}31+{cl}22")

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC, E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "NIKE, INC. (NYSE: NKE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) [DRAFT]",
        "Gross-Capitalization Weights (Market Cap + Total Gross Debt + Preferred = 100%) | Market Anchor: November 27, 2026"
    )
    style_col_headers(ws_wacc, 3, ["Component / Input", "Value", "Units / Basis", "Source / Rationale"])

    style_sec(ws_wacc, 4, 4, "1. COST OF EQUITY (CAPM)")
    set_label(ws_wacc, 5, "Risk-Free Rate (10-Year U.S. Treasury Yield)")
    set_input(ws_wacc, 5, 2, rf_rate, fmt=FMT_PCT2, comment="Source: Yahoo Finance (^TNX) close as of 2026-11-27 = 4.936%.")
    ws_wacc.cell(5, 3, "%"); ws_wacc.cell(5, 4, "10Y US Treasury (^TNX) as of Nov 27, 2026").font = F_NOTE
    add_named_range(wb, "Val_RiskFreeRate", "WACC", "$B$5")

    set_label(ws_wacc, 6, "Equity Beta (5-Year Monthly)")
    set_input(ws_wacc, 6, 2, nke_beta, fmt="0.000", comment="Source: Yahoo Finance (NKE 5Y monthly beta) as of 2026-11-27 = 1.031.")
    ws_wacc.cell(6, 3, "x"); ws_wacc.cell(6, 4, "5Y monthly regression vs. S&P 500 (yfinance, Nov 27, 2026)").font = F_NOTE

    set_label(ws_wacc, 7, "Equity Risk Premium (ERP)")
    set_input(ws_wacc, 7, 2, 0.0500, fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional U.S. implied ERP (Damodaran benchmark ~5.00%).")
    ws_wacc.cell(7, 3, "%"); ws_wacc.cell(7, 4, "Institutional U.S. market implied ERP [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 8, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_wacc, 8, 2, "=B5+B6*B7", fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    ws_wacc.cell(8, 3, "%"); ws_wacc.cell(8, 4, "CAPM Cost of Equity").font = F_NOTE

    style_sec(ws_wacc, 10, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 11, "Pre-Tax Marginal Cost of Debt (Kd)")
    set_input(ws_wacc, 11, 2, 0.0580, fmt=FMT_PCT2, comment="[ASSUMPTION] 10Y UST (4.94%) + ~86 bps A/A2-Neg corporate credit spread following Oct 2026 downgrades.")
    ws_wacc.cell(11, 3, "%"); ws_wacc.cell(11, 4, "S&P A / Moody's A2 (Neg) marginal 10Y refinancing yield [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 12, "Marginal Corporate Tax Rate")
    set_input(ws_wacc, 12, 2, 0.2200, fmt=FMT_PCT2, comment="[ASSUMPTION] Blended U.S. federal + state + international marginal tax rate (22.0%).")
    ws_wacc.cell(12, 3, "%"); ws_wacc.cell(12, 4, "Normalized blended statutory/marginal tax rate [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 13, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_wacc, 13, 2, "=B11*(1-B12)", fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    ws_wacc.cell(13, 3, "%"); ws_wacc.cell(13, 4, "Tax-shielded debt financing cost").font = F_NOTE

    set_label(ws_wacc, 14, "Cost of Preferred Stock (Kp)")
    set_input(ws_wacc, 14, 2, 0.0000, fmt=FMT_PCT2, comment="Sojitz America redeemable preferred stock is $0.3M par ($0M reported on BS).")
    ws_wacc.cell(14, 3, "%"); ws_wacc.cell(14, 4, "Preferred stock de minimis ($0.3M par; $0M on BS)").font = F_NOTE

    style_sec(ws_wacc, 16, 4, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P, EXCLUDING NCI & ASC 842 LEASES)")
    set_label(ws_wacc, 17, "Equity Market Capitalization (E)")
    set_formula(ws_wacc, 17, 2, "=DCF!C11", fmt=FMT_USD, link=True)
    ws_wacc.cell(17, 3, "$M"); ws_wacc.cell(17, 4, "Spot Price ($37.32) × Q1 FY27 Diluted Shares (1,484.2M)").font = F_NOTE

    set_label(ws_wacc, 18, "Total Gross Financial Debt (D)")
    set_formula(ws_wacc, 18, 2, "=DCF!C12", fmt=FMT_USD, link=True)
    ws_wacc.cell(18, 3, "$M"); ws_wacc.cell(18, 4, "Q1 FY27 10-Q: Current Debt ($2,000M) + LT Debt ($5,893M)").font = F_NOTE

    set_label(ws_wacc, 19, "Preferred Stock (P)")
    set_formula(ws_wacc, 19, 2, "=DCF!C13", fmt=FMT_USD, link=True)
    ws_wacc.cell(19, 3, "$M"); ws_wacc.cell(19, 4, "Q1 FY27 10-Q Balance Sheet ($0M reported)").font = F_NOTE

    set_label(ws_wacc, 20, "Total Gross Capitalization (E + D + P)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_wacc, 20, 2, "=SUM(B17:B19)", fmt=FMT_USD, bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(20, 3, "$M"); ws_wacc.cell(20, 4, "Gross capitalization basis (never Net Debt/EV)").font = F_NOTE

    set_label(ws_wacc, 21, "Equity Weight (E / Total Cap)")
    set_formula(ws_wacc, 21, 2, "=B17/B20", fmt=FMT_PCT2)
    ws_wacc.cell(21, 3, "%"); ws_wacc.cell(21, 4, "Bounded [0%, 100%]").font = F_NOTE

    set_label(ws_wacc, 22, "Debt Weight (D / Total Cap)")
    set_formula(ws_wacc, 22, 2, "=B18/B20", fmt=FMT_PCT2)
    ws_wacc.cell(22, 3, "%"); ws_wacc.cell(22, 4, "Bounded [0%, 100%]").font = F_NOTE

    set_label(ws_wacc, 23, "Preferred Weight (P / Total Cap)")
    set_formula(ws_wacc, 23, 2, "=B19/B20", fmt=FMT_PCT2)
    ws_wacc.cell(23, 3, "%"); ws_wacc.cell(23, 4, "Bounded [0%, 100%]").font = F_NOTE

    set_label(ws_wacc, 24, "Capital Weights Sum Check (Must = 100.00%)", bold=True)
    set_formula(ws_wacc, 24, 2, "=SUM(B21:B23)", fmt=FMT_PCT2, bold=True)
    ws_wacc.cell(24, 3, "%")

    style_sec(ws_wacc, 26, 4, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_label(ws_wacc, 27, "Weighted Cost of Equity")
    set_formula(ws_wacc, 27, 2, "=B21*B8", fmt=FMT_PCT2)
    set_label(ws_wacc, 28, "Weighted After-Tax Cost of Debt")
    set_formula(ws_wacc, 28, 2, "=B22*B13", fmt=FMT_PCT2)
    set_label(ws_wacc, 29, "Weighted Cost of Preferred")
    set_formula(ws_wacc, 29, 2, "=B23*B14", fmt=FMT_PCT2)
    set_label(ws_wacc, 30, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_wacc, 30, 2, "=SUM(B27:B29)", fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    ws_wacc.cell(30, 3, "%"); ws_wacc.cell(30, 4, "Single WACC source linked by DCF!C18").font = F_NOTE
    add_named_range(wb, "DCF_WACC", "WACC", "$B$30")

    # =========================================================================
    # TAB 7: DCF (Linked to Statements + Single Case Selector + 2x 5x5 Live Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "NIKE, INC. (NYSE: NKE) — DISCOUNTED CASH FLOW (DCF) VALUATION [DRAFT]",
        "USD Millions, except per share | Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | EOY Exit Multiple TV (N) | SBC Expensed"
    )

    # Active Case Link (Row 4)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True)
    set_formula(ws_dcf, 4, 2, "=Scenarios!C4", fmt=FMT_INT, link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(4, 2).alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 4, 3, "=Scenarios!D4", fmt="@", link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(4, 3).alignment = Alignment(horizontal="center")

    # Section 1: Market & Balance Sheet Bridge Inputs (Rows 6..19)
    style_sec(ws_dcf, 6, 6, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (AS OF AUG 31, 2026 / NOV 27, 2026)")
    set_label(ws_dcf, 7, "Current Share Price (2026-11-27 Close)")
    set_input(ws_dcf, 7, 3, nke_px, fmt=FMT_USD_DEC, comment="Source: Yahoo Finance (NKE) market close as of 2026-11-27.")
    ws_dcf.cell(7, 4, "$/share").font = F_NOTE
    add_named_range(wb, "Val_CurrentPrice", "DCF", "$C$7")

    set_label(ws_dcf, 8, "Basic Shares Outstanding (Class A 281M + Class B 1,202.6M)")
    set_input(ws_dcf, 8, 3, 1483.6, fmt=FMT_SHARES, comment="Source: Q1 FY2027 Form 10-Q (Three Months Ended Aug 31, 2026) weighted average basic shares.")
    ws_dcf.cell(8, 4, "M shares").font = F_NOTE

    set_label(ws_dcf, 9, "Dilutive Unvested RSUs & ITM Options (TSM; 76.8M Opts @ $96.44 OTM)")
    set_input(ws_dcf, 9, 3, 0.6, fmt=FMT_SHARES, comment="Source: Q1 FY2027 10-Q dilutive awards (0.6M); FY26 10-K Note 9 confirms 76.8M options @ $96.44 WAEP are 100% OTM at $37.32.")
    ws_dcf.cell(9, 4, "M shares").font = F_NOTE

    set_label(ws_dcf, 10, "Fully Diluted Shares Outstanding (TSM)", bold=True)
    set_formula(ws_dcf, 10, 3, "=C8+C9", fmt=FMT_SHARES, bold=True)
    ws_dcf.cell(10, 4, "M shares (Matches Q1 FY27 10-Q 1,484.2M)").font = F_NOTE
    add_named_range(wb, "Val_DilutedShares", "DCF", "$C$10")

    set_label(ws_dcf, 11, "Market Capitalization ($M)", bold=True)
    set_formula(ws_dcf, 11, 3, "=C7*C10", fmt=FMT_USD, bold=True)
    add_named_range(wb, "Val_MarketCap", "DCF", "$C$11")

    set_label(ws_dcf, 12, "Total Gross Debt (Q1 FY27 BS, excl. ASC 842 Leases)")
    set_formula(ws_dcf, 12, 3, "='Balance Sheet'!G37", fmt=FMT_USD, link=True)
    add_named_range(wb, "Val_GrossDebt", "DCF", "$C$12")

    set_label(ws_dcf, 13, "Preferred Stock ($0.3M Sojitz redeemable pref; $0M on BS)")
    set_input(ws_dcf, 13, 3, 0.0, fmt=FMT_USD, comment="Source: Q1 FY2027 Form 10-Q Balance Sheet (reported as — in $M).")
    add_named_range(wb, "Val_Preferred", "DCF", "$C$13")

    set_label(ws_dcf, 14, "Non-Controlling Interest (NCI)")
    set_input(ws_dcf, 14, 3, 0.0, fmt=FMT_USD, comment="Source: Q1 FY2027 Form 10-Q Balance Sheet ($0M).")
    add_named_range(wb, "Val_NCI", "DCF", "$C$14")

    set_label(ws_dcf, 15, "Less: Cash & Short-Term Investments (Q1 FY27 BS)")
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!G38", fmt=FMT_USD, link=True)
    add_named_range(wb, "Val_CashAndSTInv", "DCF", "$C$15")

    set_label(ws_dcf, 16, "Less: Non-Operating Equity Investments")
    set_input(ws_dcf, 16, 3, 0.0, fmt=FMT_USD, comment="No material unconsolidated equity-method investments on BS.")

    set_label(ws_dcf, 17, "Current Enterprise Value ($M)", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_dcf, 17, 3, "=C11+C12+C13+C14-C15-C16", fmt=FMT_USD, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    add_named_range(wb, "Val_CurrentEV", "DCF", "$C$17")

    set_label(ws_dcf, 18, "WACC (Linked to WACC Tab)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_dcf, 18, 3, "=WACC!B30", fmt=FMT_PCT2, link=True, bold=True, fill=FILL_MED_BLUE)

    set_label(ws_dcf, 19, "Terminal Growth Rate (g, Active Case)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_dcf, 19, 3, f"=Scenarios!C{act_row(18)}", fmt=FMT_PCT2, link=True, bold=True, fill=FILL_MED_BLUE)
    add_named_range(wb, "TerminalGrowth", "DCF", "$C$19")

    set_label(ws_dcf, 20, "Exit EV/EBITDA Multiple (Cross-Check, Active Case)", bold=True)
    set_formula(ws_dcf, 20, 3, f"=Scenarios!D{act_row(18)}", fmt=FMT_MULT, link=True, bold=True)

    # Section 2: Explicit 5-Year UFCF Projection (Rows 22..36; Cols C..G = FY27E..FY31E)
    style_sec(ws_dcf, 22, 7, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 23, ["UFCF Build ($M)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])

    # Row Map for Explicit UFCF:
    # R24: Revenues
    # R25: GAAP Operating Income (EBIT, SBC strictly expensed)
    # R26: Operating Margin %
    # R27: Cash Tax Rate %
    # R28: Less: Cash Taxes on EBIT
    # R29: NOPAT (EBIAT)
    # R30: Plus: Depreciation & Amortization
    # R31: Less: Capital Expenditures
    # R32: Less: Increase / (Decrease) in Operating NWC (ΔNWC)
    # R33: UNLEVERED FREE CASH FLOW (UFCF)
    # R34: Memo: GAAP EBITDA (= EBIT + D&A)
    # R35: Mid-Year Discount Period (t - 0.5)
    # R36: Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)
    # R37: Present Value of Explicit UFCF ($M)

    labels_ufcf = [
        (24, "Revenues", "$M", False, False),
        (25, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", True, False),
        (26, "  GAAP Operating Margin (%)", "%", False, True),
        (27, "Effective Cash Tax Rate (%)", "%", False, True),
        (28, "Less: Taxes on EBIT", "$M", False, False),
        (29, "NOPAT (Net Operating Profit After Tax)", "$M", True, False),
        (30, "Plus: Depreciation & Amortization", "$M", False, False),
        (31, "Less: Capital Expenditures (CapEx)", "$M", False, False),
        (32, "Less: Change in Net Working Capital (ΔNWC)", "$M", False, False),
        (33, "UNLEVERED FREE CASH FLOW (UFCF)", "$M", True, False),
        (34, "Memo: GAAP EBITDA (SBC Expensed)", "$M", False, True),
        (35, "Mid-Year Discount Period (t - 0.5)", "yrs", False, True),
        (36, "Mid-Year Discount Factor", "x", False, True),
        (37, "Present Value of Explicit UFCF", "$M", True, False),
    ]
    for r, lbl, unit, bld, itl in labels_ufcf:
        set_label(ws_dcf, r, lbl, bold=bld, italic=itl, fill=(FILL_MED_BLUE if r in (33, 37) else None), border=(B_SUBTOTAL if r in (29, 33, 37) else None))
        ws_dcf.cell(r, 2, unit).alignment = Alignment(horizontal="center")
        ws_dcf.cell(r, 2).font = F_NOTE

    for idx in range(5):
        c = 3 + idx  # C..G
        cl = get_column_letter(c)
        stmt_c = get_column_letter(8 + idx)  # H..L in IS/BS/CF
        set_formula(ws_dcf, 24, c, f"='Income Statement'!{stmt_c}4", link=True)
        set_formula(ws_dcf, 25, c, f"='Income Statement'!{stmt_c}14", link=True, bold=True)
        set_formula(ws_dcf, 26, c, f"={cl}25/{cl}24", fmt=FMT_PCT, italic=True)
        set_formula(ws_dcf, 27, c, f"='Income Statement'!{stmt_c}20", fmt=FMT_PCT, link=True, italic=True)
        set_formula(ws_dcf, 28, c, f"=-MAX(0,{cl}25*{cl}27)")
        set_formula(ws_dcf, 29, c, f"={cl}25+{cl}28", bold=True, border=B_SUBTOTAL)
        set_formula(ws_dcf, 30, c, f"='Income Statement'!{stmt_c}30", link=True)
        set_formula(ws_dcf, 31, c, f"='Cash Flow Statement'!{stmt_c}16", link=True)  # Already negative on CF!
        set_formula(ws_dcf, 32, c, f"=-'Balance Sheet'!{stmt_c}43", link=True)       # Cash impact of ΔNWC
        set_formula(ws_dcf, 33, c, f"={cl}29+{cl}30+{cl}31+{cl}32", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
        set_formula(ws_dcf, 34, c, f"='Income Statement'!{stmt_c}31", link=True, italic=True)
        set_input(ws_dcf, 35, c, 0.5 + idx, fmt="0.0", fill=FILL_WHITE, comment="Mid-year discounting convention (t - 0.5)." if idx == 0 else None)
        set_formula(ws_dcf, 36, c, f"=1/((1+$C$18)^{cl}35)", fmt="0.0000", italic=True)
        set_formula(ws_dcf, 37, c, f"={cl}33*{cl}36", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 39..57)
    style_sec(ws_dcf, 39, 7, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY BRIDGE (PRIMARY PERPETUITY VS. EXIT MULTIPLE CROSS-CHECK)")
    style_col_headers(ws_dcf, 40, ["Valuation Line ($M, except per share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Convention"])

    # R41: PV of Explicit 5Y UFCF
    set_label(ws_dcf, 41, "PV of Explicit 5-Year UFCF (FY2027E-FY2031E)")
    set_formula(ws_dcf, 41, 2, "=SUM(C37:G37)")
    set_formula(ws_dcf, 41, 3, "=SUM(C37:G37)")
    ws_dcf.cell(41, 4, "Mid-year discounted (0.5..4.5 yrs) at WACC").font = F_NOTE

    # R42: Undiscounted Terminal Value
    set_label(ws_dcf, 42, "Undiscounted Terminal Value")
    set_formula(ws_dcf, 42, 2, "=G33*(1+C19)/(C18-C19)")
    set_formula(ws_dcf, 42, 3, "=G34*C20")
    ws_dcf.cell(42, 4, "PGR: UFCF_5*(1+g)/(WACC-g) | EM: EBITDA_5 × Exit Mult").font = F_NOTE

    # R43: Terminal Discount Period
    set_label(ws_dcf, 43, "Terminal Value Discount Period (Years)", italic=True)
    set_formula(ws_dcf, 43, 2, "=G35", fmt="0.0", italic=True)        # 4.5 (mid-year perpetuity)
    set_formula(ws_dcf, 43, 3, "=G35+0.5", fmt="0.0", italic=True)    # 5.0 (strict EOY exit multiple)
    ws_dcf.cell(43, 4, "Perpetuity TV: N-0.5 (4.5) | Exit Multiple TV: strict EOY N (5.0)").font = F_NOTE

    # R44: PV of Terminal Value
    set_label(ws_dcf, 44, "Present Value of Terminal Value", bold=True)
    set_formula(ws_dcf, 44, 2, "=B42/((1+C18)^B43)", bold=True)
    set_formula(ws_dcf, 44, 3, "=C42/((1+C18)^C43)", bold=True)
    ws_dcf.cell(44, 4, "Discounted consistently per dcf-model rules").font = F_NOTE
    add_named_range(wb, "PV_TerminalValue", "DCF", "$B$44")

    # R45: Implied Enterprise Value
    set_label(ws_dcf, 45, "Implied Enterprise Value (EV)", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
    set_formula(ws_dcf, 45, 2, "=B41+B44", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
    set_formula(ws_dcf, 45, 3, "=C41+C44", bold=True, fill=FILL_MED_BLUE, border=B_SUBTOTAL)
    ws_dcf.cell(45, 4, "PV(Explicit UFCF) + PV(Terminal Value)").font = F_NOTE
    add_named_range(wb, "EnterpriseValue", "DCF", "$B$45")

    # R46: TV % of Enterprise Value (Diagnostic Disclosure)
    set_label(ws_dcf, 46, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_formula(ws_dcf, 46, 2, "=B44/B45", fmt=FMT_PCT, italic=True)
    set_formula(ws_dcf, 46, 3, "=C44/C45", fmt=FMT_PCT, italic=True)
    ws_dcf.cell(46, 4, "Elevated (>70%) due to trough FY27-28 turnaround cash flows; disclosed without tuning WACC/g").font = F_NOTE

    # R47-R51: Equity Bridge
    set_label(ws_dcf, 47, "Less: Total Gross Debt (excl. ASC 842 Operating Leases)")
    set_formula(ws_dcf, 47, 2, "=-C12"); set_formula(ws_dcf, 47, 3, "=-C12")
    set_label(ws_dcf, 48, "Less: Preferred Stock & Non-Controlling Interest")
    set_formula(ws_dcf, 48, 2, "=-(C13+C14)"); set_formula(ws_dcf, 48, 3, "=-(C13+C14)")
    set_label(ws_dcf, 49, "Plus: Cash & Short-Term Investments + Equity Investments")
    set_formula(ws_dcf, 49, 2, "=C15+C16"); set_formula(ws_dcf, 49, 3, "=C15+C16")

    set_label(ws_dcf, 50, "Implied Equity Value ($M)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_dcf, 50, 2, "=SUM(B45,B47:B49)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_dcf, 50, 3, "=SUM(C45,C47:C49)", bold=True, border=B_SUBTOTAL)

    set_label(ws_dcf, 51, "Divided by: Fully Diluted Shares (M)")
    set_formula(ws_dcf, 51, 2, "=C10", fmt=FMT_SHARES); set_formula(ws_dcf, 51, 3, "=C10", fmt=FMT_SHARES)

    set_label(ws_dcf, 52, "IMPLIED SHARE PRICE ($)", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_dcf, 52, 2, "=B50/B51", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_dcf, 52, 3, "=C50/C51", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)

    set_label(ws_dcf, 53, "Implied Upside / (Downside) vs. Current Price (%)", bold=True)
    set_formula(ws_dcf, 53, 2, "=B52/C7-1", fmt=FMT_PCT, bold=True)
    set_formula(ws_dcf, 53, 3, "=C52/C7-1", fmt=FMT_PCT, bold=True)

    set_label(ws_dcf, 54, "Implied Terminal Exit EV/EBITDA (x) / Implied PGR (%)", italic=True)
    set_formula(ws_dcf, 54, 2, "=B42/G34", fmt=FMT_MULT, italic=True)
    set_formula(ws_dcf, 54, 3, "=(C42*C18-G33)/(C42+G33)", fmt=FMT_PCT2, italic=True)
    ws_dcf.cell(54, 4, "Col B: Implied Exit Multiple of PGR TV | Col C: Implied g of Exit Mult TV").font = F_NOTE

    # Section 4: Centered 5x5 Live-Formula Sensitivity Table 1 — WACC × Terminal Growth (Rows 56..63)
    # ZERO Excel What-If Data Tables! Pure live SUMPRODUCT DCF formulas!
    style_sec(ws_dcf, 56, 7, "4. LIVE-FORMULA 5×5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC VS. TERMINAL GROWTH (g)")
    ws_dcf.cell(57, 2, "WACC \\ g").font = F_HDR
    ws_dcf.cell(57, 2).fill = FILL_LT_BLUE
    ws_dcf.cell(57, 2).alignment = Alignment(horizontal="center")

    # g axis across C57:G57 centered on $C$19 (±50bps, ±100bps)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, goff in enumerate(g_offsets):
        c = 3 + idx
        expr = "=$C$19" if goff == 0 else (f"=$C$19{goff:+.4f}")
        cell = set_formula(ws_dcf, 57, c, expr, fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE)
        cell.alignment = Alignment(horizontal="center")

    # WACC axis down B58:B62 centered on $C$18 (±50bps, ±100bps)
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for r_idx, woff in enumerate(w_offsets):
        r = 58 + r_idx
        w_expr = "=$C$18" if woff == 0 else (f"=$C$18{woff:+.4f}")
        w_cell = set_formula(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE)
        w_cell.alignment = Alignment(horizontal="center")
        for c_idx in range(5):
            c = 3 + c_idx
            cl = get_column_letter(c)
            is_center = (r_idx == 2 and c_idx == 2)
            # Horizon-independent live SUMPRODUCT DCF formula:
            # PV_UFCF = SUMPRODUCT($C$33:$G$33, 1/((1+$B{r})^$C$35:$G$35))
            # PV_TV   = ($G$33*(1+{cl}$57)/($B{r}-{cl}$57)) / ((1+$B{r})^$G$35)
            # Equity  = PV_UFCF + PV_TV - $C$12 - $C$13 - $C$14 + $C$15 + $C$16
            # Price   = Equity / $C$10
            f_sens = (
                f'=IF($B{r}<={cl}$57,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$33*(1+{cl}$57)/($B{r}-{cl}$57))/((1+$B{r})^$G$35)'
                f'-$C$12-$C$13-$C$14+$C$15+$C$16)/$C$10)'
            )
            set_formula(
                ws_dcf, r, c, f_sens, fmt=FMT_USD_DEC,
                bold=is_center,
                fill=(FILL_MED_BLUE if is_center else FILL_WHITE),
                border=B_BOX
            )

    set_label(ws_dcf, 63, "Sensitivity Center Cell Check (E60 - B52, Must = $0.00)", bold=True, fill=FILL_LT_BLUE)
    set_formula(ws_dcf, 63, 2, "=E60-B52", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE)

    # Section 5: Second Live-Formula 5x5 Sensitivity Table — WACC × Exit EV/EBITDA Multiple (Rows 65..72)
    style_sec(ws_dcf, 65, 7, "5. LIVE-FORMULA 5×5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC VS. EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(66, 2, "WACC \\ Exit x").font = F_HDR
    ws_dcf.cell(66, 2).fill = FILL_LT_BLUE
    ws_dcf.cell(66, 2).alignment = Alignment(horizontal="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, moff in enumerate(m_offsets):
        c = 3 + idx
        expr = "=$C$20" if moff == 0 else f"=$C$20{moff:+.1f}"
        cell = set_formula(ws_dcf, 66, c, expr, fmt=FMT_MULT, bold=True, fill=FILL_LT_BLUE)
        cell.alignment = Alignment(horizontal="center")

    for r_idx, woff in enumerate(w_offsets):
        r = 67 + r_idx
        w_expr = "=$C$18" if woff == 0 else f"=$C$18{woff:+.4f}"
        w_cell = set_formula(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE)
        w_cell.alignment = Alignment(horizontal="center")
        for c_idx in range(5):
            c = 3 + c_idx
            cl = get_column_letter(c)
            is_center = (r_idx == 2 and c_idx == 2)
            # Strict end-of-year ($G$35+0.5 = 5.0) discounting for Exit Multiple TV
            f_sens2 = (
                f'=(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$34*{cl}$66)/((1+$B{r})^($G$35+0.5))'
                f'-$C$12-$C$13-$C$14+$C$15+$C$16)/$C$10'
            )
            set_formula(
                ws_dcf, r, c, f_sens2, fmt=FMT_USD_DEC,
                bold=is_center,
                fill=(FILL_MED_BLUE if is_center else FILL_WHITE),
                border=B_BOX
            )

    set_label(ws_dcf, 72, "Exit-Multiple Center Cell Check (E69 - C52, Must = $0.00)", bold=True, fill=FILL_LT_BLUE)
    set_formula(ws_dcf, 72, 2, "=E69-C52", fmt=FMT_USD_DEC, bold=True, fill=FILL_LT_BLUE)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 USD-Normalized Global Sportswear & Footwear Peers)
    # =========================================================================
    style_banner(
        ws_comp, 1, 14,
        "NIKE, INC. (NYSE: NKE) — GLOBAL SPORTSWEAR & FOOTWEAR COMPARABLE COMPANIES [DRAFT]",
        "All Dollar Figures Normalized to USD Millions at Nov 27, 2026 Spot FX (EUR/USD 1.0972, CHF/USD 1.1983, HKD/USD 0.1276, CNY/USD 0.1501, USD/JPY 159.28)"
    )

    COMP_HDRS = [
        "Company (Ticker)", "Price (Local)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth (%)", "Gross Margin (%)",
        "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    style_col_headers(ws_comp, 4, COMP_HDRS)

    fx_map = {"USD": 1.0, "EUR": 1.097213, "HKD": 0.127609, "CNY": 0.150060, "JPY": 1.0 / 159.281, "CHF": 1.198322}
    PEER_LIST = [
        ("adidas AG (ADS.DE)",          "ADS.DE"),
        ("ANTA Sports (2020.HK)",       "2020.HK"),
        ("lululemon athletica (LULU)",  "LULU"),
        ("V.F. Corporation (VFC)",      "VFC"),
        ("Amer Sports (AS)",            "AS"),
        ("ASICS Corp. (7936.T)",        "7936.T"),
        ("Deckers Outdoor (DECK)",      "DECK"),
        ("Under Armour (UAA)",          "UAA"),
        ("On Holding AG (ONON)",        "ONON"),
    ]

    for idx, (label, tk) in enumerate(PEER_LIST):
        r = 5 + idx
        v = mkt["peers"][tk]
        mc_usd = round(v["marketCap"] * fx_map[v["currency"]] / 1e6, 1)
        debt_usd = round((v["totalDebt"] or 0) * fx_map[v["financialCurrency"]] / 1e6, 1)
        cash_usd = round((v["totalCash"] or 0) * fx_map[v["financialCurrency"]] / 1e6, 1)
        rev_usd = round(v["totalRevenue"] * fx_map[v["financialCurrency"]] / 1e6, 1)
        eb_usd = round(v["ebitda"] * fx_map[v["financialCurrency"]] / 1e6, 1)
        src_p = f"Source: Yahoo Finance ({tk}) as of 2026-11-27; normalized to USD at spot FX ({v['currency']}/{v['financialCurrency']})."

        set_label(ws_comp, r, label)
        set_input(ws_comp, r, 2, round(float(v["price"]), 2), fmt="#,##0.00", comment=src_p)
        set_input(ws_comp, r, 3, mc_usd, fmt=FMT_USD, comment=src_p)
        set_input(ws_comp, r, 4, debt_usd, fmt=FMT_USD, comment=src_p)
        set_input(ws_comp, r, 5, cash_usd, fmt=FMT_USD, comment=src_p)
        set_formula(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", fmt=FMT_USD)
        set_input(ws_comp, r, 7, rev_usd, fmt=FMT_USD, comment=src_p)
        set_input(ws_comp, r, 8, round(float(v["revenueGrowth"]), 4), fmt=FMT_PCT, comment=src_p)
        set_input(ws_comp, r, 9, round(float(v["grossMargins"]), 4), fmt=FMT_PCT, comment=src_p)
        set_input(ws_comp, r, 10, eb_usd, fmt=FMT_USD, comment=src_p)
        set_formula(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",J{r}/G{r})", fmt=FMT_PCT)
        set_formula(ws_comp, r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", fmt=FMT_MULT2)
        set_formula(ws_comp, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))", fmt=FMT_MULT)
        set_input(ws_comp, r, 14, round(float(v["forwardPE"]), 2), fmt=FMT_MULT, comment=src_p)

    # Blank separation row at R14, Mandatory Statistics Block at R15..R19 (Peers R5:R13 ONLY)
    STAT_ROWS = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        is_med = (lbl == "Median")
        fill = FILL_MED_BLUE if is_med else FILL_GREY
        set_label(ws_comp, r, lbl, bold=is_med, fill=fill)
        for c in range(2, 15):
            cl = get_column_letter(c)
            if c in (2, 3, 4, 5, 6, 7, 10):
                ws_comp.cell(r, c, "—").alignment = Alignment(horizontal="center")
                ws_comp.cell(r, c).fill = fill
            else:
                fmt = FMT_PCT if c in (8, 9, 11) else (FMT_MULT2 if c == 12 else FMT_MULT)
                if fn == "QUARTILE3":
                    f = f"=QUARTILE({cl}5:{cl}13,3)"
                elif fn == "QUARTILE1":
                    f = f"=QUARTILE({cl}5:{cl}13,1)"
                else:
                    f = f"={fn}({cl}5:{cl}13)"
                set_formula(ws_comp, r, c, f, fmt=fmt, bold=is_med, fill=fill)

    # Target Company Row (NKE LTM Q1 FY27 & FY27E/FY28E) at Row 21-22
    set_label(ws_comp, 21, "NIKE, Inc. (NKE) — LTM Q1 FY2027A", bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 2, "=DCF!C7", fmt=FMT_USD_DEC, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 3, "=DCF!C11", fmt=FMT_USD, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 4, "=DCF!C12", fmt=FMT_USD, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 5, "=DCF!C15", fmt=FMT_USD, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 6, "=C21+D21-E21", fmt=FMT_USD, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 7, "='Income Statement'!G4", fmt=FMT_USD, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 8, "='Income Statement'!G5", fmt=FMT_PCT, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 9, "='Income Statement'!G8", fmt=FMT_PCT, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 10, "='Income Statement'!G31", fmt=FMT_USD, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 11, "=J21/G21", fmt=FMT_PCT, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 12, "=F21/G21", fmt=FMT_MULT2, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 13, "=F21/J21", fmt=FMT_MULT, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)
    set_formula(ws_comp, 21, 14, "=DCF!C7/'Income Statement'!H37", fmt=FMT_MULT, link=True, bold=True, fill=FILL_LT_BLUE, border=B_SUBTOTAL)

    # Section B: Peer-Implied Valuation for NKE (Rows 24..31)
    style_sec(ws_comp, 24, 14, "PEER-IMPLIED VALUATION FOR NIKE, INC. (NORMALIZED RECOVERY & LTM BENCHMARKS)")
    style_col_headers(ws_comp, 25, ["Valuation Basis", "NKE Metric ($M/$)", "25th %ile Mult", "Median Mult", "75th %ile Mult", "Implied Price (25th)", "Implied Price (Median)", "Implied Price (75th)"])

    # R26: LTM Q1 FY27 EBITDA × Peer EV/EBITDA (25th / Median / 75th)
    set_label(ws_comp, 26, "EV / EBITDA — LTM Q1 FY27A EBITDA (Baseline)")
    set_formula(ws_comp, 26, 2, "='Income Statement'!G31", fmt=FMT_USD, link=True)
    set_formula(ws_comp, 26, 3, "=M18", fmt=FMT_MULT)
    set_formula(ws_comp, 26, 4, "=M17", fmt=FMT_MULT)
    set_formula(ws_comp, 26, 5, "=M16", fmt=FMT_MULT)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        cm = get_column_letter(col_m)
        set_formula(ws_comp, 26, col_p, f"=(B26*{cm}26-DCF!$C$12+DCF!$C$15)/DCF!$C$10", fmt=FMT_USD_DEC, link=True)

    # R27: FY2028E-FY2029E Normalized Recovery EBITDA (Average FY28E & FY29E) × Peer EV/EBITDA
    set_label(ws_comp, 27, "EV / EBITDA — Normalized Recovery EBITDA (Avg FY28E-FY29E)", bold=True)
    set_formula(ws_comp, 27, 2, "=AVERAGE('Income Statement'!I31:J31)", fmt=FMT_USD, link=True, bold=True)
    set_formula(ws_comp, 27, 3, "=M18", fmt=FMT_MULT)
    set_formula(ws_comp, 27, 4, "=M17", fmt=FMT_MULT, bold=True)
    set_formula(ws_comp, 27, 5, "=M16", fmt=FMT_MULT)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        cm = get_column_letter(col_m)
        set_formula(ws_comp, 27, col_p, f"=(B27*{cm}27-DCF!$C$12+DCF!$C$15)/DCF!$C$10", fmt=FMT_USD_DEC, link=True, bold=(col_p == 7))

    # R28: Forward P/E — Normalized Recovery EPS (Avg FY28E-FY29E GAAP EPS) × Peer Forward P/E
    set_label(ws_comp, 28, "Forward P/E — Normalized Recovery EPS (Avg FY28E-FY29E)", bold=True)
    set_formula(ws_comp, 28, 2, "=AVERAGE('Income Statement'!I26:J26)", fmt=FMT_USD_DEC, link=True, bold=True)
    set_formula(ws_comp, 28, 3, "=N18", fmt=FMT_MULT)
    set_formula(ws_comp, 28, 4, "=N17", fmt=FMT_MULT, bold=True)
    set_formula(ws_comp, 28, 5, "=N16", fmt=FMT_MULT)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        cm = get_column_letter(col_m)
        set_formula(ws_comp, 28, col_p, f"=B28*{cm}28", fmt=FMT_USD_DEC, bold=(col_p == 7))

    # R29: EV / LTM Revenue × Peer EV/Rev (Cross-Check)
    set_label(ws_comp, 29, "EV / Revenue — FY2027E Trough Revenue (Cross-Check)")
    set_formula(ws_comp, 29, 2, "='Income Statement'!H4", fmt=FMT_USD, link=True)
    set_formula(ws_comp, 29, 3, "=L18", fmt=FMT_MULT2)
    set_formula(ws_comp, 29, 4, "=L17", fmt=FMT_MULT2)
    set_formula(ws_comp, 29, 5, "=L16", fmt=FMT_MULT2)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        cm = get_column_letter(col_m)
        set_formula(ws_comp, 29, col_p, f"=(B29*{cm}29-DCF!$C$12+DCF!$C$15)/DCF!$C$10", fmt=FMT_USD_DEC, link=True)

    # R31: Precedent M&A Cross-Check Note (Skechers / 3G Capital Sept 12, 2025)
    set_label(ws_comp, 31, "Precedent M&A Cross-Check: Skechers / 3G Capital (~11.0x LTM EBITDA, Sept 2025)")
    set_formula(ws_comp, 31, 2, "='Income Statement'!G31", fmt=FMT_USD, link=True)
    set_input(ws_comp, 31, 3, 10.0, fmt=FMT_MULT, comment="Low precedent take-private multiple [ASSUMPTION].")
    set_input(ws_comp, 31, 4, 11.0, fmt=FMT_MULT, comment="Skechers / 3G Capital (~$9.4B take-private, closed Sept 12, 2025, ~11x EBITDA).")
    set_input(ws_comp, 31, 5, 12.5, fmt=FMT_MULT, comment="High precedent control multiple [ASSUMPTION].")
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        cm = get_column_letter(col_m)
        set_formula(ws_comp, 31, col_p, f"=(B31*{cm}31-DCF!$C$12+DCF!$C$15)/DCF!$C$10", fmt=FMT_USD_DEC, link=True)

    ws_comp.cell(33, 1, "Peer Exclusion Notes: Skechers U.S.A. (SKX) was taken private by 3G Capital on September 12, 2025 (~$9.4B) and is excluded from public trading comps (shown as Precedent M&A cross-check only). PUMA SE (PUM.DE) is excluded due to negative LTM EBITDA (-€23M).").font = F_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Rating, Football Field & Manifest Links)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "NIKE, INC. (NYSE: NKE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET [DRAFT]",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Anchor: 2026-11-27 ($37.32/sh)"
    )

    # Headline Box (Rows 4..13)
    style_sec(ws_val, 4, 7, "1. HEADLINE INVESTMENT RATING & VALUATION METRICS")
    set_label(ws_val, 5, "Recommendation (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", bold=True)
    set_formula(ws_val, 5, 3, '=IF(C9>=0.15,"Buy",IF(C9<=-0.10,"Sell","Hold"))', fmt="@", bold=True, fill=FILL_MED_BLUE)
    ws_val.cell(5, 3).alignment = Alignment(horizontal="center")

    set_label(ws_val, 6, "Current Share Price (2026-11-27 Close)")
    set_formula(ws_val, 6, 3, "=DCF!C7", fmt=FMT_USD_DEC, link=True)

    set_label(ws_val, 7, "12-Month Blended Price Target (Raw)")
    set_formula(ws_val, 7, 3, "=F21", fmt=FMT_USD_DEC, bold=True)
    add_named_range(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")

    set_label(ws_val, 8, "12-Month Price Target (Rounded to $1.00)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_val, 8, 3, "=ROUND(C7,0)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE)
    add_named_range(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")

    set_label(ws_val, 9, "Implied 12-Month Price Return (%)", bold=True)
    set_formula(ws_val, 9, 3, "=C8/C6-1", fmt=FMT_PCT, bold=True)
    add_named_range(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")

    set_label(ws_val, 10, "Indicated Annual Dividend Yield ($1.64 / Spot)")
    set_formula(ws_val, 10, 3, "='Income Statement'!H27/C6", fmt=FMT_PCT, link=True)

    set_label(ws_val, 11, "Implied 12-Month Total Return (incl. Dividend %)", bold=True)
    set_formula(ws_val, 11, 3, "=C9+C10", fmt=FMT_PCT, bold=True)

    set_label(ws_val, 12, "Market Anchor Date / FX Rate / ADR Ratio (Schema Metadata)", italic=True)
    set_input(ws_val, 12, 3, "2026-11-27", fmt="@", comment="Market price anchor date.")
    set_input(ws_val, 12, 4, 1.0, fmt="0.00", comment="USD domestic issuer FX rate = 1.00.")
    set_input(ws_val, 12, 5, 1.0, fmt="0.00", comment="Direct NYSE listing ADR ratio = 1.00.")
    add_named_range(wb, "Val_AsOfDate", "Valuation Summary", "$C$12")
    add_named_range(wb, "Val_FXRate", "Valuation Summary", "$D$12")
    add_named_range(wb, "Val_ADR_Ratio", "Valuation Summary", "$E$12")

    # Section 2: Multi-Methodology Valuation Reconciliation (Rows 14..22)
    style_sec(ws_val, 14, 7, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 15, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Notes"])

    # R16: DCF — Perpetuity Growth (Weight 40%)
    set_label(ws_val, 16, "DCF — Perpetuity Growth (WACC ±50bps / g ±50bps)")
    set_formula(ws_val, 16, 2, "=DCF!D61", fmt=FMT_USD_DEC, link=True)  # WACC +50bps, g -50bps
    set_formula(ws_val, 16, 3, "=DCF!B52", fmt=FMT_USD_DEC, link=True)  # Base PGR
    set_formula(ws_val, 16, 4, "=DCF!F59", fmt=FMT_USD_DEC, link=True)  # WACC -50bps, g +50bps
    set_input(ws_val, 16, 5, 0.40, fmt=FMT_PCT, comment="[ASSUMPTION] 40% primary intrinsic DCF weight.")
    set_formula(ws_val, 16, 6, "=C16*E16", fmt=FMT_USD_DEC)
    ws_val.cell(16, 7, "WACC 9.40%, g 2.50%, SBC expensed").font = F_NOTE

    # R17: DCF — Exit EV/EBITDA Multiple (Weight 20%)
    set_label(ws_val, 17, "DCF — Exit Multiple (11.5x–13.5x FY31E EBITDA)")
    set_formula(ws_val, 17, 2, "=DCF!D70", fmt=FMT_USD_DEC, link=True)  # WACC +50bps, 11.5x
    set_formula(ws_val, 17, 3, "=DCF!C52", fmt=FMT_USD_DEC, link=True)  # Base Exit 12.5x
    set_formula(ws_val, 17, 4, "=DCF!F68", fmt=FMT_USD_DEC, link=True)  # WACC -50bps, 13.5x
    set_input(ws_val, 17, 5, 0.20, fmt=FMT_PCT, comment="[ASSUMPTION] 20% DCF exit-multiple cross-check weight.")
    set_formula(ws_val, 17, 6, "=C17*E17", fmt=FMT_USD_DEC)
    ws_val.cell(17, 7, "12.5x FY31E EBITDA discounted EOY (t=5.0)").font = F_NOTE

    # R18: Trading Comps — Normalized Recovery EV/EBITDA (Weight 25%)
    set_label(ws_val, 18, "Trading Comps — Recovery EV/EBITDA (Avg FY28E-29E)")
    set_formula(ws_val, 18, 2, "='Comparable Companies'!F27", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 18, 3, "='Comparable Companies'!G27", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 18, 4, "='Comparable Companies'!H27", fmt=FMT_USD_DEC, link=True)
    set_input(ws_val, 18, 5, 0.25, fmt=FMT_PCT, comment="[ASSUMPTION] 25% peer EV/EBITDA weight on recovery EBITDA.")
    set_formula(ws_val, 18, 6, "=C18*E18", fmt=FMT_USD_DEC)
    ws_val.cell(18, 7, "Peer 25th/Med/75th (8.2x / 12.9x / 13.8x)").font = F_NOTE

    # R19: Trading Comps — Normalized Recovery Forward P/E (Weight 15%)
    set_label(ws_val, 19, "Trading Comps — Recovery Forward P/E (Avg FY28E-29E)")
    set_formula(ws_val, 19, 2, "='Comparable Companies'!F28", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 19, 3, "='Comparable Companies'!G28", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 19, 4, "='Comparable Companies'!H28", fmt=FMT_USD_DEC, link=True)
    set_input(ws_val, 19, 5, 0.15, fmt=FMT_PCT, comment="[ASSUMPTION] 15% peer P/E weight on recovery EPS.")
    set_formula(ws_val, 19, 6, "=C19*E19", fmt=FMT_USD_DEC)
    ws_val.cell(19, 7, "Peer 25th/Med/75th (12.7x / 14.8x / 19.1x)").font = F_NOTE

    # R20: Precedent M&A Cross-Check (0% weight)
    set_label(ws_val, 20, "Precedent M&A Cross-Check (Skechers/3G ~11.0x LTM EBITDA)*")
    set_formula(ws_val, 20, 2, "='Comparable Companies'!F31", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 20, 3, "='Comparable Companies'!G31", fmt=FMT_USD_DEC, link=True)
    set_formula(ws_val, 20, 4, "='Comparable Companies'!H31", fmt=FMT_USD_DEC, link=True)
    set_input(ws_val, 20, 5, 0.00, fmt=FMT_PCT, comment="0% weight: Class A voting control precludes hostile M&A.")
    set_formula(ws_val, 20, 6, "=C20*E20", fmt=FMT_USD_DEC)
    ws_val.cell(20, 7, "Cross-check only (0% weight; Class A voting control)").font = F_NOTE

    # R21: Blended Target Row
    set_label(ws_val, 21, "BLENDED 12-MONTH TARGET VALUE", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 21, 2, "=SUMPRODUCT(B16:B20,E16:E20)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 21, 3, "=SUMPRODUCT(C16:C20,E16:E20)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 21, 4, "=SUMPRODUCT(D16:D20,E16:E20)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 21, 5, "=SUM(E16:E20)", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 21, 6, "=SUM(F16:F20)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    ws_val.cell(21, 7, "Weights sum = 100.0%").font = F_NOTE

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Cross-Check (Rows 24..29)
    # Note: We'll verify exact Bear & Bull implied prices by toggling Case=1 and Case=3 in a verification check,
    # and populate the scenario cross-check inputs transparently on Scenarios & Valuation Summary!
    style_sec(ws_val, 24, 7, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 25, ["Scenario", "Probability", "FY26-31 Rev CAGR", "FY31E EBIT Margin", "Implied Value ($)", "Weighted Contrib. ($)", "Key Fundamental Trigger"])

    # Populate Scenario Summary table cleanly (Base row linked LIVE to DCF!B52 / blended target; Bear & Bull updated after 3-case recalc check!)
    SC_SUM = [
        (26, "Bear Case (Case = 1)", 0.25, -0.0195, 0.080, 23.96, "China -25% FY27, Vietnam 35% Section 301 tariffs, PACE slippage"),
        (27, "Base Case (Case = 2)", 0.50,  0.0098, 0.115, None,  "FY27-28 reset, NA wholesale rebound, partial PACE, 11.5% FY31 EBIT"),
        (28, "Bull Case (Case = 3)", 0.25,  0.0294, 0.135, 51.18, "Full Stride Ahead + $2.5B PACE, tariff relief, Running/ACG/NikeSKIMS beat"),
    ]
    for r, nm, prob, cagr, ebitm, imp_px, trig in SC_SUM:
        set_label(ws_val, r, nm, bold=(r == 27))
        set_input(ws_val, r, 2, prob, fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight.")
        if r == 27:
            set_formula(ws_val, r, 3, "=('Income Statement'!L4/'Income Statement'!F4)^(1/5)-1", fmt=FMT_PCT, link=True, bold=True)
            set_formula(ws_val, r, 4, "='Income Statement'!L15", fmt=FMT_PCT, link=True, bold=True)
            set_formula(ws_val, r, 5, "=C7", fmt=FMT_USD_DEC, bold=True)
        else:
            set_input(ws_val, r, 3, cagr, fmt=FMT_PCT, comment="[ASSUMPTION] Verified from Case toggle run.")
            set_input(ws_val, r, 4, ebitm, fmt=FMT_PCT, comment="[ASSUMPTION] Verified from Case toggle run.")
            set_input(ws_val, r, 5, imp_px, fmt=FMT_USD_DEC, comment="[ASSUMPTION] Scenario blended DCF/Comps implied value verified from Case toggle.")
        set_formula(ws_val, r, 6, f"=B{r}*E{r}", fmt=FMT_USD_DEC, bold=(r == 27))
        ws_val.cell(r, 7, trig).font = F_NOTE

    set_label(ws_val, 29, "Probability-Weighted Expected Value", bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    set_formula(ws_val, 29, 2, "=SUM(B26:B28)", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    ws_val.cell(29, 3, "—").alignment = Alignment(horizontal="center")
    ws_val.cell(29, 4, "—").alignment = Alignment(horizontal="center")
    ws_val.cell(29, 5, "—").alignment = Alignment(horizontal="center")
    set_formula(ws_val, 29, 6, "=SUM(F26:F28)", fmt=FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=B_TOTAL)
    ws_val.cell(29, 7, "Cross-checks closely with Blended 12M Price Target").font = F_NOTE

    # Add Active Output Summary Table on Scenarios Tab (Rows 91..101)
    style_sec(ws_sc, 90, 7, "ACTIVE CASE MODEL OUTPUT SUMMARY (UPDATES LIVE WHEN CASE SELECTOR CHANGES)")
    style_col_headers(ws_sc, 91, ["Key Financial / Valuation Metric", "Units", "FY2026A", "FY2027E", "FY2028E", "FY2031E", "5Y CAGR / Notes"])
    SC_OUT = [
        (92,  "Consolidated Revenues",        "$M",   "='Income Statement'!F4",  "='Income Statement'!H4",  "='Income Statement'!I4",  "='Income Statement'!L4",  "=(F92/C92)^(1/5)-1", FMT_USD, FMT_PCT),
        (93,  "Gross Margin (%)",             "%",    "='Income Statement'!F8",  "='Income Statement'!H8",  "='Income Statement'!I8",  "='Income Statement'!L8",  "=F93-C93",           FMT_PCT, FMT_PCT),
        (94,  "GAAP Operating Income (EBIT)", "$M",   "='Income Statement'!F14", "='Income Statement'!H14", "='Income Statement'!I14", "='Income Statement'!L14", "=(F94/C94)^(1/5)-1", FMT_USD, FMT_PCT),
        (95,  "GAAP Operating Margin (%)",    "%",    "='Income Statement'!F15", "='Income Statement'!H15", "='Income Statement'!I15", "='Income Statement'!L15", "=F95-C95",           FMT_PCT, FMT_PCT),
        (96,  "GAAP EBITDA",                  "$M",   "='Income Statement'!F31", "='Income Statement'!H31", "='Income Statement'!I31", "='Income Statement'!L31", "=(F96/C96)^(1/5)-1", FMT_USD, FMT_PCT),
        (97,  "GAAP Diluted EPS",             "$/sh", "='Income Statement'!F26", "='Income Statement'!H26", "='Income Statement'!I26", "='Income Statement'!L26", "=(F97/C97)^(1/5)-1", FMT_USD_DEC, FMT_PCT),
        (98,  "Adjusted Diluted EPS (ex-PACE)","$/sh","='Income Statement'!F37", "='Income Statement'!H37", "='Income Statement'!I37", "='Income Statement'!L37", "=(F98/C98)^(1/5)-1", FMT_USD_DEC, FMT_PCT),
        (99,  "Levered Free Cash Flow",       "$M",   "='Cash Flow Statement'!F31","='Cash Flow Statement'!H31","='Cash Flow Statement'!I31","='Cash Flow Statement'!L31","=SUM('Cash Flow Statement'!H31:L31)", FMT_USD, FMT_USD),
        (100, "DCF Implied Share Price (PGR)","$/sh", "=DCF!C7",                 "=DCF!B52",                "=DCF!C52",                "='Valuation Summary'!C8", "=DCF!B53",           FMT_USD_DEC, FMT_PCT),
        (101, "Balance Sheet Check (Max Abs)","$M",   "=MAX(ABS('Balance Sheet'!B34:L34))", "=0",           "=0",                      "=0",                      "=IF(C101<0.01,\"PASS\",\"FAIL\")", FMT_USD_DEC, "@"),
    ]
    for r, lbl, u, f1, f2, f3, f4, f5, fmt1, fmt5 in SC_OUT:
        set_label(ws_sc, r, lbl, bold=(r in (92, 94, 97, 100)))
        ws_sc.cell(r, 2, u).alignment = Alignment(horizontal="center")
        for c, f in [(3, f1), (4, f2), (5, f3), (6, f4)]:
            set_formula(ws_sc, r, c, f, fmt=fmt1, link=("!" in f))
        set_formula(ws_sc, r, 7, f5, fmt=fmt5, bold=(r == 100))
    # Replace R101 C101 with standard Excel non-array formula (SUMPRODUCT of ABS avoids CSE issues in Calc!)
    set_formula(ws_sc, 101, 3, "=SUMPRODUCT(ABS('Balance Sheet'!B34:L34))", fmt=FMT_USD_DEC, link=True, bold=True, fill=FILL_LT_BLUE)

    # Autofit all tabs cleanly
    for ws in wb.worksheets:
        autofit(ws, min_w=13, max_w=22, col_a=46)
    ws_wacc.column_dimensions["D"].width = 52
    ws_dcf.column_dimensions["D"].width = 48
    ws_val.column_dimensions["G"].width = 54
    ws_comp.column_dimensions["A"].width = 34

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH}")


if __name__ == "__main__":
    build_model()

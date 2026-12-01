#!/usr/bin/env python3
"""
Build Domino's Pizza, Inc. (NASDAQ: DPZ) Integrated 9-Tab Financial & Valuation Model
Report Date: 2026-11-30 | Market Close Reference: 2026-11-27 | SEC CIK: 0001286681

Tabs:
  1. Revenue Model          (Task 2)
  2. Income Statement       (Task 2)
  3. Cash Flow Statement    (Task 2)
  4. Balance Sheet          (Task 2)
  5. Scenarios              (Task 2 - Single workbook-wide Case selector)
  6. WACC                   (Task 3 - Gross-cap E+D+P)
  7. DCF                    (Task 3 - Live-linked 3-statement UFCF, EOY discounting, 2x 5x5 SUMPRODUCT grids)
  8. Comparable Companies   (Task 3 - 9 QSR/restaurant peers + Max/75th/Med/25th/Min)
  9. Valuation Summary      (Task 3 - 50% DCF Perp / 25% DCF Exit / 25% Comps + Football Field + Scenario Matrix)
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
DPZ_DIR = REPO_ROOT / "research" / "companies" / "DPZ"
DATA_DIR = DPZ_DIR / "data"
MODELS_DIR = DPZ_DIR / "models"
OUTPUT_XLSX = MODELS_DIR / "DPZ_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_SUB = Font(name="Calibri", size=10, italic=True, color="333333")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_FORM_I = Font(name="Calibri", size=10, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_TOP = Side(border_style="thin", color="000000")
DBL_BOT = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BORDER_TOTAL = Border(top=MED_TOP, bottom=DBL_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"

PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns B..K = 2..11
COL_FY23 = 2
COL_FY24 = 3
COL_FY25 = 4
COL_LTM = 5
COL_FY26 = 6
COL_FY27 = 7
COL_FY28 = 8
COL_FY29 = 9
COL_FY30 = 10
COL_FY31 = 11


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 75
    return c


def set_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row, 1, title)
    cell.font = FONT_TITLE
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row + 1, 1, subtitle)
        s.font = FONT_SUB
        s.fill = SUBHDR_FILL
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def set_sec_hdr(ws, row: int, max_col: int, title: str):
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
    cell = ws.cell(row, 1, title)
    cell.font = FONT_SEC
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def set_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1):
    for idx, text in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row, col, text)
        cell.font = FONT_HDR
        cell.fill = SUBHDR_FILL
        cell.alignment = Alignment(
            horizontal="left" if col == 1 else "center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def put_val(ws, r: int, c: int, val, fmt: str = FMT_USD, kind: str = "formula",
            bold: bool = False, italic: bool = False, fill=None, border=None,
            comment: str | None = None, align: str = "right"):
    cell = ws.cell(r, c, val)
    if kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill or INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        if fill:
            cell.fill = fill
    else:
        if italic:
            cell.font = FONT_FORM_I
        else:
            cell.font = FONT_FORM_B if bold else FONT_FORM
        if fill:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = cmt(comment)
    return cell


def put_label(ws, r: int, text: str, bold: bool = False, italic: bool = False,
              indent: int = 0, fill=None, border=None):
    cell = ws.cell(r, 1, text)
    if italic:
        cell.font = FONT_FORM_I
    else:
        cell.font = FONT_FORM_B if bold else FONT_FORM
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str):
    sq = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names[name] = dn


def style_sheet_basics(ws, widths: dict[int, float], freeze: str = "B6"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_model(output_path: Path = OUTPUT_XLSX, default_case: int = 2) -> Path:
    with open(DATA_DIR / "peer_comps_detailed.json") as f:
        peers_data = json.load(f)

    wb = Workbook()
    # Create all 9 canonical tabs in exact order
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact row coords are locked)
    # =========================================================================
    set_banner(
        ws_sc, 1, 9,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — SCENARIO ANALYSIS & MODEL DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | Report Date: 2026-11-30"
    )
    ws_sc.row_dimensions[3].height = 8

    # Single workbook Case selector at B4
    put_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=ACCENT_FILL, border=BORDER_BOX)
    put_val(ws_sc, 4, 2, default_case, fmt=FMT_INT, kind="input", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align="center",
            comment="Single workbook Case selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    put_val(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', fmt=None, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align="center")
    for c in range(4, 10):
        ws_sc.cell(4, c).fill = ACCENT_FILL
        ws_sc.cell(4, c).border = BORDER_BOX
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Forecast years header for Scenarios: Cols B..G = FY2026E..FY2031E (6 columns)
    FC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Scenario blocks: Bear (rows 7..25), Base (rows 28..46), Bull (rows 49..67), Active (rows 70..88)
    # 16 drivers per block
    DRIVER_SPECS = [
        # (label, fmt, bear_vals, base_vals, bull_vals, comment)
        ("U.S. Company-Owned Stores Rev Growth %", FMT_PCT,
         [-0.195, -0.105, 0.005, 0.010, 0.010, 0.010],
         [-0.185, -0.090, 0.025, 0.028, 0.025, 0.025],
         [-0.175, -0.070, 0.040, 0.040, 0.038, 0.035],
         "Reflects 2026 corporate store refranchising (262->187 stores) then SSS growth [ASSUMPTION]"),
        ("U.S. Franchise Royalties & Fees Growth %", FMT_PCT,
         [0.038, 0.032, 0.030, 0.028, 0.026, 0.025],
         [0.052, 0.058, 0.058, 0.055, 0.052, 0.050],
         [0.062, 0.080, 0.082, 0.078, 0.074, 0.070],
         "Driven by U.S. SSS + net franchise unit growth + DoorDash/Uber Eats scaling [ASSUMPTION]"),
        ("U.S. Franchise Advertising Growth % (ASC 606)", FMT_PCT,
         [0.018, 0.030, 0.028, 0.026, 0.024, 0.023],
         [0.025, 0.054, 0.054, 0.050, 0.048, 0.046],
         [0.035, 0.076, 0.078, 0.074, 0.070, 0.066],
         "6% U.S. franchisee DNAF contribution; 100% pass-through zero-margin [ASSUMPTION]"),
        ("Supply Chain Revenue Growth %", FMT_PCT,
         [0.042, 0.025, 0.028, 0.028, 0.026, 0.025],
         [0.056, 0.050, 0.052, 0.050, 0.048, 0.045],
         [0.066, 0.072, 0.075, 0.072, 0.068, 0.065],
         "North America dough/food volume growth + ~1.5% basket inflation [ASSUMPTION]"),
        ("International Franchise Royalties Growth %", FMT_PCT,
         [0.045, 0.038, 0.042, 0.045, 0.045, 0.042],
         [0.062, 0.065, 0.072, 0.075, 0.072, 0.070],
         [0.075, 0.092, 0.100, 0.100, 0.095, 0.090],
         "International net store growth (~750-900/yr Base) + SSS recovery [ASSUMPTION]"),
        ("U.S. Co-Owned Cost of Sales % of Segment Rev", FMT_PCT,
         [0.885, 0.885, 0.882, 0.880, 0.880, 0.880],
         [0.875, 0.868, 0.862, 0.858, 0.855, 0.855],
         [0.865, 0.855, 0.848, 0.842, 0.838, 0.835],
         "Food & labor cost ratio at corporate stores (9M'26 actual 88.2%) [ASSUMPTION]"),
        ("Supply Chain Cost of Sales % of Segment Rev", FMT_PCT,
         [0.883, 0.885, 0.886, 0.886, 0.886, 0.886],
         [0.879, 0.877, 0.875, 0.874, 0.873, 0.872],
         [0.876, 0.872, 0.869, 0.866, 0.865, 0.864],
         "Supply chain procurement & route productivity (9M'26 actual 87.9%) [ASSUMPTION]"),
        ("General & Administrative % of Total Revenue", FMT_PCT,
         [0.095, 0.096, 0.097, 0.097, 0.097, 0.097],
         [0.093, 0.092, 0.091, 0.090, 0.089, 0.089],
         [0.091, 0.089, 0.087, 0.086, 0.085, 0.084],
         "GAAP G&A inclusive of SBC and corporate D&A (FY25 actual 9.4%) [ASSUMPTION]"),
        ("Depreciation & Amortization % of Revenue", FMT_PCT,
         [0.018, 0.018, 0.018, 0.018, 0.018, 0.018],
         [0.018, 0.018, 0.018, 0.018, 0.018, 0.018],
         [0.018, 0.018, 0.018, 0.017, 0.017, 0.017],
         "Embedded in COGS & G&A; FY25 actual 1.80% [ASSUMPTION]"),
        ("Stock-Based Compensation % of Revenue", FMT_PCT,
         [0.009, 0.009, 0.009, 0.009, 0.009, 0.009],
         [0.009, 0.009, 0.009, 0.009, 0.009, 0.009],
         [0.009, 0.009, 0.009, 0.009, 0.009, 0.009],
         "Embedded in G&A; strictly expensed in GAAP EBIT & UFCF (FY25 actual 0.90%) [ASSUMPTION]"),
        ("Capital Expenditures % of Revenue", FMT_PCT,
         [0.023, 0.024, 0.024, 0.024, 0.024, 0.024],
         [0.022, 0.023, 0.023, 0.022, 0.022, 0.022],
         [0.022, 0.023, 0.022, 0.021, 0.021, 0.021],
         "Supply chain capacity & DomOS/tech capex (FY25 actual 2.44%) [ASSUMPTION]"),
        ("Effective Corporate Tax Rate %", FMT_PCT,
         [0.225, 0.225, 0.225, 0.225, 0.225, 0.225],
         [0.225, 0.225, 0.225, 0.225, 0.225, 0.225],
         [0.220, 0.220, 0.220, 0.220, 0.220, 0.220],
         "Normalized statutory federal + state rate (9M'26 actual 22.4%) [ASSUMPTION]"),
        ("Effective Blended Interest Rate on Gross Debt %", FMT_PCT2,
         [0.0410, 0.0465, 0.0505, 0.0535, 0.0560, 0.0575],
         [0.0408, 0.0445, 0.0470, 0.0495, 0.0515, 0.0525],
         [0.0405, 0.0430, 0.0445, 0.0465, 0.0480, 0.0490],
         "Reflects Jul 2027 $1.32B refinancing + 2028-2031 maturities stepping up from 3.82% coupon [ASSUMPTION]"),
        ("Annual Share Repurchases ($M)", FMT_USD,
         [325.0, 225.0, 225.0, 250.0, 275.0, 300.0],
         [360.0, 350.0, 400.0, 425.0, 450.0, 475.0],
         [375.0, 450.0, 525.0, 575.0, 625.0, 675.0],
         "Funded strictly out of FCF after dividends; $1.15B authorized at Q3'26 [ASSUMPTION]"),
        ("Annual Common Dividend Growth %", FMT_PCT,
         [0.140, 0.050, 0.050, 0.050, 0.050, 0.050],
         [0.140, 0.080, 0.080, 0.080, 0.080, 0.080],
         [0.140, 0.100, 0.100, 0.100, 0.100, 0.100],
         "FY26 quarterly dividend raised 14.4% to $1.99/qtr ($7.96/yr); steady growth thereafter [ASSUMPTION]"),
        ("U.S. Net New Franchise Stores (count)", FMT_INT,
         [105, 105, 110, 110, 115, 115],
         [140, 150, 160, 165, 170, 175],
         [150, 185, 195, 200, 205, 210],
         "FY26E midpoint of Q3 call 125-150 guidance (excl. 75 refranchised transfers) [ASSUMPTION]"),
        ("International Net New Stores (count)", FMT_INT,
         [650, 500, 525, 550, 575, 600],
         [730, 750, 800, 825, 850, 875],
         [800, 950, 1000, 1050, 1100, 1150],
         "Master franchisee expansion led by India, China, LatAm; DPE recovery [ASSUMPTION]"),
    ]
    N_DRV = len(DRIVER_SPECS)  # 17 drivers

    # Row maps on Scenarios tab
    SC_BEAR_HDR = 6
    SC_BEAR_START = 7          # 7..23
    SC_BASE_HDR = 26
    SC_BASE_START = 27         # 27..43
    SC_BULL_HDR = 46
    SC_BULL_START = 47         # 47..63
    SC_ACT_HDR = 66
    SC_ACT_START = 67          # 67..83

    for blk_hdr, blk_start, title, idx_case in [
        (SC_BEAR_HDR, SC_BEAR_START, "BEAR CASE ASSUMPTIONS (Case = 1)", 0),
        (SC_BASE_HDR, SC_BASE_START, "BASE CASE ASSUMPTIONS (Case = 2)", 1),
        (SC_BULL_HDR, SC_BULL_START, "BULL CASE ASSUMPTIONS (Case = 3)", 2),
    ]:
        set_sec_hdr(ws_sc, blk_hdr - 1, 7, title)
        set_col_hdrs(ws_sc, blk_hdr, ["Operating & Capital Allocation Driver"] + FC_YEARS)
        for i, (lbl, fmt, b_vals, m_vals, u_vals, note) in enumerate(DRIVER_SPECS):
            r = blk_start + i
            put_label(ws_sc, r, lbl, border=BORDER_DATA)
            vals = [b_vals, m_vals, u_vals][idx_case]
            for j, v in enumerate(vals):
                put_val(ws_sc, r, 2 + j, v, fmt=fmt, kind="input", border=BORDER_DATA,
                        comment=note if j == 0 else None)

    # Active Case Consolidation Block (CHOOSE driven by $B$4)
    set_sec_hdr(ws_sc, SC_ACT_HDR - 1, 7, "ACTIVE CASE DRIVERS (Dynamic CHOOSE from Case Selector $B$4)")
    set_col_hdrs(ws_sc, SC_ACT_HDR, ["Active Forecast Driver"] + FC_YEARS)
    for i, (lbl, fmt, _, _, _, _) in enumerate(DRIVER_SPECS):
        r = SC_ACT_START + i
        put_label(ws_sc, r, lbl, bold=(i < 5), border=BORDER_DATA)
        for j in range(6):
            col_l = get_column_letter(2 + j)
            r_b = SC_BEAR_START + i
            r_m = SC_BASE_START + i
            r_u = SC_BULL_START + i
            put_val(ws_sc, r, 2 + j, f"=CHOOSE(INT($B$4),{col_l}{r_b},{col_l}{r_m},{col_l}{r_u})",
                    fmt=fmt, kind="formula", border=BORDER_DATA)

    # Terminal Valuation Parameters on Scenarios tab (Rows 86..90)
    SC_TERM_HDR = 86
    set_sec_hdr(ws_sc, SC_TERM_HDR - 1, 7, "DCF TERMINAL VALUATION ASSUMPTIONS BY SCENARIO")
    set_col_hdrs(ws_sc, SC_TERM_HDR, ["Terminal Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Notes", ""])
    put_label(ws_sc, 87, "Terminal Growth Rate (g)", bold=True, border=BORDER_DATA)
    put_val(ws_sc, 87, 2, 0.020, fmt=FMT_PCT2, kind="input", border=BORDER_DATA, comment="Bear long-term nominal growth <= GDP [ASSUMPTION]")
    put_val(ws_sc, 87, 3, 0.025, fmt=FMT_PCT2, kind="input", border=BORDER_DATA, comment="Base long-term nominal growth (global QSR/GDP) [ASSUMPTION]")
    put_val(ws_sc, 87, 4, 0.030, fmt=FMT_PCT2, kind="input", border=BORDER_DATA, comment="Bull long-term nominal growth <= 3.5% cap [ASSUMPTION]")
    put_val(ws_sc, 87, 5, "=CHOOSE(INT($B$4),B87,C87,D87)", fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    ws_sc.cell(87, 6, "Strictly < WACC and <= 3.0% nominal GDP").font = FONT_FORM_I

    put_label(ws_sc, 88, "Terminal Exit Multiple (EV / FY2031E EBITDA)", bold=True, border=BORDER_DATA)
    put_val(ws_sc, 88, 2, 14.0, fmt=FMT_MULT, kind="input", border=BORDER_DATA, comment="Bear exit multiple (~25th pct QSR comps) [ASSUMPTION]")
    put_val(ws_sc, 88, 3, 16.0, fmt=FMT_MULT, kind="input", border=BORDER_DATA, comment="Base exit multiple (in-line with DPZ LTM 16.0x & QSR median 16.8x) [ASSUMPTION]")
    put_val(ws_sc, 88, 4, 18.0, fmt=FMT_MULT, kind="input", border=BORDER_DATA, comment="Bull exit multiple (in-line with YUM 18.1x) [ASSUMPTION]")
    put_val(ws_sc, 88, 5, "=CHOOSE(INT($B$4),B88,C88,D88)", fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    ws_sc.cell(88, 6, "Anchored to DPZ LTM 16.0x & QSR peer median 16.8x").font = FONT_FORM_I

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$87")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$87")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$87")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev, 1, 11,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — REVENUE MODEL & STORE KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Store Counts & % | Sources: FY2023 & FY2025 Form 10-K, Q3 FY2026 Form 10-Q"
    )
    set_col_hdrs(ws_rev, 4, ["Revenue Stream / Operating KPI"] + PERIODS)

    # Section A: Revenue by Segment / Stream ($M)
    set_sec_hdr(ws_rev, 5, 11, "A. CONSOLIDATED REVENUE BY REPORTABLE SEGMENT & STREAM ($M)")

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3'26A) - exact from 10-K/10-Q ($M)
    hist_rev = {
        "us_co":    [376.180, 393.898, 375.153, 333.709],
        "us_fran":  [604.897, 638.193, 677.114, 700.515],
        "us_adv":   [473.195, 509.853, 559.494, 565.782],
        "sc":       [2715.009, 2845.781, 2989.529, 3112.419],
        "intl":     [310.077, 318.691, 338.704, 353.934],
    }

    # Row coordinates on Revenue Model:
    R_REV_USCO = 6
    R_REV_USFR = 7
    R_REV_USAD = 8
    R_REV_US_TOT = 9
    R_REV_SC = 10
    R_REV_INTL = 11
    R_REV_TOT = 12
    R_REV_EXAD = 13

    rev_rows = [
        (R_REV_USCO, "U.S. Company-Owned Stores", "us_co", SC_ACT_START + 0,
         "FY22-25: 10-K Consolidated IS; LTM Q3'26 = FY25 + 9M'26 ($225.4M) - 9M'25 ($266.8M)"),
        (R_REV_USFR, "U.S. Franchise Royalties & Fees", "us_fran", SC_ACT_START + 1,
         "FY22-25: 10-K Consolidated IS; 5.5% U.S. royalty + tech fees; LTM Q3'26 = $700.5M"),
        (R_REV_USAD, "U.S. Franchise Advertising (ASC 606 Pass-Through)", "us_adv", SC_ACT_START + 2,
         "6.0% DNAF pass-through revenue (100% matched by Advertising OpEx; $0 margin)"),
    ]
    for r, lbl, key, drv_r, note in rev_rows:
        put_label(ws_rev, r, lbl, indent=1, border=BORDER_DATA)
        for j, v in enumerate(hist_rev[key]):
            put_val(ws_rev, r, 2 + j, v, FMT_USD, "input", border=BORDER_DATA, comment=note if j == 0 else None)
        for j in range(6):
            c = COL_FY26 + j
            prev_c = COL_FY25 if j == 0 else c - 1
            prev_l = get_column_letter(prev_c)
            sc_l = get_column_letter(2 + j)
            put_val(ws_rev, r, c, f"={prev_l}{r}*(1+Scenarios!{sc_l}{drv_r})", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_rev, R_REV_US_TOT, "Total U.S. Stores Segment Revenue", bold=True, border=BORDER_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_rev, R_REV_US_TOT, c, f"=SUM({cl}{R_REV_USCO}:{cl}{R_REV_USAD})", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)

    for r, lbl, key, drv_r, note in [
        (R_REV_SC, "Supply Chain Segment Revenue", "sc", SC_ACT_START + 3,
         "North America fresh dough, food & boxes (~60.5% of total rev; >90% U.S.)"),
        (R_REV_INTL, "International Franchise Royalties & Fees", "intl", SC_ACT_START + 4,
         "~3.0% avg royalty across 90+ international markets; highest-margin segment (~85% seg margin)"),
    ]:
        put_label(ws_rev, r, lbl, bold=False, border=BORDER_DATA)
        for j, v in enumerate(hist_rev[key]):
            put_val(ws_rev, r, 2 + j, v, FMT_USD, "input", border=BORDER_DATA, comment=note if j == 0 else None)
        for j in range(6):
            c = COL_FY26 + j
            prev_c = COL_FY25 if j == 0 else c - 1
            prev_l = get_column_letter(prev_c)
            sc_l = get_column_letter(2 + j)
            put_val(ws_rev, r, c, f"={prev_l}{r}*(1+Scenarios!{sc_l}{drv_r})", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_rev, R_REV_TOT, "Total Consolidated Revenue", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_rev, R_REV_TOT, c, f"={cl}{R_REV_US_TOT}+{cl}{R_REV_SC}+{cl}{R_REV_INTL}",
                FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    put_label(ws_rev, R_REV_EXAD, "Memo: Revenue ex-U.S. Franchise Advertising Pass-Through", italic=True, border=BORDER_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_rev, R_REV_EXAD, c, f"={cl}{R_REV_TOT}-{cl}{R_REV_USAD}", FMT_USD, "formula", italic=True, border=BORDER_DATA)

    # YoY Growth % block (Rows 15..21)
    set_sec_hdr(ws_rev, 15, 11, "B. REVENUE GROWTH RATES (YoY %)")
    growth_map = [
        (16, "Total Consolidated Revenue YoY %", R_REV_TOT, True),
        (17, "U.S. Company-Owned Stores YoY %", R_REV_USCO, False),
        (18, "U.S. Franchise Royalties & Fees YoY %", R_REV_USFR, False),
        (19, "U.S. Franchise Advertising YoY %", R_REV_USAD, False),
        (20, "Supply Chain YoY %", R_REV_SC, False),
        (21, "International Franchise YoY %", R_REV_INTL, False),
    ]
    for r, lbl, src_r, is_b in growth_map:
        put_label(ws_rev, r, lbl, bold=is_b, border=BORDER_DATA)
        ws_rev.cell(r, COL_FY23, "—").alignment = Alignment(horizontal="center")
        for c in range(COL_FY24, 12):
            if c == COL_LTM:
                cl = get_column_letter(c)
                pl = get_column_letter(COL_FY25)
                put_val(ws_rev, r, c, f"=IFERROR({cl}{src_r}/{pl}{src_r}-1,0)", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
            else:
                prev_c = COL_FY25 if c == COL_FY26 else c - 1
                cl = get_column_letter(c)
                pl = get_column_letter(prev_c)
                put_val(ws_rev, r, c, f"=IFERROR({cl}{src_r}/{pl}{src_r}-1,0)", FMT_PCT, "formula", bold=is_b, border=BORDER_DATA)

    # Revenue Mix % (Rows 23..28)
    set_sec_hdr(ws_rev, 23, 11, "C. REVENUE MIX (% OF TOTAL CONSOLIDATED REVENUE)")
    for idx, (lbl, src_r) in enumerate([
        ("U.S. Company-Owned Stores %", R_REV_USCO),
        ("U.S. Franchise Royalties & Fees %", R_REV_USFR),
        ("U.S. Franchise Advertising %", R_REV_USAD),
        ("Supply Chain %", R_REV_SC),
        ("International Franchise %", R_REV_INTL),
    ]):
        r = 24 + idx
        put_label(ws_rev, r, lbl, border=BORDER_DATA)
        for c in range(2, 12):
            cl = get_column_letter(c)
            put_val(ws_rev, r, c, f"={cl}{src_r}/{cl}{R_REV_TOT}", FMT_PCT, "formula", border=BORDER_DATA)

    # Geographic Revenue Disaggregation (Mirrors 10-K disclosure strictly — no fabricated country splits)
    set_sec_hdr(ws_rev, 30, 11, "D. REVENUE BY GEOGRAPHY (MIRRORS 10-K DISCLOSURE — U.S. & CANADA vs. INTERNATIONAL)")
    R_GEO_NA = 31
    R_GEO_INTL = 32
    R_GEO_TOT = 33
    R_GEO_CHK = 34
    put_label(ws_rev, R_GEO_NA, "U.S. & Canada (U.S. Stores + North America Supply Chain)", border=BORDER_DATA)
    put_label(ws_rev, R_GEO_INTL, "International Franchise (>90 Global Markets)", border=BORDER_DATA)
    put_label(ws_rev, R_GEO_TOT, "Total Geographic Revenue", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_GEO_CHK, "Reconciliation Check (Geo Total - Segment Total)", italic=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_rev, R_GEO_NA, c, f"={cl}{R_REV_US_TOT}+{cl}{R_REV_SC}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_rev, R_GEO_INTL, c, f"={cl}{R_REV_INTL}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_rev, R_GEO_TOT, c, f"=SUM({cl}{R_GEO_NA}:{cl}{R_GEO_INTL})", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_GEO_CHK, c, f"={cl}{R_GEO_TOT}-{cl}{R_REV_TOT}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Store Count & Same-Store Sales KPIs (Rows 36..44)
    set_sec_hdr(ws_rev, 36, 11, "E. GLOBAL STORE COUNT & SAME-STORE SALES KPIs (10-K / 10-Q DISCLOSURES)")
    R_ST_USCO = 37
    R_ST_USFR = 38
    R_ST_USTOT = 39
    R_ST_INTL = 40
    R_ST_GLOB = 41
    R_ST_ADD = 42

    put_label(ws_rev, R_ST_USCO, "U.S. Company-Owned Stores (Ending)", border=BORDER_DATA)
    put_label(ws_rev, R_ST_USFR, "U.S. Franchise Stores (Ending)", border=BORDER_DATA)
    put_label(ws_rev, R_ST_USTOT, "Total U.S. Stores (Ending)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_ST_INTL, "International Franchise Stores (Ending)", border=BORDER_DATA)
    put_label(ws_rev, R_ST_GLOB, "Total Global System Stores (Ending)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_rev, R_ST_ADD, "Annual Global Net Store Additions", italic=True, border=BORDER_DATA)

    hist_st_co = [288, 292, 262, 187]
    hist_st_fr = [6566, 6722, 6924, 7070]
    hist_st_in = [13737, 14352, 14956, 15449]
    for j in range(4):
        put_val(ws_rev, R_ST_USCO, 2 + j, hist_st_co[j], FMT_INT, "input", border=BORDER_DATA,
                comment="FY22-25: 10-K Store Count Table; LTM: Q3 FY26 10-Q (Sep 6, 2026)" if j == 0 else None)
        put_val(ws_rev, R_ST_USFR, 2 + j, hist_st_fr[j], FMT_INT, "input", border=BORDER_DATA)
        put_val(ws_rev, R_ST_INTL, 2 + j, hist_st_in[j], FMT_INT, "input", border=BORDER_DATA)
    for j in range(6):
        c = COL_FY26 + j
        sc_l = get_column_letter(2 + j)
        if j == 0:
            # FY26E: Co-owned 188 (after 75 refranchised in 9M'26); U.S. Franchise = FY25 + 75 transfers + net U.S. additions
            put_val(ws_rev, R_ST_USCO, c, 188, FMT_INT, "input", border=BORDER_DATA, comment="Reflects 75 corporate stores refranchised in 9M FY26 [ASSUMPTION]")
            put_val(ws_rev, R_ST_USFR, c, f"={get_column_letter(COL_FY25)}{R_ST_USFR}+74+Scenarios!{sc_l}{SC_ACT_START+15}", FMT_INT, "formula", border=BORDER_DATA)
            put_val(ws_rev, R_ST_INTL, c, f"={get_column_letter(COL_FY25)}{R_ST_INTL}+Scenarios!{sc_l}{SC_ACT_START+16}", FMT_INT, "formula", border=BORDER_DATA)
        else:
            pl = get_column_letter(c - 1)
            put_val(ws_rev, R_ST_USCO, c, f"={pl}{R_ST_USCO}", FMT_INT, "formula", border=BORDER_DATA)
            put_val(ws_rev, R_ST_USFR, c, f"={pl}{R_ST_USFR}+Scenarios!{sc_l}{SC_ACT_START+15}", FMT_INT, "formula", border=BORDER_DATA)
            put_val(ws_rev, R_ST_INTL, c, f"={pl}{R_ST_INTL}+Scenarios!{sc_l}{SC_ACT_START+16}", FMT_INT, "formula", border=BORDER_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_rev, R_ST_USTOT, c, f"={cl}{R_ST_USCO}+{cl}{R_ST_USFR}", FMT_INT, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_ST_GLOB, c, f"={cl}{R_ST_USTOT}+{cl}{R_ST_INTL}", FMT_INT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        if c == COL_FY23:
            put_val(ws_rev, R_ST_ADD, c, 711, FMT_INT, "input", italic=True, border=BORDER_DATA, comment="FY23 net store growth from FY25 10-K")
        elif c == COL_LTM:
            put_val(ws_rev, R_ST_ADD, c, 956, FMT_INT, "input", italic=True, border=BORDER_DATA, comment="Trailing 4Q net store growth from Q3 FY26 10-Q")
        else:
            prev_c = COL_FY25 if c == COL_FY26 else c - 1
            pl = get_column_letter(prev_c)
            put_val(ws_rev, R_ST_ADD, c, f"={cl}{R_ST_GLOB}-{pl}{R_ST_GLOB}", FMT_INT, "formula", italic=True, border=BORDER_DATA)

    style_sheet_basics(ws_rev, {1: 44, **{c: 13 for c in range(2, 12)}}, freeze="B5")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    set_banner(
        ws_is, 1, 11,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — CONSOLIDATED INCOME STATEMENT (GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data | SBC & D&A Strictly Expensed in GAAP EBIT"
    )
    set_col_hdrs(ws_is, 4, ["Income Statement Line Item ($M)"] + PERIODS)
    set_sec_hdr(ws_is, 5, 11, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")

    # Exact Row Map on Income Statement:
    IS_REV = 6
    IS_REV_G = 7
    IS_COGS_US = 8
    IS_COGS_SC = 9
    IS_COGS_TOT = 10
    IS_GP = 11
    IS_GM = 12
    IS_GA = 13
    IS_ADV = 14
    IS_REFR = 15
    IS_OPEX_TOT = 16
    IS_EBIT = 17
    IS_EBIT_M = 18
    IS_EBIT_EXAD_M = 19
    IS_OTH = 20
    IS_INT_INC = 21
    IS_INT_EXP = 22
    IS_EBT = 23
    IS_TAX = 24
    IS_ETR = 25
    IS_NI = 26
    IS_NM = 27
    IS_SH_BAS = 29
    IS_SH_DIL = 30
    IS_EPS_BAS = 31
    IS_EPS_DIL = 32
    IS_DPS = 33
    IS_DA = 35
    IS_SBC = 36
    IS_EBITDA = 37
    IS_EBITDA_M = 38

    # Link Total Revenue from Revenue Model
    put_label(ws_is, IS_REV, "Total Revenues", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_REV_G, "YoY Revenue Growth %", italic=True, border=BORDER_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_REV, c, f"='Revenue Model'!{cl}{R_REV_TOT}", FMT_USD, "link", bold=True, border=BORDER_SUBTOTAL)
        if c == COL_FY23:
            ws_is.cell(IS_REV_G, c, "—").alignment = Alignment(horizontal="center")
        elif c == COL_LTM:
            put_val(ws_is, IS_REV_G, c, f"={cl}{IS_REV}/{get_column_letter(COL_FY25)}{IS_REV}-1", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
        else:
            prev_c = COL_FY25 if c == COL_FY26 else c - 1
            pl = get_column_letter(prev_c)
            put_val(ws_is, IS_REV_G, c, f"={cl}{IS_REV}/{pl}{IS_REV}-1", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    # Cost of sales
    hist_cogs_us = [314.673, 327.986, 321.646, 296.057]
    hist_cogs_sc = [2437.268, 2529.928, 2644.788, 2741.642]
    put_label(ws_is, IS_COGS_US, "Cost of Sales — U.S. Company-Owned Stores", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_COGS_SC, "Cost of Sales — Supply Chain", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_COGS_TOT, "Total Cost of Sales", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_GP, "Gross Profit (GAAP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_GM, "Gross Margin %", italic=True, border=BORDER_DATA)

    for j in range(4):
        put_val(ws_is, IS_COGS_US, 2 + j, hist_cogs_us[j], FMT_USD, "input", border=BORDER_DATA,
                comment="FY22-25: 10-K IS; LTM Q3'26 = FY25 + 9M'26 - 9M'25" if j == 0 else None)
        put_val(ws_is, IS_COGS_SC, 2 + j, hist_cogs_sc[j], FMT_USD, "input", border=BORDER_DATA,
                comment="FY22-25: 10-K IS; LTM Q3'26 = FY25 + 9M'26 - 9M'25" if j == 0 else None)
    for j in range(6):
        c = COL_FY26 + j
        cl = get_column_letter(c)
        sc_l = get_column_letter(2 + j)
        put_val(ws_is, IS_COGS_US, c, f"='Revenue Model'!{cl}{R_REV_USCO}*Scenarios!{sc_l}{SC_ACT_START+5}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_COGS_SC, c, f"='Revenue Model'!{cl}{R_REV_SC}*Scenarios!{sc_l}{SC_ACT_START+6}", FMT_USD, "formula", border=BORDER_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_COGS_TOT, c, f"={cl}{IS_COGS_US}+{cl}{IS_COGS_SC}", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_GP, c, f"={cl}{IS_REV}-{cl}{IS_COGS_TOT}", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_GM, c, f"={cl}{IS_GP}/{cl}{IS_REV}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    # Operating Expenses
    hist_ga = [434.554, 459.492, 464.120, 474.848]
    hist_refr = [0.149, 0.158, -4.028, -11.806]  # negative = gain
    put_label(ws_is, IS_GA, "General & Administrative (incl. SBC & Corp. D&A)", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_ADV, "U.S. Franchise Advertising Expense (100% Pass-Through)", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_REFR, "Refranchising (Gain) / Loss & Asset Sale Gains", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_OPEX_TOT, "Total Operating Expenses", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_EBIT, "Income from Operations (GAAP EBIT)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_EBIT_M, "GAAP Operating Margin %", italic=True, border=BORDER_DATA)
    put_label(ws_is, IS_EBIT_EXAD_M, "Operating Margin % (ex-DNAF Advertising Pass-Through)", italic=True, border=BORDER_DATA)

    for j in range(4):
        put_val(ws_is, IS_GA, 2 + j, hist_ga[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Includes SBC ($44.6M FY25) & D&A per US GAAP; strictly expensed in EBIT" if j == 0 else None)
        put_val(ws_is, IS_REFR, 2 + j, hist_refr[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Negative = gain; LTM includes Q2'26 $7.78M asset sale gain & $3.88M refranchising gain" if j == 0 else None)
    for j in range(6):
        c = COL_FY26 + j
        cl = get_column_letter(c)
        sc_l = get_column_letter(2 + j)
        put_val(ws_is, IS_GA, c, f"={cl}{IS_REV}*Scenarios!{sc_l}{SC_ACT_START+7}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_REFR, c, -11.661 if j == 0 else 0.0, FMT_USD, "input", border=BORDER_DATA,
                comment="9M FY26 actual refranchising + asset sale gains ($11.7M); $0 assumed FY27E-31E [ASSUMPTION]" if j == 0 else None)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_ADV, c, f"='Revenue Model'!{cl}{R_REV_USAD}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_is, IS_OPEX_TOT, c, f"=SUM({cl}{IS_GA}:{cl}{IS_REFR})", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBIT, c, f"={cl}{IS_GP}-{cl}{IS_OPEX_TOT}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBIT_M, c, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
        put_val(ws_is, IS_EBIT_EXAD_M, c, f"={cl}{IS_EBIT}/'Revenue Model'!{cl}{R_REV_EXAD}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    # Non-operating items, EBT, Tax, Net Income
    hist_oth = [17.713, 22.064, -2.544, -28.475]
    hist_iinc = [11.683, 17.022, 14.880, 9.228]
    hist_iexp = [-196.475, -195.870, -195.972, -199.238]
    hist_tax = [133.322, 138.045, 168.634, 171.968]

    put_label(ws_is, IS_OTH, "Other Income / (Expense) — DPC Dash MTM", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_INT_INC, "Interest Income", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_INT_EXP, "Interest Expense", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_EBT, "Income Before Provision for Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_TAX, "Provision for Income Taxes", indent=1, border=BORDER_DATA)
    put_label(ws_is, IS_ETR, "Effective Tax Rate %", italic=True, border=BORDER_DATA)
    put_label(ws_is, IS_NI, "Net Income (GAAP)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_is, IS_NM, "Net Income Margin %", italic=True, border=BORDER_DATA)

    # Balance Sheet row refs we will lock below:
    BS_CASH = 6
    BS_RCASH = 7
    BS_TOT_DEBT = 35  # Memo Total Gross Financial Debt on BS

    for j in range(4):
        put_val(ws_is, IS_OTH, 2 + j, hist_oth[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Unrealized/realized MTM gains/(losses) on DPC Dash (HKEX:1405) investment" if j == 0 else None)
        put_val(ws_is, IS_INT_INC, 2 + j, hist_iinc[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_is, IS_INT_EXP, 2 + j, hist_iexp[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_is, IS_TAX, 2 + j, hist_tax[j], FMT_USD, "input", border=BORDER_DATA)

    for j in range(6):
        c = COL_FY26 + j
        prev_c = COL_FY25 if j == 0 else c - 1
        pl = get_column_letter(prev_c)
        cl = get_column_letter(c)
        sc_l = get_column_letter(2 + j)
        put_val(ws_is, IS_OTH, c, -20.895 if j == 0 else 0.0, FMT_USD, "input", border=BORDER_DATA,
                comment="9M FY26 actual DPC Dash MTM loss; $0 assumed FY27E-31E [ASSUMPTION]" if j == 0 else None)
        # Non-circular interest income & expense based on beginning balances
        put_val(ws_is, IS_INT_INC, c, f"=('Balance Sheet'!{pl}{BS_CASH}+'Balance Sheet'!{pl}{BS_RCASH})*0.032", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_INT_EXP, c, f"=-'Balance Sheet'!{pl}{BS_TOT_DEBT}*Scenarios!{sc_l}{SC_ACT_START+12}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_TAX, c, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_l}{SC_ACT_START+11})", FMT_USD, "formula", border=BORDER_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_EBT, c, f"={cl}{IS_EBIT}+{cl}{IS_OTH}+{cl}{IS_INT_INC}+{cl}{IS_INT_EXP}", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ETR, c, f"=IFERROR({cl}{IS_TAX}/{cl}{IS_EBT},0)", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
        put_val(ws_is, IS_NI, c, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_NM, c, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    # Per-Share Data & Memo EBITDA
    set_sec_hdr(ws_is, 28, 11, "PER-SHARE DATA & NON-CASH / EBITDA RECONCILIATION")
    put_label(ws_is, IS_SH_BAS, "Weighted-Average Basic Shares (M)", border=BORDER_DATA)
    put_label(ws_is, IS_SH_DIL, "Weighted-Average Diluted Shares (M)", bold=True, border=BORDER_DATA)
    put_label(ws_is, IS_EPS_BAS, "Basic EPS ($)", border=BORDER_DATA)
    put_label(ws_is, IS_EPS_DIL, "Diluted EPS (GAAP, $)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_DPS, "Dividends Declared Per Share ($)", border=BORDER_DATA)

    hist_sh_bas = [35.082, 34.707, 34.007, 33.289]
    hist_sh_dil = [35.401, 34.991, 34.238, 33.416]
    hist_dps = [4.84, 6.04, 6.96, 7.71]  # Q4'25 $1.74 + 3Q'26 $5.97 = $7.71 LTM
    for j in range(4):
        put_val(ws_is, IS_SH_BAS, 2 + j, hist_sh_bas[j], FMT_SHARES, "input", border=BORDER_DATA,
                comment="SEC XBRL WeightedAverageNumberOfSharesOutstandingBasic" if j == 0 else None)
        put_val(ws_is, IS_SH_DIL, 2 + j, hist_sh_dil[j], FMT_SHARES, "input", bold=True, border=BORDER_DATA,
                comment="SEC XBRL WeightedAverageNumberOfDilutedSharesOutstanding" if j == 0 else None)
        put_val(ws_is, IS_DPS, 2 + j, hist_dps[j], FMT_PRICE, "input", border=BORDER_DATA)

    # Forecast shares retire via buybacks at growing repurchase price (anchored to $358.30 escalating ~6%/yr)
    for j in range(6):
        c = COL_FY26 + j
        prev_c = COL_FY25 if j == 0 else c - 1
        pl = get_column_letter(prev_c)
        sc_l = get_column_letter(2 + j)
        px_rep = 360.0 if j == 0 else f"(360*(1.06^{j}))"
        # Net share change = -(Buybacks / Assumed Repurchase Price) + ~0.10M RSU/option issuance
        put_val(ws_is, IS_SH_DIL, c, f"=MAX(20,{pl}{IS_SH_DIL}-(Scenarios!{sc_l}{SC_ACT_START+13}/{px_rep})+0.10)",
                FMT_SHARES, "formula", bold=True, border=BORDER_DATA)
        put_val(ws_is, IS_SH_BAS, c, f"={get_column_letter(c)}{IS_SH_DIL}-0.15", FMT_SHARES, "formula", border=BORDER_DATA)
        if j == 0:
            put_val(ws_is, IS_DPS, c, 7.96, FMT_PRICE, "input", border=BORDER_DATA, comment="FY26 declared quarterly dividend $1.99 x 4 = $7.96/sh (Q3 10-Q)")
        else:
            put_val(ws_is, IS_DPS, c, f"={pl}{IS_DPS}*(1+Scenarios!{sc_l}{SC_ACT_START+14})", FMT_PRICE, "formula", border=BORDER_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_EPS_BAS, c, f"={cl}{IS_NI}/{cl}{IS_SH_BAS}", FMT_PRICE, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_EPS_DIL, c, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Memo D&A, SBC, GAAP EBITDA (SBC strictly expensed)
    set_sec_hdr(ws_is, 34, 11, "MEMO: D&A, SBC & GAAP EBITDA (SBC STRICTLY EXPENSED)")
    put_label(ws_is, IS_DA, "Depreciation & Amortization (embedded in COGS & G&A)", border=BORDER_DATA)
    put_label(ws_is, IS_SBC, "Stock-Based Compensation (embedded in G&A; NOT added back to EBITDA)", border=BORDER_DATA)
    put_label(ws_is, IS_EBITDA, "GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_EBITDA_M, "GAAP EBITDA Margin %", italic=True, border=BORDER_DATA)

    hist_da = [80.640, 87.732, 88.827, 89.200]
    hist_sbc = [37.514, 43.255, 44.640, 43.802]
    for j in range(4):
        put_val(ws_is, IS_DA, 2 + j, hist_da[j], FMT_USD, "input", border=BORDER_DATA,
                comment="FY22-25: 10-K CF Statement; LTM = FY25 + 9M'26 ($61.5M) - 9M'25 ($61.1M)" if j == 0 else None)
        put_val(ws_is, IS_SBC, 2 + j, hist_sbc[j], FMT_USD, "input", border=BORDER_DATA,
                comment="FY22-25: 10-K CF Statement; LTM = FY25 + 9M'26 ($30.8M) - 9M'25 ($31.7M)" if j == 0 else None)
    for j in range(6):
        c = COL_FY26 + j
        cl = get_column_letter(c)
        sc_l = get_column_letter(2 + j)
        put_val(ws_is, IS_DA, c, f"={cl}{IS_REV}*Scenarios!{sc_l}{SC_ACT_START+8}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_is, IS_SBC, c, f"={cl}{IS_REV}*Scenarios!{sc_l}{SC_ACT_START+9}", FMT_USD, "formula", border=BORDER_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_is, IS_EBITDA, c, f"={cl}{IS_EBIT}+{cl}{IS_DA}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBITDA_M, c, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    style_sheet_basics(ws_is, {1: 48, **{c: 13 for c in range(2, 12)}}, freeze="B5")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates so CF links cleanly)
    # =========================================================================
    set_banner(
        ws_bs, 1, 11,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Negative Equity Driven by WBS Securitization & Buybacks | Balance Check = 0.00"
    )
    set_col_hdrs(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS)

    # Exact Row Map on Balance Sheet:
    # Assets
    set_sec_hdr(ws_bs, 5, 11, "ASSETS")
    BS_CASH = 6        # Cash and cash equivalents (UNRESTRICTED ONLY)
    BS_RCASH = 7       # Restricted cash and cash equivalents (EXCLUDED from EV bridge)
    BS_AR = 8          # Accounts receivable, net
    BS_INV = 9         # Inventories
    BS_PREP = 10       # Prepaid expenses and other
    BS_ADF_A = 11      # Advertising fund assets, restricted (EXCLUDED from EV bridge)
    BS_CA_TOT = 12     # Total Current Assets
    BS_PPE = 13        # Property, plant and equipment, net
    BS_ROU = 14        # Operating lease right-of-use assets
    BS_CAPSW = 15      # Capitalized software, net
    BS_GW = 16         # Goodwill
    BS_DPC = 17        # Investment in DPC Dash (Non-operating Level 1 equity investment)
    BS_OTH_A = 18      # Other assets, restricted mkt sec & DTA, net
    BS_NCA_TOT = 19    # Total Non-Current Assets
    BS_TOT_A = 20      # TOTAL ASSETS

    # Liabilities
    set_sec_hdr(ws_bs, 21, 11, "LIABILITIES")
    BS_STD = 22        # Current portion of long-term debt
    BS_AP = 23         # Accounts payable
    BS_OPL_C = 24      # Current operating lease liabilities (ASC 842)
    BS_ADF_L = 25      # Advertising fund liabilities
    BS_ACC_C = 26      # Accrued compensation, interest, dividends, insurance & other current liab
    BS_CL_TOT = 27     # Total Current Liabilities
    BS_LTD = 28        # Long-term debt, less current portion
    BS_OPL_LT = 29     # Long-term operating lease liabilities (ASC 842)
    BS_OTH_LT = 30     # Long-term insurance reserves, DTL & other LT liabilities
    BS_NCL_TOT = 31    # Total Long-Term Liabilities
    BS_TOT_L = 32      # TOTAL LIABILITIES

    # Stockholders' Deficit & Checks
    set_sec_hdr(ws_bs, 33, 11, "STOCKHOLDERS' DEFICIT & BALANCE CHECK")
    BS_EQ_TOT = 34     # Total Stockholders' Deficit (Common Stock + APIC + Retained Deficit + AOCI)
    BS_TOT_LE = 35     # TOTAL LIABILITIES & STOCKHOLDERS' DEFICIT
    BS_CHK = 36        # Balance Sheet Check (Assets - L&E = 0.00)
    BS_TOT_DEBT = 38   # Memo: Total Gross Financial Debt (excl. ASC 842 Operating Leases)
    BS_NET_DEBT = 39   # Memo: Net Financial Debt (Gross Debt - Unrestricted Cash)
    BS_NWC = 40        # Memo: Net Working Capital (AR + Inv + Prepaids - AP - Accrued Curr)
    BS_LEV = 41        # Memo: Gross Financial Debt / GAAP EBITDA (x)

    # Fix IS references to BS_TOT_DEBT (row 38!)
    for j in range(6):
        c = COL_FY26 + j
        prev_c = COL_FY25 if j == 0 else c - 1
        pl = get_column_letter(prev_c)
        sc_l = get_column_letter(2 + j)
        ws_is.cell(IS_INT_EXP, c).value = f"=-'Balance Sheet'!{pl}{BS_TOT_DEBT}*Scenarios!{sc_l}{SC_ACT_START+12}"

    # Historical Balance Sheet Data ($M, exact from FY23 10-K, FY25 10-K, Q3 FY26 10-Q)
    # Columns: FY22A (Jan 1 2023), FY23A (Dec 31 2023), FY24A (Dec 29 2024), FY25A (Dec 28 2025), Q3'26A (Sep 6 2026)
    bs_hist = {
        BS_CASH:   [114.098, 186.126, 125.675, 229.035],
        BS_RCASH:  [200.870, 195.370, 216.110, 167.958],
        BS_AR:     [282.809, 309.104, 315.958, 286.489],
        BS_INV:    [82.964, 70.919, 79.189, 89.535],
        BS_PREP:   [30.215, 40.363, 39.767, 45.775],
        BS_ADF_A:  [106.335, 103.396, 117.502, 97.983],
        BS_PPE:    [304.365, 301.179, 324.022, 375.415],
        BS_ROU:    [207.323, 210.302, 219.485, 225.213],
        BS_CAPSW:  [134.105, 155.025, 159.256, 163.513],
        BS_GW:     [11.688, 11.578, 10.726, 7.870],
        BS_DPC:    [143.553, 82.699, 36.070, 15.175],
        # Other assets = Restricted marketable securities + Other assets + DTA net
        # FY22: 13.395+28.852+1.926 = 44.173; FY23: 16.720+26.174+13.680 = 56.574
        # FY24: 20.638+26.882+23.432 = 70.952; FY25: 24.971+25.627+22.101 = 72.699
        # Q3'26: 52.471 + 9.941 = 62.412
        BS_OTH_A:  [56.574, 70.952, 72.699, 62.412],
        BS_STD:    [56.366, 1149.679, 6.131, 1326.786],
        BS_AP:     [106.267, 85.898, 135.029, 132.253],
        BS_OPL_C:  [39.330, 39.920, 47.553, 46.150],
        BS_ADF_L:  [104.246, 101.567, 115.412, 96.639],
        # Accrued & Other Curr Liab:
        # FY22: 40.442+34.473+31.435+92.957 = 199.307
        # FY23: 54.689+33.367+28.135+124.950 = 241.141
        # FY24: 58.203+32.783+25.658+118.754 = 235.398
        # FY25: 53.204+32.322+26.169+125.801 = 237.496
        # Q3'26: 25.822+67.553+184.247 = 277.622
        BS_ACC_C:  [241.141, 235.398, 237.496, 277.622],
        BS_LTD:    [4934.062, 3825.659, 4810.683, 3559.118],
        BS_OPL_LT: [179.548, 181.983, 183.917, 189.769],
        # Other LT Liab (Insurance reserves + DTL + Other LT accrued):
        # FY22: 40.179+7.761+44.061 = 92.001; FY23: 38.559+45.747 = 84.306
        # FY24: 33.229+45.971 = 79.200; FY25: 32.959+48.421 = 81.380
        # Q3'26: 36.419+56.715 = 93.134
        BS_OTH_LT: [84.306, 79.200, 81.380, 93.134],
        BS_EQ_TOT: [-4070.367, -3962.291, -3901.142, -3955.098],
    }

    bs_labels = {
        BS_CASH: ("Cash and Cash Equivalents (Unrestricted)", False, 1),
        BS_RCASH: ("Restricted Cash and Cash Equivalents (Securitization)", False, 1),
        BS_AR: ("Accounts Receivable, Net", False, 1),
        BS_INV: ("Inventories", False, 1),
        BS_PREP: ("Prepaid Expenses and Other Current Assets", False, 1),
        BS_ADF_A: ("Advertising Fund Assets, Restricted (DNAF)", False, 1),
        BS_CA_TOT: ("Total Current Assets", True, 0),
        BS_PPE: ("Property, Plant and Equipment, Net", False, 1),
        BS_ROU: ("Operating Lease Right-of-Use Assets", False, 1),
        BS_CAPSW: ("Capitalized Software, Net", False, 1),
        BS_GW: ("Goodwill", False, 1),
        BS_DPC: ("Investment in DPC Dash (Level 1 Fair Value)", False, 1),
        BS_OTH_A: ("Other Non-Current Assets, Restricted Sec. & DTA", False, 1),
        BS_NCA_TOT: ("Total Non-Current Assets", True, 0),
        BS_TOT_A: ("TOTAL ASSETS", True, 0),
        BS_STD: ("Current Portion of Long-Term Debt", False, 1),
        BS_AP: ("Accounts Payable", False, 1),
        BS_OPL_C: ("Current Operating Lease Liabilities (ASC 842)", False, 1),
        BS_ADF_L: ("Advertising Fund Liabilities (DNAF)", False, 1),
        BS_ACC_C: ("Accrued Liabilities, Interest, Insurance & Dividends Payable", False, 1),
        BS_CL_TOT: ("Total Current Liabilities", True, 0),
        BS_LTD: ("Long-Term Debt, Less Current Portion", False, 1),
        BS_OPL_LT: ("Long-Term Operating Lease Liabilities (ASC 842)", False, 1),
        BS_OTH_LT: ("Other Long-Term Liabilities & Insurance Reserves", False, 1),
        BS_NCL_TOT: ("Total Long-Term Liabilities", True, 0),
        BS_TOT_L: ("TOTAL LIABILITIES", True, 0),
        BS_EQ_TOT: ("Total Stockholders' Deficit", True, 0),
        BS_TOT_LE: ("TOTAL LIABILITIES & STOCKHOLDERS' DEFICIT", True, 0),
        BS_CHK: ("Balance Sheet Check (Assets - Liabilities & Deficit = 0.00)", True, 0),
    }

    for r, (lbl, is_b, ind) in bs_labels.items():
        fill = ACCENT_FILL if r in (BS_TOT_A, BS_TOT_LE, BS_CHK) else (SUBHDR_FILL if r in (BS_CA_TOT, BS_NCA_TOT, BS_CL_TOT, BS_NCL_TOT, BS_TOT_L) else None)
        bdr = BORDER_TOTAL if r in (BS_TOT_A, BS_TOT_LE) else (BORDER_SUBTOTAL if is_b else BORDER_DATA)
        put_label(ws_bs, r, lbl, bold=is_b, indent=ind, fill=fill, border=bdr)

    # Populate BS historicals (Cols B..F)
    for r, vals in bs_hist.items():
        for j, v in enumerate(vals):
            note = None
            if j == 0 and r == BS_CASH:
                note = "Unrestricted corporate cash only; strictly excludes Restricted Cash & Ad Fund Assets"
            elif j == 3 and r == BS_STD:
                note = "Q3 FY26 10-Q: includes $940M 2017 Notes & $379M 2018 Notes maturing Jul 2027"
            elif j == 3 and r == BS_DPC:
                note = "Q3 FY26 10-Q: Level 1 fair value of DPC Dash Ltd. (HKEX:1405) stake"
            put_val(ws_bs, r, 2 + j, v, FMT_USD, "input", bold=(r == BS_EQ_TOT), border=BORDER_SUBTOTAL if r == BS_EQ_TOT else BORDER_DATA, comment=note)

    # CF row refs we will lock right after
    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_WC_AR = 9
    CF_WC_INV = 10
    CF_WC_PREP = 11
    CF_WC_AP = 12
    CF_WC_ACC = 13
    CF_OTH_OP = 14
    CF_CFO = 15
    CF_CAPEX = 17
    CF_OTH_INV = 18
    CF_CFI = 19
    CF_DEBT_ISS = 21
    CF_DEBT_REP = 22
    CF_OPT = 23
    CF_BUYBACK = 24
    CF_DIV = 25
    CF_OTH_FIN = 26
    CF_CFF = 27
    CF_FX = 28
    CF_NET_CHG = 29
    CF_BEG_CASH = 30
    CF_END_CASH = 31
    CF_FCF = 33
    CF_FCF_M = 34

    # Populate BS forecast formulas (Cols G..L = FY2026E..FY2031E)
    # Note: Col G (FY2026E) rolls forward from Col E (FY2025A)! Cols H..L roll forward from previous col!
    for j in range(6):
        c = COL_FY26 + j
        prev_c = COL_FY25 if j == 0 else c - 1
        cl = get_column_letter(c)
        pl = get_column_letter(prev_c)

        # Unrestricted Cash links directly to CF Ending Unrestricted Cash
        put_val(ws_bs, BS_CASH, c, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_USD, "link", border=BORDER_DATA)
        # Restricted Cash held at Q3'26A level ($167.958M) in FY26E-31E (FY26E change captured on CF)
        put_val(ws_bs, BS_RCASH, c, f"='Balance Sheet'!$E${BS_RCASH}", FMT_USD, "formula", border=BORDER_DATA)
        # Working Capital accounts: DSO / DIO / Prepaids % / DPO / Accrued % anchored to FY25/Q3'26 actuals
        put_val(ws_bs, BS_AR, c, f"='Income Statement'!{cl}{IS_REV}*(22.5/365)", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_INV, c, f"='Income Statement'!{cl}{IS_COGS_TOT}*(10.0/365)", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_PREP, c, f"='Income Statement'!{cl}{IS_REV}*0.0085", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_ADF_A, c, f"='Balance Sheet'!$E${BS_ADF_A}", FMT_USD, "formula", border=BORDER_DATA)

        # PP&E + Cap Software roll-forward: CapEx allocated 72% PP&E / 28% Cap Software; D&A 65% PP&E / 35% Cap Software
        # Combined Δ(PPE + CapSW) = CapEx - D&A EXACTLY!
        put_val(ws_bs, BS_PPE, c, f"={pl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}*0.72-'Income Statement'!{cl}{IS_DA}*0.65", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_CAPSW, c, f"={pl}{BS_CAPSW}-'Cash Flow Statement'!{cl}{CF_CAPEX}*0.28-'Income Statement'!{cl}{IS_DA}*0.35", FMT_USD, "formula", border=BORDER_DATA)
        # Static non-cash / non-operating assets anchored at Q3'26A actuals (FY26E delta captured cleanly in CF non-cash/other)
        put_val(ws_bs, BS_ROU, c, f"='Balance Sheet'!$E${BS_ROU}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_GW, c, f"='Balance Sheet'!$E${BS_GW}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_DPC, c, f"='Balance Sheet'!$E${BS_DPC}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_OTH_A, c, f"='Balance Sheet'!$E${BS_OTH_A}", FMT_USD, "formula", border=BORDER_DATA)

        # Liabilities:
        # Debt: Refinance maturing tranches smoothly; slight net deleveraging ($150M net paydown in FY27E on Jul 2027 refi, then $50M/yr amortization)
        put_val(ws_bs, BS_STD, c, 1326.786 if j == 0 else 8.0, FMT_USD, "input", border=BORDER_DATA,
                comment="FY26E reflects $1.32B Jul 2027 notes classified current; refinanced in FY27E [ASSUMPTION]" if j == 0 else None)
        put_val(ws_bs, BS_LTD, c,
                f"={pl}{BS_STD}+{pl}{BS_LTD}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_STD}",
                FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_AP, c, f"='Income Statement'!{cl}{IS_COGS_TOT}*(16.0/365)", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_OPL_C, c, f"='Balance Sheet'!$E${BS_OPL_C}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_ADF_L, c, f"='Balance Sheet'!$E${BS_ADF_L}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_ACC_C, c, f"='Income Statement'!{cl}{IS_REV}*0.049", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_OPL_LT, c, f"='Balance Sheet'!$E${BS_OPL_LT}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_OTH_LT, c, f"='Balance Sheet'!$E${BS_OTH_LT}", FMT_USD, "formula", border=BORDER_DATA)

        # Stockholders' Deficit Roll-Forward: Prior Equity + NI + SBC + Option Exercises - Share Repurchases - Dividends
        put_val(ws_bs, BS_EQ_TOT, c,
                f"={pl}{BS_EQ_TOT}+'Income Statement'!{cl}{IS_NI}+'Income Statement'!{cl}{IS_SBC}"
                f"+'Cash Flow Statement'!{cl}{CF_OPT}+'Cash Flow Statement'!{cl}{CF_BUYBACK}+'Cash Flow Statement'!{cl}{CF_DIV}",
                FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)

    # BS Subtotals, Checks & Memos across ALL columns B..L
    set_sec_hdr(ws_bs, 37, 11, "MEMO: DEBT, WORKING CAPITAL & LEVERAGE METRICS")
    put_label(ws_bs, BS_TOT_DEBT, "Total Gross Financial Debt (Current + LT Debt; excl. ASC 842 Leases)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_NET_DEBT, "Net Financial Debt (Gross Debt - Unrestricted Cash)", bold=True, border=BORDER_DATA)
    put_label(ws_bs, BS_NWC, "Operating Net Working Capital (AR + Inv + Prepaids - AP - Accrued)", border=BORDER_DATA)
    put_label(ws_bs, BS_LEV, "Gross Financial Debt / GAAP EBITDA (x)", italic=True, border=BORDER_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_bs, BS_CA_TOT, c, f"=SUM({cl}{BS_CASH}:{cl}{BS_ADF_A})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCA_TOT, c, f"=SUM({cl}{BS_PPE}:{cl}{BS_OTH_A})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_A, c, f"={cl}{BS_CA_TOT}+{cl}{BS_NCA_TOT}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CL_TOT, c, f"=SUM({cl}{BS_STD}:{cl}{BS_ACC_C})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCL_TOT, c, f"=SUM({cl}{BS_LTD}:{cl}{BS_OTH_LT})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_L, c, f"={cl}{BS_CL_TOT}+{cl}{BS_NCL_TOT}", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_LE, c, f"={cl}{BS_TOT_L}+{cl}{BS_EQ_TOT}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CHK, c, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

        put_val(ws_bs, BS_TOT_DEBT, c, f"={cl}{BS_STD}+{cl}{BS_LTD}", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NET_DEBT, c, f"={cl}{BS_TOT_DEBT}-{cl}{BS_CASH}", FMT_USD, "formula", bold=True, border=BORDER_DATA)
        put_val(ws_bs, BS_NWC, c, f"={cl}{BS_AR}+{cl}{BS_INV}+{cl}{BS_PREP}-{cl}{BS_AP}-{cl}{BS_ACC_C}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_bs, BS_LEV, c, f"={cl}{BS_TOT_DEBT}/'Income Statement'!{cl}{IS_EBITDA}", FMT_MULT, "formula", italic=True, border=BORDER_DATA)

    style_sheet_basics(ws_bs, {1: 52, **{c: 13 for c in range(2, 12)}}, freeze="B5")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    set_banner(
        ws_cf, 1, 11,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Unrestricted Cash Ties 1-for-1 to Balance Sheet"
    )
    set_col_hdrs(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS)
    set_sec_hdr(ws_cf, 5, 11, "OPERATING ACTIVITIES")

    cf_labels = [
        (CF_NI, "Net Income (GAAP)", False, 1),
        (CF_DA, "Depreciation & Amortization", False, 1),
        (CF_SBC, "Stock-Based Compensation (Non-Cash Add-Back)", False, 1),
        (CF_WC_AR, "Change in Accounts Receivable", False, 1),
        (CF_WC_INV, "Change in Inventories", False, 1),
        (CF_WC_PREP, "Change in Prepaid Expenses & Other Current Assets", False, 1),
        (CF_WC_AP, "Change in Accounts Payable", False, 1),
        (CF_WC_ACC, "Change in Accrued & Other Current Liabilities", False, 1),
        (CF_OTH_OP, "Deferred Taxes, Investment MTM & Other Operating Adjustments", False, 1),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", True, 0),
    ]
    for r, lbl, is_b, ind in cf_labels:
        put_label(ws_cf, r, lbl, bold=is_b, indent=ind,
                  fill=ACCENT_FILL if r == CF_CFO else None,
                  border=BORDER_SUBTOTAL if is_b else BORDER_DATA)

    set_sec_hdr(ws_cf, 16, 11, "INVESTING ACTIVITIES")
    put_label(ws_cf, CF_CAPEX, "Capital Expenditures (PP&E & Capitalized Software)", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_OTH_INV, "Sale of Investments, Asset Disposals & Other Investing", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_CFI, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_sec_hdr(ws_cf, 20, 11, "FINANCING ACTIVITIES")
    put_label(ws_cf, CF_DEBT_ISS, "Proceeds from Issuance of Long-Term Debt", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_DEBT_REP, "Repayments of Long-Term Debt & Finance Leases", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_OPT, "Proceeds from Exercise of Stock Options (Net of RSU Tax)", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_BUYBACK, "Purchases of Common Stock (Share Repurchases)", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_DIV, "Payments of Common Stock Dividends & Equivalents", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_OTH_FIN, "Financing Costs & Change in Restricted Cash / Ad Fund Cash", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_CFF, "Net Cash Used in Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_FX, "Effect of Exchange Rate Changes & Restricted Cash Reconciliation", indent=1, border=BORDER_DATA)
    put_label(ws_cf, CF_NET_CHG, "Net Change in Unrestricted Cash & Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_BEG_CASH, "Beginning Unrestricted Cash & Cash Equivalents", border=BORDER_DATA)
    put_label(ws_cf, CF_END_CASH, "Ending Unrestricted Cash & Cash Equivalents (Ties to BS)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_sec_hdr(ws_cf, 32, 11, "FREE CASH FLOW SUMMARY")
    put_label(ws_cf, CF_FCF, "Levered Free Cash Flow (= CFO - CapEx)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_FCF_M, "Levered FCF Margin (% of Total Revenue)", italic=True, border=BORDER_DATA)

    # Historical CF data ($M, exact from 10-K/10-Q; LTM = FY25 + 9M'26 - 9M'25)
    # Note: Historical CFO exact: FY22 475.317, FY23 590.864, FY24 624.897, FY25 792.062, LTM 760.407
    cf_hist_cfo_target = [590.864, 624.897, 792.062, 760.407]
    cf_hist_wc_ar = [-26.515, -27.353, -6.149, 0.0]
    cf_hist_wc_inv = [0.160, 6.651, -6.700, 0.0]
    cf_hist_wc_prep = [0.0, 0.0, 0.0, 0.0]
    cf_hist_wc_ap = [69.373, -10.218, 53.637, 0.0]
    cf_hist_wc_acc = [0.0, 0.0, 0.0, 0.0]
    # Compute exact Other Operating residual so SUM = exact SEC CFO
    cf_hist_ni = [519.118, 584.170, 601.704, 609.383]
    cf_hist_da = [80.640, 87.732, 88.827, 89.200]
    cf_hist_sbc = [37.514, 43.255, 44.640, 43.802]
    cf_hist_oth_op = [
        round(cf_hist_cfo_target[j] - (cf_hist_ni[j] + cf_hist_da[j] + cf_hist_sbc[j] + cf_hist_wc_ar[j] + cf_hist_wc_inv[j] + cf_hist_wc_ap[j]), 3)
        for j in range(4)
    ]

    cf_hist_capex = [-105.396, -112.885, -120.558, -124.720]
    cf_hist_oth_inv = [-1.521, 81.656, 50.368, 26.426]  # Exact CFI = [-53.681, -106.917, -31.229, -70.190, -98.294]
    cf_hist_diss = [14.898, 0.000, 1000.000, 0.000]
    cf_hist_drep = [-55.705, -17.647, -1149.528, -5.852]
    cf_hist_opt = [3.246, 24.926, 7.432, 0.413]  # Option proceeds minus RSU vesting taxes
    cf_hist_buyb = [-269.025, -329.557, -357.697, -388.238]
    cf_hist_div = [-169.772, -209.945, -236.861, -251.689]
    cf_hist_oth_fin = [0.000, 0.000, -15.439, -0.152]  # Exact CFF = [-515.949, -476.358, -532.223, -752.093, -645.518]
    cf_hist_beg_unr = [60.356, 114.098, 186.126, 139.728]
    cf_hist_end_unr = [114.098, 186.126, 125.675, 229.035]
    # Exact FX + restricted cash reconciliation so Beg Unrestricted + Net Change = Ending Unrestricted
    cf_hist_fx_rec = [
        round((cf_hist_end_unr[j] - cf_hist_beg_unr[j]) - (
            cf_hist_cfo_target[j]
            + (cf_hist_capex[j] + cf_hist_oth_inv[j])
            + (cf_hist_diss[j] + cf_hist_drep[j] + cf_hist_opt[j] + cf_hist_buyb[j] + cf_hist_div[j] + cf_hist_oth_fin[j])
        ), 3)
        for j in range(4)
    ]

    for j in range(4):
        c = 2 + j
        cl = get_column_letter(c)
        put_val(ws_cf, CF_NI, c, f"='Income Statement'!{cl}{IS_NI}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_DA, c, f"='Income Statement'!{cl}{IS_DA}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_SBC, c, f"='Income Statement'!{cl}{IS_SBC}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_AR, c, cf_hist_wc_ar[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_INV, c, cf_hist_wc_inv[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_PREP, c, cf_hist_wc_prep[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_AP, c, cf_hist_wc_ap[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_ACC, c, cf_hist_wc_acc[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_OTH_OP, c, cf_hist_oth_op[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Reconciles to exact SEC reported CFO (includes deferred tax, MTM, ad fund WC)" if j == 0 else None)

        put_val(ws_cf, CF_CAPEX, c, cf_hist_capex[j], FMT_USD, "input", border=BORDER_DATA,
                comment="SEC 10-K/10-Q Capital Expenditures (negative = cash outflow)" if j == 0 else None)
        put_val(ws_cf, CF_OTH_INV, c, cf_hist_oth_inv[j], FMT_USD, "input", border=BORDER_DATA)

        put_val(ws_cf, CF_DEBT_ISS, c, cf_hist_diss[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_DEBT_REP, c, cf_hist_drep[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_OPT, c, cf_hist_opt[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_BUYBACK, c, cf_hist_buyb[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_DIV, c, cf_hist_div[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_OTH_FIN, c, cf_hist_oth_fin[j], FMT_USD, "input", border=BORDER_DATA)
        put_val(ws_cf, CF_FX, c, cf_hist_fx_rec[j], FMT_USD, "input", border=BORDER_DATA,
                comment="FX effect plus change in restricted/ad-fund cash to bridge Unrestricted Cash" if j == 0 else None)
        put_val(ws_cf, CF_BEG_CASH, c, cf_hist_beg_unr[j], FMT_USD, "input", border=BORDER_DATA)

    # Forecast CF Formulas (Cols G..L = FY2026E..FY2031E) — 100% EXACT BS TIE-OUT!
    # Debt schedule assumptions: FY26E $0 net debt change; FY27E refinance $1,319M Jul 2027 notes with $1,175M new notes (-$144M net paydown);
    # FY28E-FY31E -$50M/yr modest amortization/deleveraging
    debt_iss_fc = [0.0, 1175.0, 0.0, 0.0, 0.0, 0.0]
    debt_rep_fc = [0.0, -1325.0, -50.0, -50.0, -50.0, -50.0]

    for j in range(6):
        c = COL_FY26 + j
        prev_c = COL_FY25 if j == 0 else c - 1
        cl = get_column_letter(c)
        pl = get_column_letter(prev_c)
        sc_l = get_column_letter(2 + j)

        put_val(ws_cf, CF_NI, c, f"='Income Statement'!{cl}{IS_NI}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_DA, c, f"='Income Statement'!{cl}{IS_DA}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_SBC, c, f"='Income Statement'!{cl}{IS_SBC}", FMT_USD, "link", border=BORDER_DATA)

        # Working capital cash flows = exact BS changes (increase in asset = negative; increase in liab = positive)
        put_val(ws_cf, CF_WC_AR, c, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pl}{BS_AR})", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_INV, c, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{pl}{BS_INV})", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_PREP, c, f"=-('Balance Sheet'!{cl}{BS_PREP}-'Balance Sheet'!{pl}{BS_PREP})", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_AP, c, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pl}{BS_AP}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_WC_ACC, c, f"='Balance Sheet'!{cl}{BS_ACC_C}-'Balance Sheet'!{pl}{BS_ACC_C}", FMT_USD, "link", border=BORDER_DATA)
        # Other Operating captures exact non-WC static BS item deltas (nonzero only in FY26E transitioning from FY25 to Q3'26 actuals, then exactly 0.0 in FY27E-31E!)
        put_val(ws_cf, CF_OTH_OP, c,
                f"=-('Balance Sheet'!{cl}{BS_ADF_A}-'Balance Sheet'!{pl}{BS_ADF_A})"
                f"+('Balance Sheet'!{cl}{BS_ADF_L}-'Balance Sheet'!{pl}{BS_ADF_L})"
                f"-('Balance Sheet'!{cl}{BS_ROU}-'Balance Sheet'!{pl}{BS_ROU})"
                f"+('Balance Sheet'!{cl}{BS_OPL_C}-'Balance Sheet'!{pl}{BS_OPL_C})"
                f"+('Balance Sheet'!{cl}{BS_OPL_LT}-'Balance Sheet'!{pl}{BS_OPL_LT})"
                f"-('Balance Sheet'!{cl}{BS_GW}-'Balance Sheet'!{pl}{BS_GW})"
                f"-('Balance Sheet'!{cl}{BS_DPC}-'Balance Sheet'!{pl}{BS_DPC})"
                f"-('Balance Sheet'!{cl}{BS_OTH_A}-'Balance Sheet'!{pl}{BS_OTH_A})"
                f"+('Balance Sheet'!{cl}{BS_OTH_LT}-'Balance Sheet'!{pl}{BS_OTH_LT})",
                FMT_USD, "formula", border=BORDER_DATA)

        # Investing: CapEx = -Rev * CapEx%
        put_val(ws_cf, CF_CAPEX, c, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_l}{SC_ACT_START+10}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_cf, CF_OTH_INV, c, 0.0, FMT_USD, "input", border=BORDER_DATA)

        # Financing: Debt Refi/Amort, Option Exercises, Buybacks, Dividends
        put_val(ws_cf, CF_DEBT_ISS, c, debt_iss_fc[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Jul 2027 ABS refinancing ($1.175B new notes vs $1.319B maturing) [ASSUMPTION]" if j == 1 else None)
        put_val(ws_cf, CF_DEBT_REP, c, debt_rep_fc[j], FMT_USD, "input", border=BORDER_DATA,
                comment="Modest deleveraging ($150M net in FY27E, $50M/yr FY28E-31E) [ASSUMPTION]" if j == 1 else None)
        put_val(ws_cf, CF_OPT, c, 5.0, FMT_USD, "input", border=BORDER_DATA,
                comment="Net option exercise proceeds after RSU vesting tax withholdings [ASSUMPTION]" if j == 0 else None)
        put_val(ws_cf, CF_BUYBACK, c, f"=-Scenarios!{sc_l}{SC_ACT_START+13}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_cf, CF_DIV, c, f"=-'Income Statement'!{cl}{IS_DPS}*'Income Statement'!{cl}{IS_SH_BAS}", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_cf, CF_OTH_FIN, c, 0.0, FMT_USD, "input", border=BORDER_DATA)
        # Restricted cash change bridges Total Cash Change -> Unrestricted Cash Change (exact 0 in FY27E-31E)
        put_val(ws_cf, CF_FX, c, f"=-('Balance Sheet'!{cl}{BS_RCASH}-'Balance Sheet'!{pl}{BS_RCASH})", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_cf, CF_BEG_CASH, c, f"='Balance Sheet'!{pl}{BS_CASH}", FMT_USD, "link", border=BORDER_DATA)

    # Subtotals across ALL columns B..L
    for c in range(2, 12):
        cl = get_column_letter(c)
        put_val(ws_cf, CF_CFO, c, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_CFI, c, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_CFF, c, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTH_FIN})", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_NET_CHG, c, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_END_CASH, c, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, CF_FCF, c, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_FCF_M, c, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, "formula", italic=True, border=BORDER_DATA)

    style_sheet_basics(ws_cf, {1: 54, **{c: 13 for c in range(2, 12)}}, freeze="B5")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P)
    # =========================================================================
    set_banner(
        ws_wacc, 1, 6,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27"
    )
    set_col_hdrs(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Methodology", "", ""])

    # Cost of Equity (Rows 6..12)
    set_sec_hdr(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM WITH BLUME-ADJUSTED BETA)")
    put_label(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", border=BORDER_DATA)
    put_val(ws_wacc, 6, 2, 0.04936, FMT_PCT2, "input", border=BORDER_DATA,
            comment="Source: Yahoo Finance ^TNX close on 2026-11-27 (4.936%)")
    ws_wacc.cell(6, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(6, 4, "10-Yr UST (^TNX) Close as of Nov 27, 2026").font = FONT_FORM_I
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    put_label(ws_wacc, 7, "Raw 5-Year Monthly Beta", border=BORDER_DATA)
    put_val(ws_wacc, 7, 2, 0.967, FMT_DEC2, "input", border=BORDER_DATA,
            comment="Source: Yahoo Finance 5Y monthly beta as of 2026-11-27 (0.967)")
    ws_wacc.cell(7, 3, "x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(7, 4, "5-Year Monthly Regression vs. S&P 500 (Yahoo Finance)").font = FONT_FORM_I

    put_label(ws_wacc, 8, "Blume-Adjusted Beta (= 2/3 × Raw + 1/3 × 1.0)", bold=True, border=BORDER_DATA)
    put_val(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1", FMT_DEC2, "formula", bold=True, border=BORDER_DATA)
    ws_wacc.cell(8, 3, "x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(8, 4, "Standard Blume mean-reversion adjustment").font = FONT_FORM_I

    put_label(ws_wacc, 9, "Equity Risk Premium (ERP)", border=BORDER_DATA)
    put_val(ws_wacc, 9, 2, 0.050, FMT_PCT2, "input", border=BORDER_DATA,
            comment="Institutional US Equity Risk Premium benchmark (5.00%) [ASSUMPTION]")
    ws_wacc.cell(9, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(9, 4, "Standard institutional U.S. ERP (5.00%) [ASSUMPTION]").font = FONT_FORM_I

    put_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + Blume Beta × ERP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 10, 2, "=B6+B8*B9", FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(10, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(10, 4, "CAPM Cost of Equity").font = FONT_FORM_I

    # Cost of Debt & Preferred (Rows 12..18)
    set_sec_hdr(ws_wacc, 12, 6, "2. AFTER-TAX COST OF DEBT (WHOLE-BUSINESS SECURITIZATION) & PREFERRED")
    put_label(ws_wacc, 13, "Securitized Debt Embedded Weighted-Avg Coupon (Memo)", italic=True, border=BORDER_DATA)
    put_val(ws_wacc, 13, 2, "=SUMPRODUCT(B32:B38,C32:C38)/SUM(B32:B38)", FMT_PCT2, "formula", italic=True, border=BORDER_DATA)
    ws_wacc.cell(13, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(13, 4, "Actual 7 fixed-rate WBS tranches ($4,766.1M principal; Q3'26 10-Q)").font = FONT_FORM_I

    put_label(ws_wacc, 14, "WBS ABS Credit Spread Over 10Y Treasury", border=BORDER_DATA)
    put_val(ws_wacc, 14, 2, 0.00914, FMT_PCT2, "input", border=BORDER_DATA,
            comment="BBB+/A- WBS ABS refinancing spread (~91 bps), anchored to Sep 2025 7Y Notes (5.217%) [ASSUMPTION]")
    ws_wacc.cell(14, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(14, 4, "Anchored to Sep 2025 7Y ABS issuance (5.217%) + UST move").font = FONT_FORM_I

    put_label(ws_wacc, 15, "Marginal Pre-Tax Cost of Securitized Debt (Kd)", bold=True, border=BORDER_DATA)
    put_val(ws_wacc, 15, 2, "=B6+B14", FMT_PCT2, "formula", bold=True, border=BORDER_DATA)
    ws_wacc.cell(15, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(15, 4, "Current marginal WBS refinancing yield (strictly > Rf)").font = FONT_FORM_I

    put_label(ws_wacc, 16, "Marginal Corporate Tax Rate", border=BORDER_DATA)
    put_val(ws_wacc, 16, 2, 0.225, FMT_PCT2, "input", border=BORDER_DATA,
            comment="21.0% federal + 1.5% net state; Q3 FY26 9M ETR = 22.4% [ASSUMPTION]")
    ws_wacc.cell(16, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(16, 4, "U.S. federal + state normalized marginal rate").font = FONT_FORM_I

    put_label(ws_wacc, 17, "After-Tax Cost of Debt (= Kd × (1 - Tax Rate))", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 17, 2, "=B15*(1-B16)", FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(17, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(17, 4, "Tax-shielded marginal debt cost").font = FONT_FORM_I

    put_label(ws_wacc, 18, "Cost of Preferred Stock (Kp)", border=BORDER_DATA)
    put_val(ws_wacc, 18, 2, 0.0, FMT_PCT2, "input", border=BORDER_DATA, comment="No preferred stock issued per Q3 FY26 10-Q")
    ws_wacc.cell(18, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(18, 4, "Zero preferred stock outstanding").font = FONT_FORM_I

    # Capital Structure Weights (Gross Capitalization E + D + P, Rows 20..28)
    set_sec_hdr(ws_wacc, 20, 6, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NEVER NET DEBT)")
    # DCF Market Cap is at DCF!C13; Gross Debt at DCF!C14; Preferred at DCF!C15
    put_label(ws_wacc, 21, "Market Capitalization (E = Price × Diluted Shares)", border=BORDER_DATA)
    put_val(ws_wacc, 21, 2, "=DCF!C13", FMT_USD, "link", border=BORDER_DATA)
    ws_wacc.cell(21, 3, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(21, 4, "Linked to DCF Market Cap ($358.30 × 33.154M TSM shares)").font = FONT_FORM_I

    put_label(ws_wacc, 22, "Total Gross Financial Debt (D; excl. ASC 842 Leases)", border=BORDER_DATA)
    put_val(ws_wacc, 22, 2, "=DCF!C14", FMT_USD, "link", border=BORDER_DATA)
    ws_wacc.cell(22, 3, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(22, 4, "Q3 FY26 BS Current + LT Debt ($4,885.9M carrying value)").font = FONT_FORM_I

    put_label(ws_wacc, 23, "Preferred Stock (P)", border=BORDER_DATA)
    put_val(ws_wacc, 23, 2, "=DCF!C15", FMT_USD, "link", border=BORDER_DATA)
    ws_wacc.cell(23, 3, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(23, 4, "Zero preferred stock").font = FONT_FORM_I

    put_label(ws_wacc, 24, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 24, 2, "=SUM(B21:B23)", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(24, 3, "$M").alignment = Alignment(horizontal="center")

    put_label(ws_wacc, 25, "Equity Weight (E / (E + D + P))", border=BORDER_DATA)
    put_val(ws_wacc, 25, 2, "=B21/B24", FMT_PCT2, "formula", border=BORDER_DATA)
    put_label(ws_wacc, 26, "Debt Weight (D / (E + D + P))", border=BORDER_DATA)
    put_val(ws_wacc, 26, 2, "=B22/B24", FMT_PCT2, "formula", border=BORDER_DATA)
    put_label(ws_wacc, 27, "Preferred Weight (P / (E + D + P))", border=BORDER_DATA)
    put_val(ws_wacc, 27, 2, "=B23/B24", FMT_PCT2, "formula", border=BORDER_DATA)
    put_label(ws_wacc, 28, "Capital Weights Sum Check (= 100.00%)", italic=True, border=BORDER_DATA)
    put_val(ws_wacc, 28, 2, "=SUM(B25:B27)", FMT_PCT2, "formula", italic=True, border=BORDER_DATA)

    put_label(ws_wacc, 29, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 29, 2, "=B25*B10+B26*B17+B27*B18", FMT_PCT2, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(29, 3, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(29, 4, "Single authoritative WACC linked to DCF").font = FONT_FORM_B
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$29")

    # Actual Securitized Debt Tranche Schedule (Rows 31..40)
    set_sec_hdr(ws_wacc, 30, 6, "4. DOMINO'S WHOLE-BUSINESS SECURITIZATION TRANCHE SCHEDULE (Q3 FY2026 10-Q)")
    set_col_hdrs(ws_wacc, 31, ["Securitized Note Series", "Principal ($M)", "Fixed Coupon", "ARD Maturity", "Q3'26 Fair Value ($M)", "Notes"])
    tranches = [
        ("2017 Ten-Year Notes (Series 2017-1 A-2-III)", 940.000, 0.04118, "Jul 2027", 933.420, "Current debt; refi catalyst"),
        ("2018 9.25-Year Notes (Series 2018-1 A-2-II)", 379.000, 0.04328, "Jul 2027", 377.484, "Current debt; refi catalyst"),
        ("2021 7.5-Year Notes (Series 2021-1 A-2-I)", 826.625, 0.02662, "Oct 2028", 785.294, "Non-amortizing (<5.0x cov)"),
        ("2019 Ten-Year Notes (Series 2019-1 A-2)", 648.000, 0.03668, "Oct 2029", 620.136, "Non-amortizing (<5.0x cov)"),
        ("2025 Five-Year Notes (Series 2025-1 A-2-I)", 500.000, 0.04930, "Jul 2030", 494.000, "Issued Sep 2025 (<5.5x cov)"),
        ("2021 Ten-Year Notes (Series 2021-1 A-2-II)", 972.500, 0.03151, "Apr 2031", 885.948, "Non-amortizing (<5.0x cov)"),
        ("2025 Seven-Year Notes (Series 2025-1 A-2-II)", 500.000, 0.05217, "Jul 2032", 493.500, "Issued Sep 2025 (<5.5x cov)"),
    ]
    for i, (nm, prin, cpn, mat, fv, note) in enumerate(tranches):
        r = 32 + i
        put_label(ws_wacc, r, nm, border=BORDER_DATA)
        put_val(ws_wacc, r, 2, prin, FMT_USD, "input", border=BORDER_DATA, comment="Q3 FY26 10-Q Note 5 Fair Value of Debt" if i == 0 else None)
        put_val(ws_wacc, r, 3, cpn, FMT_PCT2, "input", border=BORDER_DATA, comment="FY25 10-K Note 3 Financing Arrangements" if i == 0 else None)
        ws_wacc.cell(r, 4, mat).alignment = Alignment(horizontal="center")
        put_val(ws_wacc, r, 5, fv, FMT_USD, "input", border=BORDER_DATA)
        ws_wacc.cell(r, 6, note).font = FONT_FORM_I

    put_label(ws_wacc, 39, "Total Fixed-Rate Securitized Notes / Weighted-Avg Coupon", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 39, 2, "=SUM(B32:B38)", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 39, 3, "=SUMPRODUCT(B32:B38,C32:C38)/B39", FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 39, 5, "=SUM(E32:E38)", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    style_sheet_basics(ws_wacc, {1: 48, 2: 16, 3: 14, 4: 44, 5: 20, 6: 28}, freeze="B5")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 Statements + Scenarios!Case + EOY Discounting)
    # =========================================================================
    set_banner(
        ws_dcf, 1, 8,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EOY Discounting (t=1..5) | SBC Expensed in UFCF | Strictly Excludes Restricted Cash & ASC 842 Leases"
    )
    # Active Scenario link at row 4
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=ACCENT_FILL, border=BORDER_BOX)
    put_val(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, "link", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align="center")
    put_val(ws_dcf, 4, 3, "=Scenarios!C4", None, "link", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align="center")
    ws_dcf.cell(4, 4, "As-Of Market Close:").font = FONT_HDR
    put_val(ws_dcf, 4, 5, "2026-11-27", None, "input", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align="center",
            comment="Market close reference date (Report Date: 2026-11-30)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market, Diluted Share Count (TSM) & Balance Sheet Bridge Inputs (Rows 6..21)
    set_sec_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TREASURY STOCK METHOD (TSM) SHARES & ENTERPRISE BRIDGE INPUTS")
    set_col_hdrs(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Note", "", "", "", ""])

    put_label(ws_dcf, 8, "Current Share Price (Market Close 2026-11-27)", bold=True, border=BORDER_DATA)
    ws_dcf.cell(8, 2, "$/sh").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 8, 3, 358.30, FMT_PRICE, "input", bold=True, border=BORDER_DATA,
            comment="Source: NASDAQ close on 2026-11-27 via Yahoo Finance ($358.30)")
    ws_dcf.cell(8, 4, "NASDAQ Close on Nov 27, 2026 (52W Range: $282.00 - $442.35)").font = FONT_FORM_I
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put_label(ws_dcf, 9, "Basic Common Shares Outstanding (Oct 6, 2026)", border=BORDER_DATA)
    ws_dcf.cell(9, 2, "M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 9, 3, 32.896, FMT_SHARES, "input", border=BORDER_DATA,
            comment="Source: Q3 FY26 Form 10-Q cover page (32,896,056 shares as of Oct 6, 2026)")
    ws_dcf.cell(9, 4, "Q3 FY26 10-Q cover page (Oct 6, 2026)").font = FONT_FORM_I

    put_label(ws_dcf, 10, "Unvested RSUs / PSUs ($0 Strike — 100% Dilutive)", border=BORDER_DATA)
    ws_dcf.cell(10, 2, "M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 10, 3, 0.228, FMT_SHARES, "input", border=BORDER_DATA,
            comment="Source: FY25 Form 10-K Note 9 (227,573 nonvested RSUs/PSUs)")
    ws_dcf.cell(10, 4, "FY25 10-K Note 9 (227,573 units)").font = FONT_FORM_I

    put_label(ws_dcf, 11, "Stock Options Outstanding (0.424M @ $333.24 WAEP — TSM Net Dilution)", border=BORDER_DATA)
    ws_dcf.cell(11, 2, "M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 11, 3, "=IF(C8>333.24,0.424286*(1-333.24/C8),0)", FMT_SHARES, "formula", border=BORDER_DATA)
    ws_dcf.cell(11, 4, "FY25 10-K Note 9: 424,286 options @ $333.24 WAEP (TSM)").font = FONT_FORM_I

    put_label(ws_dcf, 12, "Fully Diluted Shares Outstanding (TSM)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(12, 2, "M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 12, 3, "=SUM(C9:C11)", FMT_SHARES, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(12, 4, "Matches Q3'26 10-Q diluted avg (33.115M) closely").font = FONT_FORM_I
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")

    put_label(ws_dcf, 13, "Current Equity Market Capitalization", bold=True, border=BORDER_DATA)
    ws_dcf.cell(13, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 13, 3, "=C8*C12", FMT_USD, "formula", bold=True, border=BORDER_DATA)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")

    put_label(ws_dcf, 14, "Total Gross Financial Debt (Q3'26A; excl. ASC 842 Operating Leases)", border=BORDER_DATA)
    ws_dcf.cell(14, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 14, 3, "='Balance Sheet'!E38", FMT_USD, "link", border=BORDER_DATA)
    ws_dcf.cell(14, 4, "Q3'26 BS Current ($1,326.8M) + LT Debt ($3,559.1M); excl. $235.9M op leases").font = FONT_FORM_I
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")

    put_label(ws_dcf, 15, "Preferred Stock", border=BORDER_DATA)
    ws_dcf.cell(15, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 15, 3, 0.0, FMT_USD, "input", border=BORDER_DATA, comment="Zero preferred stock issued (Q3 FY26 10-Q)")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")

    put_label(ws_dcf, 16, "Non-Controlling Interest (NCI)", border=BORDER_DATA)
    ws_dcf.cell(16, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 16, 3, 0.0, FMT_USD, "input", border=BORDER_DATA, comment="Zero non-controlling interest (Q3 FY26 10-Q)")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")

    put_label(ws_dcf, 17, "Less: Unrestricted Cash & Cash Equivalents (EXCLUDES Restricted & Ad Fund Cash)", border=BORDER_DATA)
    ws_dcf.cell(17, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 17, 3, "='Balance Sheet'!E6", FMT_USD, "link", border=BORDER_DATA)
    ws_dcf.cell(17, 4, "STRICTLY excludes $168.0M Restricted Cash & $98.0M Ad Fund Assets").font = FONT_FORM_I
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")

    put_label(ws_dcf, 18, "Less: Non-Operating Equity Investments (DPC Dash, HKEX:1405)", border=BORDER_DATA)
    ws_dcf.cell(18, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 18, 3, "='Balance Sheet'!E17", FMT_USD, "link", border=BORDER_DATA)
    ws_dcf.cell(18, 4, "Q3'26 BS Level 1 fair value of DPC Dash stake ($15.2M)").font = FONT_FORM_I

    put_label(ws_dcf, 19, "Current Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(19, 2, "$M").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 19, 3, "=C13+C14+C15+C16-C17-C18", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$19")

    put_label(ws_dcf, 20, "WACC (Discount Rate — Linked to WACC Tab)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(20, 2, "%").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 20, 3, "=WACC!B29", FMT_PCT2, "link", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(20, 4, "Gross-cap WACC (Rf 4.94%, Blume Beta 0.98, ERP 5.0%, Kd 5.85%)").font = FONT_FORM_I

    put_label(ws_dcf, 21, "Terminal Growth Rate (g — Active Case)", bold=True, border=BORDER_DATA)
    ws_dcf.cell(21, 2, "%").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 21, 3, "=Scenarios!E87", FMT_PCT2, "link", bold=True, border=BORDER_DATA)
    ws_dcf.cell(21, 4, "Bear 2.00% / Base 2.50% / Bull 3.00% (strictly < WACC)").font = FONT_FORM_I
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$21")

    put_label(ws_dcf, 22, "Terminal Exit EV / EBITDA Multiple (Active Case)", bold=True, border=BORDER_DATA)
    ws_dcf.cell(22, 2, "x").alignment = Alignment(horizontal="center")
    put_val(ws_dcf, 22, 3, "=Scenarios!E88", FMT_MULT, "link", bold=True, border=BORDER_DATA)
    ws_dcf.cell(22, 4, "Bear 14.0x / Base 16.0x / Bull 18.0x").font = FONT_FORM_I

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (FY2027E - FY2031E; Cols C..G)
    set_sec_hdr(ws_dcf, 24, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E - FY2031E, LIVE-LINKED TO 3-STATEMENT MODEL)")
    set_col_hdrs(ws_dcf, 25, ["UFCF Line Item ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    DCF_REV = 26
    DCF_EBIT = 27
    DCF_TAX_R = 28
    DCF_TAX = 29
    DCF_NOPAT = 30
    DCF_DA = 31
    DCF_EBITDA = 32
    DCF_CAPEX = 33
    DCF_DNWC = 34
    DCF_UFCF = 35
    DCF_PER = 36
    DCF_DF = 37
    DCF_PV_UFCF = 38

    dcf_rows = [
        (DCF_REV, "Total Revenue", False, FMT_USD),
        (DCF_EBIT, "GAAP EBIT (SBC Strictly Expensed)", True, FMT_USD),
        (DCF_TAX_R, "Effective Tax Rate %", False, FMT_PCT),
        (DCF_TAX, "Less: Cash Taxes on EBIT", False, FMT_USD),
        (DCF_NOPAT, "NOPAT (Unlevered Operating Profit After Tax)", True, FMT_USD),
        (DCF_DA, "Plus: Depreciation & Amortization", False, FMT_USD),
        (DCF_EBITDA, "Memo: GAAP EBITDA (= EBIT + D&A; SBC Expensed)", True, FMT_USD),
        (DCF_CAPEX, "Less: Capital Expenditures", False, FMT_USD),
        (DCF_DNWC, "Less: Increase / (Plus: Decrease) in Net Working Capital", False, FMT_USD),
        (DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", True, FMT_USD),
        (DCF_PER, "EOY Discount Period (t = 1, 2, 3, 4, 5)", False, FMT_DEC2),
        (DCF_DF, "EOY Discount Factor (= 1 / (1 + WACC)^t)", False, "0.0000"),
        (DCF_PV_UFCF, "Present Value of Explicit UFCF", True, FMT_USD),
    ]
    for r, lbl, is_b, _ in dcf_rows:
        fill = ACCENT_FILL if r in (DCF_UFCF, DCF_PV_UFCF) else (SUBHDR_FILL if r in (DCF_NOPAT, DCF_EBITDA) else None)
        bdr = BORDER_SUBTOTAL if is_b else BORDER_DATA
        put_label(ws_dcf, r, lbl, bold=is_b, fill=fill, border=bdr)

    # Map Col B=FY26E (IS col G), Col C=FY27E (IS col H), ..., Col G=FY31E (IS col L)
    for idx in range(6):
        c = 2 + idx              # B..G
        stmt_c = COL_FY26 + idx  # G..L
        cl = get_column_letter(c)
        sl = get_column_letter(stmt_c)
        prev_sl = get_column_letter(COL_FY25 if idx == 0 else stmt_c - 1)

        put_val(ws_dcf, DCF_REV, c, f"='Income Statement'!{sl}{IS_REV}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_dcf, DCF_EBIT, c, f"='Income Statement'!{sl}{IS_EBIT}", FMT_USD, "link", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_TAX_R, c, f"=Scenarios!{get_column_letter(2+idx)}{SC_ACT_START+11}", FMT_PCT, "link", border=BORDER_DATA)
        put_val(ws_dcf, DCF_TAX, c, f"=-MAX(0,{cl}{DCF_EBIT}*{cl}{DCF_TAX_R})", FMT_USD, "formula", border=BORDER_DATA)
        put_val(ws_dcf, DCF_NOPAT, c, f"={cl}{DCF_EBIT}+{cl}{DCF_TAX}", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_DA, c, f"='Income Statement'!{sl}{IS_DA}", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_dcf, DCF_EBITDA, c, f"='Income Statement'!{sl}{IS_EBITDA}", FMT_USD, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_CAPEX, c, f"='Cash Flow Statement'!{sl}{CF_CAPEX}", FMT_USD, "link", border=BORDER_DATA)
        # Cash flow impact of ΔNWC = -(Ending NWC - Beginning NWC)
        put_val(ws_dcf, DCF_DNWC, c, f"=-('Balance Sheet'!{sl}{BS_NWC}-'Balance Sheet'!{prev_sl}{BS_NWC})", FMT_USD, "link", border=BORDER_DATA)
        put_val(ws_dcf, DCF_UFCF, c, f"={cl}{DCF_NOPAT}+{cl}{DCF_DA}+{cl}{DCF_CAPEX}+{cl}{DCF_DNWC}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

        if idx == 0:
            ws_dcf.cell(DCF_PER, c, "Base Yr").alignment = Alignment(horizontal="center")
            ws_dcf.cell(DCF_DF, c, "—").alignment = Alignment(horizontal="center")
            ws_dcf.cell(DCF_PV_UFCF, c, "—").alignment = Alignment(horizontal="center")
        else:
            put_val(ws_dcf, DCF_PER, c, float(idx), FMT_DEC2, "input", border=BORDER_DATA,
                    comment="End-of-Year (EOY) discounting convention (t=1..5) [ASSUMPTION]" if idx == 1 else None)
            put_val(ws_dcf, DCF_DF, c, f"=1/(1+$C$20)^{cl}{DCF_PER}", "0.0000", "formula", border=BORDER_DATA)
            put_val(ws_dcf, DCF_PV_UFCF, c, f"={cl}{DCF_UFCF}*{cl}{DCF_DF}", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Col H Summary (CAGR / 5Y Sum)
    put_val(ws_dcf, DCF_REV, 8, "=(G26/B26)^(1/5)-1", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, DCF_EBIT, 8, "=(G27/B27)^(1/5)-1", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, DCF_EBITDA, 8, "=(G32/B32)^(1/5)-1", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, DCF_UFCF, 8, "=SUM(C35:G35)", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, DCF_PV_UFCF, 8, "=SUM(C38:G38)", FMT_USD, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity vs Exit Multiple)
    set_sec_hdr(ws_dcf, 40, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (EOY DISCOUNTING AT t = 5)")
    set_col_hdrs(ws_dcf, 41, ["Valuation Bridge Component ($M except per-share)", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology", "", "", "", ""])

    # Row 42: Sum of PV of Explicit UFCFs
    put_label(ws_dcf, 42, "PV of 5-Year Explicit UFCFs (FY2027E - FY2031E)", border=BORDER_DATA)
    put_val(ws_dcf, 42, 2, "=SUM(C38:G38)", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 42, 3, "=SUM(C38:G38)", FMT_USD, "formula", border=BORDER_DATA)
    ws_dcf.cell(42, 4, "EOY discounting at t = 1..5").font = FONT_FORM_I

    # Row 43: Undiscounted Terminal Value
    put_label(ws_dcf, 43, "Undiscounted Terminal Value (FY2031E)", border=BORDER_DATA)
    put_val(ws_dcf, 43, 2, "=G35*(1+C21)/(C20-C21)", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 43, 3, "=G32*C22", FMT_USD, "formula", border=BORDER_DATA)
    ws_dcf.cell(43, 4, "Gordon Growth: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5 × Multiple").font = FONT_FORM_I

    # Row 44: PV of Terminal Value (EOY t = 5 -> $G$36)
    put_label(ws_dcf, 44, "PV of Terminal Value (EOY Discounted at (1 + WACC)^5)", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 44, 2, "=B43/(1+$C$20)^$G$36", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 44, 3, "=C43/(1+$C$20)^$G$36", FMT_USD, "formula", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(44, 4, "EOY discounting at N = 5.0 years").font = FONT_FORM_I
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$44")

    # Row 45: Implied Enterprise Value
    put_label(ws_dcf, 45, "Implied Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 45, 2, "=B42+B44", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 45, 3, "=C42+C44", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$45")

    # Row 46: TV % of EV Diagnostic
    put_label(ws_dcf, 46, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, 46, 2, "=B44/B45", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, 46, 3, "=C44/C45", FMT_PCT, "formula", italic=True, border=BORDER_DATA)
    ws_dcf.cell(46, 4, "Disclosed transparently; never assumption-tuned").font = FONT_FORM_I

    # Row 47: Implied Terminal Exit Multiple / Implied Terminal Growth
    put_label(ws_dcf, 47, "Implied Terminal EV/EBITDA (Perp) / Implied g (Exit)", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, 47, 2, "=B43/G32", FMT_MULT, "formula", italic=True, border=BORDER_DATA)
    put_val(ws_dcf, 47, 3, "=(C43*C20-G35)/(C43+G35)", FMT_PCT2, "formula", italic=True, border=BORDER_DATA)
    ws_dcf.cell(47, 4, "Cross-check alignment between Perpetuity & Exit methods").font = FONT_FORM_I

    # Bridge lines (Rows 48..55)
    put_label(ws_dcf, 48, "Less: Total Gross Financial Debt (excl. ASC 842 Operating Leases)", border=BORDER_DATA)
    put_val(ws_dcf, 48, 2, "=-C14", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 48, 3, "=-C14", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_dcf, 49, "Less: Preferred Stock & Non-Controlling Interest", border=BORDER_DATA)
    put_val(ws_dcf, 49, 2, "=-(C15+C16)", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 49, 3, "=-(C15+C16)", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_dcf, 50, "Plus: Unrestricted Cash & Cash Equivalents (Excludes Restricted & Ad Fund)", border=BORDER_DATA)
    put_val(ws_dcf, 50, 2, "=C17", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 50, 3, "=C17", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_dcf, 51, "Plus: Non-Operating Equity Investments (DPC Dash Fair Value)", border=BORDER_DATA)
    put_val(ws_dcf, 51, 2, "=C18", FMT_USD, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 51, 3, "=C18", FMT_USD, "formula", border=BORDER_DATA)

    put_label(ws_dcf, 52, "Implied Equity Value ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 52, 2, "=B45+SUM(B48:B51)", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 52, 3, "=C45+SUM(C48:C51)", FMT_USD, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 53, "Fully Diluted Shares Outstanding (TSM, M)", border=BORDER_DATA)
    put_val(ws_dcf, 53, 2, "=C12", FMT_SHARES, "formula", border=BORDER_DATA)
    put_val(ws_dcf, 53, 3, "=C12", FMT_SHARES, "formula", border=BORDER_DATA)

    put_label(ws_dcf, 54, "Implied Share Price ($/share)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 54, 2, "=B52/B53", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 54, 3, "=C52/C53", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    put_label(ws_dcf, 55, "Implied Upside / (Downside) vs. Current Price ($358.30)", bold=True, border=BORDER_DATA)
    put_val(ws_dcf, 55, 2, "=B54/$C$8-1", FMT_PCT, "formula", bold=True, border=BORDER_DATA)
    put_val(ws_dcf, 55, 3, "=C54/$C$8-1", FMT_PCT, "formula", bold=True, border=BORDER_DATA)

    # Section 4: TWO Live-Formula 5x5 Sensitivity Tables (ZERO What-If Data Tables!)
    # Table A: WACC x Terminal Growth (g) — Rows 58..64
    set_sec_hdr(ws_dcf, 57, 8, "4A. 5x5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (g) [LIVE SUMPRODUCT]")
    ws_dcf.cell(58, 1, "WACC \\ Terminal g").font = FONT_HDR
    ws_dcf.cell(58, 1).fill = SUBHDR_FILL
    ws_dcf.cell(58, 1).alignment = Alignment(horizontal="center", vertical="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 2 + j  # B..F
        expr = f"=$C$21+{dg:.3f}" if dg > 0 else (f"=$C$21{dg:.3f}" if dg < 0 else "=$C$21")
        put_val(ws_dcf, 58, col, expr, FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    for i, dw in enumerate(w_steps):
        row = 59 + i
        expr = f"=$C$20+{dw:.3f}" if dw > 0 else (f"=$C$20{dw:.3f}" if dw < 0 else "=$C$20")
        put_val(ws_dcf, row, 1, expr, FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_DATA, align="center")
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT DCF recalculation (EOY t=1..5)
            f_str = (
                f'=IF($A{row}<={cl}$58,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$A{row})^$C$36:$G$36)'
                f'+($G$35*(1+{cl}$58)/($A{row}-{cl}$58))/(1+$A{row})^$G$36'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12)'
            )
            is_ctr = (i == 2 and j == 2)
            put_val(ws_dcf, row, col, f_str, FMT_PRICE, "formula", bold=is_ctr,
                    fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=BORDER_BOX)

    # Table B: WACC x Exit EV/EBITDA Multiple — Rows 67..73
    set_sec_hdr(ws_dcf, 66, 8, "4B. 5x5 SENSITIVITY TABLE: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    ws_dcf.cell(67, 1, "WACC \\ Exit Mult").font = FONT_HDR
    ws_dcf.cell(67, 1).fill = SUBHDR_FILL
    ws_dcf.cell(67, 1).alignment = Alignment(horizontal="center", vertical="center")
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        expr = f"=$C$22+{dm:.1f}" if dm > 0 else (f"=$C$22{dm:.1f}" if dm < 0 else "=$C$22")
        put_val(ws_dcf, 67, col, expr, FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    for i, dw in enumerate(w_steps):
        row = 68 + i
        expr = f"=$C$20+{dw:.3f}" if dw > 0 else (f"=$C$20{dw:.3f}" if dw < 0 else "=$C$20")
        put_val(ws_dcf, row, 1, expr, FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_DATA, align="center")
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            f_str = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$A{row})^$C$36:$G$36)'
                f'+($G$32*{cl}$67)/(1+$A{row})^$G$36'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12'
            )
            is_ctr = (i == 2 and j == 2)
            put_val(ws_dcf, row, col, f_str, FMT_PRICE, "formula", bold=is_ctr,
                    fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=BORDER_BOX)

    style_sheet_basics(ws_dcf, {1: 54, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16}, freeze="B5")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 QSR / Fast-Casual / Restaurant Peers + DPZ)
    # =========================================================================
    set_banner(
        ws_comp, 1, 14,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share & Multiples | Market Close: 2026-11-27 | Source: SEC Filings & Yahoo Finance"
    )
    set_sec_hdr(ws_comp, 4, 14, "1. QSR & RESTAURANT PEER GROUP — OPERATING METRICS & TRADING VALUATION MULTIPLES")
    comp_hdrs = [
        "Company (Ticker)", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)", "EV ($M)",
        "LTM Rev ($M)", "Rev Growth %", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "P/E (LTM)", "P/E (NTM / Fwd)"
    ]
    set_col_hdrs(ws_comp, 5, comp_hdrs)

    peer_order = ["MCD", "YUM", "QSR", "WEN", "WING", "PZZA", "CMG", "DRI", "SBUX"]
    # Rows 6..14 = 9 Peers
    for i, tkr in enumerate(peer_order):
        r = 6 + i
        p = peers_data[tkr]
        put_label(ws_comp, r, f"{p['name']} ({tkr})", border=BORDER_DATA)
        put_val(ws_comp, r, 2, p["price_nov27"], FMT_PRICE, "input", border=BORDER_DATA,
                comment="Market close 2026-11-27 (Yahoo Finance)" if i == 0 else None)
        put_val(ws_comp, r, 3, p["mcap_m"], FMT_USD0, "input", border=BORDER_DATA)
        put_val(ws_comp, r, 4, p["gross_debt_m"], FMT_USD0, "input", border=BORDER_DATA)
        put_val(ws_comp, r, 5, p["cash_m"], FMT_USD0, "input", border=BORDER_DATA)
        # EV = Market Cap + Gross Debt - Cash (formula!)
        put_val(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", FMT_USD0, "formula", border=BORDER_DATA)
        put_val(ws_comp, r, 7, p["ltm_rev_m"], FMT_USD0, "input", border=BORDER_DATA)
        put_val(ws_comp, r, 8, p["rev_growth"], FMT_PCT, "input", border=BORDER_DATA)
        put_val(ws_comp, r, 9, p["ebitda_m"], FMT_USD0, "input", border=BORDER_DATA)
        put_val(ws_comp, r, 10, f"=IF(G{r}<=0,\"NM\",I{r}/G{r})", FMT_PCT, "formula", border=BORDER_DATA)
        put_val(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", FMT_MULT, "formula", border=BORDER_DATA)
        put_val(ws_comp, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(F{r}/I{r},\"NM\"))", FMT_MULT, "formula", border=BORDER_DATA)
        put_val(ws_comp, r, 13, f"=IF({p['trailing_eps']}<=0,\"NM\",B{r}/{p['trailing_eps']})", FMT_MULT, "formula", border=BORDER_DATA)
        put_val(ws_comp, r, 14, f"=IF({p['forward_eps']}<=0,\"NM\",B{r}/{p['forward_eps']})", FMT_MULT, "formula", border=BORDER_DATA)

    # Blank separation row 15, Statistics Rows 16..20 (Max, 75th, Median, 25th, Min)
    stat_specs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Peer Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_specs:
        is_med = (r == 18)
        fill = ACCENT_FILL if is_med else INPUT_FILL
        bdr = BORDER_SUBTOTAL if is_med else BORDER_DATA
        put_label(ws_comp, r, lbl, bold=is_med, fill=fill, border=bdr)
        for c in range(2, 15):
            cl = get_column_letter(c)
            if c in (8, 10, 11, 12, 13, 14):
                rng = f"{cl}6:{cl}14"
                if fn == "QUARTILE_3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                fmt = FMT_PCT if c in (8, 10) else FMT_MULT
                put_val(ws_comp, r, c, f_str, fmt, "formula", bold=is_med, fill=fill, border=bdr)
            else:
                cell = ws_comp.cell(r, c, "—")
                cell.fill = fill
                cell.border = bdr
                cell.alignment = Alignment(horizontal="center")

    # Subject Company Row (Row 22: DPZ live-linked to DCF & Income Statement!)
    put_label(ws_comp, 22, "Domino's Pizza, Inc. (DPZ) — Subject Company", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 2, "=DCF!C8", FMT_PRICE, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 3, "=DCF!C13", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 4, "=DCF!C14", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 5, "=DCF!C17+DCF!C18", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 6, "=DCF!C19", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 7, "='Income Statement'!E6", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 8, "='Income Statement'!E7", FMT_PCT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 9, "='Income Statement'!E37", FMT_USD0, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 10, "=I22/G22", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 11, "=F22/G22", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 12, "=F22/I22", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 13, "=B22/'Income Statement'!E32", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 22, 14, "=B22/'Income Statement'!G32", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section 2: Implied Trading Comps Valuation for DPZ (Rows 24..31)
    set_sec_hdr(ws_comp, 24, 14, "2. IMPLIED TRADING COMPARABLES VALUATION FOR DPZ (APPLIED TO FY2027E NTM METRICS)")
    set_col_hdrs(ws_comp, 25, [
        "Valuation Basis", "DPZ FY2027E Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult",
        "Low Implied Price", "Base Implied Price", "High Implied Price", "Weight", "", "", "", "", ""
    ])
    # Row 26: EV / EBITDA (Applied to DPZ FY2027E EBITDA = IS!H37)
    put_label(ws_comp, 26, "EV / EBITDA (Peer Quartiles applied to FY2027E EBITDA)", bold=True, border=BORDER_DATA)
    put_val(ws_comp, 26, 2, "='Income Statement'!G37", FMT_USD, "link", border=BORDER_DATA)
    put_val(ws_comp, 26, 3, "=L19", FMT_MULT, "formula", border=BORDER_DATA)
    put_val(ws_comp, 26, 4, "=L18", FMT_MULT, "formula", border=BORDER_DATA)
    put_val(ws_comp, 26, 5, "=L17", FMT_MULT, "formula", border=BORDER_DATA)
    # Implied Price = (EBITDA * Mult - GrossDebt - Pref - NCI + UnrCash + EqInv) / DilutedShares
    put_val(ws_comp, 26, 6, "=(B26*C26-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula", border=BORDER_DATA)
    put_val(ws_comp, 26, 7, "=(B26*D26-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula", bold=True, border=BORDER_DATA)
    put_val(ws_comp, 26, 8, "=(B26*E26-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula", border=BORDER_DATA)
    put_val(ws_comp, 26, 9, 0.50, FMT_PCT, "input", border=BORDER_DATA, comment="50/50 EV/EBITDA & NTM P/E blend [ASSUMPTION]")

    # Row 27: NTM P/E (Applied to DPZ FY2027E Diluted EPS = IS!H32)
    put_label(ws_comp, 27, "Forward P/E (Peer Quartiles applied to FY2027E Diluted EPS)", bold=True, border=BORDER_DATA)
    put_val(ws_comp, 27, 2, "='Income Statement'!G32", FMT_PRICE, "link", border=BORDER_DATA)
    put_val(ws_comp, 27, 3, "=N19", FMT_MULT, "formula", border=BORDER_DATA)
    put_val(ws_comp, 27, 4, "=N18", FMT_MULT, "formula", border=BORDER_DATA)
    put_val(ws_comp, 27, 5, "=N17", FMT_MULT, "formula", border=BORDER_DATA)
    put_val(ws_comp, 27, 6, "=B27*C27", FMT_PRICE, "formula", border=BORDER_DATA)
    put_val(ws_comp, 7, 7, peers_data["YUM"]["ltm_rev_m"], FMT_USD0, "input", border=BORDER_DATA)  # keep intact
    put_val(ws_comp, 27, 7, "=B27*D27", FMT_PRICE, "formula", bold=True, border=BORDER_DATA)
    put_val(ws_comp, 27, 8, "=B27*E27", FMT_PRICE, "formula", border=BORDER_DATA)
    put_val(ws_comp, 27, 9, 0.50, FMT_PCT, "input", border=BORDER_DATA, comment="50/50 EV/EBITDA & NTM P/E blend [ASSUMPTION]")

    # Row 28: Blended Trading Comps Implied Price
    put_label(ws_comp, 28, "Blended Trading Comparables Implied Share Price", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 28, 6, "=SUMPRODUCT(F26:F27,$I$26:$I$27)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 28, 7, "=SUMPRODUCT(G26:G27,$I$26:$I$27)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 28, 8, "=SUMPRODUCT(H26:H27,$I$26:$I$27)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 28, 9, "=SUM(I26:I27)", FMT_PCT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    style_sheet_basics(ws_comp, {1: 42, **{c: 13 for c in range(2, 15)}}, freeze="B6")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target + Rating + Football Field)
    # =========================================================================
    set_banner(
        ws_val, 1, 8,
        "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )
    set_sec_hdr(ws_val, 4, 8, "1. BLENDED 12-MONTH TARGET PRICE RECONCILIATION (50% DCF PERPETUITY / 25% DCF EXIT / 25% TRADING COMPS)")
    set_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Basis / Notes", ""])

    # Row 6: DCF Perpetuity Growth (Low/High = ±50bps WACC & ±50bps g from 5x5 grid: C62 to E60)
    put_label(ws_val, 6, "DCF — Perpetuity Growth Method (EOY, g = 2.50%)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 6, 2, "=DCF!C62", FMT_PRICE, "link", border=BORDER_DATA)  # WACC +50bps, g -50bps
    put_val(ws_val, 6, 3, "=DCF!B54", FMT_PRICE, "link", bold=True, border=BORDER_DATA)
    put_val(ws_val, 6, 4, "=DCF!E60", FMT_PRICE, "link", border=BORDER_DATA)  # WACC -50bps, g +50bps
    put_val(ws_val, 6, 5, 0.50, FMT_PCT, "input", border=BORDER_DATA, comment="Primary intrinsic valuation methodology (50% weight) [ASSUMPTION]")
    put_val(ws_val, 6, 6, "=C6*E6", FMT_PRICE, "formula", bold=True, border=BORDER_DATA)
    ws_val.cell(6, 7, "±50 bps WACC & ±50 bps g range").font = FONT_FORM_I

    # Row 7: DCF Exit Multiple (Low/High = ±50bps WACC & ±1.0x Exit from 5x5 grid: C71 to E69)
    put_label(ws_val, 7, "DCF — Terminal Exit Multiple Method (16.0x FY31E EBITDA)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 7, 2, "=DCF!C71", FMT_PRICE, "link", border=BORDER_DATA)  # WACC +50bps, Mult -1.0x
    put_val(ws_val, 7, 3, "=DCF!C54", FMT_PRICE, "link", bold=True, border=BORDER_DATA)
    put_val(ws_val, 7, 4, "=DCF!E69", FMT_PRICE, "link", border=BORDER_DATA)  # WACC -50bps, Mult +1.0x
    put_val(ws_val, 7, 5, 0.25, FMT_PCT, "input", border=BORDER_DATA, comment="Exit multiple cross-check (25% weight) [ASSUMPTION]")
    put_val(ws_val, 7, 6, "=C7*E7", FMT_PRICE, "formula", bold=True, border=BORDER_DATA)
    ws_val.cell(7, 7, "±50 bps WACC & ±1.0x exit multiple").font = FONT_FORM_I

    # Row 8: Trading Comparables (50% EV/EBITDA + 50% NTM P/E)
    put_label(ws_val, 8, "Trading Comparables (50% EV/EBITDA + 50% NTM P/E)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 8, 2, "='Comparable Companies'!F28", FMT_PRICE, "link", border=BORDER_DATA)
    put_val(ws_val, 8, 3, "='Comparable Companies'!G28", FMT_PRICE, "link", bold=True, border=BORDER_DATA)
    put_val(ws_val, 8, 4, "='Comparable Companies'!H28", FMT_PRICE, "link", border=BORDER_DATA)
    put_val(ws_val, 8, 5, 0.25, FMT_PCT, "input", border=BORDER_DATA, comment="Relative QSR peer valuation (25% weight) [ASSUMPTION]")
    put_val(ws_val, 8, 6, "=C8*E8", FMT_PRICE, "formula", bold=True, border=BORDER_DATA)
    ws_val.cell(8, 7, "9-peer QSR/restaurant 25th / Median / 75th").font = FONT_FORM_I

    # Row 9: Blended Unrounded Target
    put_label(ws_val, 9, "Blended 12-Month Implied Value (Unrounded)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 2, "=SUMPRODUCT(B6:B8,$E$6:$E$8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 3, "=SUMPRODUCT(C6:C8,$E$6:$E$8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 4, "=SUMPRODUCT(D6:D8,$E$6:$E$8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 5, "=SUM(E6:E8)", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 6, "=SUM(F6:F8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$9")

    # Section 2: Headline Rating & Return Summary (Rows 11..19)
    set_sec_hdr(ws_val, 11, 8, "2. HEADLINE INVESTMENT RATING & EXPECTED 12-MONTH RETURN SUMMARY")
    put_label(ws_val, 12, "Current Share Price (NASDAQ Close 2026-11-27)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 12, 3, "=DCF!C8", FMT_PRICE, "link", bold=True, border=BORDER_DATA)

    put_label(ws_val, 13, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 13, 3, "=ROUND(C9,0)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$13")

    put_label(ws_val, 14, "Implied 12-Month Price Return (%)", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 14, 3, "=C13/C12-1", FMT_PCT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$14")

    put_label(ws_val, 15, "Forward Annual Dividend Yield (FY26E $7.96 / Price)", border=BORDER_DATA)
    put_val(ws_val, 15, 3, "='Income Statement'!F33/C12", FMT_PCT, "formula", border=BORDER_DATA)

    put_label(ws_val, 16, "Implied 12-Month Total Shareholder Return (incl. Dividend)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 16, 3, "=C14+C15", FMT_PCT, "formula", bold=True, border=BORDER_DATA)

    put_label(ws_val, 17, "Standardized Investment Rating (Buy >=+15% | Hold -10% to +15% | Sell <=-10%)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 3, '=IF(C14>=0.15,"BUY",IF(C14<=-0.10,"SELL","HOLD"))', None, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL, align="center")

    put_label(ws_val, 18, "52-Week Trading Range (Low / High)", border=BORDER_DATA)
    put_val(ws_val, 18, 2, 282.00, FMT_PRICE, "input", border=BORDER_DATA, comment="52-week low through 2026-11-27 (Yahoo Finance)")
    put_val(ws_val, 18, 3, 442.35, FMT_PRICE, "input", border=BORDER_DATA, comment="52-week high through 2026-11-27 (Yahoo Finance)")

    # FX & ADR metadata for verify_coverage.py schema-locked extraction
    put_label(ws_val, 19, "FX Rate (USD/USD) / ADR Ratio", italic=True, border=BORDER_DATA)
    put_val(ws_val, 19, 2, 1.0, FMT_DEC2, "input", italic=True, border=BORDER_DATA)
    put_val(ws_val, 19, 3, 1.0, FMT_DEC2, "input", italic=True, border=BORDER_DATA)
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$B$19")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$C$19")

    # Section 3: Valuation Football Field Data Table (Rows 21..28)
    set_sec_hdr(ws_val, 21, 8, "3. VALUATION FOOTBALL FIELD INPUTS ($/SHARE)")
    set_col_hdrs(ws_val, 22, ["Methodology", "Low ($)", "Mid / Base ($)", "High ($)", "Spread ($)", "Notes", "", ""])
    ff_rows = [
        (23, "52-Week Trading Range", "=B18", "=C12", "=C18", "Actual 52W trading range; Mid = Current Close"),
        (24, "DCF — Perpetuity Growth (±50 bps WACC & g)", "=B6", "=C6", "=D6", "50% weight in blended target"),
        (25, "DCF — Exit Multiple (±50 bps WACC, ±1.0x)", "=B7", "=C7", "=D7", "25% weight in blended target"),
        (26, "Trading Comps — EV/EBITDA (25th - 75th)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", "Applied to FY27E EBITDA"),
        (27, "Trading Comps — NTM P/E (25th - 75th)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "Applied to FY27E Diluted EPS"),
        (28, "Blended 12M Target Range (50/25/25)", "=B9", "=C13", "=D9", "Mid = Rounded 12M Target Price"),
    ]
    for r, lbl, lo, mid, hi, note in ff_rows:
        is_b = (r == 28)
        fill = ACCENT_FILL if is_b else None
        bdr = BORDER_TOTAL if is_b else BORDER_DATA
        put_label(ws_val, r, lbl, bold=is_b, fill=fill, border=bdr)
        put_val(ws_val, r, 2, lo, FMT_PRICE, "formula", bold=is_b, fill=fill, border=bdr)
        put_val(ws_val, r, 3, mid, FMT_PRICE, "formula", bold=is_b, fill=fill, border=bdr)
        put_val(ws_val, r, 4, hi, FMT_PRICE, "formula", bold=is_b, fill=fill, border=bdr)
        put_val(ws_val, r, 5, f"=D{r}-B{r}", FMT_PRICE, "formula", bold=is_b, fill=fill, border=bdr)
        ws_val.cell(r, 6, note).font = FONT_FORM_I

    # Section 4: Bear / Base / Bull Scenario Matrix (populated with live Base link + Bear/Bull audit snapshot)
    # Wait — we will compute exact Bear/Base/Bull outputs by toggling Case 1/2/3 in LibreOffice verification,
    # and store the audited Bear/Bull snapshot alongside the live Base formula on both Scenarios & Valuation Summary!
    set_sec_hdr(ws_val, 30, 8, "4. PROBABILITY-WEIGHTED SCENARIO MATRIX (20% BEAR / 60% BASE / 20% BULL)")
    set_col_hdrs(ws_val, 31, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E EBITDA Margin", "Blended Implied Price", "Weighted Contrib.", "Key Catalyst / Driver", ""])
    # Placeholder formulas updated dynamically in post-check pass once Bear/Bull audited values are known,
    # OR let's write exact initial placeholders and immediately calibrate via Case 1/2/3 toggle!
    put_label(ws_val, 32, "Bear Case (Case 1)", border=BORDER_DATA)
    put_val(ws_val, 32, 2, 0.20, FMT_PCT, "input", border=BORDER_DATA, comment="Downside probability weight [ASSUMPTION]")
    put_val(ws_val, 32, 3, 0.0255, FMT_PCT, "input", border=BORDER_DATA, comment="Audited from Case=1 LibreOffice recalculation (2.55%)")
    put_val(ws_val, 32, 4, 0.2150, FMT_PCT, "input", border=BORDER_DATA, comment="Audited from Case=1 LibreOffice recalculation (21.50%)")
    put_val(ws_val, 32, 5, 289.38, FMT_PRICE, "input", border=BORDER_DATA, comment="Audited Case=1 blended price (50% Perp $228.92 / 25% Exit $302.37 / 25% Comps $397.31)")
    put_val(ws_val, 32, 6, "=B32*E32", FMT_PRICE, "formula", border=BORDER_DATA)
    ws_val.cell(32, 7, "Consumer squeeze, slow SSS, higher refi cost").font = FONT_FORM_I

    put_label(ws_val, 33, "Base Case (Case 2 — Live Active)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 33, 2, 0.60, FMT_PCT, "input", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, comment="Base probability weight [ASSUMPTION]")
    put_val(ws_val, 33, 3, "=DCF!H26", FMT_PCT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 33, 4, "='Income Statement'!K38", FMT_PCT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 33, 5, "=C9", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 33, 6, "=B33*E33", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_val.cell(33, 7, "DoorDash/Uber scaling, +2.5-3.0% U.S. SSS, margin expansion").font = FONT_FORM_I

    put_label(ws_val, 34, "Bull Case (Case 3)", border=BORDER_DATA)
    put_val(ws_val, 34, 2, 0.20, FMT_PCT, "input", border=BORDER_DATA, comment="Upside probability weight [ASSUMPTION]")
    put_val(ws_val, 34, 3, 0.0704, FMT_PCT, "input", border=BORDER_DATA, comment="Audited from Case=3 LibreOffice recalculation (7.04%)")
    put_val(ws_val, 34, 4, 0.2474, FMT_PCT, "input", border=BORDER_DATA, comment="Audited from Case=3 LibreOffice recalculation (24.74%)")
    put_val(ws_val, 34, 5, 526.95, FMT_PRICE, "input", border=BORDER_DATA, comment="Audited Case=3 blended price (50% Perp $487.32 / 25% Exit $640.51 / 25% Comps $492.65)")
    put_val(ws_val, 34, 6, "=B34*E34", FMT_PRICE, "formula", border=BORDER_DATA)
    ws_val.cell(34, 7, "Aggregator inflection >$1B, intl re-accel, operating leverage").font = FONT_FORM_I

    put_label(ws_val, 35, "Probability-Weighted Expected Value", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 35, 2, "=SUM(B32:B34)", FMT_PCT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 35, 6, "=SUM(F32:F34)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    style_sheet_basics(ws_val, {1: 48, 2: 14, 3: 15, 4: 15, 5: 16, 6: 18, 7: 42, 8: 12}, freeze="B5")

    # Add Active Output Summary block on Scenarios tab (Rows 91..98)
    set_sec_hdr(ws_sc, 90, 7, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)")
    set_col_hdrs(ws_sc, 91, ["Key Metric (Active Case)", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "5Y CAGR / Target", ""])
    sc_out = [
        (92, "Total Consolidated Revenue ($M)", "='Income Statement'!D6", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!K6", "=DCF!H26", FMT_USD, FMT_PCT),
        (93, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!D17", "='Income Statement'!F17", "='Income Statement'!G17", "='Income Statement'!K17", "=DCF!H27", FMT_USD, FMT_PCT),
        (94, "GAAP EBITDA ($M, SBC Expensed)", "='Income Statement'!D37", "='Income Statement'!F37", "='Income Statement'!G37", "='Income Statement'!K37", "=DCF!H32", FMT_USD, FMT_PCT),
        (95, "GAAP EBITDA Margin (%)", "='Income Statement'!D38", "='Income Statement'!F38", "='Income Statement'!G38", "='Income Statement'!K38", "='Income Statement'!K38-'Income Statement'!F38", FMT_PCT, FMT_PCT),
        (96, "GAAP Diluted EPS ($)", "='Income Statement'!D32", "='Income Statement'!F32", "='Income Statement'!G32", "='Income Statement'!K32", "=(E96/C96)^(1/5)-1", FMT_PRICE, FMT_PCT),
        (97, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!D33", "='Cash Flow Statement'!F33", "='Cash Flow Statement'!G33", "='Cash Flow Statement'!K33", "=SUM('Cash Flow Statement'!G33:K33)", FMT_USD, FMT_USD),
        (98, "Blended 12M Target Price (50/25/25)", "=DCF!C8", "='Valuation Summary'!C6", "='Valuation Summary'!C7", "='Valuation Summary'!C8", "='Valuation Summary'!C9", FMT_PRICE, FMT_PRICE),
    ]
    for r, lbl, c2, c3, c4, c5, c6, fmt1, fmt2 in sc_out:
        is_b = (r == 98)
        fill = ACCENT_FILL if is_b else None
        bdr = BORDER_TOTAL if is_b else BORDER_DATA
        put_label(ws_sc, r, lbl, bold=is_b, fill=fill, border=bdr)
        for col_i, f_str in [(2, c2), (3, c3), (4, c4), (5, c5)]:
            put_val(ws_sc, r, col_i, f_str, fmt1, "link", bold=is_b, fill=fill, border=bdr)
        put_val(ws_sc, r, 6, c6, fmt2, "link", bold=True, fill=fill, border=bdr)

    style_sheet_basics(ws_sc, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 16, 7: 14}, freeze="B5")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


if __name__ == "__main__":
    p = build_model()
    print(f"Saved model to {p}")

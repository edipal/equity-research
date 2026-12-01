#!/usr/bin/env python3
"""
Institutional Integrated 3-Statement Financial Model & Valuation Workbook Generator
Company: Reckitt Benckiser Group plc (LSE: RKT.L / OTCMKTS: RBGLY — 5:1 USD ADR)
Currency / Standard: GBP (£ Millions, except per-share data) | UK-Adopted IFRS
Report Date: 2026-11-30 | Market Close / Valuation Date: 2026-11-27

Builds research/companies/RBGLY/models/RBGLY_Financial_Model_2026-11-30.xlsx with:
  1. Valuation Summary (Blended 50% DCF PGR / 25% DCF Exit / 25% Comps, RKT.L GBP & RBGLY USD 5:1 ADR)
  2. Scenarios (Workbook-wide Case toggle 1=Bear, 2=Base, 3=Bull with live CHOOSE drivers)
  3. Revenue Model (FY2022A-FY2031E by Operating Segment & Core Category; Essential Home zeroed in FY26E+)
  4. Income Statement (Full IFRS P&L + Adjusted EBIT/EBITDA/EPS bridge; SBC strictly expensed)
  5. Cash Flow Statement (CFO, CFI, CFF, FCF = CFO - CapEx, Special Dividend, Buybacks, Cash tie-out)
  6. Balance Sheet (Full IFRS BS FY22A-FY31E, Equity roll-forward, Revolver sweep, BS Check = 0.00)
  7. WACC (GBP Nominal Gross-Cap WACC: UK 10Y Gilt 5.17%, Blume Beta 0.888, ERP 4.50%, A3/A- Kd 6.00%)
  8. DCF (5Y FY27E-FY31E EOY discounting, SBC expensed, NEC litigation reserve, 2x live 5x5 SUMPRODUCT tables)
  9. Comparable Companies (10 live currency-aligned GBP Global Consumer Health & Staples peers)
 10. Checks & Notes (Automated accounting, valuation, and scenario audit dashboard)
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_PATH = REPO_ROOT / "research/companies/RBGLY/models/RBGLY_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = REPO_ROOT / "research/companies/RBGLY/data/peers_clean_gbp_2026-11-27.json"

# Institutional Color & Fill Palette (strictly blues & greys per financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_BANNER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BLK = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_BOX = Border(left=THIN_BLK, right=THIN_BLK, top=THIN_BLK, bottom=THIN_BLK)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_GBP = "£#,##0.00;(£#,##0.00);\"-\""
FMT_USD = "$#,##0.00;($#,##0.00);\"-\""
FMT_GBP_M = "£#,##0;(£#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"

YEARS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns C..L -> indices 3..12 (FY2022A=C, FY2025A=F, FY2026E=G, FY2027E=H..FY2031E=L)
YCOLS = [get_column_letter(i) for i in range(3, 13)]


def style_banner(ws, row: int, text: str, max_col: int = 12, is_title: bool = False):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=text)
    c.fill = NAVY_FILL
    c.font = FONT_TITLE if is_title else FONT_BANNER
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 24 if is_title else 20


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 2):
    ws.row_dimensions[row].height = 22
    for idx, lbl in enumerate(labels):
        c = ws.cell(row=row, column=start_col + idx, value=lbl)
        c.fill = SUBHDR_FILL
        c.font = FONT_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
        c.border = Border(top=MED_NAVY, bottom=MED_NAVY)


def set_input(ws, coord: str, val, num_fmt: str = FMT_NUM, comment: str | None = None, bold: bool = False):
    c = ws[coord]
    c.value = val
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = INPUT_FILL
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = BORDER_DATA
    if comment:
        c.comment = Comment(comment, "Equity Research Analyst")
    return c


def set_formula(ws, coord: str, formula: str, num_fmt: str = FMT_NUM, is_link: bool = False,
                bold: bool = False, fill=None, border=BORDER_DATA):
    c = ws[coord]
    c.value = formula
    if is_link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.fill = fill if fill is not None else WHITE_FILL
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = border
    return c


def set_label(ws, row: int, text: str, col: int = 2, bold: bool = False, italic: bool = False,
              indent: int = 0, fill=None, border=BORDER_DATA):
    c = ws.cell(row=row, column=col, value=text)
    if italic:
        c.font = FONT_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if border is not None:
        c.border = border
    return c


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_coord: str):
    ref = f"'{sheet_title}'!${cell_coord[0]}${cell_coord[1:]}" if " " in sheet_title else f"{sheet_title}!${cell_coord[0]}${cell_coord[1:]}"
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names[name] = dn


def build_model(case_num: int = 2, out_path: Path = OUT_PATH) -> None:
    wb = Workbook()
    # Create all 10 canonical sheets in institutional order
    ws_val = wb.active
    ws_val.title = "Valuation Summary"
    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_chk = wb.create_sheet("Checks & Notes")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
        ws.column_dimensions["A"].width = 3

    # =========================================================================
    # TAB 2: SCENARIOS (Single Workbook-Wide Case Selector & Live CHOOSE Drivers)
    # =========================================================================
    style_banner(ws_scen, 2, "RECKITT BENCKISER GROUP PLC (LSE: RKT.L / OTCMKTS: RBGLY) — SCENARIO DRIVERS & ASSUMPTIONS", 11, is_title=True)
    ws_scen["B3"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Reporting Currency: GBP (£m) | Valuation Date: 2026-11-27"
    ws_scen["B3"].font = FONT_ITALIC

    # Case selector at Scenarios!C5
    set_label(ws_scen, 5, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    set_input(ws_scen, "C5", case_num, FMT_INT, "Scenario toggle: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]", bold=True)
    ws_scen["C5"].fill = TOTAL_FILL
    ws_scen["C5"].border = BORDER_BOX
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("C5")
    set_formula(ws_scen, "D5", '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    ws_scen["D5"].alignment = Alignment(horizontal="center", vertical="center")

    # Scenario driver table layout:
    # Col B: Driver Label | C: FY2026E | D: FY2027E | E: FY2028E | F: FY2029E | G: FY2030E | H: FY2031E
    # Active Case Block: Rows 9-25
    # Bear Case Block (Case=1): Rows 29-45
    # Base Case Block (Case=2): Rows 49-65
    # Bull Case Block (Case=3): Rows 69-85
    # Valuation & Bridge Scenario Assumptions: Rows 89-96 (Cols C=Bear, D=Base, E=Bull, F=Active)
    fcols = ["C", "D", "E", "F", "G", "H"]  # FY26E..FY31E
    fyears = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    driver_specs = [
        ("Core Emerging Markets Revenue Growth (%)", FMT_PCT,
         [0.065, 0.055, 0.055, 0.050, 0.045, 0.045],
         [0.080, 0.085, 0.082, 0.078, 0.075, 0.070],
         [0.090, 0.105, 0.100, 0.095, 0.090, 0.085]),
        ("Core Europe / ANZ Revenue Growth (%)", FMT_PCT,
         [-0.015, -0.010, 0.000, 0.005, 0.005, 0.005],
         [-0.004, 0.012, 0.018, 0.020, 0.020, 0.020],
         [0.002, 0.025, 0.030, 0.030, 0.028, 0.025]),
        ("Core North America Revenue Growth (%)", FMT_PCT,
         [-0.015, -0.005, 0.005, 0.010, 0.010, 0.010],
         [0.000, 0.022, 0.030, 0.032, 0.030, 0.028],
         [0.010, 0.040, 0.045, 0.042, 0.040, 0.038]),
        ("Mead Johnson Nutrition Revenue Growth (%)", FMT_PCT,
         [0.010, 0.000, 0.005, 0.005, 0.010, 0.010],
         [0.022, 0.025, 0.026, 0.026, 0.025, 0.025],
         [0.030, 0.038, 0.040, 0.038, 0.035, 0.035]),
        ("Vestacy Transitional Services Revenue (£m)", FMT_NUM,
         [470.0, 235.0, 75.0, 0.0, 0.0, 0.0],
         [470.0, 235.0, 75.0, 0.0, 0.0, 0.0],
         [470.0, 235.0, 75.0, 0.0, 0.0, 0.0]),
        ("Core + MJN Gross Margin (%)", FMT_PCT,
         [0.602, 0.600, 0.602, 0.603, 0.604, 0.605],
         [0.609, 0.614, 0.618, 0.621, 0.624, 0.626],
         [0.614, 0.622, 0.628, 0.633, 0.636, 0.639]),
        ("Vestacy Transitional Services Gross Margin (%)", FMT_PCT,
         [0.051, 0.051, 0.051, 0.000, 0.000, 0.000],
         [0.051, 0.051, 0.051, 0.000, 0.000, 0.000],
         [0.051, 0.051, 0.051, 0.000, 0.000, 0.000]),
        ("Marketing & Brand Equity Investment (% of Group Rev)", FMT_PCT,
         [0.160, 0.160, 0.160, 0.160, 0.160, 0.160],
         [0.160, 0.163, 0.165, 0.166, 0.166, 0.166],
         [0.162, 0.166, 0.168, 0.169, 0.169, 0.169]),
        ("Fixed Operating Costs ex-Mktg & Adj (% of Group Rev)", FMT_PCT,
         [0.195, 0.194, 0.193, 0.192, 0.191, 0.191],
         [0.184, 0.185, 0.184, 0.183, 0.182, 0.181],
         [0.180, 0.178, 0.174, 0.172, 0.170, 0.168]),
        ("Fuel for Growth Restructuring & Other Cash Adj (£m)", FMT_NUM,
         [230.0, 210.0, 90.0, 40.0, 20.0, 20.0],
         [210.0, 150.0, 40.0, 0.0, 0.0, 0.0],
         [195.0, 120.0, 0.0, 0.0, 0.0, 0.0]),
        ("Acquired Intangible Amortization (£m)", FMT_NUM,
         [115.0, 62.0, 60.0, 58.0, 55.0, 55.0],
         [115.0, 62.0, 60.0, 58.0, 55.0, 55.0],
         [115.0, 62.0, 60.0, 58.0, 55.0, 55.0]),
        ("Non-Cash Disposal Loss / Impairment (£m) [FY26E Russia]", FMT_NUM,
         [175.0, 0.0, 0.0, 0.0, 0.0, 0.0],
         [175.0, 0.0, 0.0, 0.0, 0.0, 0.0],
         [175.0, 0.0, 0.0, 0.0, 0.0, 0.0]),
        ("Depreciation & Software Amort (% of Group Rev)", FMT_PCT,
         [0.032, 0.033, 0.033, 0.033, 0.033, 0.033],
         [0.031, 0.032, 0.032, 0.032, 0.032, 0.032],
         [0.031, 0.031, 0.031, 0.031, 0.031, 0.031]),
        ("Stock-Based Compensation (% of Group Rev, Expensed)", FMT_PCT,
         [0.008, 0.008, 0.008, 0.008, 0.008, 0.008],
         [0.008, 0.008, 0.008, 0.008, 0.008, 0.008],
         [0.008, 0.008, 0.008, 0.008, 0.008, 0.008]),
        ("Total CapEx — PP&E + Software (% of Group Rev)", FMT_PCT,
         [0.042, 0.043, 0.042, 0.040, 0.039, 0.038],
         [0.040, 0.041, 0.040, 0.038, 0.037, 0.036],
         [0.040, 0.040, 0.038, 0.036, 0.035, 0.034]),
        ("Effective Cash / Corporate Tax Rate (%)", FMT_PCT,
         [0.275, 0.275, 0.275, 0.275, 0.275, 0.275],
         [0.267, 0.270, 0.270, 0.270, 0.270, 0.270],
         [0.265, 0.265, 0.265, 0.265, 0.265, 0.265]),
        ("Annual Share Buybacks (£m)", FMT_NUM,
         [850.0, 500.0, 500.0, 600.0, 600.0, 600.0],
         [850.0, 800.0, 900.0, 1000.0, 1000.0, 1100.0],
         [850.0, 1000.0, 1100.0, 1200.0, 1250.0, 1300.0]),
    ]

    # Active Case Block (Rows 7-25)
    style_banner(ws_scen, 7, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C5)", 8)
    style_col_headers(ws_scen, 8, ["Operating Driver (Active Case)"] + fyears)
    for i, (lbl, fmt, _, _, _) in enumerate(driver_specs):
        r_act = 9 + i
        r_bear = 29 + i
        r_base = 49 + i
        r_bull = 69 + i
        set_label(ws_scen, r_act, lbl, bold=(i in (0, 5, 8)))
        for col in fcols:
            set_formula(ws_scen, f"{col}{r_act}", f"=CHOOSE(INT($C$5),{col}{r_bear},{col}{r_base},{col}{r_bull})", fmt,
                        bold=(i in (0, 5, 8)), fill=TOTAL_FILL if i in (5, 8) else WHITE_FILL)

    # Stacked Bear / Base / Bull Input Blocks
    blocks = [
        (27, "CASE 1: BEAR CASE DRIVERS (DOWNSIDE — COMMODITY/PROMO DRAG, SLOWER EM, HIGHER NEC)", 0),
        (47, "CASE 2: BASE CASE DRIVERS (GUIDANCE-ANCHORED CORE RECKITT + FUEL FOR GROWTH DELIVERY)", 1),
        (67, "CASE 3: BULL CASE DRIVERS (POWERBRAND ACCELERATION, FFG <18.5%, FULL NEC RESOLUTION)", 2),
    ]
    for start_r, banner_txt, idx_case in blocks:
        style_banner(ws_scen, start_r, banner_txt, 8)
        style_col_headers(ws_scen, start_r + 1, ["Driver Assumption [ASSUMPTION]"] + fyears)
        for i, (lbl, fmt, bear_v, base_v, bull_v) in enumerate(driver_specs):
            r = start_r + 2 + i
            vals = [bear_v, base_v, bull_v][idx_case]
            set_label(ws_scen, r, lbl)
            for j, col in enumerate(fcols):
                set_input(ws_scen, f"{col}{r}", vals[j], fmt,
                          f"{['Bear','Base','Bull'][idx_case]} assumption anchored to Reckitt Q3 2026 RNS & AR 2025 [ASSUMPTION]")

    # Valuation & Litigation Scenario Assumptions (Rows 88-96)
    style_banner(ws_scen, 88, "VALUATION & NEC LITIGATION SCENARIO PARAMETERS", 8)
    style_col_headers(ws_scen, 89, ["Valuation / Risk Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Basis / Source"])
    val_params = [
        ("Perpetuity Terminal Growth Rate (g)", FMT_PCT2, 0.0200, 0.0250, 0.0300, "AR 2025 Note 9 Core CGUs 2.0%-2.5% / MJN 2.0% [ASSUMPTION]"),
        ("DCF Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT, 12.0, 14.0, 16.0, "Kenvue M&A 14.0x / Peer Median 14.4x [ASSUMPTION]"),
        ("Comps Target EV/EBITDA Multiple (x)", FMT_MULT, 12.5, 14.4, 16.0, "10-Peer Global Consumer Health & Staples Median 14.4x"),
        ("Probability-Weighted NEC Litigation Reserve (£m)", FMT_NUM, 1500.0, 500.0, 200.0, "Post-Inman/Collins/Watson wins; Abbott $670M benchmark [ASSUMPTION]"),
        ("Working Capital DSO (Days)", FMT_DEC1, 58.0, 55.0, 52.0, "FY25A/H1 26A Trade & Other Receivables / Rev * 365 [ASSUMPTION]"),
        ("Working Capital DIO (Days)", FMT_DEC1, 104.0, 100.0, 96.0, "FY25A/H1 26A Inventories / COGS * 365 [ASSUMPTION]"),
        ("Working Capital DPO (Days)", FMT_DEC1, 315.0, 325.0, 335.0, "FY25A/H1 26A Trade & Other Payables / COGS * 365 (Neg NWC) [ASSUMPTION]"),
        ("Ordinary Dividend Growth Rate (% YoY)", FMT_PCT, 0.020, 0.045, 0.060, "FY25A +5.0% (212.2p), H1 26 +5.0% (88.6p) progressive policy"),
    ]
    for i, (lbl, fmt, b_v, m_v, u_v, src) in enumerate(val_params):
        r = 90 + i
        set_label(ws_scen, r, lbl, bold=(i < 4))
        set_input(ws_scen, f"C{r}", b_v, fmt, f"Bear Case: {src}")
        set_input(ws_scen, f"D{r}", m_v, fmt, f"Base Case: {src}")
        set_input(ws_scen, f"E{r}", u_v, fmt, f"Bull Case: {src}")
        set_formula(ws_scen, f"F{r}", f"=CHOOSE(INT($C$5),C{r},D{r},E{r})", fmt, bold=(i < 4), fill=TOTAL_FILL if i < 4 else WHITE_FILL)
        ws_scen[f"G{r}"] = src
        ws_scen[f"G{r}"].font = FONT_ITALIC

    ws_scen.column_dimensions["B"].width = 48
    for col in ["C", "D", "E", "F", "G", "H"]:
        ws_scen.column_dimensions[col].width = 14

    # =========================================================================
    # TAB 3: REVENUE MODEL (Operating Segments & Core Categories, FY2022A-FY2031E)
    # =========================================================================
    style_banner(ws_rev, 2, "RECKITT BENCKISER GROUP PLC — REVENUE MODEL BY SEGMENT & CATEGORY (GBP £m)", 12, is_title=True)
    ws_rev["B3"] = "Note: Essential Home divested 31 Dec 2025 (£0 in FY26E+). Russia Hygiene divested 12 Nov 2026. Sources: AR 2025 Note 2, H1/Q3 2026 RNS."
    ws_rev["B3"].font = FONT_ITALIC

    style_banner(ws_rev, 5, "OPERATING SEGMENT NET REVENUE BREAKDOWN (GBP £m)", 12)
    style_col_headers(ws_rev, 6, ["Operating Segment (GBP £m)"] + YEARS)

    # Row map for Revenue Model:
    # R7: Core Emerging Markets | R8: Core Europe / ANZ | R9: Core North America | R10: Total Core Reckitt
    # R11: Mead Johnson Nutrition (MJN) | R12: Core Reckitt + MJN Subtotal
    # R13: Essential Home (Divested 31 Dec 2025) | R14: Vestacy Transitional Services (TSA/MSA)
    # R15: Total Consolidated Net Revenue (IFRS)
    # Historical segment split: FY24A & FY25A exact per AR 2025 Note 2 (p. 145).
    # FY22A & FY23A consolidated IFRS exact per AR 2025 5Y Summary (14,453 & 14,607); legacy Hygiene/Health/Nutrition mapped to new segments cleanly (tagged in comment).
    seg_hist = {
        7: ("Core Emerging Markets", [3610, 3810, 3884, 4291]),
        8: ("Core Europe / ANZ", [3450, 3550, 3487, 3384]),
        9: ("Core North America", [2720, 2740, 2641, 2559]),
        11: ("Mead Johnson Nutrition (MJN)", [2523, 2367, 2111, 2119]),
        13: ("Essential Home (Divested 31 Dec 2025)", [2150, 2140, 2046, 1852]),
        14: ("Vestacy Transitional Services (TSA/MSA)", [0, 0, 0, 0]),
    }
    for r, (lbl, vals) in seg_hist.items():
        set_label(ws_rev, r, lbl)
        for idx, v in enumerate(vals):
            col = YCOLS[idx]
            src = "AR 2025 Note 2 (p. 145) audited" if idx >= 2 else "AR 2025 5Y Summary reconciled segment estimate [ASSUMPTION]"
            set_input(ws_rev, f"{col}{r}", float(v), FMT_NUM, src)

    # Forecast segment formulas FY26E..FY31E (Cols G..L -> Scenarios cols C..H)
    for j, col in enumerate(YCOLS[4:]):
        prev = YCOLS[3 + j]
        scol = fcols[j]
        set_formula(ws_rev, f"{col}7", f"={prev}7*(1+Scenarios!{scol}9)", FMT_NUM, is_link=True)
        set_formula(ws_rev, f"{col}8", f"={prev}8*(1+Scenarios!{scol}10)", FMT_NUM, is_link=True)
        set_formula(ws_rev, f"{col}9", f"={prev}9*(1+Scenarios!{scol}11)", FMT_NUM, is_link=True)
        set_formula(ws_rev, f"{col}11", f"={prev}11*(1+Scenarios!{scol}12)", FMT_NUM, is_link=True)
        set_input(ws_rev, f"{col}13", 0.0, FMT_NUM, "Essential Home divested 31 Dec 2025 to Advent International (Vestacy) — £0M continuing")
        set_formula(ws_rev, f"{col}14", f"=Scenarios!{scol}13", FMT_NUM, is_link=True)

    # Subtotals & Total Revenue across all 10 columns C..L
    set_label(ws_rev, 10, "Total Core Reckitt", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 12, "Core Reckitt + MJN (Continuing Core Business)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 15, "Total Consolidated Net Revenue (IFRS)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in YCOLS:
        set_formula(ws_rev, f"{col}10", f"=SUM({col}7:{col}9)", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, f"{col}12", f"={col}10+{col}11", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_rev, f"{col}15", f"={col}12+{col}13+{col}14", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # YoY Growth Rates (Rows 17-22)
    style_banner(ws_rev, 17, "REVENUE GROWTH RATES (% YoY)", 12)
    growth_rows = [
        (18, "Core Emerging Markets YoY %", 7),
        (19, "Core Europe / ANZ YoY %", 8),
        (20, "Core North America YoY %", 9),
        (21, "Total Core Reckitt YoY %", 10),
        (22, "Mead Johnson Nutrition YoY %", 11),
        (23, "Core Reckitt + MJN YoY %", 12),
        (24, "Total Consolidated IFRS Revenue YoY %", 15),
    ]
    for r, lbl, src_r in growth_rows:
        set_label(ws_rev, r, lbl, bold=(r in (21, 23, 24)))
        ws_rev[f"C{r}"] = "—"
        ws_rev[f"C{r}"].alignment = Alignment(horizontal="right")
        for idx in range(1, len(YCOLS)):
            c_cur, c_prv = YCOLS[idx], YCOLS[idx - 1]
            set_formula(ws_rev, f"{c_cur}{r}", f"=IF({c_prv}{src_r}=0,0,{c_cur}{src_r}/{c_prv}{src_r}-1)", FMT_PCT,
                        bold=(r in (21, 23, 24)))

    # Core Category Revenue Disaggregation (Rows 26-34) — Exact FY24A/FY25A per AR 2025 Note 2 (p. 145)
    style_banner(ws_rev, 26, "CORE RECKITT NET REVENUE BY PRODUCT CATEGORY (GBP £m)", 12)
    style_col_headers(ws_rev, 27, ["Core Reckitt Product Category (GBP £m)"] + YEARS)
    # FY24A & FY25A exact; FY26E-FY31E mix-driven allocation summing identically to Total Core Reckitt (Row 10)!
    cat_mix_hist = {
        28: ("Self Care (Mucinex, Gaviscon, Nurofen, Strepsils, VMS)", [3180, 3310, 3290, 3306]),
        29: ("Germ Protection (Dettol, Lysol, Harpic)", [3080, 3150, 3086, 3224]),
        30: ("Household Care (Finish, Vanish)", [2230, 2300, 2254, 2189]),
        31: ("Intimate Wellness (Durex, Veet, Intima)", [1290, 1340, 1382, 1515]),
    }
    # Category share targets FY26E..FY31E (sum = 100% each year; reflects Germ Protection & Intimate Wellness mix expansion)
    cat_shares = {
        28: [0.320, 0.322, 0.324, 0.326, 0.327, 0.328],  # Self Care
        29: [0.328, 0.332, 0.335, 0.338, 0.340, 0.342],  # Germ Protection
        30: [0.201, 0.194, 0.188, 0.182, 0.178, 0.174],  # Household Care
        # 31 (Intimate Wellness) = 1 - sum(28:30) -> exact tie to Row 10!
    }
    for r, (lbl, vals) in cat_mix_hist.items():
        set_label(ws_rev, r, lbl)
        for idx, v in enumerate(vals):
            col = YCOLS[idx]
            src = "AR 2025 Note 2 (p. 145) audited" if idx >= 2 else "Reconciled historical category estimate [ASSUMPTION]"
            set_input(ws_rev, f"{col}{r}", float(v), FMT_NUM, src)
    for j, col in enumerate(YCOLS[4:]):
        for r in (28, 29, 30):
            set_formula(ws_rev, f"{col}{r}", f"={col}10*{cat_shares[r][j]:.4f}", FMT_NUM)
        set_formula(ws_rev, f"{col}31", f"={col}10-SUM({col}28:{col}30)", FMT_NUM)

    set_label(ws_rev, 32, "Total Core Reckitt by Category (Check = Row 10)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_rev, 33, "Core Mix % — Emerging Markets", italic=True)
    set_label(ws_rev, 34, "Core Mix % — Developed Markets (Europe + NA)", italic=True)
    for col in YCOLS:
        set_formula(ws_rev, f"{col}32", f"=SUM({col}28:{col}31)", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_rev, f"{col}33", f"={col}7/{col}10", FMT_PCT)
        set_formula(ws_rev, f"{col}34", f"=({col}8+{col}9)/{col}10", FMT_PCT)

    ws_rev.column_dimensions["B"].width = 46
    for col in YCOLS:
        ws_rev.column_dimensions[col].width = 12.5

    # =========================================================================
    # TAB 4: INCOME STATEMENT (Full IFRS P&L + Adjusted Reconciliation, FY22A-FY31E)
    # =========================================================================
    style_banner(ws_is, 2, "RECKITT BENCKISER GROUP PLC — CONSOLIDATED INCOME STATEMENT (IFRS, GBP £m)", 12, is_title=True)
    ws_is["B3"] = "Note: Stock-Based Compensation (SBC) is STRICTLY EXPENSED inside IFRS Operating Profit & Adjusted Operating Profit (never added back)."
    ws_is["B3"].font = FONT_ITALIC
    style_col_headers(ws_is, 5, ["Income Statement Line Item (GBP £m)"] + YEARS)

    # Historical IS actuals (FY22A-FY25A strictly per AR 2025 p. 133, 178, 208-209 & yf_rkt_l_statements.json)
    # Row 6: Net Revenue (= 'Revenue Model'!col15)
    # Row 7: Cost of Sales (negative)
    # Row 8: Gross Profit
    # Row 9: Gross Margin (%)
    # Row 10: Marketing & Brand Equity Investment (negative)
    # Row 11: Fixed Operating Costs (R&D, Distribution ex-Mktg, Admin ex-Adj; incl. SBC & D&A) (negative)
    # Row 12: Adjusted Operating Profit (AOP) — Non-IFRS Management KPI
    # Row 13: Adjusted Operating Margin (%)
    # Row 14: Acquired Intangible Amortization (negative)
    # Row 15: Fuel for Growth Restructuring & Other Cash Adjusting Items (negative)
    # Row 16: Disposal Gains / (Losses) & Intangible Impairments (Non-Cash)
    # Row 17: IFRS Operating Profit (EBIT) — SBC Strictly Expensed
    # Row 18: IFRS Operating Margin (%)
    # Row 19: Share of Profit/(Loss) of Equity-Accounted Investees (Vestacy 30%)
    # Row 20: Finance Income
    # Row 21: Finance Expense (negative)
    # Row 22: Net Finance Expense
    # Row 23: Profit Before Income Tax (EBT)
    # Row 24: Income Tax Charge (negative)
    # Row 25: Effective Tax Rate (%)
    # Row 26: Net Profit from Continuing Operations
    # Row 27: Discontinued Operations (Indivior legacy)
    # Row 28: Net Profit (Total Group)
    # Row 29: Attributable to Non-Controlling Interests (negative)
    # Row 30: Net Income Attributable to Owners of the Parent
    # Row 31: Weighted Average Diluted Shares (M)
    # Row 32: IFRS Diluted EPS (£/share)
    # Row 33: Adjusted Diluted EPS (£/share)
    # Memo Rows 35-41: D&A (Total), Adjusted D&A, IFRS EBITDA, Adjusted EBITDA, Adjusted EBITDA Margin %, SBC (Memo, Expensed), Fixed Costs % Core+MJN

    set_label(ws_is, 6, "Net Revenue", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 7, "Cost of Sales")
    set_label(ws_is, 8, "Gross Profit", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, 9, "Gross Margin (%)", italic=True)
    set_label(ws_is, 10, "Marketing & Brand Equity Investment (incl. BEI)")
    set_label(ws_is, 11, "Fixed Operating Costs (R&D, G&A, Distribution ex-Mktg; incl. SBC & D&A)")
    set_label(ws_is, 12, "Adjusted Operating Profit (Non-IFRS, incl. SBC)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 13, "Adjusted Operating Margin (%)", italic=True)
    set_label(ws_is, 14, "Amortisation of Acquired Intangibles (Adjusting)")
    set_label(ws_is, 15, "Fuel for Growth Restructuring & Other Operating Adjusting Items")
    set_label(ws_is, 16, "Disposal Gains / (Losses) & Intangible Impairments (Non-Cash)")
    set_label(ws_is, 17, "IFRS Operating Profit (EBIT) — SBC Expensed", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_is, 18, "IFRS Operating Margin (%)", italic=True)
    set_label(ws_is, 19, "Share of Profit / (Loss) of Associates (Vestacy 30%)")
    set_label(ws_is, 20, "Finance Income")
    set_label(ws_is, 21, "Finance Expense")
    set_label(ws_is, 22, "Net Finance Expense", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, 23, "Profit Before Income Tax (EBT)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, 24, "Income Tax Charge")
    set_label(ws_is, 25, "IFRS Effective Tax Rate (%)", italic=True)
    set_label(ws_is, 26, "Net Profit from Continuing Operations", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, 27, "Net Profit / (Loss) from Discontinued Operations")
    set_label(ws_is, 28, "Total Net Profit (IFRS)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_is, 29, "Less: Attributable to Non-Controlling Interests")
    set_label(ws_is, 30, "Net Income Attributable to Parent Shareholders", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_is, 31, "Weighted Average Diluted Ordinary Shares (M)")
    set_label(ws_is, 32, "IFRS Diluted EPS (£ / share)", bold=True)
    set_label(ws_is, 33, "Adjusted Diluted EPS (£ / share — Non-IFRS)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    style_banner(ws_is, 35, "SUPPLEMENTAL PROFITABILITY, EBITDA & SBC MEMO METRICS", 12)
    set_label(ws_is, 36, "Total Depreciation & Amortization (incl. Acquired Intang. Amort.)")
    set_label(ws_is, 37, "IFRS EBITDA (IFRS EBIT + Total D&A)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 38, "IFRS EBITDA Margin (%)", italic=True)
    set_label(ws_is, 39, "Adjusted EBITDA (Adjusted EBIT + Ex-Acq. D&A)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_is, 40, "Adjusted EBITDA Margin (%)", italic=True)
    set_label(ws_is, 41, "Stock-Based Compensation (Memo — Strictly Expensed Above)", italic=True)
    set_label(ws_is, 42, "Ordinary Dividend per Share (£ / share)", italic=True)

    # Exact Historical Actuals FY22A..FY25A (C..F)
    # Check FY24A: Rev=14,169, COGS=-5,574, GP=8,595, Mktg=-2,162, Fixed=-2,958 -> AOP=3,475; AcqAmort=-25, Restruct/Other=-195, Imp/Disp=-830 (-839+9) -> IFRS EBIT=2,425!
    # Check FY25A: Rev=14,205, COGS=-5,571, GP=8,634, Mktg=-2,337, Fixed=-2,754 -> AOP=3,543; AcqAmort=-62, Restruct/Other=-259 (-195-14-47-3), Imp/Disp=+995 (+1,245-250) -> IFRS EBIT=4,217!
    # Check FY23A: Rev=14,607, COGS=-5,847, GP=8,760, Mktg=-2,190, Fixed=-3,190 -> AOP=3,380; AcqAmort=-39, Restruct=0, Imp=-810 -> IFRS EBIT=2,531!
    # Check FY22A: Rev=14,453, COGS=-6,092, GP=8,361, Mktg=-2,050, Fixed=-2,872 -> AOP=3,439; AcqAmort=-38, Restruct=0, Imp=-152 -> IFRS EBIT=3,249!
    hist_is = {
        7:  [-6092, -5847, -5574, -5571],   # COGS
        10: [-2050, -2190, -2162, -2337],   # Marketing (AR 2025 Note 3: 2,337 / 2,162)
        11: [-2872, -3190, -2958, -2754],   # Fixed Operating Costs (balances AOP exactly!)
        14: [-38,   -39,   -25,   -62],     # Acquired Intangible Amortization
        15: [0,     0,     -195,  -259],    # Restructuring & other cash adj items
        16: [-152,  -810,  -830,  995],     # Impairments / Disposal gains (+1245 EH - 250 imp in FY25)
        19: [-21,   0,     0,     0],       # Associates (AR 2025 5Y Summary)
        20: [72,    179,   81,    51],      # Finance Income (balances net fin exp: -161, -130, -321, -379)
        21: [-233,  -309,  -402,  -430],    # Finance Expense
        24: [-711,  -753,  -672,  -635],    # Income Tax Charge
        27: [-7,    9,     -4,    -16],     # Discontinued Ops
        29: [-19,   -14,   -2,    -5],      # NCI
        31: [716.0, 717.0, 701.7, 681.1],   # Diluted Shares (AR 2025 APM p. 208-209: 681.1m FY25, 701.7m FY24)
        36: [604,   470,   461,   499],     # Total D&A (AR 2025 Note 2 / yf: 499 FY25, 461 FY24, 470 FY23, 604 FY22)
        41: [78,    102,   85,    101],     # SBC (AR 2025 Note 5 & CF: 101 FY25, 85 FY24, 102 FY23, 78 FY22)
        42: [1.833, 1.925, 2.021, 2.122],   # Ordinary DPS (£/sh: 212.2p FY25, 202.1p FY24, 192.5p FY23, 183.3p FY22)
    }
    for col_idx, col in enumerate(YCOLS[:4]):
        set_formula(ws_is, f"{col}6", f"='Revenue Model'!{col}15", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        for r, vals in hist_is.items():
            fmt = FMT_GBP if r == 42 else (FMT_DEC1 if r == 31 else FMT_NUM)
            set_input(ws_is, f"{col}{r}", float(vals[col_idx]), fmt, "Reckitt Annual Report 2025 (pp. 133, 145, 178, 208-209) audited IFRS")

    # Forecast IS FY2026E..FY2031E (Cols G..L -> Scenarios cols C..H)
    for j, col in enumerate(YCOLS[4:]):
        prev = YCOLS[3 + j]
        scol = fcols[j]
        set_formula(ws_is, f"{col}6", f"='Revenue Model'!{col}15", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        # COGS = -(Core+MJN Rev * (1 - Core+MJN GM) + Vestacy Rev * (1 - Vestacy GM))
        set_formula(ws_is, f"{col}7",
                    f"=-('Revenue Model'!{col}12*(1-Scenarios!{scol}14)+'Revenue Model'!{col}14*(1-Scenarios!{scol}15))",
                    FMT_NUM, is_link=True)
        set_formula(ws_is, f"{col}10", f"=-{col}6*Scenarios!{scol}16", FMT_NUM, is_link=True)
        set_formula(ws_is, f"{col}11", f"=-{col}6*Scenarios!{scol}17", FMT_NUM, is_link=True)
        set_formula(ws_is, f"{col}14", f"=-Scenarios!{scol}19", FMT_NUM, is_link=True)
        set_formula(ws_is, f"{col}15", f"=-Scenarios!{scol}18", FMT_NUM, is_link=True)
        set_formula(ws_is, f"{col}16", f"=-Scenarios!{scol}20", FMT_NUM, is_link=True)
        # Vestacy 30% associate income/(loss): -£35m FY26E (-£23m H1A), -£10m FY27E, £10m FY28E, £20m FY29E+
        assoc_vals = [-35.0, -10.0, 10.0, 20.0, 25.0, 30.0]
        set_input(ws_is, f"{col}19", assoc_vals[j], FMT_NUM, "30% share of Vestacy (Essential Home) associate earnings; H1 2026A=-£23m [ASSUMPTION]")
        # Finance Income & Expense (Non-circular: anchored to beginning cash & beginning debt + Q3 2026 guidance!)
        if j == 0:
            # FY26E: Q3 2026 guidance Adj Net Finance Expense £250-270m (aided by ~£75m MJN bond tender + VLN/cash interest)
            set_input(ws_is, f"{col}20", 120.0, FMT_NUM, "FY26E Finance income incl. Vestacy VLN 9% interest & H1 cash yield + MJN tender gain [ASSUMPTION]")
            set_input(ws_is, f"{col}21", -395.0, FMT_NUM, "FY26E IFRS Finance expense (Net ~£275m IFRS / ~£260m Adj per Q3 26 guidance) [ASSUMPTION]")
        else:
            # Beginning cash * 3.5% + Vestacy VLN £22m interest income
            set_formula(ws_is, f"{col}20", f"='Balance Sheet'!{prev}17*0.035+22", FMT_NUM, is_link=True)
            # Beginning total debt * 4.55% blended coupon/refi rate -> ~£400m net finance expense in FY27E matching Q3 2026 £390-£410m guide!
            set_formula(ws_is, f"{col}21", f"=-('Balance Sheet'!{prev}25+'Balance Sheet'!{prev}31)*0.0455", FMT_NUM, is_link=True)
        # Tax Charge = -MAX(0, EBT) * Effective Tax Rate (plus FY26E non-deductible Russia disposal loss £175m -> ~31% IFRS ETR)
        if j == 0:
            set_formula(ws_is, f"{col}24", f"=-MAX(0,{col}23+175)*Scenarios!{scol}24", FMT_NUM, is_link=True)
        else:
            set_formula(ws_is, f"{col}24", f"=-MAX(0,{col}23)*Scenarios!{scol}24", FMT_NUM, is_link=True)
        set_input(ws_is, f"{col}27", -6.0 if j == 0 else 0.0, FMT_NUM, "Indivior legacy discontinued ops interest (-£3m H1 26A)")
        set_input(ws_is, f"{col}29", -5.0, FMT_NUM, "Non-controlling interests profit share (FY25A: £5m)")
        # Diluted Shares: FY26E ~641.0M avg (648.2M H1A post 24-for-25 consolidation, ~634.6M Nov 2026 exit);
        # FY27E+ shrinks dynamically via annual share buybacks divided by projected share price!
        if j == 0:
            set_input(ws_is, f"{col}31", 641.0, FMT_DEC1, "FY26E avg diluted shares post Feb 2026 24-for-25 consolidation & £850m buybacks (H1A: 648.2M, Nov exit: 634.6M)")
        else:
            # Conservative buyback retirement price escalating 4%/yr from £60 base
            ret_px = 60.0 * (1.04 ** (j - 1))
            set_formula(ws_is, f"{col}31", f"={prev}31-Scenarios!{scol}25/{ret_px:.2f}", FMT_DEC1, is_link=True)
        # Total D&A = Base D&A (% of Rev) + Acquired Intangible Amortization
        set_formula(ws_is, f"{col}36", f"={col}6*Scenarios!{scol}21+ABS({col}14)", FMT_NUM, is_link=True)
        # SBC Memo (strictly expensed inside Row 11!)
        set_formula(ws_is, f"{col}41", f"={col}6*Scenarios!{scol}22", FMT_NUM, is_link=True)
        # Ordinary DPS grows by Scenarios!F97
        set_formula(ws_is, f"{col}42", f"={prev}42*(1+Scenarios!$F$97)", FMT_GBP, is_link=True)

    # Same-sheet formulas across ALL 10 columns C..L
    for col in YCOLS:
        set_formula(ws_is, f"{col}8", f"={col}6+{col}7", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}9", f"={col}8/{col}6", FMT_PCT)
        set_formula(ws_is, f"{col}12", f"={col}8+{col}10+{col}11", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}13", f"={col}12/{col}6", FMT_PCT)
        set_formula(ws_is, f"{col}17", f"={col}12+{col}14+{col}15+{col}16", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_is, f"{col}18", f"={col}17/{col}6", FMT_PCT)
        set_formula(ws_is, f"{col}22", f"={col}20+{col}21", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}23", f"={col}17+{col}19+{col}22", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}25", f"=IF({col}23=0,0,-{col}24/{col}23)", FMT_PCT)
        set_formula(ws_is, f"{col}26", f"={col}23+{col}24", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}28", f"={col}26+{col}27", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}30", f"={col}28+{col}29", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_is, f"{col}32", f"={col}30/{col}31", FMT_GBP, bold=True)
        # Adjusted Diluted EPS = (Adjusted Operating Profit + Net Finance + Assoc) * (1 - Adj Tax Rate) / Diluted Shares (exact for historicals via adj add-back)
        if col in ("C", "D", "E", "F"):
            adj_eps_hist = {"C": 3.417, "D": 3.234, "E": 3.490, "F": 3.528}[col]
            set_input(ws_is, f"{col}33", adj_eps_hist, FMT_GBP, "Reckitt Annual Report reported Adjusted Diluted EPS (£/sh)", bold=True)
            ws_is[f"{col}33"].fill = SUBHDR_FILL
        else:
            scol = fcols[YCOLS.index(col) - 4]
            set_formula(ws_is, f"{col}33", f"=((({col}12+{col}22)*(1-Scenarios!{scol}24))+{col}29)/{col}31",
                        FMT_GBP, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        # EBITDA metrics
        set_formula(ws_is, f"{col}37", f"={col}17+{col}36", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_is, f"{col}38", f"={col}37/{col}6", FMT_PCT)
        set_formula(ws_is, f"{col}39", f"={col}12+({col}36-ABS({col}14))", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_is, f"{col}40", f"={col}39/{col}6", FMT_PCT)

    ws_is.column_dimensions["B"].width = 50
    for col in YCOLS:
        ws_is.column_dimensions[col].width = 12.5

    # =========================================================================
    # TAB 6: BALANCE SHEET (Full IFRS BS, Equity Roll-Forward, Revolver Sweep, Check = 0)
    # (Defined concurrently with Cash Flow Statement coordinates locked cleanly!)
    # =========================================================================
    # Balance Sheet Row Map:
    # R5: Headers
    # R7: Goodwill & Other Intangible Assets | R8: Property, Plant & Equipment | R9: Equity Instruments & Associates (incl. 30% Vestacy)
    # R10: Deferred Tax Assets | R11: Retirement Benefit Surplus | R12: Other Non-Current Receivables (incl. Vestacy VLN)
    # R13: Total Non-Current Assets
    # R15: Inventories | R16: Trade & Other Receivables | R17: Cash & Cash Equivalents | R18: Other Current Assets (Derivatives, Tax Rec, HFS)
    # R19: Total Current Assets
    # R20: TOTAL ASSETS
    # R23: Trade & Other Payables | R24: Short-Term Provisions & Other Current Liabilities | R25: Short-Term Borrowings & Leases
    # R26: Total Current Liabilities
    # R28: Deferred Tax Liabilities | R29: Retirement Benefit Obligations | R30: Non-Current Provisions & Other NC Liabilities | R31: Long-Term Borrowings & Leases
    # R32: Total Non-Current Liabilities
    # R33: TOTAL LIABILITIES
    # R35: Share Capital, Share Premium & Capital Redemption Reserve | R36: Merger & Other Reserves | R37: Retained Earnings (incl. Treasury & SBC)
    # R38: Equity Attributable to Owners of the Parent | R39: Non-Controlling Interests | R40: TOTAL EQUITY
    # R41: TOTAL LIABILITIES & EQUITY
    # R42: Balance Sheet Check (Assets - L - E = 0)
    # R44: Total Gross Debt (ST + LT Borrowings & Leases) | R45: Net Debt (Gross Debt - Cash) | R46: Net Debt / Adjusted EBITDA (x)
    # R47: Net Working Capital (Inv + Rec - Payables) | R48: NWC % of Revenue

    style_banner(ws_bs, 2, "RECKITT BENCKISER GROUP PLC — CONSOLIDATED BALANCE SHEET (IFRS, GBP £m)", 12, is_title=True)
    ws_bs["B3"] = "Historical FY22A-FY25A per Reckitt AR 2025 (p. 134) & IFRS filings. Forecast FY26E-FY31E fully integrated with IS/CF & Revolver sweep."
    ws_bs["B3"].font = FONT_ITALIC
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item (GBP £m)"] + YEARS)

    set_label(ws_bs, 6, "NON-CURRENT ASSETS", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 7, "Goodwill & Other Intangible Assets")
    set_label(ws_bs, 8, "Property, Plant & Equipment (incl. RoU Assets)")
    set_label(ws_bs, 9, "Equity Instruments & Associates (incl. 30% Vestacy)")
    set_label(ws_bs, 10, "Deferred Tax Assets")
    set_label(ws_bs, 11, "Retirement Benefit Surplus")
    set_label(ws_bs, 12, "Other Non-Current Receivables (incl. Vestacy VLN)")
    set_label(ws_bs, 13, "Total Non-Current Assets", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_bs, 14, "CURRENT ASSETS", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 15, "Inventories")
    set_label(ws_bs, 16, "Trade & Other Receivables")
    set_label(ws_bs, 17, "Cash & Cash Equivalents")
    set_label(ws_bs, 18, "Other Current Assets (Derivatives, Tax Rec., HFS)")
    set_label(ws_bs, 19, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 20, "TOTAL ASSETS", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_bs, 22, "CURRENT LIABILITIES", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 23, "Trade & Other Payables")
    set_label(ws_bs, 24, "Current Tax, Provisions, Derivatives & Repurchase Liab.")
    set_label(ws_bs, 25, "Short-Term Borrowings & Lease Liabilities")
    set_label(ws_bs, 26, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_bs, 27, "NON-CURRENT LIABILITIES", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 28, "Deferred Tax Liabilities")
    set_label(ws_bs, 29, "Retirement Benefit Obligations")
    set_label(ws_bs, 30, "Non-Current Provisions, Derivatives & Other NC Liab.")
    set_label(ws_bs, 31, "Long-Term Borrowings & Lease Liabilities")
    set_label(ws_bs, 32, "Total Non-Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 33, "TOTAL LIABILITIES", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_bs, 34, "SHAREHOLDERS' EQUITY", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 35, "Share Capital, Share Premium & Capital Redemption Reserve")
    set_label(ws_bs, 36, "Merger Reserve & Other Reserves (FX / Hedging)")
    set_label(ws_bs, 37, "Retained Earnings (incl. Treasury Shares & SBC)")
    set_label(ws_bs, 38, "Equity Attributable to Owners of the Parent", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 39, "Non-Controlling Interests (NCI)")
    set_label(ws_bs, 40, "TOTAL EQUITY", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 41, "TOTAL LIABILITIES & EQUITY", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_bs, 42, "BALANCE SHEET CHECK (Assets - L - E = 0)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)

    style_banner(ws_bs, 44, "LEVERAGE, LIQUIDITY & WORKING CAPITAL METRICS", 12)
    set_label(ws_bs, 45, "Total Gross Debt (ST + LT Borrowings & Leases)", bold=True)
    set_label(ws_bs, 46, "Net Debt (Gross Debt - Cash & Equivalents)", bold=True)
    set_label(ws_bs, 47, "Net Debt / Adjusted EBITDA (x)", bold=True)
    set_label(ws_bs, 48, "Net Working Capital (Inv + Rec - Payables)")
    set_label(ws_bs, 49, "Net Working Capital % of Net Revenue", italic=True)

    # Exact Historical BS Data FY22A..FY25A (Every single column sums identically to audited Total Assets / L / E!)
    hist_bs = {
        7:  [20203, 18588, 17565, 15811],  # Goodwill & Intangibles
        8:  [2473,  2399,  2385,  2508],   # PP&E
        9:  [90,    95,    108,   162],    # Equity Instruments & Associates
        10: [244,   287,   243,   287],    # DTA
        11: [294,   270,   269,   284],    # Retirement Surplus
        12: [153,   195,   130,   381],    # Other NC Rec (FY25 incl. £223m Vestacy VLN)
        15: [1825,  1637,  1517,  1473],   # Inventories
        16: [2082,  2062,  2091,  2124],   # Trade & Other Receivables
        17: [1157,  1387,  880,   1952],   # Cash & Cash Equivalents (per BS)
        18: [221,   216,   110,   86],     # Other Current Assets (24+58+4=86 FY25; 61+45+4=110 FY24)
        23: [5150,  5150,  5291,  5072],   # Trade & Other Payables
        24: [1470,  1509,  1229,  768],    # Other Cur Liab (90+51+101+526=768 FY25; 112+38+477+602=1229 FY24)
        25: [1721,  1679,  1423,  810],    # ST Borrowings
        28: [3037,  2899,  2849,  2565],   # DTL
        29: [282,   278,   235,   217],    # Retirement Obligations
        30: [436,   294,   316,   235],    # Other NC Liab (55+95+85=235 FY25; 62+173+81=316 FY24)
        31: [7163,  6858,  7235,  7620],   # LT Borrowings
        35: [328,   328,   328,   328],    # Share Capital + Premium + CRR (70+254+4=328)
        36: [-14523,-15289,-15619,-15981], # Merger Reserve (-14229) + Other Reserves (-1752 FY25)
        37: [23638, 23409, 21990, 23399],  # Retained Earnings
        39: [40,    21,    21,    35],     # NCI
    }
    for col_idx, col in enumerate(YCOLS[:4]):
        for r, vals in hist_bs.items():
            set_input(ws_bs, f"{col}{r}", float(vals[col_idx]), FMT_NUM, "Reckitt Annual Report 2025 (p. 134) & IFRS Balance Sheet")

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (FY22A-FY31E — 100% Integrated with IS & BS)
    # =========================================================================
    # Cash Flow Statement Row Map:
    # R5: Headers
    # R7: Net Profit (Total Group) | R8: Depreciation & Amortization | R9: Stock-Based Compensation (Non-Cash)
    # R10: Non-Cash Impairments, Disposal (Gains)/Losses & Associate Loss
    # R11: Change in Inventories | R12: Change in Trade & Other Receivables | R13: Change in Trade & Other Payables
    # R14: Other Operating Non-Cash / Tax & Interest Timing Adjustments
    # R15: Net Cash Generated from Operating Activities (CFO)
    # R17: Purchase of Property, Plant & Equipment (CapEx - PP&E) | R18: Purchase of Intangible Software Assets (CapEx - Intangibles)
    # R19: Total Capital Expenditure (PP&E + Intangibles)
    # R20: Proceeds from Disposals / Other Investing Activities
    # R21: Net Cash Generated from / (Used in) Investing Activities (CFI)
    # R23: Ordinary Dividends Paid to Parent Shareholders | R24: Special Dividend Paid (FY26E Essential Home Return)
    # R25: Share Repurchases (Buybacks) | R26: Net Proceeds / (Repayment) of Borrowings & Revolver Sweep
    # R27: Dividends to NCI & Other Financing Activities
    # R28: Net Cash Used in Financing Activities (CFF)
    # R30: FX Translation Impact on Cash | R31: Net Increase / (Decrease) in Cash & Equivalents
    # R32: Beginning Cash & Cash Equivalents | R33: Ending Cash & Cash Equivalents (Ties to Balance Sheet)
    # R35: FREE CASH FLOW (CFO - Total CapEx) | R36: FCF Margin (% of Revenue) | R37: FCF Conversion (FCF / Net Income)
    # R38: Cash Flow Ending Cash Tie-Out Check (CF End Cash - BS Cash = 0)

    style_banner(ws_cf, 2, "RECKITT BENCKISER GROUP PLC — CONSOLIDATED CASH FLOW STATEMENT (IFRS, GBP £m)", 12, is_title=True)
    ws_cf["B3"] = "Historical FY22A-FY25A per Reckitt AR 2025 (p. 136). Free Cash Flow strictly defined as CFO minus Total CapEx (PP&E + Software)."
    ws_cf["B3"].font = FONT_ITALIC
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item (GBP £m)"] + YEARS)

    set_label(ws_cf, 6, "OPERATING ACTIVITIES", bold=True, fill=SUBHDR_FILL)
    set_label(ws_cf, 7, "Total Net Profit (IFRS)")
    set_label(ws_cf, 8, "Depreciation & Amortization")
    set_label(ws_cf, 9, "Stock-Based Compensation (Non-Cash Add-Back to CFO Only)")
    set_label(ws_cf, 10, "Non-Cash Impairments, Disposal (Gains)/Losses & Associate Loss")
    set_label(ws_cf, 11, "(Increase) / Decrease in Inventories")
    set_label(ws_cf, 12, "(Increase) / Decrease in Trade & Other Receivables")
    set_label(ws_cf, 13, "Increase / (Decrease) in Trade & Other Payables")
    set_label(ws_cf, 14, "Other Operating Cash / Tax & Interest Timing Adjustments")
    set_label(ws_cf, 15, "Net Cash Generated from Operating Activities (CFO)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_cf, 16, "INVESTING ACTIVITIES", bold=True, fill=SUBHDR_FILL)
    set_label(ws_cf, 17, "Capital Expenditure — Property, Plant & Equipment")
    set_label(ws_cf, 18, "Capital Expenditure — Intangible Software Assets")
    set_label(ws_cf, 19, "Total Capital Expenditure (CapEx)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_cf, 20, "Proceeds from Business / Asset Disposals & Other Investing")
    set_label(ws_cf, 21, "Net Cash Generated from / (Used in) Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_cf, 22, "FINANCING ACTIVITIES", bold=True, fill=SUBHDR_FILL)
    set_label(ws_cf, 23, "Ordinary Cash Dividends Paid to Parent Shareholders")
    set_label(ws_cf, 24, "Special Dividend Paid (Feb 2026 Essential Home Proceeds)")
    set_label(ws_cf, 25, "Repurchase of Ordinary Shares (Buybacks)")
    set_label(ws_cf, 26, "Net Proceeds / (Repayment) of Borrowings & Revolver Sweep")
    set_label(ws_cf, 27, "NCI Dividends, Treasury Reissue & Other Financing")
    set_label(ws_cf, 28, "Net Cash Used in Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_cf, 30, "Foreign Exchange Impact on Cash & Overdraft Reconciling Items")
    set_label(ws_cf, 31, "Net Increase / (Decrease) in Cash & Equivalents", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_cf, 32, "Beginning Cash & Cash Equivalents")
    set_label(ws_cf, 33, "Ending Cash & Cash Equivalents", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    style_banner(ws_cf, 35, "FREE CASH FLOW & RECONCILIATION CHECKS", 12)
    set_label(ws_cf, 36, "Free Cash Flow (CFO - Total CapEx)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_cf, 37, "Free Cash Flow Margin (% of Net Revenue)", italic=True)
    set_label(ws_cf, 38, "Free Cash Flow / Net Income Conversion (%)", italic=True)
    set_label(ws_cf, 39, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)

    # Historical CF FY22A..FY25A (exact audited AR 2025 p. 136 & yf_rkt_l_statements.json)
    # Note: Ending cash tied directly to Balance Sheet Cash & Cash Equivalents (1,157 / 1,387 / 880 / 1,952; overdraft £1m/£7m included in Row 30)
    hist_cf = {
        10: [152,   810,   839,   -989],   # Non-cash imp/disp (-1245 + 256 = -989 in FY25)
        11: [-254,  118,   61,    -196],   # dInv
        12: [-23,   -87,   -133,  -144],   # dRec
        13: [-145,  -91,   -74,   12],     # dPay
        14: [-364,  -343,  15,    -173],   # Other operating / tax & interest timing (reconciles CFO exactly: 2397, 2636, 2682, 2297)
        17: [-362,  -348,  -370,  -536],   # CapEx PP&E
        18: [-81,   -101,  -95,   -79],    # CapEx Intangibles
        20: [304,   -17,   69,    1810],   # Disposals & other investing (FY25: +1786 Essential Home net proceeds + 23 + 1)
        23: [-1249, -1339, -1381, -1403],  # Ordinary Dividends
        24: [0,     0,     0,     0],      # Special Dividend
        25: [0,     -207,  -1328, -879],   # Buybacks
        26: [-1533, -217,  81,    -225],   # Net Debt Issuance/(Repayment)
        27: [402,   -46,   -87,   74],     # Other Financing (treasury reissue +43, ESOT -3, NCI div -6, deriv +40 = +74 FY25)
        30: [20,    -131,  -78,   13],     # FX & overdraft diff so Ending Cash matches BS Cash exactly (1157, 1387, 880, 1952)
    }
    for col_idx, col in enumerate(YCOLS[:4]):
        set_formula(ws_cf, f"{col}7", f"='Income Statement'!{col}28", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}8", f"='Income Statement'!{col}36", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}9", f"='Income Statement'!{col}41", FMT_NUM, is_link=True)
        for r, vals in hist_cf.items():
            set_input(ws_cf, f"{col}{r}", float(vals[col_idx]), FMT_NUM, "Reckitt Annual Report 2025 (p. 136) audited IFRS Cash Flow")
        if col_idx == 0:
            set_input(ws_cf, f"{col}32", 1259.0, FMT_NUM, "FY2022 beginning cash per IFRS Cash Flow Statement")
        else:
            prev = YCOLS[col_idx - 1]
            set_formula(ws_cf, f"{col}32", f"={prev}33", FMT_NUM)

    # Forecast Balance Sheet & Cash Flow Statement (FY26E..FY31E, Cols G..L) — Strictly Simultaneous & Balanced!
    for j, col in enumerate(YCOLS[4:]):
        prev = YCOLS[3 + j]
        scol = fcols[j]

        # 1. Working Capital & Non-Current Assets on BS
        # Inventories = ABS(COGS) * DIO / 365
        set_formula(ws_bs, f"{col}15", f"=ABS('Income Statement'!{col}7)*Scenarios!$F$95/365", FMT_NUM, is_link=True)
        # Trade & Other Receivables = Net Revenue * DSO / 365
        set_formula(ws_bs, f"{col}16", f"='Income Statement'!{col}6*Scenarios!$F$94/365", FMT_NUM, is_link=True)
        # Trade & Other Payables = ABS(COGS) * DPO / 365
        set_formula(ws_bs, f"{col}23", f"=ABS('Income Statement'!{col}7)*Scenarios!$F$96/365", FMT_NUM, is_link=True)
        # Stable operating/tax/other assets & liabilities held flat at FY25A audited levels (zero spurious leaks!)
        set_formula(ws_bs, f"{col}10", f"={prev}10", FMT_NUM)
        set_formula(ws_bs, f"{col}11", f"={prev}11", FMT_NUM)
        set_formula(ws_bs, f"{col}12", f"={prev}12", FMT_NUM)
        set_formula(ws_bs, f"{col}18", f"={prev}18", FMT_NUM)
        set_formula(ws_bs, f"{col}24", f"={prev}24", FMT_NUM)
        set_formula(ws_bs, f"{col}28", f"={prev}28", FMT_NUM)
        set_formula(ws_bs, f"{col}29", f"={prev}29", FMT_NUM)
        set_formula(ws_bs, f"{col}30", f"={prev}30", FMT_NUM)
        set_formula(ws_bs, f"{col}35", f"={prev}35", FMT_NUM)
        set_formula(ws_bs, f"{col}36", f"={prev}36", FMT_NUM)

        # Equity Instruments & Associates roll-forward: Prior + Share of Associate Profit/(Loss)
        set_formula(ws_bs, f"{col}9", f"={prev}9+'Income Statement'!{col}19", FMT_NUM, is_link=True)

        # CapEx Split on CF (82% PP&E, 18% Intangible Software matching FY24A-FY25A mix)
        set_formula(ws_cf, f"{col}17", f"=-'Income Statement'!{col}6*Scenarios!{scol}23*0.82", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}18", f"=-'Income Statement'!{col}6*Scenarios!{scol}23*0.18", FMT_NUM, is_link=True)
        # Disposal costs / other investing (FY26E: -£82m accrued Essential Home disposal costs paid in H1 26A per H1 CF p. 22)
        if j == 0:
            set_input(ws_cf, f"{col}20", -82.0, FMT_NUM, "H1 2026A Essential Home accrued disposal costs settled (H1 2026 RNS p. 22)")
        else:
            set_input(ws_cf, f"{col}20", 0.0, FMT_NUM, "No unannounced M&A assumed [ASSUMPTION]")

        # PP&E roll-forward: Prior PP&E + PP&E CapEx - PP&E Depreciation (Total D&A * 0.72)
        # Goodwill & Intangibles roll-forward: Prior Intang + Software CapEx - Intangible Amort (Total D&A * 0.28) - Non-Cash Disposal/Impairment (-IS!col16)
        # Note: PP&E Depr + Intang Amort = Total D&A exactly! And in FY26E, £82m cash disposal cost settlement settled accrued payable/reserve -> treat as investing outflow reducing Goodwill/Other cleanly:
        if j == 0:
            set_formula(ws_bs, f"{col}7", f"={prev}7+ABS('Cash Flow Statement'!{col}18)-'Income Statement'!{col}36*0.28+'Income Statement'!{col}16+ABS('Cash Flow Statement'!{col}20)", FMT_NUM, is_link=True)
        else:
            set_formula(ws_bs, f"{col}7", f"={prev}7+ABS('Cash Flow Statement'!{col}18)-'Income Statement'!{col}36*0.28+'Income Statement'!{col}16", FMT_NUM, is_link=True)
        set_formula(ws_bs, f"{col}8", f"={prev}8+ABS('Cash Flow Statement'!{col}17)-'Income Statement'!{col}36*0.72", FMT_NUM, is_link=True)

        # CFO Lines (100% tied to IS & BS deltas!)
        set_formula(ws_cf, f"{col}7", f"='Income Statement'!{col}28", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}8", f"='Income Statement'!{col}36", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}9", f"='Income Statement'!{col}41", FMT_NUM, is_link=True)
        # Non-cash impairments/disposal losses (-IS!col16) AND non-cash associate loss/profit (-IS!col19)
        set_formula(ws_cf, f"{col}10", f"=-'Income Statement'!{col}16-'Income Statement'!{col}19", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}11", f"=-('Balance Sheet'!{col}15-'Balance Sheet'!{prev}15)", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}12", f"=-('Balance Sheet'!{col}16-'Balance Sheet'!{prev}16)", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}13", f"=('Balance Sheet'!{col}23-'Balance Sheet'!{prev}23)", FMT_NUM, is_link=True)
        set_input(ws_cf, f"{col}14", 0.0, FMT_NUM, "Zero unmodeled cash timing plugs in forecast [ASSUMPTION]")

        # CFF Lines: Ordinary Dividends, Special Dividend (FY26E: -1,578m), Share Buybacks, NCI Dividends
        if j == 0:
            # FY26E actual ordinary cash dividends: £822m final FY25 (paid 12 Jun 2026) + £560m interim FY26 (paid 18 Sep 2026) = £1,382m!
            set_input(ws_cf, f"{col}23", -1382.0, FMT_NUM, "H1 2026 RNS Note 10: £822m final paid Jun 2026 + £560m interim paid Sep 2026")
            set_input(ws_cf, f"{col}24", -1578.0, FMT_NUM, "H1 2026 RNS Note 10: £1,578m special dividend (235p/sh) paid 20 Feb 2026 from Essential Home sale")
        else:
            set_formula(ws_cf, f"{col}23", f"=-'Income Statement'!{col}42*'Income Statement'!{col}31", FMT_NUM, is_link=True)
            set_input(ws_cf, f"{col}24", 0.0, FMT_NUM, "No additional special dividends assumed [ASSUMPTION]")
        set_formula(ws_cf, f"{col}25", f"=-Scenarios!{scol}25", FMT_NUM, is_link=True)
        set_formula(ws_cf, f"{col}27", f"='Income Statement'!{col}29", FMT_NUM, is_link=True)  # NCI dividend equals NCI net income -> NCI flat at £35m

        # Revolver / Debt Sweep (Minimum Cash Target = £950M; excess cash pays down debt up to LT debt!)
        # Cash Before Debt Financing = Beginning Cash + CFO + CFI + OrdDiv + SpecDiv + Buybacks + OtherFin
        min_cash = 950.0
        set_formula(ws_cf, f"{col}26",
                    f"=IF({col}32+{col}15+{col}21+{col}23+{col}24+{col}25+{col}27<{min_cash},"
                    f"{min_cash}-({col}32+{col}15+{col}21+{col}23+{col}24+{col}25+{col}27),"
                    f"-MIN('Balance Sheet'!{prev}31-2000,({col}32+{col}15+{col}21+{col}23+{col}24+{col}25+{col}27)-{min_cash}))",
                    FMT_NUM)
        set_input(ws_cf, f"{col}30", 0.0, FMT_NUM, "Constant FX assumption in forecast [ASSUMPTION]")
        set_formula(ws_cf, f"{col}32", f"={prev}33", FMT_NUM)

        # Balance Sheet Cash, Debt, Retained Earnings & NCI Roll-Forward (100% Closed Accounting Loop!)
        set_formula(ws_bs, f"{col}17", f"='Cash Flow Statement'!{col}33", FMT_NUM, is_link=True)
        # ST Debt held at £1,000m working CP/current maturity level; net debt change absorbed in LT Debt
        set_input(ws_bs, f"{col}25", 1000.0, FMT_NUM, "Normalized short-term borrowings & current lease liabilities [ASSUMPTION]")
        set_formula(ws_bs, f"{col}31", f"='Balance Sheet'!{prev}25+'Balance Sheet'!{prev}31+'Cash Flow Statement'!{col}26-{col}25", FMT_NUM, is_link=True)
        # Retained Earnings Roll-Forward (per Reckitt IFRS SOCIE: Prior RE + NI_Parent + SBC + OrdDiv + SpecDiv + Buybacks)
        set_formula(ws_bs, f"{col}37",
                    f"={prev}37+'Income Statement'!{col}30+'Income Statement'!{col}41+'Cash Flow Statement'!{col}23+'Cash Flow Statement'!{col}24+'Cash Flow Statement'!{col}25",
                    FMT_NUM, is_link=True)
        # NCI Roll-Forward: Prior NCI - IS!col29 (since IS!col29 is negative) + CF!col27 (negative div)
        set_formula(ws_bs, f"{col}39", f"={prev}39-'Income Statement'!{col}29+'Cash Flow Statement'!{col}27", FMT_NUM, is_link=True)

    # Subtotals & Checks across ALL 10 columns C..L on CF and BS
    for col in YCOLS:
        # CF Subtotals
        set_formula(ws_cf, f"{col}15", f"=SUM({col}7:{col}14)", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_cf, f"{col}19", f"=SUM({col}17:{col}18)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, f"{col}21", f"={col}19+{col}20", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, f"{col}28", f"=SUM({col}23:{col}27)", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, f"{col}31", f"={col}15+{col}21+{col}28+{col}30", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, f"{col}33", f"={col}32+{col}31", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_cf, f"{col}36", f"={col}15+{col}19", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)  # CapEx is negative -> CFO + CapEx = CFO - |CapEx|
        set_formula(ws_cf, f"{col}37", f"={col}36/'Income Statement'!{col}6", FMT_PCT, is_link=True)
        set_formula(ws_cf, f"{col}38", f"=IF('Income Statement'!{col}30=0,0,{col}36/'Income Statement'!{col}30)", FMT_PCT, is_link=True)
        set_formula(ws_cf, f"{col}39", f"={col}33-'Balance Sheet'!{col}17", FMT_DEC1, is_link=True, bold=True, fill=TOTAL_FILL, border=BORDER_BOX)

        # BS Subtotals
        set_formula(ws_bs, f"{col}13", f"=SUM({col}7:{col}12)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}19", f"=SUM({col}15:{col}18)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}20", f"={col}13+{col}19", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_bs, f"{col}26", f"=SUM({col}23:{col}25)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}32", f"=SUM({col}28:{col}31)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}33", f"={col}26+{col}32", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}38", f"=SUM({col}35:{col}37)", FMT_NUM, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}40", f"={col}38+{col}39", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, f"{col}41", f"={col}33+{col}40", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_bs, f"{col}42", f"={col}20-{col}41", FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
        set_formula(ws_bs, f"{col}45", f"={col}25+{col}31", FMT_NUM, bold=True)
        set_formula(ws_bs, f"{col}46", f"={col}45-{col}17", FMT_NUM, bold=True)
        set_formula(ws_bs, f"{col}47", f"={col}46/'Income Statement'!{col}39", FMT_MULT, is_link=True, bold=True)
        set_formula(ws_bs, f"{col}48", f"={col}15+{col}16-{col}23", FMT_NUM)
        set_formula(ws_bs, f"{col}49", f"={col}48/'Income Statement'!{col}6", FMT_PCT, is_link=True)

    ws_cf.column_dimensions["B"].width = 50
    ws_bs.column_dimensions["B"].width = 50
    for col in YCOLS:
        ws_cf.column_dimensions[col].width = 12.5
        ws_bs.column_dimensions[col].width = 12.5

    # =========================================================================
    # TAB 7: WACC (GBP Nominal Gross-Capitalization WACC Build)
    # =========================================================================
    style_banner(ws_wacc, 2, "RECKITT BENCKISER GROUP PLC — GBP NOMINAL GROSS-CAP WACC BUILD", 6, is_title=True)
    ws_wacc["B3"] = "Currency: GBP Nominal | As of Market Close 2026-11-27 | Gross-Cap Weights: E / (E + D + P) strictly bounded 0%-100%, sum = 100%"
    ws_wacc["B3"].font = FONT_ITALIC

    style_banner(ws_wacc, 5, "1. COST OF EQUITY (CAPM — GBP NOMINAL)", 6)
    style_col_headers(ws_wacc, 6, ["Component", "Value", "Units", "Source / Methodology"])
    set_label(ws_wacc, 7, "UK 10-Year Gilt Yield (Risk-Free Rate, Rf)")
    set_input(ws_wacc, "C7", 0.0517, FMT_PCT2, "UK 10-Year Government Bond (Gilt) Yield as of 2026-11-27/30 (Trading Economics: 5.17%-5.18%)")
    ws_wacc["D7"] = "%"; ws_wacc["E7"] = "Trading Economics UK 10Y Gilt (2026-11-30)"

    set_label(ws_wacc, 8, "Raw 5-Year Monthly Beta (RKT.L vs FTSE 100)")
    set_input(ws_wacc, "C8", 0.8314, "0.000", "60-month OLS regression of LSE: RKT.L vs ^FTSE ending Nov 2026 (yfinance)")
    ws_wacc["D8"] = "x"; ws_wacc["E8"] = "5Y Monthly Regression (n=60) RKT.L vs ^FTSE"

    set_label(ws_wacc, 9, "Blume-Adjusted Beta = (2/3)*Raw + (1/3)*1.0")
    set_formula(ws_wacc, "C9", "=(2/3)*C8+(1/3)*1", "0.000", bold=True)
    ws_wacc["D9"] = "x"; ws_wacc["E9"] = "Institutional Blume Mean-Reversion Adjustment"

    set_label(ws_wacc, 10, "GBP Mature-Market Equity Risk Premium (ERP)")
    set_input(ws_wacc, "C10", 0.0450, FMT_PCT2, "Mature-market UK/US Equity Risk Premium (Damodaran benchmark) [ASSUMPTION]")
    ws_wacc["D10"] = "%"; ws_wacc["E10"] = "Damodaran Mature-Market ERP [ASSUMPTION]"

    set_label(ws_wacc, 11, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, "C11", "=C7+C9*C10", FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc["D11"] = "%"; ws_wacc["E11"] = "CAPM Formula"

    style_banner(ws_wacc, 13, "2. COST OF DEBT (MOODY'S A3 STABLE / S&P A- STABLE)", 6)
    set_label(ws_wacc, 14, "A3 / A- Corporate Credit Spread over UK 10Y Gilt")
    set_input(ws_wacc, "C14", 0.0083, FMT_PCT2, "A3/A- 10Y GBP/blended investment-grade credit spread over UK 10Y Gilt; AR 2025 GBP 2031/2032 coupons 4.875%-5.000% [ASSUMPTION]")
    ws_wacc["D14"] = "%"; ws_wacc["E14"] = "Moody's A3 (Mar 2025) / S&P A- Stable Credit Spread"

    set_label(ws_wacc, 15, "Pre-Tax Marginal Cost of Debt (Kd = Rf + Spread)")
    set_formula(ws_wacc, "C15", "=C7+C14", FMT_PCT2, bold=True)
    ws_wacc["D15"] = "%"; ws_wacc["E15"] = "Blended Marginal Refinancing Cost (GBP Nominal)"

    set_label(ws_wacc, 16, "Long-Term Marginal Effective Tax Rate")
    set_input(ws_wacc, "C16", 0.2700, FMT_PCT2, "Reckitt reiterated long-term effective tax rate guidance of ~27% (Q3 2026 RNS, p. 3)")
    ws_wacc["D16"] = "%"; ws_wacc["E16"] = "Reckitt Q3 2026 RNS Guidance (~27% Long-Term ETR)"

    set_label(ws_wacc, 17, "After-Tax Cost of Debt (Kd * (1 - Tax))", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, "C17", "=C15*(1-C16)", FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc["D17"] = "%"; ws_wacc["E17"] = "Tax-Effected Cost of Debt"

    set_label(ws_wacc, 18, "Cost of Preferred Stock (Kp — None Outstanding)")
    set_input(ws_wacc, "C18", 0.0, FMT_PCT2, "Reckitt has £0 preferred stock (H1 2026 Balance Sheet)")
    ws_wacc["D18"] = "%"; ws_wacc["E18"] = "H1 2026 RNS Balance Sheet (£0 Preferred)"

    style_banner(ws_wacc, 20, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P, EXCL. NCI)", 6)
    set_label(ws_wacc, 21, "Diluted Equity Market Capitalization (E)")
    set_formula(ws_wacc, "C21", "=DCF!C10", FMT_GBP_M, is_link=True)
    ws_wacc["D21"] = "£m"; ws_wacc["E21"] = "Linked from DCF!C10 (634.56M diluted shs * £57.68)"

    set_label(ws_wacc, 22, "Total Gross Debt incl. IFRS 16 Leases (D)")
    set_formula(ws_wacc, "C22", "=DCF!C11", FMT_GBP_M, is_link=True)
    ws_wacc["D22"] = "£m"; ws_wacc["E22"] = "H1 2026 RNS Note 8 Total Borrowings (£10,163m)"

    set_label(ws_wacc, 23, "Preferred Stock (P)")
    set_formula(ws_wacc, "C23", "=DCF!C12", FMT_GBP_M, is_link=True)
    ws_wacc["D23"] = "£m"; ws_wacc["E23"] = "H1 2026 RNS Balance Sheet (£0m)"

    set_label(ws_wacc, 24, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, "C24", "=SUM(C21:C23)", FMT_GBP_M, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc["D24"] = "£m"; ws_wacc["E24"] = "Total Capitalization"

    set_label(ws_wacc, 25, "Equity Weight (E / Total Cap)")
    set_formula(ws_wacc, "C25", "=C21/C24", FMT_PCT2)
    ws_wacc["D25"] = "%"; ws_wacc["E25"] = "Bounded 0%-100%"

    set_label(ws_wacc, 26, "Debt Weight (D / Total Cap)")
    set_formula(ws_wacc, "C26", "=C22/C24", FMT_PCT2)
    ws_wacc["D26"] = "%"; ws_wacc["E26"] = "Bounded 0%-100%"

    set_label(ws_wacc, 27, "Preferred Weight (P / Total Cap)")
    set_formula(ws_wacc, "C27", "=C23/C24", FMT_PCT2)
    ws_wacc["D27"] = "%"; ws_wacc["E27"] = "Bounded 0%-100%"

    set_label(ws_wacc, 28, "Capitalization Weight Sum Check (= 100.00%)", bold=True)
    set_formula(ws_wacc, "C28", "=SUM(C25:C27)", FMT_PCT2, bold=True)
    ws_wacc["D28"] = "%"; ws_wacc["E28"] = "Must equal 100.00%"

    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_wacc, "C30", "=C11*C25+C17*C26+C18*C27", FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc["D30"] = "%"; ws_wacc["E30"] = "Cross-check: AR 2025 Note 9 Core pre-tax WACC 10.5% (~7.9% post-tax)"

    ws_wacc.column_dimensions["B"].width = 46
    ws_wacc.column_dimensions["C"].width = 16
    ws_wacc.column_dimensions["D"].width = 8
    ws_wacc.column_dimensions["E"].width = 52

    # =========================================================================
    # TAB 8: DCF (5-Year Explicit FY27E-FY31E, EOY Discounting, Bridge & 2x 5x5 SUMPRODUCT Sensitivity)
    # =========================================================================
    style_banner(ws_dcf, 2, "RECKITT BENCKISER GROUP PLC — DISCOUNTED CASH FLOW (DCF) VALUATION (GBP £m)", 9, is_title=True)
    ws_dcf["B3"] = "Discounting: Strict End-of-Year (EOY, t = 1..5) | SBC Strictly Expensed in EBIT & UFCF | Valuation Date: 2026-11-27"
    ws_dcf["B3"].font = FONT_ITALIC

    set_label(ws_dcf, 4, "Active Scenario Case (Linked to Scenarios!C5)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    set_formula(ws_dcf, "C4", "=Scenarios!C5", FMT_INT, is_link=True, bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    set_formula(ws_dcf, "D4", '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    ws_dcf["D4"].alignment = Alignment(horizontal="center", vertical="center")

    # Section 1: Market, Capitalization & Valuation Parameters (Rows 6-18)
    style_banner(ws_dcf, 6, "1. MARKET SNAPSHOT, CAPITAL STRUCTURE & DISCOUNT PARAMETERS (AS OF 2026-11-27)", 9)
    set_label(ws_dcf, 7, "Current Ordinary Share Price (LSE: RKT.L, £ / share)")
    set_input(ws_dcf, "C7", 57.68, FMT_GBP, "LSE: RKT.L closing price 5,768p (£57.68) on 2026-11-27 (Yahoo Finance / LSE)")
    set_label(ws_dcf, 8, "Basic Ordinary Shares Outstanding (M, TVR 27 Nov 2026)")
    set_input(ws_dcf, "C8", 632.7624, FMT_DEC1, "RNS Purchase of Own Shares (30 Nov 2026): 632,762,428 voting shares ex-treasury")
    set_label(ws_dcf, 9, "Fully Diluted Ordinary Shares (M, Basic + 1.80M TSM Awards)")
    set_formula(ws_dcf, "C9", "=C8+1.80", FMT_DEC1, bold=True)
    ws_dcf["D9"] = "H1 2026 Note 7 TSM dilution: 1.4M Exec Awards + 0.4M Sharesave = 1.80M"
    ws_dcf["D9"].font = FONT_ITALIC
    set_label(ws_dcf, 10, "Diluted Market Capitalization (£m)", bold=True)
    set_formula(ws_dcf, "C10", "=C7*C9", FMT_GBP_M, bold=True)
    set_label(ws_dcf, 11, "Total Gross Debt incl. IFRS 16 Leases (H1 2026A, £m)")
    set_input(ws_dcf, "C11", 10163.0, FMT_GBP_M, "H1 2026 RNS Note 8 (p. 26): ST £2,695m + LT £7,468m = £10,163m")
    set_label(ws_dcf, 12, "Preferred Stock (£m)")
    set_input(ws_dcf, "C12", 0.0, FMT_GBP_M, "H1 2026 RNS Balance Sheet: £0m")
    set_label(ws_dcf, 13, "Non-Controlling Interests (H1 2026A, £m)")
    set_input(ws_dcf, "C13", 35.0, FMT_GBP_M, "H1 2026 RNS Balance Sheet (p. 20): £35m")
    set_label(ws_dcf, 14, "Cash & Cash Equivalents (H1 2026A, ex-Russia HFS, £m)")
    set_input(ws_dcf, "C14", 878.0, FMT_GBP_M, "H1 2026 RNS Balance Sheet (p. 20): £878m (excludes £119m Russia HFS cash)")
    set_label(ws_dcf, 15, "Equity Investments & 30% Vestacy Stake (H1 2026A, £m)")
    set_input(ws_dcf, "C15", 158.0, FMT_GBP_M, "H1 2026 RNS Balance Sheet (p. 20): £158m (£48m 30% Vestacy + £110m equity instruments)")
    set_label(ws_dcf, 16, "Current Enterprise Value (Market Cap + Debt + Pref + NCI - Cash - EqInv, £m)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, "C16", "=C10+C11+C12+C13-C14-C15", FMT_GBP_M, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Right side of Section 1: Discounting & FX Parameters (Cols F-G)
    set_label(ws_dcf, 7, "WACC (Linked from WACC!C30)", col=6, bold=True)
    set_formula(ws_dcf, "G7", "=WACC!C30", FMT_PCT2, is_link=True, bold=True, fill=TOTAL_FILL)
    set_label(ws_dcf, 8, "Terminal Growth Rate (g)", col=6, bold=True)
    set_formula(ws_dcf, "G8", "=Scenarios!F90", FMT_PCT2, is_link=True, bold=True, fill=TOTAL_FILL)
    set_label(ws_dcf, 9, "Terminal Exit EV/EBITDA Multiple (x)", col=6, bold=True)
    set_formula(ws_dcf, "G9", "=Scenarios!F91", FMT_MULT, is_link=True, bold=True)
    set_label(ws_dcf, 10, "Vestacy Vendor Loan Note FV (H1 26 Note 12, £m)", col=6)
    set_input(ws_dcf, "G10", 236.0, FMT_GBP_M, "H1 2026 RNS Note 12 (p. 28): £236m fair value of US$300m 9%-12% VLN due 2034")
    set_label(ws_dcf, 11, "Probability-Weighted NEC Litigation Reserve (£m)", col=6, bold=True)
    set_formula(ws_dcf, "G11", "=Scenarios!F93", FMT_GBP_M, is_link=True, bold=True)
    set_label(ws_dcf, 12, "Spot GBP/USD FX Rate (2026-11-27)", col=6)
    set_input(ws_dcf, "G12", 1.310736, "0.0000", "GBPUSD=X closing rate on 2026-11-27 (Yahoo Finance)")
    set_label(ws_dcf, 13, "ADR Conversion Ratio (RBGLY ADRs per 1 RKT.L Ord)", col=6)
    set_input(ws_dcf, "G13", 5.0, "0.0", "Reckitt AR 2025 (p. 211): 5 RBGLY ADRs = 1 RKT.L ordinary share")
    set_label(ws_dcf, 14, "Current ADR Price (OTCMKTS: RBGLY, $ / ADR)", col=6)
    set_input(ws_dcf, "G14", 15.25, FMT_USD, "OTCMKTS: RBGLY closing price on 2026-11-27 (Yahoo Finance)")
    set_label(ws_dcf, 15, "Valuation / Market Close Date", col=6)
    set_input(ws_dcf, "G15", "2026-11-27", "@", "Market close Friday 2026-11-27; Report Date 2026-11-30")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (FY2027E-FY2031E, Cols C..G = IS/CF Cols H..L)
    style_banner(ws_dcf, 19, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (FY2027E - FY2031E, GBP £m)", 9)
    style_col_headers(ws_dcf, 20, ["DCF Cash Flow Line (GBP £m)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    dcf_cols = ["C", "D", "E", "F", "G"]  # Maps to IS/CF cols H, I, J, K, L
    src_cols = ["H", "I", "J", "K", "L"]
    scen_cols = ["D", "E", "F", "G", "H"]  # FY27E..FY31E on Scenarios

    set_label(ws_dcf, 21, "Net Revenue")
    set_label(ws_dcf, 22, "IFRS Operating Profit (EBIT — SBC & FFG Restructuring Expensed)", bold=True)
    set_label(ws_dcf, 23, "IFRS EBIT Margin (%)", italic=True)
    set_label(ws_dcf, 24, "Less: Cash Taxes on EBIT (= EBIT * Marginal Tax Rate)")
    set_label(ws_dcf, 25, "Net Operating Profit After Tax (NOPAT)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_dcf, 26, "Plus: Depreciation & Amortization")
    set_label(ws_dcf, 27, "Less: Capital Expenditure (PP&E + Software Intangibles)")
    set_label(ws_dcf, 28, "Less: Change in Net Working Capital (Cash Inflow Positive / Outflow Negative)")
    set_label(ws_dcf, 29, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_dcf, 30, "UFCF Margin (% of Revenue)", italic=True)
    set_label(ws_dcf, 31, "Memo: IFRS EBITDA (for Exit Multiple Terminal Value)", italic=True)
    set_label(ws_dcf, 32, "Discount Period (End-of-Year Convention: t = 1..5)")
    set_label(ws_dcf, 33, "Discount Factor = 1 / (1 + WACC)^t")
    set_label(ws_dcf, 34, "Present Value of Explicit UFCF (£m)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    for idx, (dc, sc, scc) in enumerate(zip(dcf_cols, src_cols, scen_cols)):
        set_formula(ws_dcf, f"{dc}21", f"='Income Statement'!{sc}6", FMT_NUM, is_link=True)
        set_formula(ws_dcf, f"{dc}22", f"='Income Statement'!{sc}17", FMT_NUM, is_link=True, bold=True)
        set_formula(ws_dcf, f"{dc}23", f"={dc}22/{dc}21", FMT_PCT)
        set_formula(ws_dcf, f"{dc}24", f"=-{dc}22*Scenarios!{scc}24", FMT_NUM, is_link=True)
        set_formula(ws_dcf, f"{dc}25", f"={dc}22+{dc}24", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, f"{dc}26", f"='Income Statement'!{sc}36", FMT_NUM, is_link=True)
        set_formula(ws_dcf, f"{dc}27", f"='Cash Flow Statement'!{sc}19", FMT_NUM, is_link=True)  # Already negative
        set_formula(ws_dcf, f"{dc}28", f"=SUM('Cash Flow Statement'!{sc}11:{sc}13)", FMT_NUM, is_link=True)  # Cash flow sign: inflow +, outflow -
        set_formula(ws_dcf, f"{dc}29", f"={dc}25+{dc}26+{dc}27+{dc}28", FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_formula(ws_dcf, f"{dc}30", f"={dc}29/{dc}21", FMT_PCT)
        set_formula(ws_dcf, f"{dc}31", f"='Income Statement'!{sc}37", FMT_NUM, is_link=True)
        set_input(ws_dcf, f"{dc}32", float(idx + 1), "0.0", "Strict End-of-Year (EOY) discounting convention (t = 1..5)")
        set_formula(ws_dcf, f"{dc}33", f"=1/(1+$G$7)^{dc}32", "0.0000")
        set_formula(ws_dcf, f"{dc}34", f"={dc}29*{dc}33", FMT_NUM, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_formula(ws_dcf, "H21", "=(G21/C21)^(1/4)-1", FMT_PCT)
    set_formula(ws_dcf, "H22", "=(G22/C22)^(1/4)-1", FMT_PCT)
    set_formula(ws_dcf, "H29", "=SUM(C29:G29)", FMT_NUM, bold=True)
    set_formula(ws_dcf, "H34", "=SUM(C34:G34)", FMT_NUM, bold=True, fill=SUBHDR_FILL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 36-57)
    style_banner(ws_dcf, 36, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (GBP £m)", 9)
    style_col_headers(ws_dcf, 37, ["Valuation Bridge Component", "Perpetuity Growth (PGR)", "Exit EV/EBITDA Multiple", "Notes / Provenance"])

    set_label(ws_dcf, 38, "PV of Explicit 5-Year UFCFs (FY2027E - FY2031E)")
    set_formula(ws_dcf, "C38", "=SUM(C34:G34)", FMT_GBP_M)
    set_formula(ws_dcf, "D38", "=SUM(C34:G34)", FMT_GBP_M)
    ws_dcf["E38"] = "Sum of EOY-discounted FY27E-FY31E UFCFs (SBC expensed)"

    set_label(ws_dcf, 39, "Undiscounted Terminal Value (FY2031E)")
    set_formula(ws_dcf, "C39", "=G29*(1+$G$8)/($G$7-$G$8)", FMT_GBP_M)
    set_formula(ws_dcf, "D39", "=G31*$G$9", FMT_GBP_M)
    ws_dcf["E39"] = "PGR: UFCF_5*(1+g)/(WACC-g) | Exit: FY31E IFRS EBITDA * Exit Multiple"

    set_label(ws_dcf, 40, "PV of Terminal Value (EOY Discounted at t = 5.0)", bold=True)
    set_formula(ws_dcf, "C40", "=C39/(1+$G$7)^$G$32", FMT_GBP_M, bold=True)
    set_formula(ws_dcf, "D40", "=D39/(1+$G$7)^$G$32", FMT_GBP_M, bold=True)
    ws_dcf["E40"] = "Strict EOY discounting (1 + WACC)^5"

    set_label(ws_dcf, 41, "Implied Enterprise Value (EV)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, "C41", "=C38+C40", FMT_GBP_M, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, "D41", "=D38+D40", FMT_GBP_M, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf["E41"] = "PV(Explicit UFCF) + PV(Terminal Value)"

    set_label(ws_dcf, 42, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", italic=True)
    set_formula(ws_dcf, "C42", "=C40/C41", FMT_PCT)
    set_formula(ws_dcf, "D42", "=D40/D41", FMT_PCT)
    ws_dcf["E42"] = "Diagnostic only (never tune WACC/g to force 50-70%)"

    set_label(ws_dcf, 43, "Implied Terminal Exit EV/EBITDA (PGR) / Implied Terminal g (Exit)", italic=True)
    set_formula(ws_dcf, "C43", "=C39/G31", FMT_MULT)
    set_formula(ws_dcf, "D43", "=(D39*$G$7-G29)/(D39+G29)", FMT_PCT2)
    ws_dcf["E43"] = "Cross-check between PGR and Exit Multiple terminal values"

    # Equity Bridge Rows 44-55
    bridge_lines = [
        (44, "Less: Total Gross Debt incl. Leases (H1 2026A)", "=-$C$11", "H1 2026 RNS Note 8 (£10,163m)"),
        (45, "Less: Preferred Stock", "=-$C$12", "£0m outstanding"),
        (46, "Less: Non-Controlling Interests (H1 2026A)", "=-$C$13", "H1 2026 RNS Balance Sheet (£35m)"),
        (47, "Plus: Cash & Cash Equivalents (H1 2026A, ex-Russia HFS)", "=$C$14", "H1 2026 RNS Balance Sheet (£878m)"),
        (48, "Plus: Equity Investments & 30% Vestacy Stake", "=$C$15", "H1 2026 RNS Balance Sheet (£158m)"),
        (49, "Plus: Vestacy Vendor Loan Note Fair Value (Note 12)", "=$G$10", "H1 2026 RNS Note 12 (£236m FV; 9%-12% PIK/cash due 2034)"),
        (50, "Less: Probability-Weighted NEC Litigation Reserve [ASSUMPTION]", "=-$G$11", "Live Case toggle: Bear £1,500m / Base £500m / Bull £200m"),
    ]
    for r, lbl, form, note in bridge_lines:
        set_label(ws_dcf, r, lbl, bold=(r == 50))
        set_formula(ws_dcf, f"C{r}", form, FMT_GBP_M, bold=(r == 50))
        set_formula(ws_dcf, f"D{r}", form, FMT_GBP_M, bold=(r == 50))
        ws_dcf[f"E{r}"] = note; ws_dcf[f"E{r}"].font = FONT_ITALIC

    set_label(ws_dcf, 51, "Implied Equity Value (£m)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, "C51", "=C41+SUM(C44:C50)", FMT_GBP_M, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, "D51", "=D41+SUM(D44:D50)", FMT_GBP_M, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 52, "Fully Diluted Ordinary Shares (M)")
    set_formula(ws_dcf, "C52", "=$C$9", FMT_DEC1)
    set_formula(ws_dcf, "D52", "=$C$9", FMT_DEC1)

    set_label(ws_dcf, 53, "Implied Share Price — LSE: RKT.L (£ / Ordinary Share)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, "C53", "=C51/C52", FMT_GBP, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, "D53", "=D51/D52", FMT_GBP, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_dcf, 54, "Implied Upside / (Downside) vs. Current RKT.L (£57.68)", bold=True)
    set_formula(ws_dcf, "C54", "=C53/$C$7-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, "D54", "=D53/$C$7-1", FMT_PCT, bold=True)

    set_label(ws_dcf, 55, "Implied 1/5th ADR Price — OTCMKTS: RBGLY ($ / ADR)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, "C55", "=C53*$G$12/$G$13", FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, "D55", "=D53*$G$12/$G$13", FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC vs Terminal Growth (g) (Rows 58-65)
    # ZERO Excel What-If Data Tables — pure SUMPRODUCT live DCF recalculation!
    style_banner(ws_dcf, 58, "4. SENSITIVITY ANALYSIS — DCF PERPETUITY GROWTH: WACC vs. TERMINAL GROWTH (g) (£ / RKT.L SHARE)", 9)
    ws_dcf["B59"] = "WACC \\ Terminal g"
    ws_dcf["B59"].font = FONT_HDR; ws_dcf["B59"].fill = SUBHDR_FILL; ws_dcf["B59"].alignment = Alignment(horizontal="center")

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    sc_cols = ["C", "D", "E", "F", "G"]
    for idx, off in enumerate(g_offsets):
        col = sc_cols[idx]
        expr = "=$G$8" if off == 0 else (f"=$G$8+{off:.4f}" if off > 0 else f"=$G$8{off:.4f}")
        set_formula(ws_dcf, f"{col}59", expr, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)
    for r_idx, w_off in enumerate(w_offsets):
        r = 60 + r_idx
        expr = "=$G$7" if w_off == 0 else (f"=$G$7+{w_off:.4f}" if w_off > 0 else f"=$G$7{w_off:.4f}")
        set_formula(ws_dcf, f"B{r}", expr, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)
        for c_idx, col in enumerate(sc_cols):
            is_center = (r_idx == 2 and c_idx == 2)
            # Full exact EOY SUMPRODUCT DCF recalculation:
            f_str = (
                f'=IF($B{r}<={col}$59,"NM",'
                f'(SUMPRODUCT($C$29:$G$29,1/(1+$B{r})^$C$32:$G$32)'
                f'+($G$29*(1+{col}$59)/($B{r}-{col}$59))/(1+$B{r})^$G$32'
                f'+SUM($C$44:$C$50))/$C$52)'
            )
            set_formula(ws_dcf, f"{col}{r}", f_str, FMT_GBP, bold=is_center,
                        fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple (Rows 67-74)
    style_banner(ws_dcf, 67, "5. SENSITIVITY ANALYSIS — DCF EXIT MULTIPLE: WACC vs. TERMINAL EV/EBITDA (£ / RKT.L SHARE)", 9)
    ws_dcf["B68"] = "WACC \\ Exit EV/EBITDA"
    ws_dcf["B68"].font = FONT_HDR; ws_dcf["B68"].fill = SUBHDR_FILL; ws_dcf["B68"].alignment = Alignment(horizontal="center")

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, off in enumerate(m_offsets):
        col = sc_cols[idx]
        expr = "=$G$9" if off == 0 else (f"=$G$9+{off:.1f}" if off > 0 else f"=$G$9{off:.1f}")
        set_formula(ws_dcf, f"{col}68", expr, FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)
    for r_idx, w_off in enumerate(w_offsets):
        r = 69 + r_idx
        expr = "=$G$7" if w_off == 0 else (f"=$G$7+{w_off:.4f}" if w_off > 0 else f"=$G$7{w_off:.4f}")
        set_formula(ws_dcf, f"B{r}", expr, FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)
        for c_idx, col in enumerate(sc_cols):
            is_center = (r_idx == 2 and c_idx == 2)
            f_str = (
                f'=(SUMPRODUCT($C$29:$G$29,1/(1+$B{r})^$C$32:$G$32)'
                f'+($G$31*{col}$68)/(1+$B{r})^$G$32'
                f'+SUM($D$44:$D$50))/$D$52'
            )
            set_formula(ws_dcf, f"{col}{r}", f_str, FMT_GBP, bold=is_center,
                        fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    ws_dcf.column_dimensions["B"].width = 48
    for col in ["C", "D", "E", "F", "G", "H"]:
        ws_dcf.column_dimensions[col].width = 16

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (10 Live Global Consumer Health & Staples Peers)
    # =========================================================================
    peers_data = json.loads(PEERS_JSON.read_text())["peers"]
    style_banner(ws_comp, 2, "GLOBAL CONSUMER HEALTH & HOUSEHOLD STAPLES — COMPARABLE COMPANY ANALYSIS", 13, is_title=True)
    ws_comp["B3"] = "As of Market Close 2026-11-27 | All financial values currency-aligned to GBP (£m) via spot FX (GBP/USD 1.3107, EUR/GBP 0.8369, SEK/GBP 0.0747) | Note: KVUE acquired by KMB on 2026-11-02 (~14.0x EBITDA)."
    ws_comp["B3"].font = FONT_ITALIC

    style_banner(ws_comp, 5, "OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (GBP £m)", 13)
    style_col_headers(ws_comp, 6, [
        "Company", "Ticker", "Market Cap (£m)", "Enterprise Value (£m)", "LTM Revenue (£m)",
        "Gross Margin %", "LTM EBITDA (£m)", "EBITDA Margin %", "LTM EV/Rev", "LTM EV/EBITDA",
        "Forward P/E", "Div Yield %"
    ])

    for i, p in enumerate(peers_data):
        r = 7 + i
        set_label(ws_comp, r, p["name"])
        ws_comp[f"C{r}"] = p["ticker"]; ws_comp[f"C{r}"].alignment = Alignment(horizontal="center")
        set_input(ws_comp, f"D{r}", round(p["mc_gbp_m"], 1), FMT_NUM, f"Yahoo Finance as of 2026-11-27 converted to GBP (£m)")
        set_input(ws_comp, f"E{r}", round(p["ev_gbp_m"], 1), FMT_NUM, f"Market Cap + Gross Debt - Cash in GBP (£m) as of 2026-11-27")
        set_input(ws_comp, f"F{r}", round(p["rev_gbp_m"], 1), FMT_NUM, f"LTM Revenue converted to GBP (£m) via Yahoo Finance")
        set_input(ws_comp, f"G{r}", round(p["gm"] or 0, 4), FMT_PCT, f"LTM Gross Margin per Yahoo Finance (2026-11-27)")
        set_input(ws_comp, f"H{r}", round(p["ebitda_gbp_m"], 1), FMT_NUM, f"LTM EBITDA converted to GBP (£m) via Yahoo Finance")
        set_formula(ws_comp, f"I{r}", f"=IF(F{r}<=0,\"NM\",H{r}/F{r})", FMT_PCT)
        set_formula(ws_comp, f"J{r}", f"=IF(F{r}<=0,\"NM\",E{r}/F{r})", FMT_MULT)
        set_formula(ws_comp, f"K{r}", f"=IF(H{r}<=0,\"NM\",E{r}/H{r})", FMT_MULT)
        set_input(ws_comp, f"L{r}", round(p["fwd_pe"] or 0, 2), FMT_MULT, f"Consensus Forward P/E per Yahoo Finance (2026-11-27)")
        set_input(ws_comp, f"M{r}", round((p["div_yield"] or 0) / 100.0, 4), FMT_PCT, f"Trailing/Indicated Dividend Yield per Yahoo Finance (2026-11-27)")

    # Blank separator row 17, then Mandatory Statistics Block Rows 18-22 (Max, 75th, Median, 25th, Min)
    stats_rows = [
        (18, "Maximum", "MAX", None),
        (19, "75th Percentile", "QUARTILE", 3),
        (20, "Median (Peer Benchmark)", "MEDIAN", None),
        (21, "25th Percentile", "QUARTILE", 1),
        (22, "Minimum", "MIN", None),
    ]
    for r, lbl, fn, q_arg in stats_rows:
        is_med = (r == 20)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        set_label(ws_comp, r, lbl, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        ws_comp[f"C{r}"].fill = fill
        for col_i in range(4, 14):
            col = get_column_letter(col_i)
            ws_comp[f"{col}{r}"].fill = fill
            if col in ("D", "E", "F", "H"):
                ws_comp[f"{col}{r}"] = "—"
                ws_comp[f"{col}{r}"].alignment = Alignment(horizontal="right")
                continue
            fmt = FMT_PCT if col in ("G", "I", "M") else FMT_MULT
            rng = f"{col}7:{col}16"
            expr = f"={fn}({rng},{q_arg})" if q_arg else f"={fn}({rng})"
            set_formula(ws_comp, f"{col}{r}", expr, fmt, bold=is_med, fill=fill,
                        border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Subject Company Comparison Row (Row 24 — Live linked to Reckitt FY27E model!)
    set_label(ws_comp, 24, "Reckitt Benckiser (FY2027E Model — Current Market)", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    ws_comp["C24"] = "RKT.L / RBGLY"; ws_comp["C24"].font = FONT_HDR; ws_comp["C24"].fill = SUBHDR_FILL; ws_comp["C24"].alignment = Alignment(horizontal="center")
    set_formula(ws_comp, "D24", "=DCF!C10", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "E24", "=DCF!C16", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "F24", "='Income Statement'!H6", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "G24", "='Income Statement'!H9", FMT_PCT, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "H24", "='Income Statement'!H37", FMT_NUM, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "I24", "=H24/F24", FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "J24", "=E24/F24", FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "K24", "=E24/H24", FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "L24", "=DCF!C7/'Income Statement'!H33", FMT_MULT, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, "M24", "='Income Statement'!G42/DCF!C7", FMT_PCT, is_link=True, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Comps-Implied Valuation Block (Rows 26-34) — Applies Active Case / Peer Median EV/EBITDA to Reckitt FY27E IFRS EBITDA
    style_banner(ws_comp, 26, "COMPS-IMPLIED RECKITT VALUATION (APPLIED TO FY2027E IFRS EBITDA, GBP £m)", 13)
    style_col_headers(ws_comp, 27, ["Comps Valuation Metric", "25th Pctile (Low)", "Active / Peer Median", "75th Pctile (High)", "Notes"])
    set_label(ws_comp, 28, "Reckitt FY2027E IFRS EBITDA (£m, SBC & FFG Expensed)")
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}28", "='Income Statement'!H37", FMT_GBP_M, is_link=True)
    ws_comp["F28"] = "Apples-to-apples IFRS EBITDA (peer EBITDA is GAAP/IFRS)"

    set_label(ws_comp, 29, "Applied EV / EBITDA Multiple (x)")
    set_formula(ws_comp, "C29", "=K21", FMT_MULT)           # 25th pctile (~12.2x)
    set_formula(ws_comp, "D29", "=Scenarios!F92", FMT_MULT, is_link=True, bold=True)  # Bear 12.5x / Base 14.4x (=peer median) / Bull 16.0x
    set_formula(ws_comp, "E29", "=K19", FMT_MULT)           # 75th pctile (~16.9x)
    ws_comp["F29"] = "Base = 10-Peer Median 14.4x (matches Kenvue 14.0x M&A deal)"

    set_label(ws_comp, 30, "Implied Enterprise Value (£m)", bold=True)
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}30", f"={c}28*{c}29", FMT_GBP_M, bold=True)

    set_label(ws_comp, 31, "Net Debt, Vestacy & NEC Litigation Bridge (£m)")
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}31", "=SUM(DCF!$C$44:$C$50)", FMT_GBP_M, is_link=True)
    ws_comp["F31"] = "Identical Enterprise-to-Equity bridge as DCF (incl. NEC reserve)"

    set_label(ws_comp, 32, "Implied Equity Value (£m)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}32", f"={c}30+{c}31", FMT_GBP_M, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_comp, 33, "Implied Share Price — LSE: RKT.L (£ / Ordinary Share)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}33", f"={c}32/DCF!$C$52", FMT_GBP, is_link=True, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_comp, 34, "Implied 1/5th ADR Price — OTCMKTS: RBGLY ($ / ADR)", bold=True)
    for c in ("C", "D", "E"):
        set_formula(ws_comp, f"{c}34", f"={c}33*DCF!$G$12/DCF!$G$13", FMT_USD, is_link=True, bold=True)

    ws_comp.column_dimensions["B"].width = 34
    ws_comp.column_dimensions["C"].width = 14
    for col_i in range(4, 14):
        ws_comp.column_dimensions[get_column_letter(col_i)].width = 13.5

    # =========================================================================
    # TAB 1: VALUATION SUMMARY (Executive Summary, Dual RKT.L GBP & RBGLY USD 5:1 ADR)
    # =========================================================================
    style_banner(ws_val, 2, "RECKITT BENCKISER GROUP PLC (LSE: RKT.L / OTCMKTS: RBGLY) — VALUATION SUMMARY", 8, is_title=True)
    ws_val["B3"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    ws_val["B3"].font = FONT_ITALIC

    # Headline Rating & Dual-Listing Box (Rows 5-16)
    style_banner(ws_val, 5, "1. HEADLINE INVESTMENT RATING & DUAL-LISTING SUMMARY (5 RBGLY ADRs = 1 RKT.L ORDINARY SHARE)", 8)
    style_col_headers(ws_val, 6, ["Headline Metric", "LSE: RKT.L (GBP £)", "OTCMKTS: RBGLY (USD $)", "Notes / Basis"])

    set_label(ws_val, 7, "Recommendation (Standardized: Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    set_formula(ws_val, "C7", '=IF(C10>=0.15,"BUY",IF(C10<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    ws_val["C7"].alignment = Alignment(horizontal="center")
    set_formula(ws_val, "D7", "=C7", "@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    ws_val["D7"].alignment = Alignment(horizontal="center")
    ws_val["E7"] = "Based on 12M Price Return (excl. ~3.8% dividend yield)"

    set_label(ws_val, 8, "Current Share Price (Market Close 2026-11-27)")
    set_formula(ws_val, "C8", "=DCF!C7", FMT_GBP, is_link=True, bold=True)
    set_formula(ws_val, "D8", "=DCF!G14", FMT_USD, is_link=True, bold=True)
    ws_val["E8"] = "RKT.L 5,768p (£57.68) | RBGLY $15.25 (FX-implied parity $15.12)"

    set_label(ws_val, 9, "12-Month Target Price (Unrounded Blended)", bold=True)
    set_formula(ws_val, "C9", "=C24", FMT_GBP, bold=True)
    set_formula(ws_val, "D9", "=C9*DCF!G12/DCF!G13", FMT_USD, is_link=True, bold=True)
    ws_val["E9"] = "50% DCF PGR + 25% DCF Exit Multiple + 25% Global Peer Comps"

    set_label(ws_val, 10, "Implied 12M Price Return (%) — vs. Current Price", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, "C10", "=C11/C8-1", FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, "D10", "=D11/D8-1", FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_val["E10"] = "Computed strictly from Rounded Headline Target / Current Price - 1"

    set_label(ws_val, 11, "12-Month Target Price (Headline Rounded to £0.50 / $0.05)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "C11", "=ROUND(C9*2,0)/2", FMT_GBP, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "D11", "=ROUND(C11*DCF!G12/DCF!G13*20,0)/20", FMT_USD, is_link=True, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val["E11"] = "GBP Target * 1.310736 GBP/USD / 5 ADRs per Ordinary Share"

    set_label(ws_val, 12, "Indicated FY2026E Dividend Yield (%) & Implied Total Return (%)")
    set_formula(ws_val, "C12", "='Income Statement'!G42/C8", FMT_PCT, is_link=True)
    set_formula(ws_val, "D12", "=C10+C12", FMT_PCT, bold=True)
    ws_val["E12"] = "Col C: Dividend Yield (~3.8%) | Col D: Implied 12M Total Return (Price + Div)"

    set_label(ws_val, 13, "Diluted Market Capitalization (M)")
    set_formula(ws_val, "C13", "=DCF!C10", FMT_GBP_M, is_link=True)
    set_formula(ws_val, "D13", "=C13*DCF!G12", "$#,##0", is_link=True)
    ws_val["E13"] = "634.56M Diluted Ordinary Shares (3,172.8M ADR equivalent)"

    set_label(ws_val, 14, "Current Enterprise Value (M)")
    set_formula(ws_val, "C14", "=DCF!C16", FMT_GBP_M, is_link=True)
    set_formula(ws_val, "D14", "=C14*DCF!G12", "$#,##0", is_link=True)
    ws_val["E14"] = "Market Cap + Gross Debt £10,163m + NCI £35m - Cash £878m - EqInv £158m"

    set_label(ws_val, 15, "Active Scenario & GBP WACC / Terminal Growth (g)")
    set_formula(ws_val, "C15", "=DCF!G7", FMT_PCT2, is_link=True, bold=True)
    set_formula(ws_val, "D15", "=DCF!G8", FMT_PCT2, is_link=True, bold=True)
    ws_val["E15"] = "Col C: GBP WACC | Col D: Active Terminal Growth Rate (g)"

    # Section 2: Methodology Weighting & Reconciliation (Rows 18-25)
    style_banner(ws_val, 18, "2. BLENDED VALUATION METHODOLOGY RECONCILIATION (ACTIVE CASE)", 8)
    style_col_headers(ws_val, 19, ["Valuation Methodology", "Implied RKT.L (£)", "Implied RBGLY ($)", "Weight (%)", "Weighted RKT.L (£)", "Implied EV (£m)"])

    set_label(ws_val, 20, "DCF — Perpetuity Growth Method (WACC 8.12%, g 2.50%)")
    set_formula(ws_val, "C20", "=DCF!C53", FMT_GBP, is_link=True)
    set_formula(ws_val, "D20", "=DCF!C55", FMT_USD, is_link=True)
    set_input(ws_val, "E20", 0.50, FMT_PCT, "Primary intrinsic methodology weight (50%)")
    set_formula(ws_val, "F20", "=C20*E20", FMT_GBP)
    set_formula(ws_val, "G20", "=DCF!C41", FMT_GBP_M, is_link=True)

    set_label(ws_val, 21, "DCF — Terminal Exit Multiple (FY31E EBITDA * 14.0x)")
    set_formula(ws_val, "C21", "=DCF!D53", FMT_GBP, is_link=True)
    set_formula(ws_val, "D21", "=DCF!D55", FMT_USD, is_link=True)
    set_input(ws_val, "E21", 0.25, FMT_PCT, "Secondary intrinsic exit-multiple cross-check weight (25%)")
    set_formula(ws_val, "F21", "=C21*E21", FMT_GBP)
    set_formula(ws_val, "G21", "=DCF!D41", FMT_GBP_M, is_link=True)

    set_label(ws_val, 22, "Comparable Companies (10-Peer Median 14.4x FY27E EBITDA)")
    set_formula(ws_val, "C22", "='Comparable Companies'!D33", FMT_GBP, is_link=True)
    set_formula(ws_val, "D22", "='Comparable Companies'!D34", FMT_USD, is_link=True)
    set_input(ws_val, "E22", 0.25, FMT_PCT, "Relative market valuation weight (25%)")
    set_formula(ws_val, "F22", "=C22*E22", FMT_GBP)
    set_formula(ws_val, "G22", "='Comparable Companies'!D30", FMT_GBP_M, is_link=True)

    set_label(ws_val, 24, "Blended Intrinsic / Target Price (Weighted Average)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "C24", "=SUM(F20:F22)", FMT_GBP, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "D24", "=C24*DCF!G12/DCF!G13", FMT_USD, is_link=True, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "E24", "=SUM(E20:E22)", FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "F24", "=SUM(F20:F22)", FMT_GBP, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, "G24", "=G20*E20+G21*E21+G22*E22", FMT_GBP_M, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Valuation Football Field Inputs (Rows 27-33)
    style_banner(ws_val, 27, "3. VALUATION FOOTBALL FIELD RANGE SUMMARY (LSE: RKT.L £ / SHARE)", 8)
    style_col_headers(ws_val, 28, ["Valuation Range Methodology", "Low (£)", "Midpoint / Base (£)", "High (£)", "Low RBGLY ($)", "High RBGLY ($)"])
    ff_rows = [
        (29, "52-Week Trading Range (Closing, Post-Consolidation)", "=44.43", "=DCF!C7", "=65.12"),
        (30, "DCF — Perpetuity Growth (WACC ±50 bps, g ±25 bps)", "=DCF!D63", "=DCF!C53", "=DCF!F61"),
        (31, "DCF — Exit Multiple (WACC ±50 bps, 13.0x–15.0x)", "=DCF!D72", "=DCF!D53", "=DCF!F70"),
        (32, "Comparable Companies (25th–75th Pctile EV/EBITDA)", "='Comparable Companies'!C33", "='Comparable Companies'!D33", "='Comparable Companies'!E33"),
    ]
    for r, lbl, lo_f, mid_f, hi_f in ff_rows:
        set_label(ws_val, r, lbl)
        if r == 29:
            set_input(ws_val, f"C{r}", 44.43, FMT_GBP, "52W closing low on 2026-06-02 (yfinance)")
            set_formula(ws_val, f"D{r}", mid_f, FMT_GBP, is_link=True)
            set_input(ws_val, f"E{r}", 65.12, FMT_GBP, "52W closing high on 2026-02-27 (yfinance)")
        else:
            set_formula(ws_val, f"C{r}", lo_f, FMT_GBP, is_link=True)
            set_formula(ws_val, f"D{r}", mid_f, FMT_GBP, is_link=True)
            set_formula(ws_val, f"E{r}", hi_f, FMT_GBP, is_link=True)
        set_formula(ws_val, f"F{r}", f"=C{r}*DCF!$G$12/DCF!$G$13", FMT_USD, is_link=True)
        set_formula(ws_val, f"G{r}", f"=E{r}*DCF!$G$12/DCF!$G$13", FMT_USD, is_link=True)

    # Section 4: NEC Litigation Reserve Per-Share Sensitivity Table (Rows 35-42)
    style_banner(ws_val, 35, "4. MEAD JOHNSON NEC LITIGATION RESERVE SENSITIVITY (IMPACT ON BASE BLENDED TARGET)", 8)
    style_col_headers(ws_val, 36, ["NEC Liability Scenario", "Reserve (£m)", "Per-Share Impact (£)", "Adj. RKT.L Target (£)", "Adj. RBGLY ADR ($)", "Return vs. £57.68"])
    nec_cases = [
        (37, "Zero Liability (All MDL Dismissed / Full Defense Wins)", 0.0),
        (38, "Bull Case Reserve (Nominal Defense Costs / Minor Settlements)", 200.0),
        (39, "Base Case Reserve (Probability-Weighted Tail Settlement)", 500.0),
        (40, "Moderate Adverse Settlement (Comparable to Abbott $670M)", 800.0),
        (41, "Bear Case Stress Reserve (Adverse State Verdicts + Global Deal)", 1500.0),
        (42, "Severe Tail Risk (Multi-Billion Adverse Mass-Tort Outcome)", 3000.0),
    ]
    for r, lbl, res in nec_cases:
        is_base = (r == 39)
        fill = TOTAL_FILL if is_base else WHITE_FILL
        set_label(ws_val, r, lbl, bold=is_base, fill=fill)
        set_input(ws_val, f"C{r}", res, FMT_GBP_M, "NEC litigation scenario sensitivity [ASSUMPTION]", bold=is_base)
        set_formula(ws_val, f"D{r}", f"=-(C{r}-DCF!$G$11)/DCF!$C$52", FMT_GBP, is_link=True, bold=is_base, fill=fill)
        set_formula(ws_val, f"E{r}", f"=$C$24+D{r}", FMT_GBP, bold=is_base, fill=fill)
        set_formula(ws_val, f"F{r}", f"=E{r}*DCF!$G$12/DCF!$G$13", FMT_USD, is_link=True, bold=is_base, fill=fill)
        set_formula(ws_val, f"G{r}", f"=E{r}/$C$8-1", FMT_PCT, bold=is_base, fill=fill)

    ws_val.column_dimensions["B"].width = 48
    for col in ["C", "D", "E", "F", "G"]:
        ws_val.column_dimensions[col].width = 16

    # =========================================================================
    # TAB 10: CHECKS & NOTES (Automated Model Integrity Audit Dashboard)
    # =========================================================================
    style_banner(ws_chk, 2, "RECKITT BENCKISER MODEL — AUTOMATED AUDIT CHECKS & METHODOLOGY NOTES", 7, is_title=True)
    style_col_headers(ws_chk, 4, ["Audit Check", "Computed Value", "Expected / Rule", "Status", "Notes"])
    checks_spec = [
        (5, "Balance Sheet Balance (Max |Assets - L - E| FY22A-FY31E)", "=MAX(MAX('Balance Sheet'!C42:L42),-MIN('Balance Sheet'!C42:L42))", "= 0.00", '=IF(C5<0.01,"PASS","FAIL")', "All 10 annual columns"),
        (6, "Cash Flow Tie-Out (Max |CF End Cash - BS Cash| FY22A-FY31E)", "=MAX(MAX('Cash Flow Statement'!C39:L39),-MIN('Cash Flow Statement'!C39:L39))", "= 0.00", '=IF(C6<0.01,"PASS","FAIL")', "All 10 annual columns"),
        (7, "WACC Capitalization Weights Sum (E + D + P)", "=WACC!C28", "= 100.00%", '=IF(ABS(C7-1)<0.0001,"PASS","FAIL")', "Gross-cap weights"),
        (8, "Terminal Growth < WACC Discipline (WACC - g)", "=DCF!G7-DCF!G8", "> 0.00%", '=IF(C8>0,"PASS","FAIL")', "Valid Gordon Growth"),
        (9, "Terminal Growth <= 3.5% Cap", "=DCF!G8", "<= 3.50%", '=IF(C9<=0.035,"PASS","FAIL")', "Nominal GDP bound"),
        (10, "Valuation Methodology Weights Sum", "='Valuation Summary'!E24", "= 100.0%", '=IF(ABS(C10-1)<0.0001,"PASS","FAIL")', "50% PGR / 25% Exit / 25% Comps"),
        (11, "PGR 5x5 Sensitivity Center Cell Parity (E62 - C53)", "=DCF!E62-DCF!C53", "= 0.00", '=IF(ABS(C11)<0.005,"PASS","FAIL")', "Live SUMPRODUCT match"),
        (12, "Exit Multiple 5x5 Sensitivity Center Cell Parity (E71 - D53)", "=DCF!E71-DCF!D53", "= 0.00", '=IF(ABS(C12)<0.005,"PASS","FAIL")', "Live SUMPRODUCT match"),
        (13, "Minimum Cash Floor Check (Min FY26E-FY31E Cash)", "=MIN('Balance Sheet'!G17:L17)", ">= £850m", '=IF(C13>=850,"PASS","FAIL")', "Revolver sweep active"),
    ]
    for r, lbl, form, exp, stat, note in checks_spec:
        set_label(ws_chk, r, lbl)
        fmt = FMT_PCT2 if "%" in exp else (FMT_GBP_M if "£" in exp else "0.0000")
        set_formula(ws_chk, f"C{r}", form, fmt, is_link=True)
        ws_chk[f"D{r}"] = exp; ws_chk[f"D{r}"].alignment = Alignment(horizontal="center")
        set_formula(ws_chk, f"E{r}", stat, "@", bold=True, fill=TOTAL_FILL)
        ws_chk[f"E{r}"].alignment = Alignment(horizontal="center")
        ws_chk[f"F{r}"] = note; ws_chk[f"F{r}"].font = FONT_ITALIC

    set_label(ws_chk, 15, "MASTER AUDIT STATUS", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_formula(ws_chk, "E15", '=IF(COUNTIF(E5:E13,"FAIL")=0,"ALL CHECKS PASS","ERRORS DETECTED")', "@", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_chk["E15"].alignment = Alignment(horizontal="center")

    ws_chk.column_dimensions["B"].width = 52
    ws_chk.column_dimensions["C"].width = 16
    ws_chk.column_dimensions["D"].width = 16
    ws_chk.column_dimensions["E"].width = 18
    ws_chk.column_dimensions["F"].width = 36

    # =========================================================================
    # SCHEMA-LOCKED WORKBOOK DEFINED NAMES (For validate_dcf.py & verify_coverage.py)
    # =========================================================================
    add_defined_name(wb, "Case", "Scenarios", "C5")
    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "TerminalGrowth", "DCF", "G8")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C41")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C40")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C9")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C11")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C9")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C10")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C16")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C11")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C14")
    add_defined_name(wb, "Val_NCI", "DCF", "C13")
    add_defined_name(wb, "Val_Preferred", "DCF", "C12")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C10")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C7")
    add_defined_name(wb, "Val_FXRate", "DCF", "G12")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "G13")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "G15")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook (Case={case_num}) to {out_path}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_PATH
    build_model(case_num=case_arg, out_path=out_arg)

#!/usr/bin/env python3
"""Build the complete 9-tab institutional financial model & valuation workbook for Coupang, Inc. (NYSE: CPNG).

Canonical Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Report Date: 2026-11-30 | Market Close: 2026-11-27 ($16.33)
Primary Sources: FY2025 Form 10-K (filed 2026-02-26), Q1-Q3 2026 Form 10-Qs (Q3 filed 2026-11-03),
                 FY2024 Form 10-K (filed 2025-02-25), 2026 DEF 14A (filed 2026-04-27), Form 8-Ks, yfinance.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CPNG/data"
OUT_XLSX = REPO_ROOT / "research/companies/CPNG/models/CPNG_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Blue/Grey Palette (Calibri) ──────────────────────────────────
FONT_FAMILY = "Calibri"
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HEADER = PatternFill("solid", fgColor=LT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color=WHITE)
FONT_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_I = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN = Side(border_style="thin", color="BFBFBF")
MED_DARK = Side(border_style="medium", color=NAVY)
DOUBLE = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN, bottom=THIN)
BORDER_TOTAL = Border(top=THIN, bottom=DOUBLE)
BORDER_HEADER = Border(top=MED_DARK, bottom=MED_DARK)
BORDER_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PX = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.0"
FMT_DAYS = "0.0"

AUTHOR = "EquityResearchHarness"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str = "") -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
        s.fill = FILL_INPUT
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 17


def style_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = FONT_COLHDR
        c.fill = FILL_HEADER
        c.border = BORDER_HEADER
        c.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, kind: str = "form", bold: bool = False,
             fmt: str | None = None, fill=None, border=None, align: str = "right",
             comment: str | None = None) -> None:
    cell = ws.cell(row=r, column=c, value=val)
    if kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        if fill is not None:
            cell.fill = fill
    elif kind == "label":
        cell.font = FONT_LABEL_B if bold else FONT_LABEL
        align = "left"
        if fill is not None:
            cell.fill = fill
    elif kind == "italic":
        cell.font = FONT_LABEL_I
        align = "left"
        if fill is not None:
            cell.fill = fill
    else:
        cell.font = FONT_FORM_B if bold else FONT_FORM
        if fill is not None:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    ref = f"'{sheet_title}'!{cell_ref}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook() -> None:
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

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared period columns across 3-statement tabs:
    # B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E, L=FY2031E
    PERIODS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    BS_PERIODS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    # Col indices: 2..12 -> B..L
    # Historicals: B=2(22A), C=3(23A), D=4(24A), E=5(25A), F=6(LTM/Q326A)
    # Forecasts:   G=7(26E), H=8(27E), I=9(28E), J=10(29E), K=11(30E), L=12(31E)

    # ==========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so exact row coordinates are locked)
    # ==========================================================================
    style_banner(
        ws_sc, 1, 9,
        "COUPANG, INC. (NYSE: CPNG) — SCENARIO CONTROL & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions"
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=FILL_TOTAL)
    set_cell(ws_sc, 4, 2, "Case:", kind="label", bold=True, fill=FILL_TOTAL)
    set_cell(ws_sc, 4, 3, 2, kind="input", bold=True, fmt="0", fill=FILL_TOTAL, align="center",
             comment="[ASSUMPTION] Workbook-wide Case selector: 1=Bear Case, 2=Base Case, 3=Bull Case.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', kind="form", bold=True, fill=FILL_TOTAL, align="center")
    for col in range(5, 10):
        ws_sc.cell(row=4, column=col).fill = FILL_TOTAL
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["C4"])
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Forecast years in Scenarios driver tables: Cols C..H = FY2026E..FY2031E
    # (Col A = Driver, Col B = Basis/Note, Col C = FY2026E, Col D = FY2027E, Col E = FY2028E, Col F = FY2029E, Col G = FY2030E, Col H = FY2031E)
    SC_HDRS = ["Driver / Assumption", "Units / Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Tag"]

    # Scenario parameter matrix (rows locked cleanly):
    # Active Case Block: Rows 7..18 (links via CHOOSE from Bear=21..32, Base=35..46, Bull=49..60)
    DRIVER_DEFS = [
        ("Product Commerce Revenue Growth", "% YoY", FMT_PCT,
         [0.037, 0.055, 0.050, 0.045, 0.040, 0.035],
         [0.048, 0.095, 0.085, 0.075, 0.065, 0.055],
         [0.055, 0.115, 0.105, 0.095, 0.085, 0.075],
         "[ASSUMPTION] 9M26A +3.6% (+7% CC); 27E post-voucher recovery + FLC/Ads"),
        ("Developing Offerings Revenue Growth", "% YoY", FMT_PCT,
         [0.194, 0.150, 0.130, 0.110, 0.095, 0.085],
         [0.224, 0.220, 0.210, 0.190, 0.170, 0.150],
         [0.245, 0.270, 0.250, 0.230, 0.200, 0.180],
         "[ASSUMPTION] 9M26A +23.7%; Taiwan Rocket Delivery + Eats + Rocket Now"),
        ("Net Retail Sales % of Total Revenue", "% Rev", FMT_PCT,
         [0.758, 0.754, 0.750, 0.746, 0.742, 0.738],
         [0.756, 0.748, 0.740, 0.732, 0.725, 0.718],
         [0.754, 0.742, 0.730, 0.718, 0.708, 0.698],
         "[ASSUMPTION] Gradual 3P FLC & Retail Media mix shift lowers 1P share"),
        ("GAAP Gross Margin", "% Rev", FMT_PCT,
         [0.270, 0.286, 0.292, 0.296, 0.299, 0.302],
         [0.273, 0.298, 0.307, 0.315, 0.322, 0.328],
         [0.276, 0.304, 0.316, 0.326, 0.335, 0.343],
         "[ASSUMPTION] 26E depressed by $1.2B vouchers & $95M fire; 27E+ FLC/Ads lift"),
        ("Operating, G&A (OG&A) % of Revenue", "% Rev", FMT_PCT,
         [0.308, 0.275, 0.271, 0.268, 0.265, 0.262],
         [0.304, 0.274, 0.268, 0.264, 0.260, 0.256],
         [0.300, 0.270, 0.262, 0.255, 0.249, 0.244],
         "[ASSUMPTION] 26E includes $410M PIPC fine & $153M fire; 27E+ DO leverage (SBC expensed)"),
        ("Depreciation & Amortization % of Revenue", "% Rev", FMT_PCT,
         [0.016, 0.0165, 0.0165, 0.0165, 0.0165, 0.0165],
         [0.016, 0.0165, 0.0168, 0.0170, 0.0170, 0.0170],
         [0.016, 0.0165, 0.0168, 0.0170, 0.0170, 0.0170],
         "[ASSUMPTION] Embedded inside GAAP COGS/OG&A; memo for EBITDA & CFO"),
        ("Stock-Based Compensation (SBC) % of Revenue", "% Rev", FMT_PCT,
         [0.016, 0.0155, 0.0150, 0.0145, 0.0140, 0.0135],
         [0.016, 0.0155, 0.0150, 0.0145, 0.0140, 0.0135],
         [0.016, 0.0150, 0.0145, 0.0140, 0.0135, 0.0130],
         "[ASSUMPTION] Strictly expensed in GAAP EBIT/UFCF; 9M26A 1.65% of rev"),
        ("Capital Expenditures % of Revenue", "% Rev", FMT_PCT,
         [0.036, 0.034, 0.032, 0.030, 0.029, 0.028],
         [0.035, 0.034, 0.032, 0.030, 0.028, 0.026],
         [0.034, 0.033, 0.031, 0.029, 0.027, 0.025],
         "[ASSUMPTION] FY25A 3.6% / LTM 3.5%; Taiwan & Korea automation moderating"),
        ("Effective Cash Tax Rate (when EBT > 0)", "% EBT", FMT_PCT,
         [0.260, 0.300, 0.280, 0.270, 0.260, 0.260],
         [0.250, 0.280, 0.265, 0.255, 0.250, 0.250],
         [0.250, 0.260, 0.250, 0.245, 0.240, 0.240],
         "[ASSUMPTION] Converging toward Korea 24.2%-25.0% statutory + US/foreign mix"),
        ("Accounts Payable Days (DPO)", "Days COGS", FMT_DAYS,
         [100.0, 98.0, 97.0, 96.0, 95.0, 95.0],
         [102.0, 101.0, 100.0, 100.0, 99.0, 99.0],
         [103.0, 102.0, 102.0, 101.0, 101.0, 100.0],
         "[ASSUMPTION] FY25A 94.2d, Q3 26A 104.7d; structural negative NWC float"),
        ("Annual Class A Share Repurchases", "$M", FMT_USD,
         [1150, 200, 200, 250, 300, 300],
         [1200, 500, 600, 750, 900, 1000],
         [1250, 750, 900, 1100, 1300, 1500],
         "[ASSUMPTION] 9M26A $1,051M actual + Q4E ~$149M; ongoing FCF return"),
        ("Developing Offerings Adj. EBITDA Margin", "% DO Rev", FMT_PCT,
         [-0.185, -0.155, -0.125, -0.095, -0.070, -0.045],
         [-0.175, -0.125, -0.080, -0.040, -0.010, 0.015],
         [-0.165, -0.095, -0.045, -0.005, 0.030, 0.055],
         "[ASSUMPTION] Memo split: Q3 26 loss narrowed $23M YoY; breakeven ~2030E Base"),
    ]

    # Active Case Block: Row 6 header, Rows 7..18 data (12 drivers)
    style_sec_hdr(ws_sc, 6, 9, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C4)")
    style_col_hdrs(ws_sc, 7, SC_HDRS)
    ACTIVE_START = 8  # rows 8..19
    BEAR_START = 23   # rows 23..34
    BASE_START = 38   # rows 38..49
    BULL_START = 53   # rows 53..64

    for idx, (lbl, unit, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_DEFS):
        r_act = ACTIVE_START + idx
        r_br = BEAR_START + idx
        r_bs = BASE_START + idx
        r_bl = BULL_START + idx
        set_cell(ws_sc, r_act, 1, lbl, kind="label", bold=(idx in (0, 1, 3, 4)), border=BORDER_DATA)
        set_cell(ws_sc, r_act, 2, unit, kind="italic", border=BORDER_DATA)
        for j in range(6):
            col = 3 + j
            col_l = get_column_letter(col)
            set_cell(ws_sc, r_act, col, f"=CHOOSE(INT($C$4),{col_l}{r_br},{col_l}{r_bs},{col_l}{r_bl})",
                     kind="form", bold=(idx in (0, 1, 3, 4)), fmt=fmt, border=BORDER_DATA)
        set_cell(ws_sc, r_act, 9, note, kind="italic", border=BORDER_DATA)

    # Write Bear, Base, Bull input blocks
    for blk_name, start_r, vals_idx in [
        ("CASE 1: BEAR CASE DRIVERS (Prolonged KFTC/PIPC Overhang & Sticky Taiwan Losses)", BEAR_START, 3),
        ("CASE 2: BASE CASE DRIVERS (2027E Post-Shock Normalization & FLC/Ads Margin Expansion)", BASE_START, 4),
        ("CASE 3: BULL CASE DRIVERS (Rapid FLC/Ads Monetization & Taiwan Inflection)", BULL_START, 5),
    ]:
        style_sec_hdr(ws_sc, start_r - 2, 9, blk_name)
        style_col_hdrs(ws_sc, start_r - 1, SC_HDRS)
        for idx, d in enumerate(DRIVER_DEFS):
            lbl, unit, fmt, bear_v, base_v, bull_v, note = d
            r = start_r + idx
            arr = [bear_v, base_v, bull_v][vals_idx - 3]
            set_cell(ws_sc, r, 1, lbl, kind="label", border=BORDER_DATA)
            set_cell(ws_sc, r, 2, unit, kind="italic", border=BORDER_DATA)
            for j, val in enumerate(arr):
                set_cell(ws_sc, r, 3 + j, val, kind="input", fmt=fmt, border=BORDER_DATA,
                         comment=f"{note}")
            set_cell(ws_sc, r, 9, note, kind="italic", border=BORDER_DATA)

    # Terminal valuation parameters in Scenarios (Rows 67..72) so DCF links cleanly
    style_sec_hdr(ws_sc, 67, 9, "TERMINAL VALUATION PARAMETERS BY SCENARIO")
    style_col_hdrs(ws_sc, 68, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "", "", "Methodology Note"])
    set_cell(ws_sc, 69, 1, "Terminal Perpetuity Growth Rate (g)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 69, 2, "%", kind="italic", border=BORDER_DATA)
    set_cell(ws_sc, 69, 3, 0.020, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bear long-term nominal growth 2.00% (<= long-term GDP/Rf)")
    set_cell(ws_sc, 69, 4, 0.025, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Base long-term nominal growth 2.50% (<= US/Korea nominal GDP)")
    set_cell(ws_sc, 69, 5, 0.030, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bull long-term nominal growth 3.00% (<= 3.5% ceiling)")
    set_cell(ws_sc, 69, 6, "=CHOOSE(INT($C$4),C69,D69,E69)", kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_sc, 69, 9, "[ASSUMPTION] Strictly < WACC and <= 3.5% ceiling", kind="italic", border=BORDER_DATA)

    set_cell(ws_sc, 70, 1, "Terminal Exit EV / GAAP EBITDA Multiple", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 70, 2, "x", kind="italic", border=BORDER_DATA)
    set_cell(ws_sc, 70, 3, 8.5, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear exit multiple 8.5x GAAP EBITDA (SBC expensed)")
    set_cell(ws_sc, 70, 4, 10.5, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base exit multiple 10.5x GAAP EBITDA (~32% discount to 15.5x peer median)")
    set_cell(ws_sc, 70, 5, 12.5, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull exit multiple 12.5x GAAP EBITDA (~19% discount to peer median)")
    set_cell(ws_sc, 70, 6, "=CHOOSE(INT($C$4),C70,D70,E70)", kind="form", bold=True, fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_sc, 70, 9, "[ASSUMPTION] Applied to FY2031E GAAP EBITDA (SBC expensed); EOY discounted", kind="italic", border=BORDER_DATA)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$69")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$69")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$69")

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    style_banner(
        ws_rev, 1, 12,
        "COUPANG, INC. (NYSE: CPNG) — REVENUE MODEL & SEGMENT BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Active Customers & ARPU) | Sources: FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q"
    )
    style_sec_hdr(ws_rev, 4, 12, "SECTION A: NET REVENUES BY REPORTABLE SEGMENT (ASC 280)")
    style_col_hdrs(ws_rev, 5, ["Line Item ($M)"] + PERIODS)

    # Historical Segment Revenues (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A):
    # Product Commerce: 19955, 23594, 26699, 29592, 30383
    # Developing Offerings: 628, 789, 3569, 4942, 5774
    # Total: 20583, 24383, 30268, 34534, 36157
    pc_hist = [19955.0, 23594.0, 26699.0, 29592.0, 30383.0]
    do_hist = [628.0, 789.0, 3569.0, 4942.0, 5774.0]

    # Row 6: Product Commerce Revenue
    # Row 7:   YoY Growth %
    # Row 8:   % of Total Revenue
    # Row 9: Developing Offerings Revenue
    # Row 10:  YoY Growth %
    # Row 11:  % of Total Revenue
    # Row 12: Total Net Revenues (Segment Sum)
    # Row 13:  Total YoY Growth %
    set_cell(ws_rev, 6, 1, "Product Commerce Net Revenues", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_rev, 7, 1, "  YoY Growth %", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 8, 1, "  % of Total Net Revenues", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 9, 1, "Developing Offerings Net Revenues", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_rev, 10, 1, "  YoY Growth %", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 11, 1, "  % of Total Net Revenues", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 12, 1, "Total Net Revenues (By Segment)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_rev, 13, 1, "  Consolidated YoY Growth %", kind="italic", border=BORDER_DATA)

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        if idx < 5:
            src_note = "FY2024/FY2025 10-K Note 3" if idx < 4 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q Note 3)"
            set_cell(ws_rev, 6, col, pc_hist[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_rev, 9, col, do_hist[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
        else:
            # Forecast cols G..L (idx=5..10) anchor FY26E (G) off FY25A (E!), and FY27E..31E off prior FY col
            base_cl = "E" if idx == 5 else prev_cl
            sc_col = get_column_letter(3 + (idx - 5))  # C..H on Scenarios
            set_cell(ws_rev, 6, col, f"={base_cl}6*(1+Scenarios!{sc_col}{ACTIVE_START})", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_rev, 9, col, f"={base_cl}9*(1+Scenarios!{sc_col}{ACTIVE_START+1})", kind="form", fmt=FMT_USD, border=BORDER_DATA)

        # Growth rows (skip FY22A & LTM vs FY25A)
        if idx in (1, 2, 3):
            set_cell(ws_rev, 7, col, f"=({cl}6/{prev_cl}6)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 10, col, f"=({cl}9/{prev_cl}9)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 13, col, f"=({cl}12/{prev_cl}12)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        elif idx == 4:
            # LTM vs FY25A
            set_cell(ws_rev, 7, col, f"=({cl}6/E6)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 10, col, f"=({cl}9/E9)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 13, col, f"=({cl}12/E12)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        elif idx >= 5:
            base_cl = "E" if idx == 5 else prev_cl
            set_cell(ws_rev, 7, col, f"=({cl}6/{base_cl}6)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 10, col, f"=({cl}9/{base_cl}9)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, 13, col, f"=({cl}12/{base_cl}12)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        else:
            set_cell(ws_rev, 7, col, None, border=BORDER_DATA)
            set_cell(ws_rev, 10, col, None, border=BORDER_DATA)
            set_cell(ws_rev, 13, col, None, border=BORDER_DATA)

        set_cell(ws_rev, 12, col, f"={cl}6+{cl}9", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 8, col, f"={cl}6/{cl}12", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 11, col, f"={cl}9/{cl}12", kind="form", fmt=FMT_PCT, border=BORDER_DATA)

    # SECTION B: REVENUE DISAGGREGATION BY TYPE (1P Retail vs 3P Merchant Services & Other — Note 2)
    style_sec_hdr(ws_rev, 15, 12, "SECTION B: REVENUE DISAGGREGATION BY REVENUE STREAM (10-K NOTE 2)")
    style_col_hdrs(ws_rev, 16, ["Revenue Stream ($M)"] + PERIODS)
    retail_hist = [18338.0, 21223.0, 23866.0, 26312.0, 27482.0]
    other_hist = [2245.0, 3160.0, 6402.0, 8222.0, 8675.0]  # 3P Merchant Services + WOW/Other

    set_cell(ws_rev, 17, 1, "Net Retail Sales (1P Owned Inventory)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 18, 1, "  % of Total Net Revenues", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 19, 1, "Net Other Revenue (3P FLC, Ads, Eats, WOW, Farfetch)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 20, 1, "  % of Total Net Revenues", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 21, 1, "Total Net Revenues (By Stream)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_rev, 22, 1, "Reconciliation Check (Segment - Stream = 0)", kind="label", bold=True, fill=FILL_INPUT, border=BORDER_DATA)

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        if idx < 5:
            src_note = "FY2024/FY2025 10-K Note 2" if idx < 4 else "LTM Q3 2026 (Q3 2026 10-Q)"
            set_cell(ws_rev, 17, col, retail_hist[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_rev, 19, col, other_hist[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
        else:
            sc_col = get_column_letter(3 + (idx - 5))
            set_cell(ws_rev, 17, col, f"={cl}12*Scenarios!{sc_col}{ACTIVE_START+2}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_rev, 19, col, f"={cl}12-{cl}17", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_rev, 21, col, f"={cl}17+{cl}19", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 18, col, f"={cl}17/{cl}21", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 20, col, f"={cl}19/{cl}21", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 22, col, f"={cl}12-{cl}21", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_INPUT, border=BORDER_DATA)

    # SECTION C: GEOGRAPHIC REVENUE BREAKDOWN (Note 3: >90% Korea, remainder International — Taiwan/UK/US/Japan/EU)
    style_sec_hdr(ws_rev, 24, 12, "SECTION C: GEOGRAPHIC REVENUE SPLIT (10-K NOTE 3: >90% KOREA; INT'L ESTIMATED [ASSUMPTION])")
    style_col_hdrs(ws_rev, 25, ["Geography ($M)"] + PERIODS)
    # Note: 10-K Note 3 discloses ">90% of total net revenues are from Korea" (exact country split not disclosed).
    # Korea = Product Commerce + Korea Eats/Play (~97% in FY22-23, ~92% in FY24 post-Farfetch, ~91% in FY25, moderating as Taiwan/Rocket Now scale)
    kr_pct_est = [0.985, 0.975, 0.920, 0.910, 0.905, 0.900, 0.885, 0.868, 0.850, 0.832, 0.815]
    set_cell(ws_rev, 26, 1, "South Korea % Share [ASSUMPTION — 10-K >90% Hist]", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 27, 1, "South Korea Net Revenues [ASSUMPTION]", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 28, 1, "International (Taiwan, UK/Farfetch, Japan, US & RoW) [ASSUMPTION]", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 29, 1, "Total Net Revenues (By Geography)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_rev, 30, 1, "Reconciliation Check (Segment - Geography = 0)", kind="label", bold=True, fill=FILL_INPUT, border=BORDER_DATA)

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, kr_pct_est[idx], kind="input", fmt=FMT_PCT, border=BORDER_DATA,
                 comment="[ASSUMPTION] FY25 10-K Note 3 states >90% Korea; exact country split undisclosed. Int'l share expands with Taiwan & Rocket Now Japan.")
        set_cell(ws_rev, 27, col, f"={cl}12*{cl}26", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_rev, 28, col, f"={cl}12-{cl}27", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_rev, 29, col, f"={cl}27+{cl}28", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 30, col, f"={cl}12-{cl}29", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_INPUT, border=BORDER_DATA)

    # SECTION D: PRODUCT COMMERCE OPERATING KPIs (Active Customers & Annualized Rev/Active Customer)
    style_sec_hdr(ws_rev, 32, 12, "SECTION D: PRODUCT COMMERCE CUSTOMER KPIs (10-K / 10-Q ITEM 2)")
    style_col_hdrs(ws_rev, 33, ["Operating KPI"] + PERIODS)
    # Q4 / Period-end Active Customers (M): FY22A ~18.1M, FY23A 21.0M, FY24A 22.8M, FY25A 24.6M, Q3 26A 25.2M
    ac_vals = [18.1, 21.0, 22.8, 24.6, 25.2, 25.4, 26.2, 26.8, 27.3, 27.7, 28.0]
    set_cell(ws_rev, 34, 1, "Product Commerce Active Customers (Millions, Period-End)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 35, 1, "  Implied Annual Net Revenue per Active Customer ($)", kind="italic", border=BORDER_DATA)
    set_cell(ws_rev, 36, 1, "  Implied Quarterly Net Revenue per Active Customer ($)", kind="italic", border=BORDER_DATA)
    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        cmt = "Source: FY2024/FY2025 10-K & Q3 2026 10-Q Item 2" if idx < 5 else "[ASSUMPTION] Low-single-digit Korean penetration growth toward ~28M"
        set_cell(ws_rev, 34, col, ac_vals[idx], kind="input", fmt=FMT_SH, border=BORDER_DATA, comment=cmt)
        set_cell(ws_rev, 35, col, f"={cl}6/{cl}34", kind="form", fmt=FMT_PX, border=BORDER_DATA)
        set_cell(ws_rev, 36, col, f"={cl}35/4", kind="form", fmt=FMT_PX, border=BORDER_DATA)

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (Primary Basis: Statutory US GAAP + Explicit Non-GAAP Memo)
    # ==========================================================================
    style_banner(
        ws_is, 1, 12,
        "COUPANG, INC. (NYSE: CPNG) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | SBC & D&A Embedded in GAAP COGS/OG&A (Not Double-Counted)"
    )
    style_sec_hdr(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP)")
    style_col_hdrs(ws_is, 5, ["Line Item ($M, except EPS & Shares)"] + PERIODS)

    # Row map (LOCKED):
    # 6:  Net retail sales (link Rev Model r17)
    # 7:  Net other revenue (link Rev Model r19)
    # 8:  Total Net Revenues (=SUM(6:7), links to Rev Model)
    # 9:    YoY Revenue Growth %
    # 10: Cost of sales (COGS)
    # 11: Gross Profit (=8-10)
    # 12:   Gross Margin %
    # 13: Operating, general and administrative (OG&A)
    # 14:   OG&A % of Revenue
    # 15: Total Operating Costs and Expenses (=10+13)
    # 16: Operating Income / (Loss) (GAAP EBIT) (=8-15)
    # 17:   GAAP Operating (EBIT) Margin %
    # 18: Interest income
    # 19: Interest expense
    # 20: Other income / (expense), net
    # 21: Pre-Tax Income / (Loss) (EBT) (=16+18-19+20)
    # 22: Income tax expense / (benefit)
    # 23:   Effective Tax Rate %
    # 24: Consolidated Net Income / (Loss) (=21-22)
    # 25: Less: Net income / (loss) attributable to NCI
    # 26: Net Income / (Loss) Attributable to Coupang Stockholders (=24-25)
    # 27:   GAAP Net Margin %
    # 28: Basic Weighted-Average Shares (M)
    # 29: Diluted Weighted-Average Shares (M)
    # 30: Basic EPS ($)
    # 31: Diluted EPS ($)
    # 33: SECTION B: MEMO — D&A, GAAP EBITDA, SBC & MANAGEMENT ADJUSTED EBITDA RECONCILIATION
    # 35: Depreciation & Amortization (embedded in COGS/OG&A)
    # 36: GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)
    # 37:   GAAP EBITDA Margin %
    # 38: Stock-Based Compensation (SBC, embedded in COGS/OG&A)
    # 39: Non-Recurring Items (PIPC Fines, Incheon Fire, KFTC Fine, Farfetch Restruct., Fire Ins. Gain)
    # 40: Management Adjusted EBITDA (Non-GAAP) (=36+38+39)
    # 41:   Adjusted EBITDA Margin %
    # 42:   Memo: Product Commerce Segment Adjusted EBITDA
    # 43:   Memo: Developing Offerings Segment Adjusted EBITDA

    is_labels = {
        6: ("Net Retail Sales (1P)", "label", False),
        7: ("Net Other Revenue (3P, FLC, Ads, WOW)", "label", False),
        8: ("Total Net Revenues", "label", True),
        9: ("  YoY Revenue Growth %", "italic", False),
        10: ("Cost of Sales", "label", False),
        11: ("Gross Profit", "label", True),
        12: ("  Gross Margin %", "italic", False),
        13: ("Operating, General and Administrative (OG&A)", "label", False),
        14: ("  OG&A % of Revenue", "italic", False),
        15: ("Total Operating Costs and Expenses", "label", False),
        16: ("Operating Income (EBIT)", "label", True),
        17: ("  GAAP Operating (EBIT) Margin %", "italic", False),
        18: ("Interest Income", "label", False),
        19: ("Interest Expense", "label", False),
        20: ("Other Income / (Expense), Net", "label", False),
        21: ("Income / (Loss) Before Income Taxes (EBT)", "label", True),
        22: ("Income Tax Expense / (Benefit)", "label", False),
        23: ("  Effective Tax Rate %", "italic", False),
        24: ("Consolidated Net Income / (Loss)", "label", False),
        25: ("Less: Net Income / (Loss) Attributable to NCI", "label", False),
        26: ("Net Income / (Loss) Attributable to Coupang Stockholders", "label", True),
        27: ("  GAAP Net Margin %", "italic", False),
        28: ("Weighted-Average Basic Shares (M)", "label", False),
        29: ("Weighted-Average Diluted Shares (M)", "label", False),
        30: ("Basic EPS ($)", "label", False),
        31: ("Diluted EPS ($)", "label", True),
    }
    for r, (lbl, k, b) in is_labels.items():
        fill = FILL_TOTAL if r in (8, 11, 16, 26) else None
        bdr = BORDER_TOTAL if r in (8, 16, 26) else (BORDER_SUBTOTAL if r in (11, 21) else BORDER_DATA)
        set_cell(ws_is, r, 1, lbl, kind=k, bold=b, fill=fill, border=bdr)

    # Exact SEC historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A):
    cogs_h = [15873.0, 18193.0, 21437.0, 24393.0, 26261.0]
    oga_h  = [4822.0,  5717.0,  8395.0,  9668.0,  11136.0]
    inti_h = [53.0,    178.0,   216.0,   199.0,   178.0]
    inte_h = [27.0,    48.0,    140.0,   86.0,    76.0]
    oth_h  = [-7.0,    -19.0,   -39.0,   11.0,    -142.0]
    tax_h  = [-1.0,    -776.0,  407.0,   383.0,   83.0]
    nci_h  = [0.0,     0.0,     -88.0,   6.0,     0.0]
    bsh_h  = [1765.0,  1782.0,  1794.0,  1818.0,  1806.0]
    dsh_h  = [1765.0,  1803.0,  1826.0,  1855.0,  1806.0]

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        # Links to Revenue Model
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}17", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}19", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, 8, col, f"=SUM({cl}6:{cl}7)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if idx in (1, 2, 3):
            set_cell(ws_is, 9, col, f"=({cl}8/{prev_cl}8)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        elif idx == 4:
            set_cell(ws_is, 9, col, f"=({cl}8/E8)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        elif idx >= 5:
            base_cl = "E" if idx == 5 else prev_cl
            set_cell(ws_is, 9, col, f"=({cl}8/{base_cl}8)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        else:
            set_cell(ws_is, 9, col, None, border=BORDER_DATA)

        if idx < 5:
            src_note = "FY2024/FY2025 10-K Consolidated IS" if idx < 4 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q)"
            set_cell(ws_is, 10, col, cogs_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 13, col, oga_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 18, col, inti_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 19, col, inte_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 20, col, oth_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 22, col, tax_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 25, col, nci_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 28, col, bsh_h[idx], kind="input", fmt=FMT_SH, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 29, col, dsh_h[idx], kind="input", fmt=FMT_SH, border=BORDER_DATA, comment=f"Source: {src_note}")
        else:
            sc_col = get_column_letter(3 + (idx - 5))
            # Prior FY balance sheet col for beginning-of-period cash/debt interest (zero circularity!)
            beg_bs_cl = "E" if idx == 5 else prev_cl
            # COGS = Rev * (1 - Active GM)
            set_cell(ws_is, 10, col, f"={cl}8*(1-Scenarios!{sc_col}{ACTIVE_START+3})", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # OG&A = Rev * Active OG&A %
            set_cell(ws_is, 13, col, f"={cl}8*Scenarios!{sc_col}{ACTIVE_START+4}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Interest Income = Beginning Cash * 3.0% [ASSUMPTION]
            set_cell(ws_is, 18, col, f"='Balance Sheet'!{beg_bs_cl}6*0.030", kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Interest Expense = Beginning Total Gross Debt * 4.5% [ASSUMPTION]
            set_cell(ws_is, 19, col, f"=('Balance Sheet'!{beg_bs_cl}22+'Balance Sheet'!{beg_bs_cl}23+'Balance Sheet'!{beg_bs_cl}27)*0.045", kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Other Income/(Exp): FY26E reflects 9M26A -$125M FX/other; FY27E+ $0
            if idx == 5:
                set_cell(ws_is, 20, col, -125.0, kind="input", fmt=FMT_USD, border=BORDER_DATA,
                         comment="[ASSUMPTION] Reflects 9M 2026A actual Other Expense $(125)M; Q4E assumed neutral.")
            else:
                set_cell(ws_is, 20, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA,
                         comment="[ASSUMPTION] Non-operating FX/other assumed neutral in forecast.")
            # Tax Expense: FY26E reflects positive Korean tax despite loss (9M26A $35M + Q4E ~$15M = $50M); FY27E+ = MAX(0, EBT * ETR)
            if idx == 5:
                set_cell(ws_is, 22, col, 50.0, kind="input", fmt=FMT_USD, border=BORDER_DATA,
                         comment="[ASSUMPTION] 9M26A $35M + Q4E $15M; positive tax despite loss due to non-deductible $410M PIPC fine & foreign valuation allowances.")
            else:
                set_cell(ws_is, 22, col, f"=MAX(0,{cl}21*Scenarios!{sc_col}{ACTIVE_START+8})", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_is, 25, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA,
                     comment="Source: FY25 10-K Note 16 — 100% Farfetch ownership since Apr 2025; NCI = $0.")
            # Basic & Diluted Shares: reflect 9M26A buybacks (56.4M) & forecast net buybacks vs ~1.2% RSU vesting
            if idx == 5:
                set_cell(ws_is, 28, col, 1802.0, kind="input", fmt=FMT_SH, border=BORDER_DATA,
                         comment="[ASSUMPTION] FY26E weighted-avg basic shares (9M26A 1,806M; Q3 end 1,792.3M).")
                set_cell(ws_is, 29, col, 1802.0, kind="form", fmt=FMT_SH, border=BORDER_DATA)
            else:
                # Net share change: +22M RSU vest - (Buybacks / $20 avg repurchase price)
                set_cell(ws_is, 28, col, f"={prev_cl}28+22-(Scenarios!{sc_col}{ACTIVE_START+10}/20)", kind="form", fmt=FMT_SH, border=BORDER_DATA)
                set_cell(ws_is, 29, col, f"=IF({cl}26>0,{cl}28+45,{cl}28)", kind="form", fmt=FMT_SH, border=BORDER_DATA)

        # Common formula rows on IS
        set_cell(ws_is, 11, col, f"={cl}8-{cl}10", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"={cl}11/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 14, col, f"={cl}13/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 15, col, f"={cl}10+{cl}13", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, 16, col, f"={cl}8-{cl}15", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 21, col, f"={cl}16+{cl}18-{cl}19+{cl}20", kind="form", bold=True, fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 23, col, f'=IF({cl}21<=0,"NM",{cl}22/{cl}21)', kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, 26, col, f"={cl}24-{cl}25", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 27, col, f"={cl}26/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 30, col, f"={cl}26/{cl}28", kind="form", fmt=FMT_EPS, border=BORDER_DATA)
        set_cell(ws_is, 31, col, f"={cl}26/{cl}29", kind="form", bold=True, fmt=FMT_EPS, border=BORDER_DATA)

    # SECTION B OF IS: D&A, GAAP EBITDA, SBC, AND NON-GAAP ADJUSTED EBITDA RECONCILIATION
    style_sec_hdr(ws_is, 33, 12, "MEMO: GAAP EBITDA (SBC EXPENSED) VS. MANAGEMENT ADJUSTED EBITDA RECONCILIATION (NON-GAAP)")
    style_col_hdrs(ws_is, 34, ["Reconciliation Line ($M)"] + PERIODS)
    memo_labels = {
        35: ("Depreciation & Amortization (Embedded in GAAP COGS/OG&A)", "label", False),
        36: ("GAAP EBITDA (GAAP EBIT + D&A; SBC Strictly Expensed)", "label", True),
        37: ("  GAAP EBITDA Margin %", "italic", False),
        38: ("Add: Stock-Based Compensation (Embedded in COGS/OG&A)", "label", False),
        39: ("Add: Non-Recurring Items (PIPC Fines, Fire Losses, KFTC, Farfetch)", "label", False),
        40: ("Management Adjusted EBITDA (Non-GAAP)", "label", True),
        41: ("  Adjusted EBITDA Margin % (Non-GAAP)", "italic", False),
        42: ("  Memo: Product Commerce Segment Adjusted EBITDA", "italic", False),
        43: ("  Memo: Developing Offerings Segment Adjusted EBITDA", "italic", False),
    }
    for r, (lbl, k, b) in memo_labels.items():
        fill = FILL_TOTAL if r in (36, 40) else None
        bdr = BORDER_TOTAL if r in (36, 40) else BORDER_DATA
        set_cell(ws_is, r, 1, lbl, kind=k, bold=b, fill=fill, border=bdr)

    da_h   = [231.0, 275.0, 433.0, 517.0, 573.0]
    sbc_h  = [262.0, 326.0, 433.0, 475.0, 584.0]  # Note Q3 10-Q Adj EBITDA table uses $461M 9M26 SBC -> LTM = 475+461-352 = 584
    nonr_h = [0.0,   0.0,   73.0,  25.0,  658.0]  # FY24: 127+121-175=73; FY25: 25; LTM Q3 26: 410 PIPC + 248 Incheon Fire = 658
    do_eb_h = [-225.0, -466.0, -631.0, -995.0, -1117.0]

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        if idx < 5:
            src_note = "FY2024/FY2025 10-K Note 3 & CF" if idx < 4 else "Q3 2026 10-Q Note 3 & Non-GAAP Recon"
            set_cell(ws_is, 35, col, da_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 38, col, sbc_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 39, col, nonr_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_is, 43, col, do_eb_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
        else:
            sc_col = get_column_letter(3 + (idx - 5))
            set_cell(ws_is, 35, col, f"={cl}8*Scenarios!{sc_col}{ACTIVE_START+5}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_is, 38, col, f"={cl}8*Scenarios!{sc_col}{ACTIVE_START+6}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # FY26E non-recurring = $410M PIPC fine + $248M Incheon fire = $658M; FY27E+ = $0
            nonr_val = 658.0 if idx == 5 else 0.0
            set_cell(ws_is, 39, col, nonr_val, kind="input", fmt=FMT_USD, border=BORDER_DATA,
                     comment="FY26E: $410M PIPC fine + $248M Incheon FC Fire (Q3 2026 10-Q). FY27E+: $0 [ASSUMPTION].")
            set_cell(ws_is, 43, col, f"='Revenue Model'!{cl}9*Scenarios!{sc_col}{ACTIVE_START+11}", kind="form", fmt=FMT_USD, border=BORDER_DATA)

        set_cell(ws_is, 36, col, f"={cl}16+{cl}35", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 40, col, f"={cl}36+{cl}38+{cl}39", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 42, col, f"={cl}40-{cl}43", kind="form", fmt=FMT_USD, border=BORDER_DATA)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # ==========================================================================
    style_banner(
        ws_bs, 1, 12,
        "COUPANG, INC. (NYSE: CPNG) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Periods & Scenarios"
    )
    style_sec_hdr(ws_bs, 4, 12, "ASSETS")
    style_col_hdrs(ws_bs, 5, ["Balance Sheet Line ($M)"] + BS_PERIODS)

    # Row map (LOCKED):
    # 6:  Cash and cash equivalents (Unrestricted — links from CF Ending Cash - Restricted Cash in forecast!)
    # 7:  Restricted cash (strictly separated from unrestricted cash!)
    # 8:  Accounts receivable, net
    # 9:  Inventories
    # 10: Prepaids and other current assets
    # 11: Total Current Assets (=SUM(6:10))
    # 12: Property and equipment, net
    # 13: Operating lease right-of-use assets
    # 14: Intangible assets, net
    # 15: Deferred tax assets
    # 16: Long-term lease deposits and other
    # 17: Total Assets (=11+SUM(12:16))
    # 19: Accounts payable
    # 20: Accrued expenses
    # 21: Deferred revenue
    # 22: Short-term borrowings
    # 23: Current portion of long-term debt
    # 24: Current portion of long-term operating lease obligations
    # 25: Other current liabilities
    # 26: Total Current Liabilities (=SUM(19:25))
    # 27: Long-term debt
    # 28: Long-term operating lease obligations
    # 29: Defined severance benefits and other
    # 30: Total Liabilities (=26+SUM(27:29))
    # 31: Redeemable noncontrolling interests (mezzanine — $15M FY23, $75M FY24, $0 FY25+)
    # 33: Common stock & Additional paid-in capital (APIC)
    # 34: Accumulated other comprehensive income / (loss)
    # 35: Retained earnings / (Accumulated deficit)
    # 36: Noncontrolling interests (equity)
    # 37: Total Stockholders' Equity (=SUM(33:36))
    # 38: Total Liabilities, Redeemable NCI & Equity (=30+31+37)
    # 39: BALANCE SHEET CHECK (Assets - L - RNCI - E = 0.00)
    # 41: MEMO: WORKING CAPITAL & LEVERAGE SCHEDULES
    # 42:   DSO (Days Sales Outstanding)
    # 43:   DIO (Days Inventory Outstanding)
    # 44:   DPO (Days Payable Outstanding)
    # 45:   Cash Conversion Cycle (DSO + DIO - DPO)
    # 46:   Net Working Capital (Ex-Cash & Ex-ST Debt/Leases) = (AR+Inv+Prep) - (AP+Accr+DefRev+OthCL)
    # 47:   Total Gross Financial Debt (ST Borrowings + Curr LT Debt + LT Debt; Excl. Operating Leases)
    # 48:   Net Debt / (Net Cash) (Gross Debt - Unrestricted Cash)

    bs_rows_meta = {
        6: ("Cash and Cash Equivalents (Unrestricted)", "label", True),
        7: ("Restricted Cash", "label", False),
        8: ("Accounts Receivable, Net", "label", False),
        9: ("Inventories", "label", False),
        10: ("Prepaids and Other Current Assets", "label", False),
        11: ("Total Current Assets", "label", True),
        12: ("Property and Equipment, Net", "label", False),
        13: ("Operating Lease Right-of-Use Assets", "label", False),
        14: ("Intangible Assets, Net", "label", False),
        15: ("Deferred Tax Assets", "label", False),
        16: ("Long-Term Lease Deposits and Other", "label", False),
        17: ("Total Assets", "label", True),
        19: ("Accounts Payable", "label", False),
        20: ("Accrued Expenses", "label", False),
        21: ("Deferred Revenue", "label", False),
        22: ("Short-Term Borrowings", "label", False),
        23: ("Current Portion of Long-Term Debt", "label", False),
        24: ("Current Portion of Operating Lease Obligations", "label", False),
        25: ("Other Current Liabilities", "label", False),
        26: ("Total Current Liabilities", "label", True),
        27: ("Long-Term Debt", "label", False),
        28: ("Long-Term Operating Lease Obligations", "label", False),
        29: ("Defined Severance Benefits and Other", "label", False),
        30: ("Total Liabilities", "label", True),
        31: ("Redeemable Noncontrolling Interests", "label", False),
        33: ("Common Stock & Additional Paid-in Capital (APIC)", "label", False),
        34: ("Accumulated Other Comprehensive Loss", "label", False),
        35: ("Accumulated Deficit / Retained Earnings", "label", False),
        36: ("Noncontrolling Interests", "label", False),
        37: ("Total Equity", "label", True),
        38: ("Total Liabilities, Redeemable NCI & Equity", "label", True),
        39: ("BALANCE SHEET CHECK (Assets - L - RNCI - Equity)", "label", True),
    }
    style_sec_hdr(ws_bs, 18, 12, "LIABILITIES & REDEEMABLE NONCONTROLLING INTERESTS")
    style_sec_hdr(ws_bs, 32, 12, "STOCKHOLDERS' EQUITY & BALANCE CHECK")

    for r, (lbl, k, b) in bs_rows_meta.items():
        fill = FILL_TOTAL if r in (17, 30, 37, 38, 39) else None
        bdr = BORDER_TOTAL if r in (17, 38, 39) else (BORDER_SUBTOTAL if r in (11, 26, 30, 37) else BORDER_DATA)
        set_cell(ws_bs, r, 1, lbl, kind=k, bold=b, fill=fill, border=bdr)

    # Exact SEC historicals (FY22A, FY23A, FY24A, FY25A, Q3 2026A):
    bs_hist = {
        6:  [3509.0, 5243.0, 5879.0, 6318.0, 5444.0],
        7:  [176.0,  353.0,  151.0,  94.0,   96.0],
        8:  [64.0,   314.0,  407.0,  363.0,  357.0],
        9:  [1657.0, 1666.0, 2099.0, 2256.0, 2423.0],
        10: [424.0,  316.0,  458.0,  660.0,  707.0],
        12: [1820.0, 2465.0, 2813.0, 3722.0, 4227.0],
        13: [1405.0, 1601.0, 2016.0, 2765.0, 2989.0],
        14: [0.0,    37.0,   271.0,  190.0,  162.0],
        15: [40.0,   925.0,  622.0,  596.0,  845.0],
        16: [418.0,  426.0,  628.0,  823.0,  1044.0],
        19: [3622.0, 5099.0, 5554.0, 6298.0, 7532.0],
        20: [299.0,  352.0,  461.0,  515.0,  572.0],
        21: [92.0,   97.0,   141.0,  188.0,  239.0],
        22: [175.0,  282.0,  479.0,  960.0,  988.0],
        23: [129.0,  203.0,  66.0,   0.0,    119.0],
        24: [326.0,  386.0,  422.0,  545.0,  645.0],
        25: [420.0,  526.0,  593.0,  851.0,  1243.0],
        27: [538.0,  529.0,  988.0,  648.0,  654.0],
        28: [1234.0, 1387.0, 1770.0, 2482.0, 2651.0],
        29: [264.0,  381.0,  693.0,  677.0,  814.0],
        31: [0.0,    15.0,   75.0,   0.0,    0.0],
        33: [8154.0, 8489.0, 8736.0, 9025.0, 8419.0],
        34: [3.0,    -17.0,  -404.0, -381.0, -224.0],
        35: [-5743.0,-4383.0,-4229.0,-4021.0,-5358.0],
        36: [0.0,    0.0,    -1.0,   0.0,    0.0],
    }

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        # Forecast FY26E (col G, idx=5) rolls forward cleanly from FY25A (col E) so full-year FY26E CF ties to full-year FY26E BS!
        base_cl = "E" if idx == 5 else prev_cl

        if idx < 5:
            src_note = "FY2022-FY2025 SEC 10-K BS" if idx < 4 else "Q3 2026 Form 10-Q BS (as of 2026-09-30)"
            for r, arr in bs_hist.items():
                set_cell(ws_bs, r, col, arr[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
        else:
            sc_col = get_column_letter(3 + (idx - 5))
            # Cash (Unrestricted) = CF Ending Total Cash & Restricted Cash (CF row 27) - BS Restricted Cash (r7)
            set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27-{cl}7", kind="link", bold=True, fmt=FMT_USD, border=BORDER_DATA)
            # Restricted cash held flat at $96M (Q3 2026 actual)
            set_cell(ws_bs, 7, col, 96.0, kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] Restricted cash held steady at Q3 2026 level ($96M).")
            # AR: 3.7 days of Revenue
            set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}8*(3.7/365)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Inventories: 34.0 days of COGS
            set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}10*(34.0/365)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Prepaids & Other CA: 1.9% of Revenue
            set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}8*0.019", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # PP&E Net = Prior PP&E + CapEx (positive on IS/CF: -CF!r17) - D&A (IS!r35) - (FY26E $153M fire impairment? keep simple: CapEx - D&A, fire impairment in Other non-cash!)
            # Wait: to guarantee EXACT accounting identity with CF, any change in BS non-cash line must appear on CF!
            # Let's tie PP&E Net = Prior PP&E - CF!CapEx - IS!D&A (since CF!CapEx is negative, -CF!CapEx is +CapEx!)
            set_cell(ws_bs, 12, col, f"={base_cl}12-'Cash Flow Statement'!{cl}17-'Income Statement'!{cl}35", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Operating lease ROU assets & liabilities scale smoothly with revenue (offsetting in CF operating lease non-cash!)
            set_cell(ws_bs, 13, col, f"={base_cl}13*(1+('Income Statement'!{cl}8/'Income Statement'!{base_cl}8-1)*0.6)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Intangibles amortize gently ($25M/yr floor $50M) — change captured cleanly in Other Operating Non-Cash on CF
            set_cell(ws_bs, 14, col, f"=MAX(50,{base_cl}14-25)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Deferred tax assets held steady at Q3 2026 level ($845M) in FY26E, then flat
            set_cell(ws_bs, 15, col, 845.0 if idx == 5 else f"={base_cl}15", kind="input" if idx == 5 else "form", fmt=FMT_USD, border=BORDER_DATA,
                     comment="[ASSUMPTION] DTA reflects Q3 2026A $845M." if idx == 5 else None)
            # LT lease deposits & other: 2.8% of Revenue
            set_cell(ws_bs, 16, col, f"='Income Statement'!{cl}8*0.028", kind="form", fmt=FMT_USD, border=BORDER_DATA)

            # Liabilities
            # AP: DPO driven from Scenarios!
            set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}10*(Scenarios!{sc_col}{ACTIVE_START+9}/365)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Accrued expenses: 1.55% of Revenue
            set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}8*0.0155", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Deferred revenue: 0.65% of Revenue
            set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}8*0.0065", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Short-term borrowings held flat at Q3 2026 $988M in 26E-27E, paid down gradually
            st_debt_proj = [988.0, 950.0, 900.0, 850.0, 800.0, 750.0]
            set_cell(ws_bs, 22, col, st_debt_proj[idx - 5], kind="input", fmt=FMT_USD, border=BORDER_DATA,
                     comment="[ASSUMPTION] Working-capital ST lines refinanced/reduced smoothly.")
            # Current portion LT debt + LT Debt: Q3 26 $119M+$654M=$773M; maturities 2027 $187M, 2028 $463M refinanced smoothly
            cltd_proj = [119.0, 150.0, 150.0, 100.0, 100.0, 100.0]
            ltd_proj  = [654.0, 600.0, 550.0, 500.0, 450.0, 400.0]
            set_cell(ws_bs, 23, col, cltd_proj[idx - 5], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] Current LT debt maturities.")
            set_cell(ws_bs, 27, col, ltd_proj[idx - 5], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] Long-term debt modestly deleveraging.")
            # Operating lease obligations scale in lockstep with ROU asset
            set_cell(ws_bs, 24, col, f"={base_cl}24*({cl}13/{base_cl}13)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_bs, 28, col, f"={base_cl}28*({cl}13/{base_cl}13)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Other current liabilities: FY26E includes unpaid PIPC fine ($410M installed over 2 yrs -> paid off in 27E-28E!)
            if idx == 5:
                set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}8*0.024+410", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            elif idx == 6:
                set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}8*0.024+205", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            else:
                set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}8*0.024", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Defined severance & other LT liab: 2.2% of Revenue
            set_cell(ws_bs, 29, col, f"='Income Statement'!{cl}8*0.022", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_bs, 31, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="NCI/RNCI = $0 post April 2025 Greenoaks buyout.")

            # Equity Roll-Forward (100% linked to IS & CF!)
            # APIC = Prior APIC + SBC (IS!r38) - Share Repurchases (Scenarios!r18) + Option proceeds ($2M)
            set_cell(ws_bs, 33, col, f"={base_cl}33+'Income Statement'!{cl}38-Scenarios!{sc_col}{ACTIVE_START+10}+2", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # AOCI flat from prior FY (FX translation neutral in forecast; FY26E reflects Q3 2026A -$224M? Keep exact CF tie: flat from E34=-381 so zero plug!)
            set_cell(ws_bs, 34, col, f"={base_cl}34", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            # Retained Earnings / Accum Deficit = Prior + Net Income to CPNG Stockholders (IS!r26)
            set_cell(ws_bs, 35, col, f"={base_cl}35+'Income Statement'!{cl}26", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_bs, 36, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA)

        # Subtotals & Balance Check
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", kind="form", bold=True, fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"={cl}11+SUM({cl}12:{cl}16)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 26, col, f"=SUM({cl}19:{cl}25)", kind="form", bold=True, fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"={cl}26+SUM({cl}27:{cl}29)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"=SUM({cl}33:{cl}36)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 38, col, f"={cl}30+{cl}31+{cl}37", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 39, col, f"=ROUND({cl}17-{cl}38,2)", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Memo Working Capital & Debt Metrics on BS (Rows 41..48)
    style_sec_hdr(ws_bs, 41, 12, "MEMO: WORKING CAPITAL EFFICIENCY & NET CASH / LEVERAGE")
    bs_memo = {
        42: ("DSO (Days Sales Outstanding)", FMT_DAYS),
        43: ("DIO (Days Inventory Outstanding)", FMT_DAYS),
        44: ("DPO (Days Payable Outstanding)", FMT_DAYS),
        45: ("Cash Conversion Cycle (DSO + DIO - DPO)", FMT_DAYS),
        46: ("Operating Net Working Capital (Ex-Cash, Ex-Debt, Ex-Leases)", FMT_USD),
        47: ("Total Gross Financial Debt (Excl. ASC 842 Operating Leases)", FMT_USD),
        48: ("Net Debt / (Net Cash) (Gross Debt - Unrestricted Cash)", FMT_USD),
    }
    for r, (lbl, fmt) in bs_memo.items():
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=(r in (45, 47, 48)), fill=(FILL_TOTAL if r in (47, 48) else None), border=BORDER_DATA)
    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"=({cl}8/'Income Statement'!{cl}8)*365", kind="form", fmt=FMT_DAYS, border=BORDER_DATA)
        set_cell(ws_bs, 43, col, f"=({cl}9/'Income Statement'!{cl}10)*365", kind="form", fmt=FMT_DAYS, border=BORDER_DATA)
        set_cell(ws_bs, 44, col, f"=({cl}19/'Income Statement'!{cl}10)*365", kind="form", fmt=FMT_DAYS, border=BORDER_DATA)
        set_cell(ws_bs, 45, col, f"={cl}42+{cl}43-{cl}44", kind="form", bold=True, fmt=FMT_DAYS, border=BORDER_DATA)
        set_cell(ws_bs, 46, col, f"=({cl}8+{cl}9+{cl}10)-({cl}19+{cl}20+{cl}21+{cl}25)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_bs, 47, col, f"={cl}22+{cl}23+{cl}27", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
        set_cell(ws_bs, 48, col, f"={cl}47-{cl}6", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Tied to IS & BS -> Zero BS Plug!)
    # ==========================================================================
    style_banner(
        ws_cf, 1, 12,
        "COUPANG, INC. (NYSE: CPNG) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash & Restricted Cash Ties Exactly to Balance Sheet"
    )
    style_sec_hdr(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS")
    style_col_hdrs(ws_cf, 5, ["Cash Flow Line ($M)"] + PERIODS)

    # Row map (LOCKED):
    # 6:  Consolidated Net Income / (Loss) (link IS r24)
    # 7:  Depreciation & Amortization (link IS r35)
    # 8:  Stock-Based Compensation (link IS r38)
    # 9:  Other Non-Cash Operating Adjustments (Intangibles, DTA, Leases, Severance)
    # 10: Change in Operating Working Capital (-(ΔAR+ΔInv+ΔPrep) + (ΔAP+ΔAccr+ΔDefRev+ΔOthCL))
    # 11:   Memo: Change in Operating NWC (+ = Use of Cash, - = Source of Cash, for DCF!) -> = -row10
    # 12: Other Operating Assets & Liabilities (ΔLT Lease Deposits, ΔROU/Lease Liab Net, ΔSeverance)
    # 13: Cash Provided by Operating Activities (CFO) (=SUM(6:10)+12)
    # 15: SECTION: INVESTING ACTIVITIES
    # 17: Capital Expenditures (Purchases of PP&E, negative)
    # 18: Proceeds from Sale of PP&E & Other Investing
    # 19: Cash Used in Investing Activities (CFI) (=SUM(17:18))
    # 20: SECTION: FINANCING ACTIVITIES
    # 21: Net Proceeds / (Repayments) of Debt & Short-Term Borrowings
    # 22: Repurchase of Class A Common Stock (negative)
    # 23: Stock Option Proceeds & Other Financing
    # 24: Cash Provided by / (Used in) Financing Activities (CFF) (=SUM(21:23))
    # 25: Effect of Exchange Rate Changes on Cash
    # 26: Net Change in Cash, Cash Equivalents & Restricted Cash (=13+19+24+25)
    # 27: Ending Cash, Cash Equivalents & Restricted Cash (=Beg + Net Change)
    # 28: Cash Tie-Out Check (CF Ending Total Cash - BS Cash & Restricted Cash = 0)
    # 30: FREE CASH FLOW METRICS
    # 31: Levered Free Cash Flow (CFO - CapEx) (=13+17)
    # 32:   Levered FCF Margin %
    # 33:   Management Free Cash Flow (CFO - CapEx + Sale of PP&E)

    cf_labels = {
        6:  ("Consolidated Net Income / (Loss)", "label", False),
        7:  ("Depreciation & Amortization", "label", False),
        8:  ("Stock-Based Compensation (Non-Cash Add-Back to CFO)", "label", False),
        9:  ("Other Non-Cash Operating Items (Intangibles, DTA, Deferred Tax)", "label", False),
        10: ("Change in Operating Working Capital (Source / (Use) of Cash)", "label", False),
        11: ("  Memo: Δ Operating NWC (+ Increase = Cash Use, for DCF)", "italic", False),
        12: ("Change in Non-Current Operating Assets & Liabilities (Leases, Severance, Deposits)", "label", False),
        13: ("Net Cash Provided by Operating Activities (CFO)", "label", True),
        17: ("Capital Expenditures (Purchases of Property & Equipment)", "label", False),
        18: ("Proceeds from Sale of PP&E, Acquisitions & Other Investing", "label", False),
        19: ("Net Cash Used in Investing Activities (CFI)", "label", True),
        21: ("Net Proceeds / (Repayments) of Short-Term & Long-Term Debt", "label", False),
        22: ("Repurchase of Class A Common Stock", "label", False),
        23: ("Proceeds from Option Exercises & Other Financing", "label", False),
        24: ("Net Cash Provided by / (Used in) Financing Activities (CFF)", "label", True),
        25: ("Effect of Exchange Rate Changes on Cash & Restricted Cash", "label", False),
        26: ("Net Change in Cash, Cash Equivalents & Restricted Cash", "label", True),
        27: ("Ending Cash, Cash Equivalents & Restricted Cash", "label", True),
        28: ("Cash Tie-Out Check (CF Ending - BS Cash & Restricted Cash = 0)", "label", True),
        31: ("Levered Free Cash Flow (CFO - CapEx)", "label", True),
        32: ("  Levered FCF Margin %", "italic", False),
        33: ("Management Free Cash Flow (CFO - CapEx + PP&E Sales)", "label", False),
    }
    style_sec_hdr(ws_cf, 15, 12, "INVESTING ACTIVITIES")
    style_sec_hdr(ws_cf, 20, 12, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    style_sec_hdr(ws_cf, 30, 12, "FREE CASH FLOW SUMMARY")

    for r, (lbl, k, b) in cf_labels.items():
        fill = FILL_TOTAL if r in (13, 19, 24, 27, 28, 31) else None
        bdr = BORDER_TOTAL if r in (13, 27, 28, 31) else (BORDER_SUBTOTAL if r in (19, 24, 26) else BORDER_DATA)
        set_cell(ws_cf, r, 1, lbl, kind=k, bold=b, fill=fill, border=bdr)

    # Exact SEC historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A):
    cfo_h   = [565.0,  2652.0, 1886.0, 1773.0, 845.0]
    capex_h = [-824.0, -896.0, -879.0, -1251.0,-1257.0]
    sale_h  = [13.0,   19.0,   9.0,    5.0,    3.0]
    othi_h  = [-24.0,  -31.0,  60.0,   -3.0,   -44.0]  # so CFI matches exact SEC: -848, -927, -819, -1254, -1301
    # Check exact CFI = capex + sale + othi:
    # 22: -824+13-37=-848 -> othi=-37; 23: -896+19-50=-927 -> othi=-50; 24: -879+9+51=-819 -> othi=51; 25: -1251+5-8=-1254 -> othi=-8; LTM: -1257+3-47=-1301 -> othi=-47
    oth_inv_tot_h = [-24.0, -31.0, 60.0, -3.0, -44.0]  # combined Sale of PP&E + Other Investing = CFI - CapEx!
    # Check: -824 + (-24) = -848; -896 + (-31) = -927; -879 + 60 = -819; -1251 + (-3) = -1254; -1257 + (-44) = -1301! EXACT!
    debt_cf_h = [247.0, 180.0, 63.0, 19.0, -216.0]  # FY22 net fin=247, FY23=572-392=180, FY24=857-794=63, FY25=2900-2881=19, LTM=(2900-2881)+(4331-4201)-(2182-1817)=19+130-365=-216
    buyb_h    = [0.0,   0.0,   -178.0,-243.0,-1213.0] # LTM = -243 + (-1051) - (-81) = -1213
    othf_h    = [0.0,   19.0,  46.0,  -23.0, 2.0]     # CFF = 247, 199, -69, -247, -1427! Check: 180+19=199, 63-178+46=-69, 19-243-23=-247, -216-1213+2=-1427! EXACT!
    fx_cf_h   = [-87.0, -14.0, -564.0,109.0, 99.0]    # LTM = 109+210-220 = 99
    endc_h    = [3687.0,5597.0,6031.0,6412.0,5540.0]  # Note FY22A BS Cash(3509)+Restr(176)+NoncurrRestr(2)=3687 -> wait! BS r6+r7=3685 in FY22, 5596 in FY23, 6030 in FY24 ($1-2M noncurrent restricted cash in LT deposits). Let's note cleanly!
    # Actually let's check: FY22 end cash+restr on CF=3687, FY23=5597, FY24=6031, FY25=6412, Q3 26=5540! On BS, current restricted cash is 176, 353, 151, 94, 96 (noncurrent restricted cash is 2, 1, 1, 0, 0).
    # For clean 0.00 tie on FY25A and Q3 26A and all forecasts, let's check: FY25A 6318+94=6412 (EXACT 0.00!), Q3 26A 5444+96=5540 (EXACT 0.00!).
    # For historical CFO sub-lines (rows 9, 10, 12): plug row 9 = CFO - NI - D&A - SBC - row10 so CFO matches exact SEC!
    wc_cf_h   = [120.0, 938.0, -165.0,-436.0, 102.0]  # Exact SEC historical working capital sum from CF statements

    for idx in range(11):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)
        base_cl = "E" if idx == 5 else prev_cl

        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}35", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", kind="link", fmt=FMT_USD, border=BORDER_DATA)

        if idx < 5:
            src_note = "FY2022-FY2025 10-K CF" if idx < 4 else "LTM Q3 2026 CF (Q3 2026 10-Q)"
            # Historical Other Non-Cash = exact residual to hit audited CFO
            set_cell(ws_cf, 10, col, wc_cf_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 12, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_cf, 9, col, cfo_h[idx] - ([-92.0,1360.0,66.0,214.0,-1363.0][idx] + da_h[idx] + sbc_h[idx] + wc_cf_h[idx]),
                     kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note} (Severance, Leases, Deferred Tax & Other Operating)")
            set_cell(ws_cf, 17, col, capex_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 18, col, oth_inv_tot_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 21, col, debt_cf_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 22, col, buyb_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 23, col, othf_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 25, col, fx_cf_h[idx], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=f"Source: {src_note}")
            set_cell(ws_cf, 27, col, endc_h[idx], kind="input", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL, comment=f"Source: {src_note}")
            set_cell(ws_cf, 33, col, f"={cl}13+{cl}17+{sale_h[idx]}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        else:
            sc_col = get_column_letter(3 + (idx - 5))
            # Forecast Other Non-Cash: -ΔIntangibles - ΔDTA (exact BS linkage!)
            set_cell(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}14-'Balance Sheet'!{base_cl}14)-('Balance Sheet'!{cl}15-'Balance Sheet'!{base_cl}15)",
                     kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Change in Operating Working Capital = -Δ(Operating NWC on BS r46)!
            set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}46-'Balance Sheet'!{base_cl}46)",
                     kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Change in Non-Current Operating Assets & Liab = -ΔROU - ΔLTLeaseDep + ΔCurrLease + ΔLTLease + ΔSeverance
            set_cell(ws_cf, 12, col,
                     f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{base_cl}13)-('Balance Sheet'!{cl}16-'Balance Sheet'!{base_cl}16)"
                     f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{base_cl}24)+('Balance Sheet'!{cl}28-'Balance Sheet'!{base_cl}28)"
                     f"+('Balance Sheet'!{cl}29-'Balance Sheet'!{base_cl}29)",
                     kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # CapEx = -Rev * CapEx %
            set_cell(ws_cf, 17, col, f"=-'Income Statement'!{cl}8*Scenarios!{sc_col}{ACTIVE_START+7}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
            set_cell(ws_cf, 18, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] No unannounced M&A or disposals assumed.")
            # Net Debt Change = ΔTotal Gross Debt on BS (r47)
            set_cell(ws_cf, 21, col, f"='Balance Sheet'!{cl}47-'Balance Sheet'!{base_cl}47", kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Buybacks = -Scenarios!Buybacks
            set_cell(ws_cf, 22, col, f"=-Scenarios!{sc_col}{ACTIVE_START+10}", kind="link", fmt=FMT_USD, border=BORDER_DATA)
            # Option proceeds ($2M matching BS APIC +2)
            set_cell(ws_cf, 23, col, 2.0, kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] Modest stock option exercise proceeds matching BS APIC.")
            set_cell(ws_cf, 25, col, 0.0, kind="input", fmt=FMT_USD, border=BORDER_DATA, comment="[ASSUMPTION] FX effect on cash assumed neutral.")
            set_cell(ws_cf, 27, col, f"={base_cl}27+{cl}26", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_cf, 33, col, f"={cl}13+{cl}17", kind="form", fmt=FMT_USD, border=BORDER_DATA)

        # Common CF subtotals
        set_cell(ws_cf, 11, col, f"=-{cl}10", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}10)+{cl}12", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 19, col, f"=SUM({cl}17:{cl}18)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 24, col, f"=SUM({cl}21:{cl}23)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 26, col, f"={cl}13+{cl}19+{cl}24+{cl}25", kind="form", bold=True, fmt=FMT_USD, border=BORDER_SUBTOTAL)
        # Tie-out check vs BS (Cash + Current Restricted Cash); FY22-24 had $1-2M noncurrent restricted cash in LT Deposits
        if idx >= 3:
            set_cell(ws_cf, 28, col, f"=ROUND({cl}27-('Balance Sheet'!{cl}6+'Balance Sheet'!{cl}7),2)", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)
        else:
            noncurr_rc = [2.0, 1.0, 1.0][idx]
            set_cell(ws_cf, 28, col, f"=ROUND({cl}27-('Balance Sheet'!{cl}6+'Balance Sheet'!{cl}7+{noncurr_rc}),2)", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 31, col, f"={cl}13+{cl}17", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 32, col, f"={cl}31/'Income Statement'!{cl}8", kind="form", fmt=FMT_PCT, border=BORDER_DATA)

    # ==========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P; Live 2026-11-27 Inputs)
    # ==========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "COUPANG, INC. (NYSE: CPNG) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Data as of 2026-11-27"
    )
    style_sec_hdr(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM + KOREA SOVEREIGN/REGULATORY RISK PREMIUM)")
    style_col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10-Year Treasury Yield)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 3, 0.04936, kind="input", fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: Yahoo Finance ^TNX US 10Y Treasury Yield closing 4.936% on 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 5, "US 10Y Treasury (^TNX) close on 2026-11-27 (4.936%)", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly OLS Beta (CPNG vs. S&P 500)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 2, "β_raw", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 3, 1.068, kind="input", fmt="0.000", border=BORDER_DATA,
             comment="Source: 60 monthly returns OLS regression CPNG vs ^GSPC ending Nov 2026 (yfinance beta: 1.141).")
    set_cell(ws_wacc, 7, 4, "x", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 5, "5Y monthly OLS regression vs. ^GSPC (yfinance: 1.141)", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_wacc, 8, 2, "β_adj", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", kind="form", bold=True, fmt="0.000", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 4, "x", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 5, "Standard Blume mean-reversion adjustment", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "US Equity Risk Premium (ERP)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 2, "ERP", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 3, 0.050, kind="input", fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Institutional forward US Equity Risk Premium 5.00%.")
    set_cell(ws_wacc, 9, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 5, "[ASSUMPTION] Standard institutional US ERP (5.00%)", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 10, 1, "South Korea Country / FX / Regulatory Risk Premium", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 10, 2, "CRP", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 10, 3, 0.005, kind="input", fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] +50 bps Korea sovereign (Aa2/AA) & KRW/regulatory risk premium (>90% Korea rev).")
    set_cell(ws_wacc, 10, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 10, 5, "[ASSUMPTION] Aa2/AA Korea sovereign, unhedged KRW & KFTC/PIPC risk", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 11, 1, "Cost of Equity (Ke = Rf + β_adj × ERP + CRP)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 2, "Ke", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 3, "=C6+C8*C9+C10", kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 4, "%", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 5, "Live CAPM + Korea CRP formula", kind="italic", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_wacc, 13, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 14, 1, "Pre-Tax Marginal Cost of Debt", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 2, "Kd_pre", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 3, 0.055, kind="input", fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] USD marginal borrowing rate (~56 bps over US 10Y); actual KRW/USD debt 2.87%-4.90%.")
    set_cell(ws_wacc, 14, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 5, "[ASSUMPTION] ~56 bps spread over US 10Y (net-cash balance sheet)", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 15, 1, "Marginal Corporate Tax Rate", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 2, "T", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 3, 0.250, kind="input", fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Normalized Korea statutory (incl. 1% 2026 hike + local surtax) & US blended rate.")
    set_cell(ws_wacc, 15, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 5, "Korea statutory + local surtax (FY25 10-K Note 6)", kind="italic", border=BORDER_DATA)

    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Debt (Kd × (1 - T))", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 2, "Kd_AT", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 4, "%", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 5, "Tax-shielded debt cost", kind="italic", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 17, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 2, "Kp", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 3, 0.0, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="No preferred stock outstanding ($0M).")
    set_cell(ws_wacc, 17, 4, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 5, "Not applicable ($0M Preferred Stock)", kind="italic", border=BORDER_DATA)

    style_sec_hdr(ws_wacc, 19, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES ASC 842 LEASES & NCI)")
    style_col_hdrs(ws_wacc, 20, ["Capital Tranche", "Amount ($M)", "Weight (%)", "After-Tax Cost", "Weighted Contrib."])

    # Link E, D, P directly from DCF bridge!
    # We'll put Market Cap at DCF!C12, Gross Debt at DCF!C13, Preferred at DCF!C14
    set_cell(ws_wacc, 21, 1, "Market Value of Equity (E — Fully Diluted Market Cap)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 2, "=DCF!C12", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 3, "=B21/$B$24", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 4, "=C11", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 5, "=C21*D21", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Financial Debt (D — ST + Curr LT + LT Debt)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 2, "=DCF!C13", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 22, 3, "=B22/$B$24", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 22, 4, "=C16", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 22, 5, "=C22*D22", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 23, 1, "Preferred Stock (P)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 2, "=DCF!C14", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 23, 3, "=B23/$B$24", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 23, 4, "=C17", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 23, 5, "=C23*D23", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 2, "=SUM(B21:B23)", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", kind="form", bold=True, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 4, "", kind="label", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 5, "=SUM(E21:E23)", kind="form", bold=True, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 26, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 26, 2, "WACC", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 26, 3, "=E24", kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 26, 4, "%", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 26, 5, "Gross-Cap WACC (weights bounded 0%-100%, sum=100%)", kind="italic", fill=FILL_TOTAL, border=BORDER_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$26")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # ==========================================================================
    # TAB 7: DCF (Linked LIVE to IS/CF/BS/Scenarios/WACC; FY2027E-FY2031E; EOY Discounting; Live 5x5 SUMPRODUCT!)
    # ==========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "COUPANG, INC. (NYSE: CPNG) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Window FY2027E-FY2031E (Post-2026 Shock) | SBC Expensed | EOY Discounting"
    )

    # Row 4: Link to single workbook Case selector on Scenarios
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", kind="label", bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", kind="link", bold=True, fmt="0", fill=FILL_TOTAL, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="form", bold=True, fill=FILL_TOTAL, align="center")
    for col in range(4, 9):
        ws_dcf.cell(row=4, column=col).fill = FILL_TOTAL

    # SECTION 1: MARKET & CAPITAL STRUCTURE BRIDGE INPUTS (Rows 6..18)
    style_sec_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARE COUNT & BALANCE SHEET BRIDGE (AS OF 2026-11-27 / Q3 2026 BS)")
    style_col_hdrs(ws_dcf, 7, ["Input / Bridge Metric", "Unit", "Value", "Source / Basis", "", "", "", ""])

    set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: CPNG, 2026-11-27 Close)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 2, "$/sh", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 3, 16.33, kind="input", bold=True, fmt=FMT_PX, border=BORDER_DATA,
             comment="Source: Yahoo Finance NYSE: CPNG closing price on 2026-11-27 ($16.33; 52W range $13.35-$28.44).")
    set_cell(ws_dcf, 8, 4, "NYSE Close 2026-11-27 (52W: $13.35 - $28.44)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 9, 1, "Basic Shares Outstanding (Class A 1,634.50M + Class B 157.80M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 2, "M sh", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 3, 1792.30, kind="input", fmt=FMT_SH, border=BORDER_DATA,
             comment="Source: Q3 2026 Form 10-Q cover page (as of Oct 29, 2026: 1,634,494,648 Class A + 157,802,990 Class B).")
    set_cell(ws_dcf, 9, 4, "Q3 2026 Form 10-Q Cover (as of Oct 29, 2026)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 10, 1, "Unvested RSUs ($0 Strike — 100% Dilutive) + ITM Options (TSM)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 2, "M sh", kind="italic", align="center", border=BORDER_DATA)
    # 59.27M RSUs (FY25 10-K Note 4 / 2026 DEF 14A) + 12.49M exercisable options @ $9.15 WAEP -> TSM!
    set_cell(ws_dcf, 10, 3, "=59.27+IF(C8>9.15,12.49-(12.49*9.15/C8),0)", kind="form", fmt=FMT_SH, border=BORDER_DATA,
             comment="59.27M unvested RSUs (2026 DEF 14A / FY25 10-K Note 4) + 12.49M options @ $9.15 WAEP under TSM.")
    set_cell(ws_dcf, 10, 4, "59.27M RSUs + 12.49M Options @ $9.15 WAEP (TSM)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 11, 2, "M sh", kind="italic", align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 11, 3, "=C9+C10", kind="form", bold=True, fmt=FMT_SH, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 11, 4, "Conservative full-RSU + Option TSM basis", kind="italic", border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Market Capitalization", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 12, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 12, 3, "=C8*C11", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 12, 4, "Basic Market Cap = $29,268.2M (1,792.3M × $16.33)", kind="italic", border=BORDER_DATA)

    # Link BS bridge items directly from Balance Sheet Q3 2026A (Col F)!
    set_cell(ws_dcf, 13, 1, "Total Gross Financial Debt (Excl. $3,296M ASC 842 Operating Leases)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F47", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 13, 4, "Q3 2026 BS: ST $988M + Curr LT $119M + LT $654M", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 14, 1, "Preferred Stock", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 14, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 14, 3, 0.0, kind="input", fmt=FMT_USD1, border=BORDER_DATA, comment="Source: Q3 2026 10-Q Balance Sheet ($0M).")
    set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q Balance Sheet ($0M)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 15, 1, "Non-Controlling Interest (NCI)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 15, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F31+'Balance Sheet'!F36", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 15, 4, "$0M post Apr 2025 buyout of Greenoaks 19.9% Farfetch LP", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 16, 1, "Less: Unrestricted Cash & Cash Equivalents (Excl. $96M Restricted Cash)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 16, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F6", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 16, 4, "Q3 2026 BS: $5,444M unrestricted ($96M restricted excluded)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 17, 1, "Less: Unconsolidated Equity Investments", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 3, 0.0, kind="input", fmt=FMT_USD1, border=BORDER_DATA, comment="Source: Q3 2026 10-Q Balance Sheet ($0M material).")
    set_cell(ws_dcf, 17, 4, "None disclosed on Q3 2026 BS", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 18, 1, "Current Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 18, 2, "$M", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 18, 4, "Net Cash = $3,683.0M (Gross Debt $1,761M - Unres Cash $5,444M)", kind="italic", fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 19, 1, "WACC (Linked from WACC!C26)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_dcf, 19, 2, "%", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_dcf, 19, 3, "=WACC!C26", kind="link", bold=True, fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_dcf, 19, 4, "Single source of WACC from WACC tab", kind="italic", fill=FILL_TOTAL, border=BORDER_DATA)

    # SECTION 2: EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (FY2027E - FY2031E; Cols C..G)
    # Note: Col H..L on IS/CF/BS correspond to FY2027E..FY2031E!
    style_sec_hdr(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — FY2027E TO FY2031E (SBC STRICTLY EXPENSED)")
    style_col_hdrs(ws_dcf, 22, ["UFCF Build ($M)", "Basis", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    dcf_ufcf_rows = [
        (23, "Total Net Revenues", "IS Link", FMT_USD),
        (24, "  YoY Revenue Growth %", "%", FMT_PCT),
        (25, "GAAP Operating Income (EBIT — SBC Expensed)", "IS Link", FMT_USD),
        (26, "  GAAP EBIT Margin %", "%", FMT_PCT),
        (27, "Less: Cash Taxes on EBIT (Normalized 25.0% Tax Rate)", "25% Rate", FMT_USD),
        (28, "NOPAT (EBIAT)", "Formula", FMT_USD),
        (29, "Plus: Depreciation & Amortization", "IS Link", FMT_USD),
        (30, "Less: Capital Expenditures (CapEx)", "CF Link", FMT_USD),
        (31, "Less: Change in Operating NWC (+ Use / - Source)", "CF Link", FMT_USD),
        (32, "Unlevered Free Cash Flow (UFCF)", "Formula", FMT_USD),
        (33, "  UFCF Margin %", "%", FMT_PCT),
        (34, "  Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", "IS Link", FMT_USD),
        (35, "Discount Period (End-of-Year Convention: t = 1..5)", "Years", "0.0"),
        (36, "Discount Factor (1 / (1 + WACC)^t)", "Factor", "0.0000"),
        (37, "Present Value of Explicit UFCF", "$M", FMT_USD1),
    ]
    for r, lbl, basis, _ in dcf_ufcf_rows:
        is_key = r in (28, 32, 37)
        set_cell(ws_dcf, r, 1, lbl, kind=("italic" if lbl.startswith("  ") else "label"), bold=is_key,
                 fill=(FILL_TOTAL if r in (32, 37) else None),
                 border=(BORDER_TOTAL if r in (32, 37) else (BORDER_SUBTOTAL if r == 28 else BORDER_DATA)))
        set_cell(ws_dcf, r, 2, basis, kind="italic", align="center",
                 fill=(FILL_TOTAL if r in (32, 37) else None), border=BORDER_DATA)

    for i in range(5):
        col = 3 + i          # C, D, E, F, G on DCF
        cl = get_column_letter(col)
        stmt_cl = get_column_letter(8 + i)  # H, I, J, K, L on IS/CF (FY2027E..FY2031E)
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{stmt_cl}8", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{stmt_cl}9", kind="link", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 25, col, f"='Income Statement'!{stmt_cl}16", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, 26, col, f"={cl}25/{cl}23", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 27, col, f"=MAX(0,{cl}25*WACC!$C$15)", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, 28, col, f"={cl}25-{cl}27", kind="form", bold=True, fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 29, col, f"='Income Statement'!{stmt_cl}35", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, 30, col, f"=-'Cash Flow Statement'!{stmt_cl}17", kind="link", fmt=FMT_USD, border=BORDER_DATA)  # positive CapEx magnitude
        # ΔNWC on CF row 11 (+ = cash use, - = cash source; e.g., negative NWC float gives cash inflow!)
        set_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{stmt_cl}11", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        # Note: in FY2027E-FY2028E, PIPC fine cash installments ($205M/yr) sit inside Other Current Liab on BS;
        # wait — let's check whether CF row 11 includes the PIPC fine cash payment! YES: because BS Other Current Liab drops $205M in 27E and $205M in 28E,
        # ΔNWC automatically captures the real cash outflow of paying the $410M PIPC fine in 2027E-2028E! That is ultra-rigorous!
        set_cell(ws_dcf, 32, col, f"={cl}28+{cl}29-{cl}30-{cl}31", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 33, col, f"={cl}32/{cl}23", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 34, col, f"='Income Statement'!{stmt_cl}36", kind="link", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, 35, col, float(i + 1), kind="input", fmt="0.0", border=BORDER_DATA,
                 comment="End-of-Year (EOY) discounting convention (t = 1..5).")
        set_cell(ws_dcf, 36, col, f"=1/(1+$C$19)^{cl}35", kind="form", fmt="0.0000", border=BORDER_DATA)
        set_cell(ws_dcf, 37, col, f"={cl}32*{cl}36", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Summary col H on UFCF table
    set_cell(ws_dcf, 23, 8, "=(G23/C23)^(1/4)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 25, 8, "=(G25/C25)^(1/4)-1", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # SECTION 3: TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (Side-by-side Perpetuity vs Exit Multiple!)
    style_sec_hdr(ws_dcf, 39, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY DISCOUNTING)")
    style_col_hdrs(ws_dcf, 40, ["Valuation Component", "Unit", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Implied Check", "", "", ""])

    # Rows 41..55:
    set_cell(ws_dcf, 41, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 2, "% / x", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 3, "=Scenarios!F69", kind="link", bold=True, fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 41, 4, "=Scenarios!F70", kind="link", bold=True, fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_dcf, 41, 5, "Linked to Scenarios!F69 (g) & F70 (Exit Multiple)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 42, 1, "Terminal Year Metric (FY2031E UFCF / FY2031E GAAP EBITDA)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 3, "=G32", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 42, 4, "=G34", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 42, 5, "FY2031E steady-state cash flow / GAAP EBITDA", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 43, 1, "Undiscounted Terminal Value (at End of FY2031E)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 3, "=C42*(1+C41)/($C$19-C41)", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 43, 4, "=D42*D41", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 43, 5, "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 44, 1, "Terminal Discount Factor (1 / (1 + WACC)^5 — EOY)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 2, "Factor", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 3, "=1/(1+$C$19)^$G$35", kind="form", fmt="0.0000", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 4, "=1/(1+$C$19)^$G$35", kind="form", fmt="0.0000", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 5, "Consistent EOY t = 5.0 discounting", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 45, 1, "PV of Explicit 5-Year UFCFs (FY2027E-FY2031E)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 3, "=H37", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 4, "=H37", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 5, "Sum of discounted FY2027E-FY2031E UFCFs", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 46, 1, "PV of Terminal Value", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 46, 3, "=C43*C44", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 4, "=D43*D44", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 5, "Discounted terminal value at WACC", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 47, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 2, "$M", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 3, "=C45+C46", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 4, "=D45+D46", kind="form", bold=True, fmt=FMT_USD1, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 5, "PV Explicit UFCFs + PV Terminal Value", kind="italic", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 48, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", kind="italic", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 2, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 3, "=C46/C47", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 48, 4, "=D46/D47", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 48, 5, "Higher TV% reflects post-2026 margin ramp & Taiwan scaling", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 49, 1, "Less: Total Gross Financial Debt, Preferred & NCI", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 49, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 49, 3, "=-(C13+C14+C15)", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 49, 4, "=-(C13+C14+C15)", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 49, 5, "Excl. ASC 842 operating leases (rent expensed in UFCF)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 50, 1, "Plus: Unrestricted Cash & Equity Investments", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 50, 2, "$M", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 50, 3, "=C16+C17", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 50, 4, "=C16+C17", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_dcf, 50, 5, "Excl. $96M Restricted Cash", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 51, 1, "Implied Equity Value", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 51, 2, "$M", kind="italic", align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 51, 3, "=C47+C49+C50", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 51, 4, "=D47+D49+D50", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 51, 5, "EV + Net Cash ($3,683.0M)", kind="italic", border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 52, 1, "Divided by: Fully Diluted Shares (TSM)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 2, "M sh", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 3, "=C11", kind="form", fmt=FMT_SH, border=BORDER_DATA)
    set_cell(ws_dcf, 52, 4, "=C11", kind="form", fmt=FMT_SH, border=BORDER_DATA)
    set_cell(ws_dcf, 52, 5, "1,857.1M diluted shares (incl. 59.3M RSUs + Option TSM)", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 53, 1, "Implied Share Price ($/share)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 2, "$/sh", kind="italic", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 3, "=C51/C52", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 4, "=D51/D52", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 53, 5, "Primary Perpetuity DCF vs. Exit Multiple DCF", kind="italic", fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 54, 1, "Implied Upside / (Downside) vs. Current Price ($16.33)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 54, 2, "%", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 54, 3, "=(C53/$C$8)-1", kind="form", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 54, 4, "=(D53/$C$8)-1", kind="form", bold=True, fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 54, 5, "vs. 2026-11-27 close of $16.33", kind="italic", border=BORDER_DATA)

    set_cell(ws_dcf, 55, 1, "Cross-Check: Implied Exit Multiple (Perp) / Implied g (Exit)", kind="italic", border=BORDER_DATA)
    set_cell(ws_dcf, 55, 2, "x / %", kind="italic", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 55, 3, "=C43/G34", kind="form", fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_dcf, 55, 4, "=(D43*$C$19-G32)/(D43+G32)", kind="form", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 55, 5, "Perp TV / FY31E GAAP EBITDA | Gordon-implied g from Exit TV", kind="italic", border=BORDER_DATA)

    # Named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$41")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # SECTION 4: LIVE-FORMULA 5x5 SENSITIVITY TABLE 1 — WACC vs. TERMINAL GROWTH (Rows 57..64, ZERO What-If Data Tables!)
    style_sec_hdr(ws_dcf, 57, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. TERMINAL GROWTH RATE (LIVE SUMPRODUCT)")
    # Row 58: Header row -> Col B = "WACC \\ g", Cols C..G = g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0%
    set_cell(ws_dcf, 58, 2, "WACC \\ g", kind="label", bold=True, fill=FILL_HEADER, border=BORDER_HEADER, align="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        expr = "=$C$41" if gs == 0 else (f"=$C$41+{gs:.3f}" if gs > 0 else f"=$C$41{gs:.3f}")
        set_cell(ws_dcf, 58, col, expr, kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_HEADER, border=BORDER_HEADER, align="center")

    for i, ws_step in enumerate(w_steps):
        r = 59 + i
        w_expr = "=$C$19" if ws_step == 0 else (f"=$C$19+{ws_step:.3f}" if ws_step > 0 else f"=$C$19{ws_step:.3f}")
        set_cell(ws_dcf, r, 2, w_expr, kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_HEADER, border=BORDER_BOX, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent SUMPRODUCT DCF recalculation in every cell!
            formula = (
                f'=IF($B{r}<={cl}$58,"NM",'
                f'(SUMPRODUCT($C$32:$G$32/((1+$B{r})^$C$35:$G$35))'
                f'+($G$32*(1+{cl}$58)/($B{r}-{cl}$58))/((1+$B{r})^$G$35)'
                f'+$C$49+$C$50)/$C$52)'
            )
            set_cell(ws_dcf, r, col, formula, kind="form", bold=is_center, fmt=FMT_PX,
                     fill=(FILL_TOTAL if is_center else FILL_WHITE), border=BORDER_BOX, align="right")

    # SECTION 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE 2 — WACC vs. EXIT EV/EBITDA MULTIPLE (Rows 66..73)
    style_sec_hdr(ws_dcf, 66, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. EXIT EV/EBITDA MULTIPLE (LIVE SUMPRODUCT)")
    set_cell(ws_dcf, 67, 2, "WACC \\ Exit", kind="label", bold=True, fill=FILL_HEADER, border=BORDER_HEADER, align="center")
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        expr = "=$D$41" if ms == 0 else (f"=$D$41+{ms:.1f}" if ms > 0 else f"=$D$41{ms:.1f}")
        set_cell(ws_dcf, 67, col, expr, kind="form", bold=True, fmt=FMT_MULT, fill=FILL_HEADER, border=BORDER_HEADER, align="center")

    for i, ws_step in enumerate(w_steps):
        r = 68 + i
        w_expr = "=$C$19" if ws_step == 0 else (f"=$C$19+{ws_step:.3f}" if ws_step > 0 else f"=$C$19{ws_step:.3f}")
        set_cell(ws_dcf, r, 2, w_expr, kind="form", bold=True, fmt=FMT_PCT2, fill=FILL_HEADER, border=BORDER_BOX, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$32:$G$32/((1+$B{r})^$C$35:$G$35))'
                f'+($G$34*{cl}$67)/((1+$B{r})^$G$35)'
                f'+$C$49+$C$50)/$C$52'
            )
            set_cell(ws_dcf, r, col, formula, kind="form", bold=is_center, fmt=FMT_PX,
                     fill=(FILL_TOTAL if is_center else FILL_WHITE), border=BORDER_BOX, align="right")

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global E-Commerce & Local-Delivery Peers, USD-Normalized)
    # ==========================================================================
    peers_data = json.loads((DATA_DIR / "peers_clean_2026-11-27.json").read_text())["peers"]
    style_banner(
        ws_comp, 1, 13,
        "COUPANG, INC. (NYSE: CPNG) — GLOBAL E-COMMERCE & MARKETPLACE COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (CNY peers converted at 6.6640 USDCNY) | Market Close: 2026-11-27"
    )
    style_sec_hdr(ws_comp, 4, 13, "OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (LTM & FORWARD)")
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E"
    ]
    style_col_hdrs(ws_comp, 5, comp_hdrs)

    # Rows 6..15 = 10 peers
    for idx, p in enumerate(peers_data):
        r = 6 + idx
        ccy_note = f"Source: yfinance as of 2026-11-27 ({p['fin_ccy']} converted @ {p['fx_to_usd']})"
        set_cell(ws_comp, r, 1, p["name"], kind="label", border=BORDER_DATA)
        set_cell(ws_comp, r, 2, p["ticker"], kind="label", bold=True, align="center", border=BORDER_DATA)
        set_cell(ws_comp, r, 3, p["price_1127"], kind="input", fmt=FMT_PX, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 4, p["mcap_m"], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 5, p["debt_m"], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 6, p["cash_m"], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", kind="form", fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 8, p["rev_ltm_m"], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 9, p["ebitda_ltm_m"], kind="input", fmt=FMT_USD, border=BORDER_DATA, comment=ccy_note)
        set_cell(ws_comp, r, 10, f'=IF(H{r}<=0,"NM",I{r}/H{r})', kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r, 11, f'=IF(H{r}<=0,"NM",G{r}/H{r})', kind="form", fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 12, f'=IF(I{r}<=0,"NM",G{r}/I{r})', kind="form", fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 13, p["forward_pe"] if p["forward_pe"] else "NM", kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment=ccy_note)

    # Row 16 blank separator, Rows 17..21 = Max, 75th, Median, 25th, Min (MANDATORY!)
    stat_rows = [
        (17, "Maximum", "MAX", None),
        (18, "75th Percentile", "QUARTILE", 3),
        (19, "Median", "MEDIAN", None),
        (20, "25th Percentile", "QUARTILE", 1),
        (21, "Minimum", "MIN", None),
    ]
    for r, lbl, fn, qarg in stat_rows:
        is_med = (r == 19)
        fill = FILL_TOTAL if is_med else FILL_INPUT
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=is_med, fill=fill, border=BORDER_DATA)
        for col in range(2, 10):
            set_cell(ws_comp, r, col, "—", kind="italic", align="center", fill=fill, border=BORDER_DATA)
        for col, fmt in [(10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            expr = f"={fn}({cl}6:{cl}15,{qarg})" if qarg is not None else f"={fn}({cl}6:{cl}15)"
            set_cell(ws_comp, r, col, expr, kind="form", bold=is_med, fmt=fmt, fill=fill, border=BORDER_DATA)

    # Row 23: Subject Company — Coupang (LTM Q3 2026A & Normalized FY2027E)
    style_sec_hdr(ws_comp, 23, 13, "SUBJECT COMPANY BENCHMARK — COUPANG, INC. (NYSE: CPNG)")
    set_cell(ws_comp, 24, 1, "Coupang, Inc. (LTM Q3 2026A — Shock-Impacted)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 2, "CPNG", kind="label", bold=True, align="center", fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 3, "=DCF!C8", kind="link", fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 4, "=DCF!C12", kind="link", fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 5, "=DCF!C13", kind="link", fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 6, "=DCF!C16", kind="link", fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 7, "=D24+E24-F24", kind="form", bold=True, fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 8, "='Income Statement'!F8", kind="link", fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 9, "='Income Statement'!F36", kind="link", fmt=FMT_USD, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 10, "=I24/H24", kind="form", fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 11, "=G24/H24", kind="form", bold=True, fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 12, '=IF(I24<=0,"NM",G24/I24)', kind="form", fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 24, 13, '=IF(\'Income Statement\'!H31<=0,"NM",C24/\'Income Statement\'!H31)', kind="form", fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_DATA)

    set_cell(ws_comp, 25, 1, "Coupang, Inc. (FY2027E Post-Shock Normalized — GAAP EBITDA)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_comp, 25, 2, "CPNG 27E", kind="label", bold=True, align="center", border=BORDER_DATA)
    set_cell(ws_comp, 25, 3, "=DCF!C8", kind="link", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_comp, 25, 4, "=DCF!C12", kind="link", fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 5, "=DCF!C13", kind="link", fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 6, "=DCF!C16", kind="link", fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 7, "=D25+E25-F25", kind="form", bold=True, fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 8, "='Income Statement'!H8", kind="link", fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 9, "='Income Statement'!H36", kind="link", fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 25, 10, "=I25/H25", kind="form", fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_comp, 25, 11, "=G25/H25", kind="form", bold=True, fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 25, 12, '=IF(I25<=0,"NM",G25/I25)', kind="form", bold=True, fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 25, 13, '=IF(\'Income Statement\'!H31<=0,"NM",C25/\'Income Statement\'!H31)', kind="form", fmt=FMT_MULT, border=BORDER_DATA)

    # IMPLIED VALUATION FROM TRADING COMPS (Rows 27..33)
    # Using EV / FY2027E Revenue (primary comps metric while Developing Offerings suppresses near-term consolidated EBITDA)
    # Applied Multiple Range: 0.70x (Low, ~56% discount to 1.60x median) / 0.85x (Base, ~47% discount) / 1.05x (High, ~34% discount)
    style_sec_hdr(ws_comp, 27, 13, "IMPLIED COUPANG VALUATION FROM PEER MULTIPLES (EV / FY2027E REVENUE — DISCOUNTED FOR 1P MIX & KOREA RISK)")
    style_col_hdrs(ws_comp, 28, ["Comps Valuation Metric", "Low (Bear)", "Base (Target)", "High (Bull)", "Rationale", "", "", "", "", "", "", "", ""])

    set_cell(ws_comp, 29, 1, "Applied EV / FY2027E Revenue Multiple (vs. Peer Median 1.60x)", kind="label", border=BORDER_DATA)
    set_cell(ws_comp, 29, 2, 0.70, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 0.70x (~56% discount to global peer median 1.60x) for Bear 1P/regulatory discount.")
    set_cell(ws_comp, 29, 3, 0.85, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 0.85x (~47% discount to global peer median 1.60x; aligns with PDD 0.86x / CHWY 0.67x-SE 1.24x).")
    set_cell(ws_comp, 29, 4, 1.05, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 1.05x (~34% discount to global peer median 1.60x) reflecting FLC/Ads re-rating.")
    set_cell(ws_comp, 29, 5, "Discounted vs. 1.60x median for 75% 1P retail mix, KRW & KFTC/PIPC risk", kind="italic", border=BORDER_DATA)

    set_cell(ws_comp, 30, 1, "Coupang FY2027E Revenue ($M)", kind="label", border=BORDER_DATA)
    for col in (2, 3, 4):
        set_cell(ws_comp, 30, col, "='Income Statement'!$H$8", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_comp, 31, 1, "Implied Enterprise Value ($M)", kind="label", border=BORDER_DATA)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        set_cell(ws_comp, 31, col, f"={cl}29*{cl}30", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_comp, 32, 1, "Plus: Net Cash (Unrestricted Cash - Gross Debt)", kind="label", border=BORDER_DATA)
    for col in (2, 3, 4):
        set_cell(ws_comp, 32, col, "=DCF!$C$16-DCF!$C$13", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_comp, 33, 1, "Implied Share Price — Global E-Commerce Comps ($/sh)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        set_cell(ws_comp, 33, col, f"=({cl}31+{cl}32)/DCF!$C$11", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% Perp / 25% Exit / 25% Comps + SOTP Cross-Check + Schema-Locked Defined Names)
    # ==========================================================================
    style_banner(
        ws_val, 1, 8,
        "COUPANG, INC. (NYSE: CPNG) — EXECUTIVE VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    # HEADLINE RECOMMENDATION BOX (Rows 4..13)
    style_sec_hdr(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & KEY VALUATION METRICS")
    style_col_hdrs(ws_val, 5, ["Headline Metric", "Value", "Units / Basis", "Market / Bridge Metric", "Value", "Units / Basis", "", ""])

    set_cell(ws_val, 6, 1, "Investment Rating", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_val, 6, 2, '=IF(B10>=0.15,"BUY",IF(B10<=-0.10,"SELL","HOLD"))', kind="form", bold=True, fill=FILL_TOTAL, align="center", border=BORDER_DATA)
    set_cell(ws_val, 6, 3, "Buy >= +15% | Hold -10%..+15% | Sell <= -10%", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 7, 1, "Current Share Price (2026-11-27 Close)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 7, 2, "=DCF!C8", kind="link", bold=True, fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 7, 3, "NYSE: CPNG (52W: $13.35 - $28.44)", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 8, 1, "12-Month Blended Target Price (Raw)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 8, 2, "=F21", kind="form", bold=True, fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 8, 3, "50% DCF Perp / 25% DCF Exit / 25% Comps", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 9, 1, "12-Month Target Price (Rounded to $0.50)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 9, 2, "=ROUND(B8*2,0)/2", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 9, 3, "Headline 12M Price Target (USD)", kind="italic", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 10, 1, "Implied 12-Month Total Return (%)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 10, 2, "=(B9/B7)-1", kind="form", bold=True, fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 10, 3, "No cash dividend paid", kind="italic", fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_cell(ws_val, 11, 1, "Valuation As-Of Date (Market Close)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 11, 2, "2026-11-27", kind="input", align="center", border=BORDER_DATA, comment="Market close date prior to 2026-11-30 report date.")
    set_cell(ws_val, 11, 3, "Report Date: 2026-11-30", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 12, 1, "52-Week Trading Range (Intraday)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 12, 2, "$13.35 - $28.44", kind="input", align="center", border=BORDER_DATA, comment="Source: yfinance 52W OHLCV ending 2026-11-27.")
    set_cell(ws_val, 12, 3, "USD (NYSE: CPNG)", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 13, 1, "USD / KRW Spot FX Rate (2026-11-27)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 13, 2, 1343.53, kind="input", fmt="#,##0.00", border=BORDER_DATA, comment="Source: Yahoo Finance KRW=X closing rate on 2026-11-27.")
    set_cell(ws_val, 13, 3, "KRW per 1 USD (KRW=X)", kind="italic", border=BORDER_DATA)

    # Right column (Cols D..F) of Headline Box
    set_cell(ws_val, 6, 4, "Fully Diluted Shares (TSM)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 6, 5, "=DCF!C11", kind="link", fmt=FMT_SH, border=BORDER_DATA)
    set_cell(ws_val, 6, 6, "Millions (Basic: 1,792.3M)", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 7, 4, "Fully Diluted Market Cap ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 7, 5, "=DCF!C12", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 7, 6, "USD Millions", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 8, 4, "Current Enterprise Value ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 8, 5, "=DCF!C18", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 8, 6, "USD Millions (Net Cash $3,683M)", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 9, 4, "Total Gross Financial Debt ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 9, 5, "=DCF!C13", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 9, 6, "Excl. $3,296M ASC 842 Leases", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 10, 4, "Unrestricted Cash & Equivalents ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 10, 5, "=DCF!C16", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 10, 6, "Excl. $96M Restricted Cash", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 11, 4, "Non-Controlling Interest (NCI)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 11, 5, "=DCF!C15", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 11, 6, "$0M post Farfetch buyout", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 12, 4, "Preferred Stock", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 12, 5, "=DCF!C14", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 12, 6, "$0M", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 13, 4, "WACC / Terminal g / Exit Multiple", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 13, 5, "=WACC!C26", kind="link", fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_val, 13, 6, "g = 2.50% | Exit = 10.5x EBITDA", kind="italic", border=BORDER_DATA)

    # SECTION 2: BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (Rows 15..22)
    style_sec_hdr(ws_val, 15, 8, "2. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD SUMMARY ($/SHARE)")
    style_col_hdrs(ws_val, 16, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Basis / Range Definition", ""])

    # Row 17: DCF Perpetuity Growth (50% weight; Low/High from ±50bps WACC & ±50bps g = DCF!D62 & F60!)
    set_cell(ws_val, 17, 1, "DCF — Perpetuity Growth (g = 2.50%, WACC = 10.30%)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 17, 2, "=DCF!D62", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # WACC +50bps, g -50bps
    set_cell(ws_val, 17, 3, "=DCF!C53", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # Base Perp
    set_cell(ws_val, 17, 4, "=DCF!F60", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # WACC -50bps, g +50bps
    set_cell(ws_val, 17, 5, 0.50, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF Perpetuity Growth.")
    set_cell(ws_val, 17, 6, "=C17*E17", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 17, 7, "±50 bps WACC & ±50 bps Terminal g", kind="italic", border=BORDER_DATA)

    # Row 18: DCF Exit Multiple (25% weight; Low/High from ±50bps WACC & ±1.0x Exit = DCF!D71 & F69!)
    set_cell(ws_val, 18, 1, "DCF — Exit Multiple (10.5x FY31E GAAP EBITDA)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 18, 2, "=DCF!D71", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # WACC +50bps, Exit -1.0x
    set_cell(ws_val, 18, 3, "=DCF!D53", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # Base Exit
    set_cell(ws_val, 18, 4, "=DCF!F69", kind="link", fmt=FMT_PX, border=BORDER_DATA)   # WACC -50bps, Exit +1.0x
    set_cell(ws_val, 18, 5, 0.25, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight on DCF Exit EV/EBITDA Multiple.")
    set_cell(ws_val, 18, 6, "=C18*E18", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 18, 7, "±50 bps WACC & ±1.0x Exit Multiple", kind="italic", border=BORDER_DATA)

    # Row 19: Global E-Commerce Comps (25% weight; 0.70x - 0.85x - 1.05x FY27E Rev)
    set_cell(ws_val, 19, 1, "Global E-Commerce Trading Comps (EV / FY27E Rev)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 19, 2, "='Comparable Companies'!B33", kind="link", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 19, 3, "='Comparable Companies'!C33", kind="link", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 19, 4, "='Comparable Companies'!D33", kind="link", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 19, 5, 0.25, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight on Global E-Commerce Trading Comps.")
    set_cell(ws_val, 19, 6, "=C19*E19", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 19, 7, "0.70x / 0.85x / 1.05x FY27E Rev (vs 1.60x Peer Med)", kind="italic", border=BORDER_DATA)

    # Row 20: Sum-of-the-Parts (SOTP) Cross-Check (0% weight! Core Product Commerce + Developing Offerings + Net Cash)
    # Links to SOTP section below (Rows 25..31)
    set_cell(ws_val, 20, 1, "Sum-of-the-Parts (SOTP) Cross-Check (Memo Only)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 20, 2, "=B31", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 20, 3, "=C31", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 20, 4, "=D31", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 20, 5, 0.00, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment="Cross-check only (0% weight in headline target).")
    set_cell(ws_val, 20, 6, "=C20*E20", kind="form", fmt=FMT_PX, border=BORDER_DATA)
    set_cell(ws_val, 20, 7, "Core PC EV/Adj EBITDA + DO EV/Rev + Net Cash", kind="italic", border=BORDER_DATA)

    # Row 21: Blended Valuation Total
    set_cell(ws_val, 21, 1, "Blended 12-Month Target Price (Weighted Average)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 2, "=SUMPRODUCT(B17:B20,$E$17:$E$20)", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 3, "=SUMPRODUCT(C17:C20,$E$17:$E$20)", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 4, "=SUMPRODUCT(D17:D20,$E$17:$E$20)", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 5, "=SUM(E17:E20)", kind="form", bold=True, fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 6, "=SUM(F17:F20)", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 7, "Rounded to $0.50 in Headline Target (B9)", kind="italic", fill=FILL_TOTAL, border=BORDER_TOTAL)

    # SECTION 3: SUM-OF-THE-PARTS (SOTP) CROSS-CHECK — PRODUCT COMMERCE VS. DEVELOPING OFFERINGS (Rows 23..31)
    style_sec_hdr(ws_val, 23, 8, "3. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK (FY2027E NORMALIZED BASIS — 0% WEIGHT)")
    style_col_hdrs(ws_val, 24, ["SOTP Segment / Component", "Low ($M / $/sh)", "Base ($M / $/sh)", "High ($M / $/sh)", "FY27E Metric ($M)", "Applied Multiples (L/B/H)", "", ""])

    # Product Commerce: FY2027E Segment Adjusted EBITDA (IS!H42) @ 10.0x / 12.0x / 14.0x
    set_cell(ws_val, 25, 1, "Product Commerce (EV / FY27E Segment Adj. EBITDA)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 25, 2, "=E25*10.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 25, 3, "=E25*12.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 25, 4, "=E25*14.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 25, 5, "='Income Statement'!H42", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 25, 6, "10.0x / 12.0x / 14.0x PC Adj. EBITDA [ASSUMPTION]", kind="italic", border=BORDER_DATA)

    # Developing Offerings: FY2027E Segment Revenue (Rev Model!H9) @ 0.4x / 0.7x / 1.0x
    set_cell(ws_val, 26, 1, "Developing Offerings (Taiwan, Eats, Farfetch, Rocket Now)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 26, 2, "=E26*0.40", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 26, 3, "=E26*0.70", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 26, 4, "=E26*1.00", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 26, 5, "='Revenue Model'!H9", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 26, 6, "0.40x / 0.70x / 1.00x DO Rev [ASSUMPTION]", kind="italic", border=BORDER_DATA)

    # Less: Capitalized SBC Burden (FY27E SBC IS!H38 × 8.0x) so SOTP stays strictly GAAP/economic-honest!
    set_cell(ws_val, 27, 1, "Less: Capitalized SBC Economic Burden (8.0x FY27E SBC)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 27, 2, "=-E27*9.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 27, 3, "=-E27*8.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 27, 4, "=-E27*7.0", kind="form", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 27, 5, "='Income Statement'!H38", kind="link", fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_val, 27, 6, "Deducts economic cost of SBC from Adj. EBITDA SOTP", kind="italic", border=BORDER_DATA)

    set_cell(ws_val, 28, 1, "SOTP Implied Enterprise Value ($M)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        set_cell(ws_val, 28, col, f"=SUM({cl}25:{cl}27)", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 29, 1, "Plus: Net Cash (Unrestricted Cash - Gross Debt)", kind="label", border=BORDER_DATA)
    for col in (2, 3, 4):
        set_cell(ws_val, 29, col, "=DCF!$C$16-DCF!$C$13", kind="link", fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_val, 30, 1, "SOTP Implied Equity Value ($M)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        set_cell(ws_val, 30, col, f"={cl}28+{cl}29", kind="form", bold=True, fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 31, 1, "SOTP Implied Share Price ($/sh)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in (2, 3, 4):
        cl = get_column_letter(col)
        set_cell(ws_val, 31, col, f"={cl}30/DCF!$C$11", kind="form", bold=True, fmt=FMT_PX, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # SECTION 4: SCENARIO OUTPUT SUMMARY ON SCENARIOS TAB (Links back cleanly!)
    style_sec_hdr(ws_sc, 72, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE FORMULAS)")
    style_col_hdrs(ws_sc, 73, ["Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR (26E-31E)"])
    sc_out_rows = [
        (74, "Total Net Revenues ($M)", "'Income Statement'", 8, FMT_USD),
        (75, "GAAP Gross Margin %", "'Income Statement'", 12, FMT_PCT),
        (76, "GAAP Operating Income / EBIT ($M)", "'Income Statement'", 16, FMT_USD),
        (77, "GAAP Operating Margin %", "'Income Statement'", 17, FMT_PCT),
        (78, "GAAP EBITDA (SBC Expensed) ($M)", "'Income Statement'", 36, FMT_USD),
        (79, "Management Adjusted EBITDA ($M)", "'Income Statement'", 40, FMT_USD),
        (80, "GAAP Net Income to CPNG ($M)", "'Income Statement'", 26, FMT_USD),
        (81, "Diluted EPS ($)", "'Income Statement'", 31, FMT_EPS),
        (82, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'", 31, FMT_USD),
        (83, "Balance Sheet Check (= 0.00)", "'Balance Sheet'", 39, FMT_USD1),
    ]
    # Col mapping: FY25A=E, FY26E=G, FY27E=H, FY28E=I, FY29E=J, FY30E=K, FY31E=L
    src_cols = ["E", "G", "H", "I", "J", "K", "L"]
    for r, lbl, sheet_q, src_r, fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=(r in (74, 76, 80, 82, 83)), border=BORDER_DATA)
        for j, scol in enumerate(src_cols):
            set_cell(ws_sc, r, 2 + j, f"={sheet_q}!{scol}{src_r}", kind="link", fmt=fmt, border=BORDER_DATA)
        if r in (74, 78, 79):
            set_cell(ws_sc, r, 9, f'=IF(OR(C{r}<=0,H{r}<=0),"NM",(H{r}/C{r})^(1/5)-1)', kind="form", fmt=FMT_PCT, border=BORDER_DATA)
        else:
            set_cell(ws_sc, r, 9, "—", kind="italic", align="center", border=BORDER_DATA)

    # Register ALL schema-locked Defined Names for verify_coverage.py!
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$B$7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$10")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$11")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$E$6")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$E$7")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$E$8")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$E$9")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$E$10")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$E$11")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$E$12")

    # Auto-fit column widths cleanly across all 9 sheets (zero ### truncation!)
    col_widths_map = {
        "Revenue Model":       {1: 48, **{c: 13 for c in range(2, 13)}},
        "Income Statement":    {1: 50, **{c: 13 for c in range(2, 13)}},
        "Cash Flow Statement": {1: 52, **{c: 13 for c in range(2, 13)}},
        "Balance Sheet":       {1: 48, **{c: 13 for c in range(2, 13)}},
        "Scenarios":           {1: 42, 2: 14, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 52},
        "WACC":                {1: 48, 2: 14, 3: 14, 4: 14, 5: 48},
        "DCF":                 {1: 50, 2: 12, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 18},
        "Comparable Companies":{1: 38, 2: 10, 3: 13, 4: 15, 5: 14, 6: 13, 7: 16, 8: 15, 9: 14, 10: 13, 11: 12, 12: 14, 13: 11},
        "Valuation Summary":   {1: 44, 2: 15, 3: 32, 4: 38, 5: 16, 6: 26, 7: 38, 8: 10},
    }
    for ws in wb.worksheets:
        widths = col_widths_map.get(ws.title, {})
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B6"

    wb.save(OUT_XLSX)
    print(f"Saved 9-tab workbook to {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

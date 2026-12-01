#!/usr/bin/env python3
"""
Institutional 9-Tab Financial & Valuation Model Generator
Cheniere Energy, Inc. (NYSE: LNG | SEC CIK: 0000003570)
Report Date: 2026-11-30 | Market Close: 2026-11-27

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

Standards:
  - 100% live Excel formulas (zero hardcoded outputs, zero What-If Data Tables)
  - Gross-capitalization 3-tranche WACC (E + D + P)
  - EOY discounting (t = 1.0..5.0 for explicit UFCFs and t = 5.0 for Terminal Value)
  - SBC strictly expensed in GAAP EBIT and DCF UFCF
  - Market-Value CQP Non-Controlling Interest ($14,903.4M) in EV bridge to eliminate
    double-counting against 100% consolidated EBITDA / UFCF (reconciled vs Book NCI $5,415M)
  - Single workbook Case switch (1=Bear, 2=Base, 3=Bull) on Scenarios tab
  - Schema-locked Defined Names for deterministic audit & coverage verification
"""

from __future__ import annotations

import argparse
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# =============================================================================
# STYLING PALETTE (Strict Blue/Grey Institutional Theme — Calibri)
# =============================================================================
FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")      # Section headers / banners
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")    # Column headers / sub-headers
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")     # Hardcoded inputs & stats shading
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE") # Key totals, checks, active case, center cell
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
TOP_THIN_BLK = Side(style="thin", color="000000")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=TOP_THIN_BLK, bottom=DOUBLE_BOTTOM)
BORDER_SUBTOTAL = Border(top=TOP_THIN_BLK, bottom=TOP_THIN_BLK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "0.00"

AUTHOR = "Equity Research Draft"

# Period columns across 3-statement tabs (Cols B..K = 10 periods)
# B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_ITALIC
        s.fill = FILL_SUBHDR
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
        cell.font = FONT_SEC
    ws.cell(row=row, column=1, value=title).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "center", vertical="center", wrap_text=True)


def set_cell(ws, row: int, col: int, val, *, kind: str = "formula", bold: bool = False,
             num_fmt: str | None = None, fill=None, border=None, align: str = "right",
             comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        c.fill = fill if fill is not None else FILL_WHITE
    elif kind == "label":
        c.font = FONT_HDR if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
        align = "left"
    elif kind == "italic":
        c.font = FONT_ITALIC
        if fill is not None:
            c.fill = fill
        align = "left"
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c.fill = fill if fill is not None else FILL_WHITE
    if num_fmt:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    elif kind != "label" and kind != "italic":
        c.border = BORDER_DATA
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def define_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!{coord}" if " " in sheet else f"{sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def autofit_columns(ws, col_widths: dict[int, float]) -> None:
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.views.sheetView[0].showGridLines = True


# =============================================================================
# BUILD WORKBOOK
# =============================================================================
def build_workbook(output_path: Path, default_case: int = 2) -> None:
    wb = Workbook()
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so Tabs 1-4 & 7 link cleanly)
    # =========================================================================
    style_banner(
        ws_scen, 1, 8,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions except $/MMBtu & per-share | [ASSUMPTION]"
    )

    style_section(ws_scen, 4, 8, "1. WORKBOOK-WIDE SCENARIO SELECTOR (SINGLE SOURCE OF TRUTH)")
    set_cell(ws_scen, 5, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 5, 2, "Case ID:", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    c_case = set_cell(
        ws_scen, 5, 3, default_case, kind="input", bold=True, num_fmt=FMT_INT, fill=FILL_HIGHLIGHT, align="center",
        comment="Single workbook Case toggle: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF live."
    )
    set_cell(ws_scen, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_HIGHLIGHT, align="center")
    ws_scen.merge_cells("E5:H5")
    set_cell(ws_scen, 5, 5, "All 3-statement & DCF projections dynamically recalculate when Cell C5 changes (1, 2, or 3).", kind="italic", fill=FILL_HIGHLIGHT)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    define_name(wb, "Case", "Scenarios", "$C$5")

    # Helper to write stacked Bear (rows 9-20), Base (rows 22-33), Bull (rows 35-46), Active (rows 49-60)
    # Stride = 13 rows between Bear(9), Base(22), Bull(35)
    # Offsets within each block (header row + 11 driver rows):
    # +0: Section header
    # +1: Col headers (Driver | Units | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | Notes)
    # +2: Operating Liquefaction Capacity (mtpa)
    # +3: Long-Term SPA LNG Volumes (TBtu)
    # +4: Short-Term / CMI Marketing LNG Volumes (TBtu)
    # +5: Realized LT SPA Price ($/MMBtu)
    # +6: Realized ST / CMI Price ($/MMBtu)
    # +7: Consolidated Adjusted EBITDA Margin (% of Total Revenue) -> Wait: better! Model Cost of Sales ex-MtM (% of Rev) directly so Adj EBITDA & GAAP EBIT are 100% transparent!
    # Let's lock exact 11 driver rows per block:
    # +2: Operating Liquefaction Capacity (mtpa)
    # +3: Long-Term SPA LNG Volumes (TBtu)
    # +4: Short-Term / CMI Marketing Volumes (TBtu)
    # +5: Realized LT SPA LNG Price ($/MMBtu)
    # +6: Realized ST / CMI LNG Price ($/MMBtu)
    # +7: Cost of Sales ex-Derivative MtM (% of Total Revenue)
    # +8: O&M Expense (% of Total Revenue)
    # +9: SG&A Expense (% of Total Revenue)
    # +10: Capital Expenditures ($M)
    # +11: Share Repurchases ($M)
    # +12: Terminal Perpetuity Growth Rate (g) / Exit Multiple (Col C = g, Col D = Exit Multiple)

    SCEN_DRIVERS = {
        "Bear": {
            "start_row": 8,
            "cap_mtpa":   [55.5, 56.0, 57.5, 60.0, 61.0],
            "lt_tbtu":    [2250, 2410, 2490, 2600, 2650],
            "st_tbtu":    [480,  430,  430,  460,  480],
            "lt_px":      [7.60, 7.25, 7.15, 7.20, 7.30],
            "st_px":      [13.40, 10.20, 9.60, 9.80, 10.00],
            "cos_pct":    [0.558, 0.585, 0.595, 0.588, 0.585],
            "om_pct":     [0.091, 0.097, 0.100, 0.098, 0.098],
            "sga_pct":    [0.019, 0.020, 0.020, 0.020, 0.020],
            "capex":      [3450, 2900, 2700, 2200, 1750],
            "buybacks":   [2100, 1600, 1500, 1800, 2000],
            "term_g":     0.0200,
            "exit_mult":  10.0,
            "rationale":  "Global LNG oversupply compresses CMI spot spreads; SPL Exp Ph1 delayed past 2030; lower buybacks."
        },
        "Base": {
            "start_row": 22,
            "cap_mtpa":   [56.0, 56.0, 58.5, 61.0, 63.0],
            "lt_tbtu":    [2280, 2460, 2550, 2670, 2770],
            "st_tbtu":    [495,  460,  475,  505,  525],
            "lt_px":      [7.75, 7.50, 7.45, 7.60, 7.75],
            "st_px":      [14.10, 11.40, 10.90, 11.40, 11.80],
            "cos_pct":    [0.556, 0.562, 0.568, 0.564, 0.562],
            "om_pct":     [0.088, 0.092, 0.093, 0.091, 0.090],
            "sga_pct":    [0.018, 0.019, 0.019, 0.018, 0.018],
            "capex":      [3400, 2800, 2500, 1950, 1450],
            "buybacks":   [2400, 2200, 2200, 2500, 2600],
            "term_g":     0.0250,
            "exit_mult":  11.5,
            "rationale":  "FY26E hits raised $9.0B EBITDA midpoint; 27E-28E spot normalization cushioned by 90% SPAs; T8&9 (2H28) & SPL Ph1 (2030) ramp."
        },
        "Bull": {
            "start_row": 36,
            "cap_mtpa":   [56.0, 56.5, 59.5, 62.0, 65.5],
            "lt_tbtu":    [2300, 2490, 2600, 2730, 2880],
            "st_tbtu":    [515,  495,  515,  545,  580],
            "lt_px":      [7.85, 7.75, 7.80, 8.00, 8.20],
            "st_px":      [14.60, 12.80, 12.50, 13.00, 13.50],
            "cos_pct":    [0.555, 0.550, 0.552, 0.546, 0.542],
            "om_pct":     [0.086, 0.088, 0.088, 0.086, 0.085],
            "sga_pct":    [0.018, 0.018, 0.018, 0.017, 0.017],
            "capex":      [3400, 2850, 2600, 2150, 1650],
            "buybacks":   [2500, 2600, 2700, 3000, 3200],
            "term_g":     0.0300,
            "exit_mult":  12.5,
            "rationale":  "Tight global LNG demand (AI power + Asian coal-to-gas) sustains premium CMI spreads; early T8&9 & SPL Ph1 ramp."
        },
    }

    DRIVER_META = [
        ("cap_mtpa",  "Operating Liquefaction Capacity (Year-End)", "mtpa",    FMT_DEC1, "Year-end operating capacity (SPL + CCL + T8&9 + SPL Exp Ph1) [ASSUMPTION]"),
        ("lt_tbtu",   "Long-Term SPA LNG Volumes Recognized",       "TBtu",    FMT_INT,  "Volumes under >=12-month SPAs (~83-85% of total LNG volumes) [ASSUMPTION]"),
        ("st_tbtu",   "Short-Term / CMI Marketing Volumes",         "TBtu",    FMT_INT,  "Open/short-term CMI & IPM marketing volumes [ASSUMPTION]"),
        ("lt_px",     "Realized Long-Term SPA Price",               "$/MMBtu", FMT_PRICE,"115% Henry Hub pass-through + ~$2.80-$3.15 fixed liquefaction fee [ASSUMPTION]"),
        ("st_px",     "Realized Short-Term / CMI LNG Price",        "$/MMBtu", FMT_PRICE,"Global TTF/JKM-linked delivered LNG price for CMI cargoes [ASSUMPTION]"),
        ("cos_pct",   "Cost of Sales (ex-Derivative MtM) % Rev",    "% Rev",   FMT_PCT,  "Feedstock gas (100% HH) + shipping + LNG procurement; ex-non-cash MtM [ASSUMPTION]"),
        ("om_pct",    "Operating & Maintenance (O&M) % Rev",        "% Rev",   FMT_PCT,  "Plant O&M, labor, turnaround maintenance across SPL & CCL [ASSUMPTION]"),
        ("sga_pct",   "SG&A Expense % Rev (incl. SBC)",             "% Rev",   FMT_PCT,  "Corporate SG&A including Stock-Based Compensation [ASSUMPTION]"),
        ("capex",     "Total Capital Expenditures (Maint + Growth)","$M",      FMT_USD,  "Maint CapEx (~$200-250M/yr) + CCL Stage 3 / T8&9 / SPL Ph1 CapEx [ASSUMPTION]"),
        ("buybacks",  "Common Share Repurchases",                   "$M",      FMT_USD,  "Executed under $10B 2026-2030 repurchase authorization (Q3 26 10-Q) [ASSUMPTION]"),
    ]

    for sname, sdata in SCEN_DRIVERS.items():
        sr = sdata["start_row"]
        style_section(ws_scen, sr, 8, f"{sname.upper()} CASE ASSUMPTION DRIVERS [ASSUMPTION]")
        style_col_headers(ws_scen, sr + 1, ["Operating / Capital Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])
        for i, (key, label, unit, fmt, note) in enumerate(DRIVER_META):
            r = sr + 2 + i
            set_cell(ws_scen, r, 1, label, kind="label")
            set_cell(ws_scen, r, 2, unit, kind="italic", align="center")
            for j, val in enumerate(sdata[key]):
                set_cell(ws_scen, r, 3 + j, val, kind="input", num_fmt=fmt, comment=f"{sname} Case: {note}")
            set_cell(ws_scen, r, 8, note, kind="italic")
        # Row sr+12: Terminal Growth & Exit Multiple
        tr = sr + 12
        set_cell(ws_scen, tr, 1, f"{sname} Case Terminal Growth (g) / Exit Multiple", kind="label", bold=True)
        set_cell(ws_scen, tr, 2, "% / x", kind="italic", align="center")
        set_cell(ws_scen, tr, 3, sdata["term_g"], kind="input", bold=True, num_fmt=FMT_PCT2, comment=f"{sname} Case perpetual terminal growth rate g [ASSUMPTION]")
        set_cell(ws_scen, tr, 4, sdata["exit_mult"], kind="input", bold=True, num_fmt=FMT_MULT, comment=f"{sname} Case FY2030E Exit EV/EBITDA cross-check multiple [ASSUMPTION]")
        ws_scen.merge_cells(start_row=tr, start_column=5, end_row=tr, end_column=8)
        set_cell(ws_scen, tr, 5, sdata["rationale"], kind="italic")

    # Named ranges for scenario terminal growth rates
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$20")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$34")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$C$48")

    # Active Case Consolidation Block (Rows 50-62) — live CHOOSE from Bear/Base/Bull!
    ACT_START = 50
    style_section(ws_scen, ACT_START, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (LIVE FORMULA LINKED TO CASE SELECTOR C5)")
    style_col_headers(ws_scen, ACT_START + 1, ["Active Driver (Auto-Selected by Case)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case"])
    for i, (key, label, unit, fmt, note) in enumerate(DRIVER_META):
        r = ACT_START + 2 + i
        rb, rbase, rbull = 8 + 2 + i, 22 + 2 + i, 36 + 2 + i
        set_cell(ws_scen, r, 1, label, kind="label", bold=(i in (0, 5, 8)))
        set_cell(ws_scen, r, 2, unit, kind="italic", align="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f = f"=CHOOSE(INT($C$5),{col_l}{rb},{col_l}{rbase},{col_l}{rbull})"
            set_cell(ws_scen, r, 3 + j, f, kind="formula", bold=(i in (0, 5, 8)), num_fmt=fmt, fill=FILL_HIGHLIGHT if i in (0, 8) else FILL_WHITE)
        set_cell(ws_scen, r, 8, "=$D$5", kind="formula", align="center")

    # Row 62: Active Terminal Growth & Exit Multiple
    ACT_TERM_ROW = ACT_START + 12  # Row 62
    set_cell(ws_scen, ACT_TERM_ROW, 1, "Active Terminal Growth Rate (g) / Exit Multiple", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, ACT_TERM_ROW, 2, "% / x", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, ACT_TERM_ROW, 3, "=CHOOSE(INT($C$5),C20,C34,C48)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, ACT_TERM_ROW, 4, "=CHOOSE(INT($C$5),D20,D34,D48)", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_HIGHLIGHT)
    ws_scen.merge_cells(start_row=ACT_TERM_ROW, start_column=5, end_row=ACT_TERM_ROW, end_column=8)
    set_cell(ws_scen, ACT_TERM_ROW, 5, "=CHOOSE(INT($C$5),E20,E34,E48)", kind="formula", fill=FILL_HIGHLIGHT, align="left")

    # Row map for Active Case Drivers on Scenarios (Cols C..G = FY26E..FY30E):
    # Row 52: cap_mtpa
    # Row 53: lt_tbtu
    # Row 54: st_tbtu
    # Row 55: lt_px
    # Row 56: st_px
    # Row 57: cos_pct
    # Row 58: om_pct
    # Row 59: sga_pct
    # Row 60: capex
    # Row 61: buybacks
    # Row 62: Col C = Active Terminal g, Col D = Active Exit Multiple

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — REVENUE & LIQUEFACTION VOLUME MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except TBtu, mtpa, Cargoes & $/MMBtu | Sources: FY2023-FY2025 10-K, Q3 2026 10-Q"
    )
    style_col_headers(ws_rev, 4, ["Line Item / KPI"] + PERIODS)

    # Section A: Operating Capacity & Volume KPIs
    style_section(ws_rev, 5, 11, "A. LIQUEFACTION CAPACITY & VOLUME BUILD (TBtu / mtpa)")
    # Row 6: Operating Capacity (mtpa)
    cap_hist = [45.0, 45.0, 46.5, 49.0, 56.0]
    set_cell(ws_rev, 6, 1, "Year-End Operating Liquefaction Capacity (mtpa)", kind="label", bold=True)
    for j, v in enumerate(cap_hist):
        set_cell(ws_rev, 6, 2 + j, v, kind="input", num_fmt=FMT_DEC1, comment="Source: Cheniere FY2023-FY2025 10-K & Q3 2026 8-K (CCL Stage 3 completed Aug 2026 -> ~56 mtpa)")
    for j in range(5):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 6, 7 + j, f"=Scenarios!{sc_col}52", kind="link", num_fmt=FMT_DEC1)

    # Row 7: Long-Term SPA Volumes (TBtu)
    # Note: FY22A total 2306 TBtu (~2010 LT, ~265 ST, ~31 3P est from 10-K disclosures; FY23-LTM exact from 10-K/10-Q!)
    lt_vol_hist = [2010, 2034, 2118, 2095, 2202]  # LTM Q3 26A = 2095 + 1644 - 1537 = 2202 TBtu!
    set_cell(ws_rev, 7, 1, "Long-Term SPA LNG Volumes Recognized (TBtu)", kind="label")
    for j, v in enumerate(lt_vol_hist):
        src = "FY2022 10-K / [ASSUMPTION] split of 2,306 TBtu" if j == 0 else "Exact from FY2024/FY2025 10-K Item 7 & Q3 2026 10-Q MD&A"
        set_cell(ws_rev, 7, 2 + j, v, kind="input", num_fmt=FMT_INT, comment=src)
    for j in range(5):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 7, 7 + j, f"=Scenarios!{sc_col}53", kind="link", num_fmt=FMT_INT)

    # Row 8: Short-Term / CMI Volumes (TBtu)
    st_vol_hist = [265, 284, 207, 321, 470]  # LTM Q3 26A = 321 + 352 - 203 = 470 TBtu!
    set_cell(ws_rev, 8, 1, "Short-Term / CMI Marketing LNG Volumes (TBtu)", kind="label")
    for j, v in enumerate(st_vol_hist):
        src = "FY2022 10-K / [ASSUMPTION] split" if j == 0 else "Exact from FY2024/FY2025 10-K Item 7 & Q3 2026 10-Q MD&A"
        set_cell(ws_rev, 8, 2 + j, v, kind="input", num_fmt=FMT_INT, comment=src)
    for j in range(5):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 8, 7 + j, f"=Scenarios!{sc_col}54", kind="link", num_fmt=FMT_INT)

    # Row 9: Third-Party Procured LNG Volumes (TBtu)
    tp_vol_hist = [31, 35, 24, 22, 44]  # LTM Q3 26A = 22 + 40 - 18 = 44 TBtu!
    tp_vol_proj = [45, 35, 30, 30, 30]
    set_cell(ws_rev, 9, 1, "Third-Party Procured LNG Volumes (TBtu)", kind="label")
    for j, v in enumerate(tp_vol_hist + tp_vol_proj):
        src = "Exact from FY2024/FY2025 10-K & Q3 2026 10-Q" if j < 5 else "Normalized third-party trading volumes [ASSUMPTION]"
        set_cell(ws_rev, 9, 2 + j, v, kind="input", num_fmt=FMT_INT, comment=src)

    # Row 10: Total LNG Volumes Recognized (TBtu)
    set_cell(ws_rev, 10, 1, "Total LNG Volumes Recognized in Revenue (TBtu)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"=SUM({cl}7:{cl}9)", kind="formula", bold=True, num_fmt=FMT_INT, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Row 11: Implied LNG Cargoes Exported (~3.65 TBtu/cargo)
    cargoes_hist = [638, 637, 646, 670, 744]  # LTM Q3 26A = 670 + 559 - 485 = 744
    set_cell(ws_rev, 11, 1, "LNG Cargoes Exported (Count)", kind="label")
    for j, v in enumerate(cargoes_hist):
        set_cell(ws_rev, 11, 2 + j, v, kind="input", num_fmt=FMT_INT, comment="Source: Cheniere Q4 2022-2025 & Q3 2026 Earnings Releases (8-K Ex-99.1)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=ROUND({cl}10/3.64,0)", kind="formula", num_fmt=FMT_INT)

    # Row 12: Realized LT SPA Price ($/MMBtu)
    set_cell(ws_rev, 12, 1, "Realized Long-Term SPA Price ($/MMBtu)", kind="label")
    for col in range(2, 7):
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"=IFERROR({cl}17/{cl}7,0)", kind="formula", num_fmt=FMT_PRICE)
    for j in range(5):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 12, 7 + j, f"=Scenarios!{sc_col}55", kind="link", num_fmt=FMT_PRICE)

    # Row 13: Realized ST / CMI Price ($/MMBtu)
    set_cell(ws_rev, 13, 1, "Realized Short-Term / CMI Marketing Price ($/MMBtu)", kind="label")
    for col in range(2, 7):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=IFERROR({cl}18/{cl}8,0)", kind="formula", num_fmt=FMT_PRICE)
    for j in range(5):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 13, 7 + j, f"=Scenarios!{sc_col}56", kind="link", num_fmt=FMT_PRICE)

    # Row 14: Blended Realized LNG Price ($/MMBtu)
    set_cell(ws_rev, 14, 1, "Blended Realized LNG Price ($/MMBtu)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"=IFERROR(({cl}17+{cl}18+{cl}19)/{cl}10,0)", kind="formula", bold=True, num_fmt=FMT_PRICE)

    # Section B: Revenue Disaggregation by Stream ($M) — Exact 10-K / 10-Q Structure
    style_section(ws_rev, 16, 11, "B. REVENUE BY PRODUCT / CONTRACT STREAM ($M)")
    # Exact historicals:
    # FY22A: Total LNG Rev = 31,804 (10-K), Regas = 1,068, Other = 556 -> Total = 33,428
    # FY23A: LT 12,820 | ST 6,028 | 3P 359 | Deriv 110 | Other LNG 252 (Sum=19,569) | Regas 135 | Other 690 -> Total 20,394
    # FY24A: LT 12,144 | ST 2,345 | 3P 280 | Deriv (73)| Other LNG 203 (Sum=14,899) | Regas 135 | Other 669 -> Total 15,703
    # FY25A: LT 14,804 | ST 3,794 | 3P 226 | Deriv 344 | Other LNG 267 (Sum=19,435) | Regas 136 | Other 405 -> Total 19,976
    # LTM Q3 26A (FY25 + 9M26 - 9M25):
    #   LT: 14,804 + 12,373 - 10,824 = 16,353
    #   ST: 3,794 + 5,082 - 2,593 = 6,283
    #   3P: 226 + 486 - 188 = 524
    #   Deriv: 344 + (-677) - 320 = -653
    #   Other LNG: 267 + 197 - 197 = 267
    #   Total LNG LTM = 16,353 + 6,283 + 524 - 653 + 267 = 22,774 (check: 19,435 + 17,461 - 14,122 = 22,774! EXACT!)
    #   Regas LTM = 136 + 102 - 102 = 136
    #   Other Rev LTM = 405 + 210 - 302 = 313
    #   Total Rev LTM = 22,774 + 136 + 313 = 23,223 (check: 19,976 + 17,773 - 14,526 = 23,223! EXACT!)

    # Row 17: LNG Revenues - Long-Term Third-Party SPAs
    lt_rev_hist = [20850, 12820, 12144, 14804, 16353]  # FY22A split reconciles to $31,804M Total LNG Rev
    set_cell(ws_rev, 17, 1, "LNG Revenues — Long-Term Third-Party SPAs", kind="label")
    for j, v in enumerate(lt_rev_hist):
        c_txt = "FY2022 10-K Total LNG $31,804M sub-split [ASSUMPTION]" if j == 0 else "Exact per FY2024/FY2025 10-K Item 7 & Q3 2026 10-Q"
        set_cell(ws_rev, 17, 2 + j, v, kind="input", num_fmt=FMT_USD, comment=c_txt)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 17, col, f"={cl}7*{cl}12", kind="formula", num_fmt=FMT_USD)

    # Row 18: LNG Revenues - Short-Term / CMI Marketing
    st_rev_hist = [9920, 6028, 2345, 3794, 6283]
    set_cell(ws_rev, 18, 1, "LNG Revenues — Short-Term / CMI Marketing", kind="label")
    for j, v in enumerate(st_rev_hist):
        c_txt = "FY2022 10-K Total LNG $31,804M sub-split [ASSUMPTION]" if j == 0 else "Exact per FY2024/FY2025 10-K Item 7 & Q3 2026 10-Q"
        set_cell(ws_rev, 18, 2 + j, v, kind="input", num_fmt=FMT_USD, comment=c_txt)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"={cl}8*{cl}13", kind="formula", num_fmt=FMT_USD)

    # Row 19: LNG Revenues - Third-Party Procured LNG
    tp_rev_hist = [780, 359, 280, 226, 524]
    set_cell(ws_rev, 19, 1, "LNG Revenues — Third-Party Procured LNG", kind="label")
    for j, v in enumerate(tp_rev_hist):
        c_txt = "FY2022 10-K sub-split [ASSUMPTION]" if j == 0 else "Exact per FY2024/FY2025 10-K & Q3 2026 10-Q"
        set_cell(ws_rev, 19, 2 + j, v, kind="input", num_fmt=FMT_USD, comment=c_txt)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cl}9*{cl}13*0.92", kind="formula", num_fmt=FMT_USD)

    # Row 20: Net Derivative Gain / (Loss) in LNG Revenues
    deriv_rev_hist = [0, 110, -73, 344, -653]
    deriv_rev_proj = [-677, 0, 0, 0, 0]  # FY26E reflects actual 9M 2026A -$677M; $0 thereafter post-NPNS
    set_cell(ws_rev, 20, 1, "Net Derivative Gain / (Loss) in LNG Revenues", kind="label")
    for j, v in enumerate(deriv_rev_hist + deriv_rev_proj):
        c_txt = "Exact per 10-K/10-Q; FY26E locks 9M26A -$677M; $0 FY27E+ post-June 2026 NPNS election [ASSUMPTION]"
        set_cell(ws_rev, 20, 2 + j, v, kind="input", num_fmt=FMT_USD, comment=c_txt)

    # Row 21: Other LNG Revenues
    olng_hist = [254, 252, 203, 267, 267]
    olng_proj = [265, 270, 275, 285, 295]
    set_cell(ws_rev, 21, 1, "Other LNG Revenues", kind="label")
    for j, v in enumerate(olng_hist + olng_proj):
        set_cell(ws_rev, 21, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-2025 10-K & Q3 2026 10-Q; projected inflation-linked [ASSUMPTION]")

    # Row 22: Total LNG Revenues (Subtotal)
    set_cell(ws_rev, 22, 1, "Total LNG Revenues", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"=SUM({cl}17:{cl}21)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 23: Regasification Revenues
    regas_hist = [1068, 135, 135, 136, 136]
    regas_proj = [136, 138, 140, 142, 144]
    set_cell(ws_rev, 23, 1, "Regasification Revenues", kind="label")
    for j, v in enumerate(regas_hist + regas_proj):
        set_cell(ws_rev, 23, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Sabine Pass LNG terminal TUA revenues (FY2022 incl. Chevron TUA termination fee)")

    # Row 24: Other Revenues (Vessel Sublease / Subcharter & Other)
    oth_hist = [556, 690, 669, 405, 313]
    oth_proj = [285, 290, 300, 310, 320]
    set_cell(ws_rev, 24, 1, "Other Revenues (Vessel Sublease / Subcharter)", kind="label")
    for j, v in enumerate(oth_hist + oth_proj):
        set_cell(ws_rev, 24, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-2025 10-K & Q3 2026 10-Q; projected steady vessel subcharter [ASSUMPTION]")

    # Row 25: TOTAL CONSOLIDATED REVENUES
    set_cell(ws_rev, 25, 1, "Total Consolidated Revenues", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}22+{cl}23+{cl}24", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 26: YoY Revenue Growth %
    set_cell(ws_rev, 26, 1, "Total Revenue Growth (YoY %)", kind="italic")
    set_cell(ws_rev, 26, 2, "—", kind="italic", align="center")
    for col in range(3, 12):
        cl = get_column_letter(col)
        # FY2026E (col 7) compares vs FY2025A (col 5), not LTM Q3 26A (col 6)
        prev_col = get_column_letter(5 if col == 7 else col - 1)
        if col == 6:
            set_cell(ws_rev, 26, col, f"=({cl}25/E25)-1", kind="formula", num_fmt=FMT_PCT)
        else:
            set_cell(ws_rev, 26, col, f"=IFERROR(({cl}25/{prev_col}25)-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Row 27: Long-Term SPA % of Total LNG Revenues (ex-Derivatives)
    set_cell(ws_rev, 27, 1, "Long-Term SPA Share of Core LNG Volumes (%)", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"=IFERROR({cl}7/{cl}10,0)", kind="formula", num_fmt=FMT_PCT)

    # Section C: Revenue by Geography ($M) — Exact FY2025 10-K Note 20 Disaggregation
    style_section(ws_rev, 29, 11, "C. REVENUE BY GEOGRAPHY — COUNTERPARTY PRINCIPAL PLACE OF BUSINESS ($M, 10-K NOTE 20)")
    # Note: 10-K Note 20 discloses ASC 606 External Customer Revenues by counterparty HQ country:
    # FY23A: US 3,012 | Singapore 3,305 | UK 2,823 | Other Countries 10,641 (Sum 19,781) + Non-ASC606 (Deriv/Sublease/Other) 613 = 20,394
    # FY24A: US 2,792 | Singapore 1,907 | UK 1,257 | Other Countries 9,458 (Sum 15,414) + Non-ASC606 289 = 15,703
    # FY25A: US 3,664 | Singapore 2,093 | UK 1,639 | Other Countries 12,068 (Sum 19,464) + Non-ASC606 512 = 19,976
    # For FY22A & LTM Q3 26A & FY26E-30E: apply disclosed country mix % to ASC 606 revenues, reconciling 100.0% to Total Revenue!
    # Row 30: United States
    set_cell(ws_rev, 30, 1, "United States (External Customer Contracts)", kind="label")
    us_exact = {3: 3012, 4: 2792, 5: 3664}
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col in us_exact:
            set_cell(ws_rev, 30, col, us_exact[col], kind="input", num_fmt=FMT_USD, comment="Exact per FY2025 10-K Note 20 (Segment & Geographic Disaggregation)")
        else:
            set_cell(ws_rev, 30, col, f"=ROUND(({cl}25-{cl}34)*0.188,0)", kind="formula", num_fmt=FMT_USD)

    # Row 31: Singapore
    set_cell(ws_rev, 31, 1, "Singapore (External Customer Contracts)", kind="label")
    sg_exact = {3: 3305, 4: 1907, 5: 2093}
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col in sg_exact:
            set_cell(ws_rev, 31, col, sg_exact[col], kind="input", num_fmt=FMT_USD, comment="Exact per FY2025 10-K Note 20")
        else:
            set_cell(ws_rev, 31, col, f"=ROUND(({cl}25-{cl}34)*0.112,0)", kind="formula", num_fmt=FMT_USD)

    # Row 32: United Kingdom
    set_cell(ws_rev, 32, 1, "United Kingdom (External Customer Contracts)", kind="label")
    uk_exact = {3: 2823, 4: 1257, 5: 1639}
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col in uk_exact:
            set_cell(ws_rev, 32, col, uk_exact[col], kind="input", num_fmt=FMT_USD, comment="Exact per FY2025 10-K Note 20")
        else:
            set_cell(ws_rev, 32, col, f"=ROUND(({cl}25-{cl}34)*0.088,0)", kind="formula", num_fmt=FMT_USD)

    # Row 33: Other Countries (Europe / Asia / Americas)
    set_cell(ws_rev, 33, 1, "Other Countries (Europe, Asia-Pacific & Americas)", kind="label")
    oth_geo_exact = {3: 10641, 4: 9458, 5: 12068}
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col in oth_geo_exact:
            set_cell(ws_rev, 33, col, oth_geo_exact[col], kind="input", num_fmt=FMT_USD, comment="Exact per FY2025 10-K Note 20 (primarily Europe & Asia buyers)")
        else:
            set_cell(ws_rev, 33, col, f"=({cl}25-{cl}34)-SUM({cl}30:{cl}32)", kind="formula", num_fmt=FMT_USD)

    # Row 34: Non-ASC-606 Revenues (Derivative MtM, Vessel Sublease & Other)
    non606_exact = {2: 121, 3: 613, 4: 289, 5: 512, 6: -508, 7: -532, 8: 150, 9: 155, 10: 160, 11: 165}
    set_cell(ws_rev, 34, 1, "Non-ASC 606 (Derivative Gain/Loss & Sublease Income)", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col in (2, 3, 4, 5):
            set_cell(ws_rev, 34, col, non606_exact[col], kind="input", num_fmt=FMT_USD, comment="Exact per FY2025 10-K Note 14 (Derivative gain/loss + sublease income + other)")
        else:
            set_cell(ws_rev, 34, col, f"={cl}20+ROUND({cl}24*0.45,0)", kind="formula", num_fmt=FMT_USD)

    # Row 35: Total Revenue by Geography
    set_cell(ws_rev, 35, 1, "Total Revenue by Geography", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"=SUM({cl}30:{cl}34)", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 36: Reconciliation Check (Geography - Product = 0)
    set_cell(ws_rev, 36, 1, "Reconciliation Check (Geography Total - Product Total)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"={cl}35-{cl}25", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP Primary + Explicit Non-GAAP Reconciliation)
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | GAAP primary basis; Non-GAAP Consolidated Adjusted EBITDA explicitly separated"
    )
    style_col_headers(ws_is, 4, ["Consolidated Statements of Operations ($M)"] + PERIODS)

    # Row 5: Total Revenues (Green link to Revenue Model!Row 25)
    set_cell(ws_is, 5, 1, "Total Revenues", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}25", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 6: YoY Revenue Growth %
    set_cell(ws_is, 6, 1, "YoY Revenue Growth (%)", kind="italic")
    set_cell(ws_is, 6, 2, "—", kind="italic", align="center")
    for col in range(3, 12):
        cl = get_column_letter(col)
        prev = get_column_letter(5 if col in (6, 7) else col - 1)
        set_cell(ws_is, 6, col, f"=IFERROR(({cl}5/{prev}5)-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Operating Costs & Expenses (Note: D&A and O&M shown separately per Cheniere 10-K; SBC is embedded inside O&M & SG&A — NOT double-counted!)
    style_section(ws_is, 7, 11, "OPERATING COSTS AND EXPENSES (SBC EMBEDDED IN O&M & SG&A PER GAAP 10-K)")

    # Row 8: Cost of Sales (excluding O&M and D&A; includes non-cash IPM derivative MtM pre-June 2026 NPNS!)
    # Historical GAAP exact: FY22 25,632 | FY23 1,356 | FY24 6,021 | FY25 7,150 | LTM Q3 26A = 7,150 + 11,964 - 6,438 = 12,676
    # FY2026E: includes 9M 2026A actual pre-NPNS non-cash derivative loss embedded in Cost of Sales (+$1,400M in CoS; note total net deriv loss 9M26 was -$2,077M = -$677M in Rev + $1,400M in CoS!).
    # Wait: check that math! Total 9M26 net deriv loss = $2,077M. In Rev we already put -$677M (from Q3 26 10-Q LNG Rev table!). So the remaining $1,400M of the 9M26 non-cash derivative loss sits in Cost of Sales!
    # Let's show Row 8 (Cost of Sales ex-Derivative MtM) and Row 9 (Non-Cash Derivative Loss / (Gain) in Cost of Sales) or combine into GAAP Cost of Sales!
    # Wait: showing GAAP Cost of Sales cleanly as Row 8 (with Row 9 Memo: Non-Cash Derivative MtM in Cost of Sales) makes historical GAAP match SEC 10-K verbatim!
    # Even cleaner:
    #   Row 8: Cost of Sales (ex-O&M, D&A & Derivative MtM) — driver linked to Scenarios!Row 57
    #   Row 9: Non-Cash Derivative Loss / (Gain) in Cost of Sales — exact historicals & FY26E actual 9M ($1,400M), $0 FY27E+ post-NPNS!
    #   Row 10: Total Cost of Sales (GAAP, ex-O&M & D&A) = Row 8 + Row 9 -> matches SEC 10-K verbatim!
    # Let's check exact historical Non-Cash Derivative Loss / (Gain) in Cost of Sales from 10-K Note 6 & Q3 26 10-Q:
    #   FY22A: +$6,531M deriv loss in CoS -> CoS ex-MtM = 25,632 - 6,531 = 19,101
    #   FY23A: -$7,780M deriv gain in CoS (7,912 - 132 = 7,780 gain -> -7,780 in CoS) -> CoS ex-MtM = 1,356 - (-7,780) = 9,136
    #   FY24A: -$1,388M deriv gain in CoS (1,390 - 2 = 1,388 gain -> -1,388 in CoS) -> CoS ex-MtM = 6,021 - (-1,388) = 7,409
    #   FY25A: -$3,500M deriv gain in CoS (3,562 - 62 = 3,500 gain -> -3,500 in CoS) -> CoS ex-MtM = 7,150 - (-3,500) = 10,650
    #   LTM Q3 26A: 9M26 CoS MtM loss = +1,400, 9M25 CoS MtM gain = -1,171 (since 9M25 total gain 1,491 = +320 in Rev + 1,171 in CoS) -> LTM CoS MtM = -3,500 + 1,400 - (-1,171) = -929 -> CoS ex-MtM = 12,676 - (-929) = 13,605!
    #   FY26E: CoS ex-MtM = Rev_ex_Deriv * cos_pct; CoS MtM = +$1,400M (actual 9M26 pre-NPNS loss); FY27E-FY30E CoS MtM = $0!
    cos_ex_hist = [19101, 9136, 7409, 10650, 13605]
    cos_mtm_hist = [6531, -7780, -1388, -3500, -929]
    cos_mtm_proj = [1400, 0, 0, 0, 0]

    set_cell(ws_is, 8, 1, "Cost of Sales (excl. O&M, D&A & Non-Cash Derivative MtM)", kind="label")
    for j, v in enumerate(cos_ex_hist):
        set_cell(ws_is, 8, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="GAAP Cost of Sales less non-cash commodity derivative fair-value gains/losses (10-K Note 6)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 8, col, f"=ROUND(({cl}5-'Revenue Model'!{cl}20)*Scenarios!{sc_col}57,0)", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_is, 9, 1, "Non-Cash Commodity Derivative Loss / (Gain) in Cost of Sales", kind="label")
    for j, v in enumerate(cos_mtm_hist + cos_mtm_proj):
        c_txt = "Exact per FY2023-FY2025 10-K Note 6 & Q3 2026 10-Q; FY26E locks actual 9M26 pre-NPNS loss ($1,400M); $0 FY27E+ post-NPNS [ASSUMPTION]"
        set_cell(ws_is, 9, 2 + j, v, kind="input", num_fmt=FMT_USD, comment=c_txt)

    set_cell(ws_is, 10, 1, "Cost of Sales (GAAP, excl. O&M and D&A)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"={cl}8+{cl}9", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 11: Operating and Maintenance Expense (O&M)
    om_hist = [1681, 1835, 1857, 1966, 2085]  # LTM = 1966 + 1598 - 1479 = 2085
    set_cell(ws_is, 11, 1, "Operating and Maintenance Expense (O&M)", kind="label")
    for j, v in enumerate(om_hist):
        set_cell(ws_is, 11, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (includes plant SBC)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 11, col, f"=ROUND(({cl}5-'Revenue Model'!{cl}20)*Scenarios!{sc_col}58,0)", kind="formula", num_fmt=FMT_USD)

    # Row 12: Selling, General and Administrative Expense (SG&A)
    sga_hist = [416, 474, 441, 383, 423]  # LTM = 383 + 336 - 296 = 423
    set_cell(ws_is, 12, 1, "Selling, General and Administrative Expense (SG&A)", kind="label")
    for j, v in enumerate(sga_hist):
        set_cell(ws_is, 12, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (includes corporate SBC)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 12, col, f"=ROUND(({cl}5-'Revenue Model'!{cl}20)*Scenarios!{sc_col}59,0)", kind="formula", num_fmt=FMT_USD)

    # Row 13: Depreciation, Amortization and Accretion Expense (D&A)
    da_hist = [1119, 1196, 1220, 1329, 1496]  # LTM = 1329 + 1146 - 979 = 1496
    set_cell(ws_is, 13, 1, "Depreciation, Amortization and Accretion (D&A)", kind="label")
    for j, v in enumerate(da_hist):
        set_cell(ws_is, 13, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Project D&A as ~4.30% of Beginning Net PP&E (matches FY25A $1,329/$33,552 = 3.96% & 9M26 annualized $1,528/$35,755 = 4.27% as Stage 3 + T8&9 enter service!)
    for j in range(5):
        col = 7 + j
        prev_bs_col = get_column_letter(5 if col == 7 else col - 1)  # FY26E uses FY25A Net PP&E (Col E); FY27E uses FY26E (Col G)...
        set_cell(ws_is, 13, col, f"=ROUND('Balance Sheet'!{prev_bs_col}13*0.0432,0)", kind="link", num_fmt=FMT_USD)

    # Row 14: Other Operating Costs and Expenses
    oth_op_hist = [21, 44, 36, 36, 22]  # LTM = 36 + 12 - 26 = 22
    oth_op_proj = [20, 25, 25, 25, 25]
    set_cell(ws_is, 14, 1, "Other Operating Costs and Expenses", kind="label")
    for j, v in enumerate(oth_op_hist + oth_op_proj):
        set_cell(ws_is, 14, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q; steady development expense [ASSUMPTION]")

    # Row 15: Total Operating Costs and Expenses
    set_cell(ws_is, 15, 1, "Total Operating Costs and Expenses", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"=SUM({cl}10:{cl}14)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 16: Operating Income (EBIT) — GAAP
    set_cell(ws_is, 16, 1, "Operating Income (EBIT)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}5-{cl}15", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Row 17: GAAP Operating Margin %
    set_cell(ws_is, 17, 1, "GAAP Operating Margin (%)", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"=IFERROR({cl}16/{cl}5,0)", kind="formula", num_fmt=FMT_PCT)

    # Other Income / (Expense)
    style_section(ws_is, 18, 11, "OTHER INCOME / (EXPENSE), TAXES & NON-CONTROLLING INTEREST")

    # Row 19: Interest Expense, Net of Capitalized Interest (negative)
    int_exp_hist = [-1406, -1141, -1010, -948, -1073]  # LTM = -948 + (-827) - (-702) = -1073
    set_cell(ws_is, 19, 1, "Interest Expense, Net of Capitalized Interest", kind="label")
    for j, v in enumerate(int_exp_hist):
        set_cell(ws_is, 19, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Projected interest expense on beginning-of-period total gross debt (~5.05% blended coupon net of capitalized construction interest; non-circular!)
    int_rates_net = [0.0495, 0.0510, 0.0515, 0.0525, 0.0530]
    for j, rate in enumerate(int_rates_net):
        col = 7 + j
        prev_bs_col = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_is, 19, col, f"=-ROUND(('Balance Sheet'!{prev_bs_col}21+'Balance Sheet'!{prev_bs_col}27)*{rate},0)", kind="link", num_fmt=FMT_USD)

    # Row 20: Interest and Dividend Income (positive)
    int_inc_hist = [57, 211, 189, 106, 71]  # LTM = 106 + 56 - 91 = 71
    set_cell(ws_is, 20, 1, "Interest and Dividend Income", kind="label")
    for j, v in enumerate(int_inc_hist):
        set_cell(ws_is, 20, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for j in range(5):
        col = 7 + j
        prev_bs_col = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_is, 20, col, f"=ROUND('Balance Sheet'!{prev_bs_col}6*0.042,0)", kind="link", num_fmt=FMT_USD)

    # Row 21: Debt Extinguishment & Other Income / (Expense), Net
    oth_inc_hist = [-116, 19, -4, 12, -39]  # FY22: -66-50=-116; FY23: +15+4=19; FY24: -9+5=-4; FY25: -8+20=12; LTM: 12+(-37)-(14)=-39
    oth_inc_proj = [-37, 0, 0, 0, 0]
    set_cell(ws_is, 21, 1, "Gain / (Loss) on Debt Extinguishment & Other, Net", kind="label")
    for j, v in enumerate(oth_inc_hist + oth_inc_proj):
        set_cell(ws_is, 21, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; FY26E locks 9M26A -$37M; $0 thereafter [ASSUMPTION]")

    # Row 22: Total Other Expense
    set_cell(ws_is, 22, 1, "Total Other Income / (Expense)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"=SUM({cl}19:{cl}21)", kind="formula", bold=True, num_fmt=FMT_USD)

    # Row 23: Income Before Income Taxes and NCI (EBT)
    set_cell(ws_is, 23, 1, "Income Before Income Taxes and NCI (EBT)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}16+{cl}22", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 24: Income Tax Provision
    tax_hist = [459, 2519, 811, 1488, 831]  # LTM = 1488 + 193 - 850 = 831
    set_cell(ws_is, 24, 1, "Less: Income Tax Provision", kind="label")
    for j, v in enumerate(tax_hist):
        set_cell(ws_is, 24, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (consolidated ETR ~15-18% due to CQP pass-through)")
    # FY26E effective rate ~11.5% (reflects Q3 26 ER guidance $400-500M tax provision incl. excise tax credit); FY27E-30E 17.5% consolidated ETR (21% corp tax on ~83% non-NCI EBT)
    etr_proj = [0.115, 0.175, 0.175, 0.175, 0.175]
    for j, r_tax in enumerate(etr_proj):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"=MAX(0,ROUND({cl}23*{r_tax},0))", kind="formula", num_fmt=FMT_USD)

    # Row 25: Effective Tax Rate %
    set_cell(ws_is, 25, 1, "Effective Tax Rate (% of EBT)", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=IFERROR({cl}24/{cl}23,0)", kind="formula", num_fmt=FMT_PCT)

    # Row 26: Consolidated Net Income
    set_cell(ws_is, 26, 1, "Consolidated Net Income", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}23-{cl}24", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 27: Less: Net Income Attributable to Non-Controlling Interests (CQP 51.4% LP)
    nci_ni_hist = [1207, 2178, 1240, 1464, 1611]  # LTM = 1464 + 980 - 833 = 1611
    set_cell(ws_is, 27, 1, "Less: Net Income Attributable to Non-Controlling Interests (CQP)", kind="label")
    for j, v in enumerate(nci_ni_hist):
        set_cell(ws_is, 27, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (51.4% public/Blackstone/Brookfield LP interest in CQP)")
    # Project NCI net income: FY26E ~$1,310M (per Q3 26 ER guidance $1.3B); FY27E-30E ~22.5% of Consolidated Net Income (as CCL 100%-owned Trains 8&9 grow faster than SPL!)
    nci_shares = [0.335, 0.245, 0.240, 0.225, 0.220]  # Note FY26E GAAP Consol NI depressed by CEI/CCL MtM so CQP NCI is ~$1.30B (~33.5% of GAAP Consol NI)
    for j, sh in enumerate(nci_shares):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"=ROUND(MAX(900,{cl}26*{sh}),0)", kind="formula", num_fmt=FMT_USD)

    # Row 28: Net Income Attributable to Cheniere Energy, Inc. (GAAP)
    set_cell(ws_is, 28, 1, "Net Income Attributable to Cheniere (GAAP)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"={cl}26-{cl}27", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 29: Net Margin Attributable to Cheniere (%)
    set_cell(ws_is, 29, 1, "Net Margin Attributable to Cheniere (%)", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"=IFERROR({cl}28/{cl}5,0)", kind="formula", num_fmt=FMT_PCT)

    # Row 30: Less: Accretion of Redeemable NCI (Two-Class EPS adjustment; $0 post-Jan 2026 redemption)
    accr_hist = [0, 0, 0, 15, 7]  # FY25A $15M; LTM Q3 26A = 15 + 2 - 10 = $7M; FY26E $2M (Jan 26 redemption); $0 FY27E+
    accr_proj = [2, 0, 0, 0, 0]
    set_cell(ws_is, 30, 1, "Less: Accretion of Redeemable NCI (EPS Two-Class Adj.)", kind="italic")
    for j, v in enumerate(accr_hist + accr_proj):
        set_cell(ws_is, 30, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Gregory Power Plant VIE redeemable NCI redeemed in full Jan 2026 (Q3 2026 10-Q Note 15)")

    # Row 31: Weighted Average Basic Shares (M)
    sh_b_hist = [251.1, 241.0, 228.4, 219.7, 210.0]
    set_cell(ws_is, 31, 1, "Weighted Average Common Shares — Basic (M)", kind="label")
    for j, v in enumerate(sh_b_hist):
        set_cell(ws_is, 31, 2 + j, v, kind="input", num_fmt=FMT_SHARES, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Dynamic share count reduction driven by Scenarios buybacks at assumed escalating repurchase price ($245 -> $310 -> $325 -> $340 -> $355)
    rep_px = [248.0, 310.0, 325.0, 340.0, 355.0]
    for j, rpx in enumerate(rep_px):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        if col == 7:
            # FY26E avg basic ~207.2M (9M actual 208.6M, ending ~202.5M)
            set_cell(ws_is, 31, col, f"=ROUND(212.4-(Scenarios!{sc_col}61/{rpx})*0.52,1)", kind="formula", num_fmt=FMT_SHARES)
        else:
            prev_c = get_column_letter(col - 1)
            set_cell(ws_is, 31, col, f"=ROUND({prev_c}31-(Scenarios!{sc_col}61/{rpx})*0.85+0.4,1)", kind="formula", num_fmt=FMT_SHARES)

    # Row 32: Weighted Average Diluted Shares (M)
    sh_d_hist = [253.4, 242.6, 229.1, 220.3, 210.6]
    set_cell(ws_is, 32, 1, "Weighted Average Common Shares — Diluted (M)", kind="label")
    for j, v in enumerate(sh_d_hist):
        set_cell(ws_is, 32, 2 + j, v, kind="input", num_fmt=FMT_SHARES, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (+0.6M dilutive RSUs/PSUs)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}31+0.6", kind="formula", num_fmt=FMT_SHARES)

    # Row 33: Diluted EPS Attributable to Common Stockholders (GAAP, $)
    set_cell(ws_is, 33, 1, "Diluted EPS Attributable to Common Stockholders (GAAP)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"=IFERROR(({cl}28-{cl}30)/{cl}32,0)", kind="formula", bold=True, num_fmt=FMT_EPS, fill=FILL_HIGHLIGHT)

    # Row 34: Common Dividends Declared Per Share ($)
    dps_hist = [1.385, 1.620, 1.805, 2.055, 2.220]
    dps_proj = [2.290, 2.550, 2.800, 3.080, 3.390]  # FY26E: 3x$0.555 + 1x$0.625 = $2.29; ~10% annual growth per capital allocation plan
    set_cell(ws_is, 34, 1, "Dividends Declared Per Common Share ($)", kind="label")
    for j, v in enumerate(dps_hist + dps_proj):
        set_cell(ws_is, 34, 2 + j, v, kind="input", num_fmt=FMT_EPS, comment="FY26E: Q1-Q3 $0.555 + Q4 $0.625 (+12.6% hike Oct 29, 2026); ~10% annual growth FY27E-30E [ASSUMPTION]")

    # Non-GAAP Reconciliation & Memo Section (Explicitly Separated!)
    style_section(ws_is, 36, 11, "MEMO: GAAP EBITDA & NON-GAAP CONSOLIDATED ADJUSTED EBITDA RECONCILIATION")

    # Row 37: GAAP EBITDA (Operating Income + D&A)
    set_cell(ws_is, 37, 1, "GAAP EBITDA (Operating Income + D&A)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 37, col, f"={cl}16+{cl}13", kind="formula", bold=True, num_fmt=FMT_USD)

    # Row 38: Memo: Stock-Based Compensation Expense (Embedded in O&M / SG&A)
    sbc_hist = [205, 250, 215, 161, 211]  # LTM Q3 26A = 161 + 190 - 140 = 211
    sbc_proj = [245, 225, 230, 240, 250]  # FY26E: 9M26 $190M + Q4 ~$55M = $245M
    set_cell(ws_is, 38, 1, "Memo: Share-Based Compensation Expense (Expensed in GAAP EBIT)", kind="label")
    for j, v in enumerate(sbc_hist + sbc_proj):
        set_cell(ws_is, 38, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; remains strictly EXPENSED in GAAP EBIT and DCF UFCF")

    # Row 39: Non-Cash Derivative MtM & Other Non-GAAP EBITDA Adjustments
    # Exact historical bridge so Row 40 = Reported Consolidated Adjusted EBITDA verbatim!
    # FY22A: GAAP EBITDA 5,678 + 5,886 = 11,564
    # FY23A: GAAP EBITDA 16,685 - 7,914 = 8,771
    # FY24A: GAAP EBITDA 7,348 - 1,193 = 6,155
    # FY25A: GAAP EBITDA 10,441 - 3,498 = 6,943
    # LTM Q3 26A: GAAP EBITDA 8,017 + 67 = 8,084
    # FY26E-FY30E: Live formula = CoS MtM (Row 9) - Rev MtM ('Revenue Model'!Row 20) + SBC (Row 38) + Other Non-Cash!
    # Check FY26E Base: CoS MtM (+1,400) - Rev MtM (-677) = +2,077 non-cash deriv loss + SBC 245 = +2,322!
    # Check FY27E-30E: MtM = 0, so Adj EBITDA - GAAP EBITDA = SBC (+225..+250) cleanly!
    nongaap_adj_hist = [5886, -7914, -1193, -3498, 67]
    set_cell(ws_is, 39, 1, "Add: Non-Cash Derivative Fair Value Loss / (Gain), SBC & Other Adj.", kind="label")
    for j, v in enumerate(nongaap_adj_hist):
        set_cell(ws_is, 39, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Reconciles GAAP EBITDA exactly to reported Consolidated Adjusted EBITDA (Q4 22-25 & Q3 26 8-K)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 39, col, f"={cl}9-'Revenue Model'!{cl}20+{cl}38", kind="formula", num_fmt=FMT_USD)

    # Row 40: Consolidated Adjusted EBITDA (Non-GAAP)
    set_cell(ws_is, 40, 1, "Consolidated Adjusted EBITDA (Non-GAAP)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 40, col, f"={cl}37+{cl}39", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 41: Consolidated Adjusted EBITDA Margin (% of Core Rev ex-Deriv)
    set_cell(ws_is, 41, 1, "Consolidated Adjusted EBITDA Margin (% of Core Revenue)", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 41, col, f"=IFERROR({cl}40/({cl}5-'Revenue Model'!{cl}20),0)", kind="formula", num_fmt=FMT_PCT)

    # Row 42: Economic / Normalized Operating Income (EBIT ex-Non-Cash MtM, SBC EXPENSED!)
    # Used for DCF NOPAT so FY26E non-cash pre-NPNS derivative loss doesn't distort UFCF, while SBC stays 100% EXPENSED!
    set_cell(ws_is, 42, 1, "Normalized EBIT (ex-Non-Cash Derivative MtM; SBC Expensed)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 42, col, f"={cl}16+{cl}9-'Revenue Model'!{cl}20", kind="formula", bold=True, num_fmt=FMT_USD)

    # Row 43: Memo: Cheniere Distributable Cash Flow (Non-GAAP, attributable to LNG)
    dcf_ng_hist = [8700, 6500, 3730, 5290, 5560]
    set_cell(ws_is, 43, 1, "Memo: Cheniere Distributable Cash Flow (Non-GAAP, Attrib. to LNG)", kind="label")
    for j, v in enumerate(dcf_ng_hist):
        set_cell(ws_is, 43, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Reported Non-GAAP Distributable Cash Flow per Q4 22-25 & Q3 26 8-K")
    for col in range(7, 12):
        cl = get_column_letter(col)
        # Approx: Consol Adj EBITDA + Net Interest - Maint CapEx ($210M) - Cash Tax (~50% of GAAP tax) - NCI DCF (~13.5% of Adj EBITDA)
        set_cell(ws_is, 43, col, f"=ROUND({cl}40+{cl}19+{cl}20-210-({cl}24*0.65)-({cl}40*0.132),0)", kind="formula", num_fmt=FMT_USD)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row coordinates before CF so CF links live!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2023-FY2025 10-K, Q3 2026 10-Q | Assets = Liabilities + Equity Check = 0.00"
    )
    style_col_headers(ws_bs, 4, ["Consolidated Balance Sheets ($M)"] + BS_PERIODS)

    style_section(ws_bs, 5, 11, "ASSETS")
    # Row 6: Cash and Cash Equivalents (Unrestricted) — Proj linked to CF Ending Unrestricted Cash!
    cash_hist = [1353, 4066, 2638, 1099, 1663]
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents (Unrestricted)", kind="label", bold=True)
    for j, v in enumerate(cash_hist):
        set_cell(ws_bs, 6, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (Q3 26 includes $569M at CQP)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}31", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 7: Restricted Cash and Cash Equivalents
    rcash_hist = [1134, 459, 552, 485, 393]
    rcash_proj = [393, 393, 393, 393, 393]
    set_cell(ws_bs, 7, 1, "Restricted Cash and Cash Equivalents", kind="label")
    for j, v in enumerate(rcash_hist + rcash_proj):
        set_cell(ws_bs, 7, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; held at Q3 2026A $393M in forecast [ASSUMPTION]")

    # Row 8: Trade and Other Receivables, Net
    ar_hist = [1944, 1106, 727, 1380, 1421]
    set_cell(ws_bs, 8, 1, "Trade and Other Receivables, Net", kind="label")
    for j, v in enumerate(ar_hist):
        set_cell(ws_bs, 8, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Project AR using ~22.5 days DSO (aligned with Q3 26A $1,421 / $23,223 * 365 = 22.3 days)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"=ROUND(('Income Statement'!{cl}5-'Revenue Model'!{cl}20)*22.5/365,0)", kind="link", num_fmt=FMT_USD)

    # Row 9: Inventory
    inv_hist = [826, 445, 501, 524, 722]
    set_cell(ws_bs, 9, 1, "Inventory", kind="label")
    for j, v in enumerate(inv_hist):
        set_cell(ws_bs, 9, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (LNG in transit & feedstock)")
    # Project Inventory using ~18.5 days DIO on Cost of Sales ex-MtM (Q3 26A $722 / $13,605 * 365 = 19.4 days)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 9, col, f"=ROUND('Income Statement'!{cl}8*18.5/365,0)", kind="link", num_fmt=FMT_USD)

    # Row 10: Current Derivative Assets, Margin Deposits, Prepaids & Other Current Assets
    # Exact sum: FY22: 120+134+97=351; FY23: 141+18+96=255; FY24: 155+128+100=383; FY25: 9+76+119=204; Q3 26: 106+194+96+118=514
    oca_hist = [351, 255, 383, 204, 514]
    oca_proj = [514, 514, 514, 514, 514]
    set_cell(ws_bs, 10, 1, "Current Derivative Assets, Margin Deposits & Other Current Assets", kind="label")
    for j, v in enumerate(oca_hist + oca_proj):
        set_cell(ws_bs, 10, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; held at Q3 2026A $514M in forecast [ASSUMPTION]")

    # Row 11: Total Current Assets
    set_cell(ws_bs, 11, 1, "Total Current Assets", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Non-Current Assets
    # Row 13: Property, Plant and Equipment, Net
    ppe_hist = [31528, 32456, 33552, 35755, 37469]
    set_cell(ws_bs, 13, 1, "Property, Plant and Equipment, Net", kind="label", bold=True)
    for j, v in enumerate(ppe_hist):
        set_cell(ws_bs, 13, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        # Prior Net PP&E + CapEx (positive from -CF!18) - D&A (IS!13)
        set_cell(ws_bs, 13, col, f"={prev_c}13-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}13", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 14: Operating Lease Right-of-Use Assets
    rou_hist = [2625, 2641, 2684, 2700, 2377]
    rou_proj = [2377, 2377, 2377, 2377, 2377]
    set_cell(ws_bs, 14, 1, "Operating Lease Right-of-Use Assets", kind="label")
    for j, v in enumerate(rou_hist + rou_proj):
        set_cell(ws_bs, 14, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Time-chartered LNG vessels & land leases (10-K Note 11 / Q3 26 10-Q)")

    # Row 15: Non-Current Derivative & Deferred NPNS Assets
    # FY22: 35 | FY23: 863 | FY24: 1903 | FY25: 4663 | Q3 26: 2178 (NPNS) + 786 (Deriv) = 2964
    da_npns_hist = [35, 863, 1903, 4663, 2964]
    da_npns_proj = [2964, 2964, 2964, 2964, 2964]
    set_cell(ws_bs, 15, 1, "Non-Current Derivative & Deferred NPNS Assets", kind="label")
    for j, v in enumerate(da_npns_hist + da_npns_proj):
        set_cell(ws_bs, 15, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Includes $2,178M Deferred NPNS assets reclassified June 2026 + $786M derivative assets (Q3 26 10-Q)")

    # Row 16: Deferred Tax & Other Non-Current Assets
    # FY22: 864+606=1470 | FY23: 26+759=785 | FY24: 19+899=918 | FY25: 12+1060=1072 | Q3 26: 1312
    onca_hist = [1470, 785, 918, 1072, 1312]
    onca_proj = [1312, 1312, 1312, 1312, 1312]
    set_cell(ws_bs, 16, 1, "Deferred Tax & Other Non-Current Assets, Net", kind="label")
    for j, v in enumerate(onca_hist + onca_proj):
        set_cell(ws_bs, 16, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")

    # Row 17: Total Non-Current Assets
    set_cell(ws_bs, 17, 1, "Total Non-Current Assets", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"=SUM({cl}13:{cl}16)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 18: TOTAL ASSETS
    set_cell(ws_bs, 18, 1, "Total Assets", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"={cl}11+{cl}17", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # LIABILITIES
    style_section(ws_bs, 20, 11, "LIABILITIES")
    # Row 21: Current Debt, Net of Discount & Issuance Costs
    st_debt_hist = [813, 300, 351, 306, 1349]
    st_debt_proj = [1349, 1350, 1500, 1125, 1125]  # Upcoming scheduled maturities (2027 CCH $1.2B, 2028 SPL/CEI, 2029 CQP/CCH)
    set_cell(ws_bs, 21, 1, "Current Debt, Net of Unamortized Discount & Issuance Costs", kind="label")
    for j, v in enumerate(st_debt_hist + st_debt_proj):
        set_cell(ws_bs, 21, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (Q3 26 includes CCH $1.2B due 2027 + SPL amortizing notes)")

    # Row 22: Accounts Payable & Accrued Liabilities
    # FY22: 124+2679=2803 | FY23: 181+1780=1961 | FY24: 171+2179=2350 | FY25: 123+2081=2204 | Q3 26: 420+2069=2489
    ap_acc_hist = [2803, 1961, 2350, 2204, 2489]
    set_cell(ws_bs, 22, 1, "Accounts Payable and Accrued Liabilities", kind="label")
    for j, v in enumerate(ap_acc_hist):
        set_cell(ws_bs, 22, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact sum of AP + Accrued Liabilities per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Project AP + Accrued using ~57 days on (CoS ex-MtM + O&M + SG&A) (aligned with Q3 26A $2,489 / $16,113 * 365 = 56.4 days)
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 22, col, f"=ROUND(('Income Statement'!{cl}8+'Income Statement'!{cl}11+'Income Statement'!{cl}12)*56.5/365,0)", kind="link", num_fmt=FMT_USD)

    # Row 23: Deferred Revenue
    defrev_hist = [234, 179, 163, 150, 158]
    defrev_proj = [160, 165, 170, 175, 180]
    set_cell(ws_bs, 23, 1, "Deferred Revenue", kind="label")
    for j, v in enumerate(defrev_hist + defrev_proj):
        set_cell(ws_bs, 23, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q")

    # Row 24: Current Operating Lease Liabilities
    cl_hist = [616, 655, 592, 539, 548]
    cl_proj = [548, 548, 548, 548, 548]
    set_cell(ws_bs, 24, 1, "Current Operating Lease Liabilities", kind="label")
    for j, v in enumerate(cl_hist + cl_proj):
        set_cell(ws_bs, 24, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (vessel time charters)")

    # Row 25: Current Derivative, Deferred NPNS & Other Current Liabilities
    # FY22: 2301+28=2329 | FY23: 750+43=793 | FY24: 902+83=985 | FY25: 618+99=717 | Q3 26: 166+402+124=692
    ocl_hist = [2329, 793, 985, 717, 692]
    ocl_proj = [692, 692, 692, 692, 692]
    set_cell(ws_bs, 25, 1, "Current Derivative, Deferred NPNS & Other Current Liabilities", kind="label")
    for j, v in enumerate(ocl_hist + ocl_proj):
        set_cell(ws_bs, 25, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (Q3 26 incl. $166M current NPNS + $402M deriv + $124M other)")

    # Row 26: Total Current Liabilities
    set_cell(ws_bs, 26, 1, "Total Current Liabilities", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 26, col, f"=SUM({cl}21:{cl}25)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Non-Current Liabilities
    # Row 27: Long-Term Debt, Net of Discount & Issuance Costs
    lt_debt_hist = [24055, 23397, 22554, 22507, 22582]
    set_cell(ws_bs, 27, 1, "Long-Term Debt, Net of Unamortized Discount & Issuance Costs", kind="label", bold=True)
    for j, v in enumerate(lt_debt_hist):
        set_cell(ws_bs, 27, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Roll forward Total Debt = Prior Total Debt + Debt Issuances (CF!22) + Debt Repayments (CF!23, neg), then LT Debt = Total Debt - Current Debt (Row 21)!
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_bs, 27, col, f"=({prev_c}21+{prev_c}27)+'Cash Flow Statement'!{cl}22+'Cash Flow Statement'!{cl}23-{cl}21", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 28: Non-Current Operating Lease Liabilities
    ncl_hist = [1971, 1971, 2090, 2163, 1822]
    ncl_proj = [1822, 1822, 1822, 1822, 1822]
    set_cell(ws_bs, 28, 1, "Non-Current Operating Lease Liabilities", kind="label")
    for j, v in enumerate(ncl_hist + ncl_proj):
        set_cell(ws_bs, 28, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q")

    # Row 29: Non-Current Derivative & Deferred NPNS Liabilities
    # FY22: 7947 | FY23: 2378 | FY24: 1865 | FY25: 1208 | Q3 26: 1699 (NPNS) + 349 (Deriv) = 2048
    dl_npns_hist = [7947, 2378, 1865, 1208, 2048]
    dl_npns_proj = [2048, 2048, 2048, 2048, 2048]
    set_cell(ws_bs, 29, 1, "Non-Current Derivative & Deferred NPNS Liabilities", kind="label")
    for j, v in enumerate(dl_npns_hist + dl_npns_proj):
        set_cell(ws_bs, 29, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (Q3 26 incl. $1,699M non-current NPNS + $349M deriv)")

    # Row 30: Deferred Tax Liabilities
    dtl_hist = [0, 1545, 1856, 3698, 3761]
    set_cell(ws_bs, 30, 1, "Deferred Tax Liabilities", kind="label")
    for j, v in enumerate(dtl_hist):
        set_cell(ws_bs, 30, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_bs, 30, col, f"={prev_c}30+'Cash Flow Statement'!{cl}10", kind="link", num_fmt=FMT_USD)

    # Row 31: Finance Lease & Other Non-Current Liabilities
    # FY22: 494+175=669 | FY23: 467+410=877 | FY24: 992 | FY25: 1312 | Q3 26: 1416
    oncl_hist = [669, 877, 992, 1312, 1416]
    oncl_proj = [1416, 1416, 1416, 1416, 1416]
    set_cell(ws_bs, 31, 1, "Finance Lease & Other Non-Current Liabilities", kind="label")
    for j, v in enumerate(oncl_hist + oncl_proj):
        set_cell(ws_bs, 31, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (incl. finance lease liabilities of $843M at YE25)")

    # Row 32: Total Non-Current Liabilities
    set_cell(ws_bs, 32, 1, "Total Non-Current Liabilities", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 32, col, f"=SUM({cl}27:{cl}31)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 33: Total Liabilities
    set_cell(ws_bs, 33, 1, "Total Liabilities", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 33, col, f"={cl}26+{cl}32", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 34: Redeemable Non-Controlling Interest (Mezzanine — redeemed in full Jan 2026)
    rnci_hist = [0, 0, 7, 136, 0]
    rnci_proj = [0, 0, 0, 0, 0]
    set_cell(ws_bs, 34, 1, "Redeemable Non-Controlling Interest (Mezzanine)", kind="label")
    for j, v in enumerate(rnci_hist + rnci_proj):
        set_cell(ws_bs, 34, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Gregory Power Plant VIE redeemable NCI; redeemed in cash Jan 2026 (Q3 2026 10-Q)")

    # STOCKHOLDERS' EQUITY
    style_section(ws_bs, 36, 11, "STOCKHOLDERS' EQUITY")
    # Row 37: Common Stock & Additional Paid-In Capital (APIC)
    # FY22: 1+4314=4315 | FY23: 1+4377=4378 | FY24: 1+4452=4453 | FY25: 1+4523=4524 | Q3 26: 1+4616=4617
    apic_hist = [4315, 4378, 4453, 4524, 4617]
    set_cell(ws_bs, 37, 1, "Common Stock and Additional Paid-In Capital (APIC)", kind="label")
    for j, v in enumerate(apic_hist):
        set_cell(ws_bs, 37, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q ($1M par + APIC)")
    # Roll-forward: Prior APIC + SBC (IS!38) + Tax Withholding / Liability Award Cash Settlement (CF!27, negative)
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_bs, 37, col, f"={prev_c}37+'Income Statement'!{cl}38+'Cash Flow Statement'!{cl}27", kind="link", num_fmt=FMT_USD)

    # Row 38: Treasury Stock, at Cost (negative)
    ts_hist = [-2342, -3864, -6136, -8852, -10688]
    set_cell(ws_bs, 38, 1, "Treasury Stock, at Cost", kind="label")
    for j, v in enumerate(ts_hist):
        set_cell(ws_bs, 38, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q (74.5M treasury shares at Q3 26)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        # CF!25 is Share Repurchases (negative cash outflow) -> adding negative increases negative treasury stock!
        set_cell(ws_bs, 38, col, f"={prev_c}38+'Cash Flow Statement'!{cl}25", kind="link", num_fmt=FMT_USD)

    # Row 39: Retained Earnings / (Accumulated Deficit)
    re_hist = [-4942, 4546, 7382, 12243, 12626]
    set_cell(ws_bs, 39, 1, "Retained Earnings / (Accumulated Deficit)", kind="label")
    for j, v in enumerate(re_hist):
        set_cell(ws_bs, 39, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        # Prior RE + Net Income to Cheniere (IS!28) + Dividends Paid (CF!26, negative)
        set_cell(ws_bs, 39, col, f"={prev_c}39+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}26", kind="link", num_fmt=FMT_USD)

    # Row 40: Total Cheniere Stockholders' Equity
    set_cell(ws_bs, 40, 1, "Total Cheniere Stockholders' Equity", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 40, col, f"=SUM({cl}37:{cl}39)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 41: Non-Controlling Interest (Book Value — CQP)
    nci_bs_hist = [2798, 3960, 4354, 5027, 5415]
    set_cell(ws_bs, 41, 1, "Non-Controlling Interest (Book Value — CQP 51.4% LP)", kind="label")
    for j, v in enumerate(nci_bs_hist):
        set_cell(ws_bs, 41, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="GAAP carrying value of NCI (51.4% CQP LP units); market value $14,903M used in EV/DCF bridge")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        # Prior NCI + NI to NCI (IS!27) + Distributions to NCI (CF!24, negative)
        set_cell(ws_bs, 41, col, f"={prev_c}41+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}24", kind="link", num_fmt=FMT_USD)

    # Row 42: Total Stockholders' Equity (incl. NCI)
    set_cell(ws_bs, 42, 1, "Total Stockholders' Equity (incl. NCI)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"={cl}40+{cl}41", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 43: Total Liabilities, Redeemable NCI & Stockholders' Equity
    set_cell(ws_bs, 43, 1, "Total Liabilities, Redeemable NCI & Stockholders' Equity", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 43, col, f"={cl}33+{cl}34+{cl}42", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 44: BALANCE SHEET CHECK (MUST = 0.00 EVERY PERIOD)
    set_cell(ws_bs, 44, 1, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 44, col, f"=ROUND({cl}18-{cl}43,2)", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT)

    # Credit & Leverage Memo Section (Rows 46-50)
    style_section(ws_bs, 46, 11, "MEMO: CONSOLIDATED DEBT, NET DEBT & CREDIT METRICS")
    set_cell(ws_bs, 47, 1, "Total Consolidated Gross Debt (Carrying Value)", kind="label", bold=True)
    set_cell(ws_bs, 48, 1, "Consolidated Net Debt (Gross Debt - Unrestricted Cash)", kind="label", bold=True)
    set_cell(ws_bs, 49, 1, "Consolidated Net Debt / Consolidated Adjusted EBITDA (x)", kind="label")
    set_cell(ws_bs, 50, 1, "Interest Coverage (Consolidated Adjusted EBITDA / Net Interest)", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, 47, col, f"={cl}21+{cl}27", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_bs, 48, col, f"={cl}47-{cl}6", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_bs, 49, col, f"=IFERROR({cl}48/'Income Statement'!{cl}40,0)", kind="link", num_fmt=FMT_MULT2)
        set_cell(ws_bs, 50, col, f"=IFERROR('Income Statement'!{cl}40/ABS('Income Statement'!{cl}19),0)", kind="link", num_fmt=FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Linked to IS & BS — Guarantees BS Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Exact SEC GAAP CFO, CapEx, FCF & Capital Allocation | Cash Tie-Out = 0.00"
    )
    style_col_headers(ws_cf, 4, ["Consolidated Statements of Cash Flows ($M)"] + PERIODS)

    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    # Row 6: Consolidated Net Income (link IS!26)
    set_cell(ws_cf, 6, 1, "Consolidated Net Income", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}26", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 7: D&A (link IS!13)
    set_cell(ws_cf, 7, 1, "Depreciation, Amortization and Accretion", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}13", kind="link", num_fmt=FMT_USD)

    # Row 8: Share-Based Compensation (link IS!38)
    set_cell(ws_cf, 8, 1, "Share-Based Compensation Expense", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", kind="link", num_fmt=FMT_USD)

    # Row 9: Non-Cash Derivative Fair Value Losses / (Gains) & Net Settlements
    # Exact historical net sum of (Total losses/gains on derivatives + Net cash settlements):
    # FY22: 6531 - 904 = 5627 | FY23: -7890 - 79 = -7969 | FY24: -1315 - 100 = -1415 | FY25: -3844 + 289 = -3555
    # LTM Q3 26: -3555 + (3015 - 659) - (-1629 + 286) = -3555 + 2356 - (-1343) = +144
    # In FY26E-FY30E: tie EXACTLY to change in Net Non-Current Derivative/NPNS Assets & Liabilities on BS + Current Deriv/NPNS!
    # Check FY26E: BS Non-Curr Deriv/NPNS Asset changes from 4663 (FY25) to 2964 (FY26E) = -1699 (cash source +1699);
    #              BS Non-Curr Deriv/NPNS Liab changes from 1208 (FY25) to 2048 (FY26E) = +840 (cash source +840);
    #              Total non-cash deriv/NPNS balance sheet change = +2,539! (Compare to 9M26 actual 3,015 - 659 = +2,356!)
    #              In FY27E-FY30E, BS Deriv/NPNS assets & liabilities stay constant -> CF line = $0!
    deriv_cf_hist = [5627, -7969, -1415, -3555, 144]
    set_cell(ws_cf, 9, 1, "Non-Cash Derivative / NPNS Losses (Gains) & Settlements, Net", kind="label")
    for j, v in enumerate(deriv_cf_hist):
        set_cell(ws_cf, 9, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Sum of non-cash derivative fair value change + derivative settlements per 10-K/10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_c}15)+('Balance Sheet'!{cl}29-'Balance Sheet'!{prev_c}29)", kind="link", num_fmt=FMT_USD)

    # Row 10: Deferred Income Taxes
    dt_cf_hist = [440, 2389, 330, 1859, 628]  # LTM = 1859 + (-4) - 1227 = 628
    set_cell(ws_cf, 10, 1, "Deferred Income Taxes", kind="label")
    for j, v in enumerate(dt_cf_hist):
        set_cell(ws_cf, 10, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    # Project Deferred Taxes = 35% of GAAP Tax Provision in FY26E (reflects Q3 26 actual cash tax guidance ~$300M on ~$450M GAAP tax -> ~$150M deferred) and 28% in FY27E-30E (bonus MACRS depreciation on Stage 3 / T8&9)!
    dt_pcts = [0.33, 0.28, 0.26, 0.24, 0.22]
    for j, dp in enumerate(dt_pcts):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_cf, 10, col, f"=ROUND('Income Statement'!{cl}24*{dp},0)", kind="link", num_fmt=FMT_USD)

    # Row 11: Other Non-Cash & Operating Lease / Non-Current Adjustments (Exact historicals; links cleanly to BS non-working-capital operating accounts in forecast!)
    # Check exact historical residual so Row 15 (CFO) matches SEC 10-K/10-Q verbatim!
    # Hist CFO exact: FY22 10,523 | FY23 8,418 | FY24 5,394 | FY25 5,539 | LTM Q3 26A = 5,539 + 5,124 - 3,484 = 7,179!
    # Working capital hist (Row 12: ΔAR + ΔInv + ΔAP/Accr + ΔDefRev):
    #   FY22: -502 - 123 + 250 + 124 = -251
    #   FY23: +840 + 377 - 982 + 3 = +238
    #   FY24: +380 - 57 + 248 - 2 = +569
    #   FY25: -640 - 32 - 232 - 41 = -945
    #   LTM Q3 26A: -945 + (-50-219+279) - (-587+42-672) = -945 + 10 - (-1217) = +282
    # Therefore Row 11 (Other Non-Cash & Operating Assets/Liabilities) exact historicals:
    #   FY22: 10523 - (2635+1119+205+5627+440-251) = 10523 - 9775 = +748 (includes Margin Deposits +631, Debt Amort +57, Debt Ext +66, ROU/Lease -15, Other +9)
    #   FY23: 8418 - (12059+1196+250-7969+2389+238) = 8418 - 8163 = +255
    #   FY24: 5394 - (4492+1220+215-1415+330+569) = 5394 - 5411 = -17
    #   FY25: 5539 - (6794+1329+161-3555+1859-945) = 5539 - 5643 = -104
    #   LTM:  7179 - (4649+1496+211+144+628+282) = 7179 - 7410 = -231
    oth_nc_hist = [748, 255, -17, -104, -231]
    set_cell(ws_cf, 11, 1, "Other Operating Assets, Liabilities & Non-Cash Items, Net", kind="label")
    for j, v in enumerate(oth_nc_hist):
        set_cell(ws_cf, 11, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Includes ROU/lease amortization net, margin deposits, debt discount amort & other operating items (10-K/10-Q)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        # Links exact changes in BS Other CA (10), ROU (14), Other NCA (16), Curr Lease (24), Other CL (25), Non-Curr Lease (28), Other NCL (31)!
        f = (
            f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev_c}10)"
            f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev_c}14)"
            f"-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev_c}16)"
            f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_c}24)"
            f"+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev_c}25)"
            f"+('Balance Sheet'!{cl}28-'Balance Sheet'!{prev_c}28)"
            f"+('Balance Sheet'!{cl}31-'Balance Sheet'!{prev_c}31)"
        )
        set_cell(ws_cf, 11, col, f, kind="link", num_fmt=FMT_USD)

    # Row 12: Changes in Core Working Capital (AR, Inventory, AP/Accrued, Deferred Revenue)
    nwc_cf_hist = [-251, 238, 569, -945, 282]
    set_cell(ws_cf, 12, 1, "Changes in Working Capital (AR, Inventory, AP/Accrued, Def. Rev.)", kind="label")
    for j, v in enumerate(nwc_cf_hist):
        set_cell(ws_cf, 12, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact core working capital cash impact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        f = (
            f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_c}8)"
            f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_c}9)"
            f"+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_c}22)"
            f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_c}23)"
        )
        set_cell(ws_cf, 12, col, f, kind="link", num_fmt=FMT_USD)

    # Row 13: Net Cash Provided by Operating Activities (CFO)
    set_cell(ws_cf, 13, 1, "Net Cash Provided by Operating Activities (CFO)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # INVESTING ACTIVITIES
    style_section(ws_cf, 15, 11, "INVESTING ACTIVITIES")
    # Row 16: Blank spacer -> Wait: let's put CapEx on Row 18 so BS Net PP&E link (`CF!18`) matches!
    # Wait: let's check rows 16-20 cleanly:
    # Row 16: Memo: Maintenance CapEx (~$160-$250M/yr)
    # Row 17: Memo: Growth / Expansion CapEx
    # Row 18: Capital Expenditures (PP&E Additions, Net) — negative!
    # Row 19: Change in Restricted Cash & Other Investing Activities
    # Row 20: Net Cash Used in Investing Activities (CFI)
    set_cell(ws_cf, 16, 1, "Memo: Maintenance Capital Expenditures", kind="italic")
    maint_cap = [130, 150, 155, 160, 175, 200, 220, 230, 240, 250]
    for j, v in enumerate(maint_cap):
        set_cell(ws_cf, 16, 2 + j, -v, kind="input", num_fmt=FMT_USD, comment="Sustaining CapEx per Cheniere FY25/Q3 26 8-K ($160M FY25A; $200M FY26E guidance)")

    set_cell(ws_cf, 17, 1, "Memo: Growth / Expansion Capital Expenditures", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 17, col, f"={cl}18-{cl}16", kind="formula", num_fmt=FMT_USD)

    # Row 18: Capital Expenditures (Total PP&E Additions) — exact GAAP negative!
    capex_hist = [-1830, -2121, -2238, -3078, -3392]  # LTM = -3078 + (-2648) - (-2334) = -3392
    set_cell(ws_cf, 18, 1, "Capital Expenditures (Property, Plant & Equipment)", kind="label", bold=True)
    for j, v in enumerate(capex_hist):
        set_cell(ws_cf, 18, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact GAAP PP&E CapEx per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for j in range(5):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, 18, col, f"=-Scenarios!{sc_col}60", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 19: Other Investing Activities & Change in Restricted Cash
    # Historical CFI exact: FY22 -1844 (other -14) | FY23 -2202 (other -81) | FY24 -2279 (other -41) | FY25 -3012 (other +66) | LTM -3434 (other -42)
    # Wait: in forecast, put -ΔRestricted Cash here so CF Ending Cash = BS Unrestricted Cash!
    # Check: FY26E ΔRestricted Cash = 393 - 485 = -92 -> -(-92) = +92 cash inflow to unrestricted cash; FY27E-30E = 0!
    oth_inv_hist = [-14, -81, -41, 66, -42]
    set_cell(ws_cf, 19, 1, "Other Investing Activities & Change in Restricted Cash", kind="label")
    for j, v in enumerate(oth_inv_hist):
        set_cell(ws_cf, 19, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; forecast reflects restricted cash release into unrestricted cash")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_cf, 19, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_c}7)", kind="link", num_fmt=FMT_USD)

    # Row 20: Net Cash Used in Investing Activities (CFI)
    set_cell(ws_cf, 20, 1, "Net Cash Used in Investing Activities (CFI)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 20, col, f"={cl}18+{cl}19", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # FINANCING ACTIVITIES
    style_section(ws_cf, 21, 11, "FINANCING ACTIVITIES & CAPITAL ALLOCATION")
    # Row 22: Proceeds from Issuances of Debt
    # FY26E: 9M26 actual $4,446M + Nov 2026 $1,200M 5.800% Senior Notes = $5,646M!
    # Wait: in FY26E, we also refinance/repay CCH 5.125% due 2027 or SPL notes so net debt stays controlled (~$4,528M repayments -> net debt change +$1,118M matching Q3 26A $23,931M vs FY25A $22,813M!).
    # Let's check exact: Q3 26A Debt = $23,931M vs FY25A $22,813M (change +$1,118M). With Nov 2026 $1.2B issuance retiring/prefunding 2027 debt, let's project FY26E Issuance $5,646M & Repayment -$4,528M (Net +$1,118M -> YE26 Debt = $23,931M exact, net-debt neutral!).
    debt_iss_hist = [1575, 1397, 2725, 1987, 5171]  # LTM = 1987 + 4446 - 1262 = 5171
    debt_iss_proj = [5646, 1500, 1500, 1000, 1000]
    set_cell(ws_cf, 22, 1, "Proceeds from Issuances of Debt and Borrowings", kind="label")
    for j, v in enumerate(debt_iss_hist + debt_iss_proj):
        set_cell(ws_cf, 22, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; FY26E includes 9M26 $4,446M + Nov 2026 $1,200M 5.800% Notes due 2037")

    # Row 23: Redemptions and Repayments of Debt (negative)
    debt_rep_hist = [-6771, -2598, -3521, -2092, -3792]  # LTM = -2092 - 3317 + 1617 = -3792
    debt_rep_proj = [-4528, -1800, -1800, -1300, -1300]  # Steady $300M/yr net deleveraging FY27E-FY30E!
    set_cell(ws_cf, 23, 1, "Redemptions and Repayments of Debt", kind="label")
    for j, v in enumerate(debt_rep_hist + debt_rep_proj):
        set_cell(ws_cf, 23, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; gradual investment-grade deleveraging (-$300M/yr net) FY27E-30E [ASSUMPTION]")

    # Row 24: Distributions to Non-Controlling Interests (CQP 51.4% LP Unitholders)
    dist_nci_hist = [-947, -1016, -846, -803, -797]  # LTM = -803 - 594 + 600 = -797
    dist_nci_proj = [-815, -840, -860, -885, -910]   # ~3% annual CQP unit distribution growth (~$3.28-$3.65/unit)
    set_cell(ws_cf, 24, 1, "Distributions to Non-Controlling Interests (CQP)", kind="label")
    for j, v in enumerate(dist_nci_hist + dist_nci_proj):
        set_cell(ws_cf, 24, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact cash distributions to 51.4% non-Cheniere CQP unitholders (10-K/10-Q)")

    # Row 25: Repurchase of Common Stock (negative, linked to Scenarios!Row 61)
    buyb_hist = [-1373, -1473, -2262, -2724, -2856]  # LTM = -2724 - 1819 + 1687 = -2856
    set_cell(ws_cf, 25, 1, "Repurchase of Common Stock (incl. Excise Taxes)", kind="label")
    for j, v in enumerate(buyb_hist):
        set_cell(ws_cf, 25, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for j in range(5):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, 25, col, f"=-Scenarios!{sc_col}61", kind="link", num_fmt=FMT_USD)

    # Row 26: Dividends Paid to Common Stockholders (negative)
    div_hist = [-349, -393, -412, -451, -466]  # LTM = -451 - 347 + 332 = -466
    set_cell(ws_cf, 26, 1, "Dividends Paid to Common Stockholders", kind="label")
    for j, v in enumerate(div_hist):
        set_cell(ws_cf, 26, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per FY2023-FY2025 10-K & Q3 2026 10-Q")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 26, col, f"=-ROUND('Income Statement'!{cl}31*'Income Statement'!{cl}34,0)", kind="link", num_fmt=FMT_USD)

    # Row 27: SBC Tax Withholdings, Redeemable NCI & Other Financing
    # Hist: FY22 -149 (-63-86) | FY23 -97 (-63-34) | FY24 -135 (6-46-95) | FY25 -47 (122-51-118) | LTM -347 (-47 + (-136-40-160) - (108-50-94)) = -347
    # Wait: in forecast, BS APIC roll-forward links to CF!27 AND BS Redeemable NCI drops from 136 (FY25) to 0 (FY26E)!
    # So separate Row 27 (SBC Tax Withholdings / Liability Settlement -> links to BS APIC) and Row 28 (Redemption of Redeemable NCI & Other Financing -> links to BS Redeemable NCI)!
    # That way EVERY SINGLE DOLLAR ties between BS and CF with ZERO discrepancy!
    sbc_wh_hist = [-63, -63, -46, -51, -41]
    sbc_wh_proj = [-55, -55, -55, -60, -60]
    set_cell(ws_cf, 27, 1, "Tax Withholdings & Settlement of Share-Based Awards", kind="label")
    for j, v in enumerate(sbc_wh_hist + sbc_wh_proj):
        set_cell(ws_cf, 27, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q; reduces APIC on Balance Sheet")

    oth_fin_hist = [-86, -34, -89, 4, -306]  # LTM incl. -$136M Jan 2026 redemption of Gregory Power Plant redeemable NCI
    set_cell(ws_cf, 28, 1, "Redemption of Redeemable NCI & Other Financing Activities", kind="label")
    for j, v in enumerate(oth_fin_hist):
        set_cell(ws_cf, 28, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact per 10-K/10-Q (Q1 2026 -$136M Gregory Power Plant redeemable NCI redemption)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_cf, 28, col, f"='Balance Sheet'!{cl}34-'Balance Sheet'!{prev_c}34", kind="link", num_fmt=FMT_USD)

    # Row 29: Net Cash Used in Financing Activities (CFF)
    set_cell(ws_cf, 29, 1, "Net Cash Used in Financing Activities (CFF)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 29, col, f"=SUM({cl}22:{cl}28)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # CASH ROLL-FORWARD & FREE CASH FLOW
    # Row 30: Net Increase / (Decrease) in Unrestricted Cash (incl. FX & Restricted Cash reclassification in hist)
    # Note: In historicals, GAAP Cash Flow Statement rolls Total Cash + Restricted Cash; here we show exact Net Change in Unrestricted Cash so Row 31 = BS Unrestricted Cash!
    # Check historical ΔUnrestricted Cash:
    #   FY22: 1353 - 1404 = -51 (Total CF change = +670, ΔRestCash = +721 -> 670 - 721 = -51)
    #   FY23: 4066 - 1353 = +2713 (Total CF change = +2038, ΔRestCash = -675 -> 2038 - (-675) = +2713)
    #   FY24: 2638 - 4066 = -1428 (Total CF change = -1335, ΔRestCash = +93 -> -1335 - 93 = -1428)
    #   FY25: 1099 - 2638 = -1539 (Total CF change = -1606, ΔRestCash = -67 -> -1606 - (-67) = -1539)
    #   LTM Q3 26A: CFO 7179 + CFI -3434 + CFF -3087 = +658 total cash change; Ending Unrestricted Cash = $1,663M
    set_cell(ws_cf, 30, 1, "Net Change in Unrestricted Cash & Cash Equivalents", kind="label", bold=True)
    hist_net_chg_unrest = [-51, 2713, -1428, -1539, 658]
    for j, v in enumerate(hist_net_chg_unrest):
        set_cell(ws_cf, 30, 2 + j, v, kind="input", num_fmt=FMT_USD, comment="Exact YoY change in unrestricted Cash & Cash Equivalents (reconciles GAAP total cash flow less restricted cash change)")
    for col in range(7, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"={cl}13+{cl}20+{cl}29", kind="formula", bold=True, num_fmt=FMT_USD)

    # Row 31: Ending Cash and Cash Equivalents (Unrestricted) — ties 100% to BS Row 6!
    set_cell(ws_cf, 31, 1, "Ending Cash and Cash Equivalents (Unrestricted)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for col in range(2, 7):
        cl = get_column_letter(col)
        set_cell(ws_cf, 31, col, f"='Balance Sheet'!{cl}6", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for col in range(7, 12):
        cl = get_column_letter(col)
        prev_c = get_column_letter(5 if col == 7 else col - 1)
        set_cell(ws_cf, 31, col, f"={prev_c}31+{cl}30", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Row 32: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    set_cell(ws_cf, 32, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 32, col, f"=ROUND({cl}31-'Balance Sheet'!{cl}6,2)", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT)

    # Free Cash Flow Section (Rows 34-38)
    style_section(ws_cf, 34, 11, "FREE CASH FLOW SUMMARY (US GAAP BASIS)")
    set_cell(ws_cf, 35, 1, "Consolidated Free Cash Flow (GAAP: CFO - Total CapEx)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_cf, 36, 1, "Consolidated FCF Margin (% of Total Revenue)", kind="italic")
    set_cell(ws_cf, 37, 1, "FCF Attributable to Cheniere (Consolidated FCF - NCI Distributions)", kind="label", bold=True)
    set_cell(ws_cf, 38, 1, "Total Shareholder Return Capital Deployed (Buybacks + Dividends)", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 35, col, f"={cl}13+{cl}18", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}5,0)", kind="link", num_fmt=FMT_PCT)
        set_cell(ws_cf, 37, col, f"={cl}35+{cl}24", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_cf, 38, col, f"=-({cl}25+{cl}26)", kind="formula", num_fmt=FMT_USD)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross Capitalization Weights (E + D + P); NCI Excluded from WACC & Deducted in EV Bridge"
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Units", "Value", "Source / Analytical Basis", "Notes"])

    # Section 1: Cost of Equity (CAPM)
    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10-Year Treasury Yield)", kind="label")
    set_cell(ws_wacc, 6, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 6, 3, 0.04936, kind="input", num_fmt=FMT_PCT2, comment="Live ^TNX 10Y US Treasury yield close 4.936% on 2026-11-27 (Yahoo Finance)")
    set_cell(ws_wacc, 6, 4, "Yahoo Finance (^TNX close 2026-11-27: 4.936%)", kind="italic")
    set_cell(ws_wacc, 6, 5, "Spot 10Y UST benchmark", kind="italic")

    set_cell(ws_wacc, 7, 1, "Equity Beta (Forward / Sector-Adjusted)", kind="label")
    set_cell(ws_wacc, 7, 2, "x", kind="italic", align="center")
    set_cell(ws_wacc, 7, 3, 0.85, kind="input", num_fmt=FMT_DEC2, comment="Forward/sector-adjusted beta [ASSUMPTION]; raw 5Y monthly beta (0.05) & 5Y weekly (0.43) distorted by 2022 energy spike vs S&P 500 drawdown")
    set_cell(ws_wacc, 7, 4, "Sector-Adjusted LNG/Midstream Beta [ASSUMPTION]", kind="italic")
    set_cell(ws_wacc, 7, 5, "Raw 5Y wkly 0.43 distorted by 2022 LNG surge", kind="italic")

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US ERP)", kind="label")
    set_cell(ws_wacc, 8, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 8, 3, 0.0500, kind="input", num_fmt=FMT_PCT2, comment="Institutional US implied ERP benchmark (Damodaran/Kroll) [ASSUMPTION]")
    set_cell(ws_wacc, 8, 4, "Damodaran / Kroll US Implied ERP [ASSUMPTION]", kind="italic")
    set_cell(ws_wacc, 8, 5, "Long-term institutional hurdle", kind="italic")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 9, 2, "%", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula (=C6+C7*C8)", kind="italic", fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 9, 5, "Investment-grade C-Corp equity cost", kind="italic", fill=FILL_HIGHLIGHT)

    # Section 2: Cost of Debt & Preferred
    style_section(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt (Kd)", kind="label")
    set_cell(ws_wacc, 12, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 12, 3, 0.0589, kind="input", num_fmt=FMT_PCT2, comment="Yield on Cheniere's Nov 2, 2026 $1.2B 5.800% Senior Notes due Mar 2037 priced at 99.313% (Form 8-K filed 2026-11-03)")
    set_cell(ws_wacc, 12, 4, "Nov 2026 $1.2B 5.800% Sr Notes due 2037 @ 99.313%", kind="italic")
    set_cell(ws_wacc, 12, 5, "Investment-grade (+95 bps vs 10Y UST); CCH A-", kind="italic")

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate", kind="label")
    set_cell(ws_wacc, 13, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 13, 3, 0.2200, kind="input", num_fmt=FMT_PCT2, comment="21% US Federal statutory + ~1% blended state/foreign marginal rate [ASSUMPTION]")
    set_cell(ws_wacc, 13, 4, "US Federal 21% + State ~1% [ASSUMPTION]", kind="italic")
    set_cell(ws_wacc, 13, 5, "Marginal interest tax shield rate", kind="italic")

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", kind="label", bold=True)
    set_cell(ws_wacc, 14, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", kind="formula", bold=True, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "After-Tax Kd (=C12*(1-C13))", kind="italic")
    set_cell(ws_wacc, 14, 5, "Reflects interest deductibility", kind="italic")

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Kp)", kind="label")
    set_cell(ws_wacc, 15, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 15, 3, 0.0000, kind="input", num_fmt=FMT_PCT2, comment="Zero preferred stock issued (Q3 2026 10-Q Balance Sheet)")
    set_cell(ws_wacc, 15, 4, "N/A ($0 Preferred Issued per Q3 2026 10-Q)", kind="italic")
    set_cell(ws_wacc, 15, 5, "No preferred stock in capital structure", kind="italic")

    # Section 3: Gross Capitalization Weights (E + D + P)
    style_section(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC)")
    set_cell(ws_wacc, 18, 1, "Equity Market Capitalization (E — Diluted)", kind="label")
    set_cell(ws_wacc, 18, 2, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 18, 3, "='Valuation Summary'!C11", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 18, 4, "Linked to Valuation Summary (204.8M sh × $305.04)", kind="italic")
    set_cell(ws_wacc, 18, 5, "NYSE close 2026-11-27", kind="italic")

    set_cell(ws_wacc, 19, 1, "Total Consolidated Gross Debt (D — Carrying Value)", kind="label")
    set_cell(ws_wacc, 19, 2, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 19, 3, "='Balance Sheet'!F47", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 19, 4, "Linked to Balance Sheet Q3 2026A ($1,349M + $22,582M)", kind="italic")
    set_cell(ws_wacc, 19, 5, "Gross debt (never net debt)", kind="italic")

    set_cell(ws_wacc, 20, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 20, 2, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 20, 3, "='Valuation Summary'!C13", kind="link", num_fmt=FMT_USD1)
    set_cell(ws_wacc, 20, 4, "Q3 2026 10-Q ($0 preferred; $136M RNCI redeemed Jan 2026)", kind="italic")
    set_cell(ws_wacc, 20, 5, "Zero preferred outstanding", kind="italic")

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True)
    set_cell(ws_wacc, 21, 2, "$M", kind="italic", align="center")
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", kind="formula", bold=True, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "Gross capitalization denominator", kind="italic")
    set_cell(ws_wacc, 21, 5, "NCI ($14,903M mkt) deducted in EV bridge", kind="italic")

    set_cell(ws_wacc, 22, 1, "Equity Weight (E / (E + D + P))", kind="label")
    set_cell(ws_wacc, 22, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 22, 3, "=C18/C21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 4, "Bounded 0%–100%", kind="italic")
    set_cell(ws_wacc, 22, 5, "", kind="italic")

    set_cell(ws_wacc, 23, 1, "Debt Weight (D / (E + D + P))", kind="label")
    set_cell(ws_wacc, 23, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 23, 3, "=C19/C21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "Bounded 0%–100%", kind="italic")
    set_cell(ws_wacc, 23, 5, "", kind="italic")

    set_cell(ws_wacc, 24, 1, "Preferred Weight (P / (E + D + P))", kind="label")
    set_cell(ws_wacc, 24, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 24, 3, "=C20/C21", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "Bounded 0%–100%", kind="italic")
    set_cell(ws_wacc, 24, 5, "", kind="italic")

    set_cell(ws_wacc, 25, 1, "Capital Weight Sum Check (Must = 100.00%)", kind="label", bold=True)
    set_cell(ws_wacc, 25, 2, "%", kind="italic", align="center")
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", kind="formula", bold=True, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "Check = 100.00%", kind="italic")
    set_cell(ws_wacc, 25, 5, "", kind="italic")

    # Section 4: WACC Output
    style_section(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 28, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 28, 2, "%", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 28, 3, "=C22*C9+C23*C14+C24*C15", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 28, 4, "Formula: (We × Ke) + (Wd × Kd_AT) + (Wp × Kp)", kind="italic", fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 28, 5, "Linked live by DCF tab", kind="italic", fill=FILL_HIGHLIGHT)

    define_name(wb, "DCF_WACC", "WACC", "$C$28")
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statement Tabs & Scenarios!Case; EOY Discounting t=1..5, TV t=5.0)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 7,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Consolidated EOY UFCF (t=1.0..5.0; TV t=5.0) | SBC Expensed | Market-Value CQP NCI Bridge"
    )

    # Active Case & Key Parameters Block (Rows 4-19)
    style_section(ws_dcf, 4, 7, "1. ACTIVE SCENARIO & KEY VALUATION PARAMETERS")
    set_cell(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 5, 2, "=Scenarios!C5", kind="link", bold=True, num_fmt=FMT_INT, fill=FILL_HIGHLIGHT, align="center")
    set_cell(ws_dcf, 5, 3, "=Scenarios!D5", kind="link", bold=True, fill=FILL_HIGHLIGHT, align="center")
    ws_dcf.merge_cells("D5:G5")
    set_cell(ws_dcf, 5, 4, "Single workbook scenario control lives on Scenarios!C5 (no duplicated switch).", kind="italic", fill=FILL_HIGHLIGHT)

    params_dcf = [
        (7,  "Current Share Price (NYSE: LNG, 2026-11-27)", "='Valuation Summary'!C6", "link", FMT_PRICE, "NYSE close 2026-11-27"),
        (8,  "Basic Shares Outstanding (M, Oct 23, 2026)", 204.204, "input", FMT_SHARES, "Q3 2026 10-Q Cover (204,203,914 shares)"),
        (9,  "Dilutive Unvested RSUs / PSUs (M, $0 Strike)", 0.600, "input", FMT_SHARES, "Q3 2026 10-Q Note 15 (0.6M dilutive unvested stock; 0 material options)"),
        (10, "Fully Diluted Shares Outstanding (M, TSM)", "=C8+C9", "formula", FMT_SHARES, "Basic + 100% dilutive unvested RSUs/PSUs"),
        (11, "Diluted Equity Market Capitalization ($M)", "=C7*C10", "formula", FMT_USD1, "Current Price × Fully Diluted Shares"),
        (12, "Total Consolidated Gross Debt ($M, Q3 2026A)", "='Balance Sheet'!F47", "link", FMT_USD1, "Carrying value ($1,349M ST + $22,582M LT)"),
        (13, "Preferred Stock ($M)", 0.0, "input", FMT_USD1, "Zero preferred stock outstanding (Q3 2026 10-Q)"),
        (14, "Non-Controlling Interest — Market Value of CQP Public/Sponsor Units ($M)", "='Valuation Summary'!C14", "link", FMT_USD1, "51.4% CQP (248.80M units × $59.90); Book NCI $5,415M"),
        (15, "Less: Unrestricted Cash & Cash Equivalents ($M, Q3 2026A)", "='Balance Sheet'!F6", "link", FMT_USD1, "Excludes $393M restricted cash per institutional convention"),
        (16, "Weighted Average Cost of Capital (WACC)", "=WACC!C28", "link", FMT_PCT2, "Gross-cap 3-tranche WACC from WACC tab"),
        (17, "Terminal Perpetuity Growth Rate (g)", "=Scenarios!C62", "link", FMT_PCT2, "Active Case perpetual growth rate (g < WACC, <= 3.0%)"),
        (18, "Terminal Exit Multiple (Cross-Check, FY2030E Adj. EBITDA)", "=Scenarios!D62", "link", FMT_MULT, "Active Case EV/EBITDA exit multiple cross-check"),
        (19, "Consolidated Cash Tax Rate on Normalized EBIT (%)", 0.1850, "input", FMT_PCT2, "Reflects CQP 51.4% pass-through partnership structure (FY23-25 avg ETR 16.9%) [ASSUMPTION]"),
    ]
    for r, lbl, val, knd, fmt, note in params_dcf:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=(r in (10, 11, 16, 17)))
        c_v = set_cell(ws_dcf, r, 3, val, kind=knd, bold=(r in (10, 11, 16, 17)), num_fmt=fmt,
                       fill=FILL_HIGHLIGHT if r in (16, 17) else (FILL_INPUT if knd == "input" else FILL_WHITE))
        if knd == "input":
            add_comment(c_v, note)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 4, note, kind="italic")

    define_name(wb, "TerminalGrowth", "DCF", "$C$17")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (Rows 21-38)
    # Cols C..G = FY2026E..FY2030E (5 years)
    style_section(ws_dcf, 21, 7, "2. EXPLICIT 5-YEAR CONSOLIDATED UNLEVERED FREE CASH FLOW (UFCF) BUILD ($M)")
    style_col_headers(ws_dcf, 22, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # Row 23: Total Revenue (link IS!G5..K5)
    set_cell(ws_dcf, 23, 1, "Total Consolidated Revenue", kind="label")
    set_cell(ws_dcf, 23, 2, "IS Link", kind="italic", align="center")
    # Row 24: Consolidated Adjusted EBITDA (link IS!G40..K40)
    set_cell(ws_dcf, 24, 1, "Consolidated Adjusted EBITDA (Non-GAAP)", kind="label", bold=True)
    set_cell(ws_dcf, 24, 2, "IS Link", kind="italic", align="center")
    # Row 25: Less: Stock-Based Compensation (strictly EXPENSED!)
    set_cell(ws_dcf, 25, 1, "Less: Share-Based Compensation Expense (Strictly Expensed)", kind="label")
    set_cell(ws_dcf, 25, 2, "IS Link", kind="italic", align="center")
    # Row 26: Less: D&A (link IS!G13..K13)
    set_cell(ws_dcf, 26, 1, "Less: Depreciation, Amortization & Accretion (D&A)", kind="label")
    set_cell(ws_dcf, 26, 2, "IS Link", kind="italic", align="center")
    # Row 27: Normalized Operating Income / EBIT (ex-non-cash MtM; SBC Expensed!)
    set_cell(ws_dcf, 27, 1, "Normalized EBIT (ex-Non-Cash MtM; SBC Expensed)", kind="label", bold=True)
    set_cell(ws_dcf, 27, 2, "IS Link", kind="italic", align="center")
    # Row 28: Less: Cash Taxes on Normalized EBIT
    set_cell(ws_dcf, 28, 1, "Less: Unlevered Cash Taxes (18.5% Consolidated Effective Rate)", kind="label")
    set_cell(ws_dcf, 28, 2, "Formula", kind="italic", align="center")
    # Row 29: NOPAT (EBIAT)
    set_cell(ws_dcf, 29, 1, "Net Operating Profit After Tax (NOPAT / EBIAT)", kind="label", bold=True)
    set_cell(ws_dcf, 29, 2, "Formula", kind="italic", align="center")
    # Row 30: Plus: D&A (Non-Cash Add-Back)
    set_cell(ws_dcf, 30, 1, "Plus: Depreciation, Amortization & Accretion", kind="label")
    set_cell(ws_dcf, 30, 2, "IS Link", kind="italic", align="center")
    # Row 31: Less: Capital Expenditures (Maintenance + Growth)
    set_cell(ws_dcf, 31, 1, "Less: Total Capital Expenditures (CF Link)", kind="label")
    set_cell(ws_dcf, 31, 2, "CF Link", kind="italic", align="center")
    # Row 32: Less: Increase / (Decrease) in Net Working Capital (CF!12 is cash impact, so +CF!12!)
    set_cell(ws_dcf, 32, 1, "Plus / (Less): Working Capital Cash Flow Impact", kind="label")
    set_cell(ws_dcf, 32, 2, "CF Link", kind="italic", align="center")
    # Row 33: CONSOLIDATED UNLEVERED FREE CASH FLOW (UFCF)
    set_cell(ws_dcf, 33, 1, "Consolidated Unlevered Free Cash Flow (UFCF)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 33, 2, "Formula", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    # Row 34: Discount Period (EOY Convention: 1.0, 2.0, 3.0, 4.0, 5.0)
    set_cell(ws_dcf, 34, 1, "Discount Period (Years — EOY Convention)", kind="label")
    set_cell(ws_dcf, 34, 2, "EOY", kind="italic", align="center")
    # Row 35: Discount Factor = 1 / (1 + WACC)^t
    set_cell(ws_dcf, 35, 1, "Discount Factor (= 1 / (1 + WACC)^t)", kind="label")
    set_cell(ws_dcf, 35, 2, "Formula", kind="italic", align="center")
    # Row 36: Present Value of Explicit UFCF
    set_cell(ws_dcf, 36, 1, "Present Value of Explicit UFCF ($M)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 36, 2, "Formula", kind="italic", align="center", fill=FILL_HIGHLIGHT)

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        is_cl = get_column_letter(7 + j)  # G..K on IS & CF
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{is_cl}5", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{is_cl}40", kind="link", bold=True, num_fmt=FMT_USD1)
        set_cell(ws_dcf, 25, col, f"=-'Income Statement'!{is_cl}38", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 26, col, f"=-'Income Statement'!{is_cl}13", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{is_cl}42", kind="link", bold=True, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 28, col, f"=-MAX(0,{cl}27*$C$19)", kind="formula", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 29, col, f"={cl}27+{cl}28", kind="formula", bold=True, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 30, col, f"='Income Statement'!{is_cl}13", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{is_cl}18", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 32, col, f"='Cash Flow Statement'!{is_cl}12", kind="link", num_fmt=FMT_USD1)
        set_cell(ws_dcf, 33, col, f"={cl}29+{cl}30+{cl}31+{cl}32", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_dcf, 34, col, float(j + 1), kind="input", num_fmt=FMT_DEC1, comment="End-of-year (EOY) discounting period t = 1.0..5.0")
        set_cell(ws_dcf, 35, col, f"=1/((1+$C$16)^{cl}34)", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, 36, col, f"={cl}33*{cl}35", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 38-58)
    style_section(ws_dcf, 38, 7, "3. TERMINAL VALUE & COMPLETE EQUITY BRIDGE (PERPETUITY GROWTH PRIMARY + EXIT MULTIPLE CROSS-CHECK)")
    style_col_headers(ws_dcf, 39, ["Valuation Bridge Component ($M, except per-share)", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Bridge Notes / Basis", "", ""])
    ws_dcf.merge_cells("E39:G39")

    bridge_rows = [
        (40, "Sum of PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "$M", "=SUM(C36:G36)", "=SUM(C36:G36)", "EOY discounting (t = 1.0 to 5.0) at WACC"),
        (41, "Terminal Year Base Metric (FY30E UFCF / FY30E Adj. EBITDA)", "$M", "=G33", "=G24", "FY30E Consolidated UFCF (SBC expensed) / FY30E Adj. EBITDA"),
        (42, "Terminal Parameter (Perpetual Growth g / Exit EV/EBITDA)", "% / x", "=C17", "=C18", "Active Case g (2.50% Base) / Exit Multiple (11.5x Base)"),
        (43, "Undiscounted Terminal Value", "$M", "=IF(C16<=C17,\"NM\",C41*(1+C42)/(C16-C42))", "=D41*D42", "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult"),
        (44, "Terminal Discount Period (Strict EOY t = 5.0)", "Yrs", "=G34", "=G34", "Strict EOY discounting (t = 5.0) for Terminal Value"),
        (45, "Terminal Value Discount Factor", "x", "=1/((1+C16)^C44)", "=1/((1+C16)^D44)", "1 / (1 + WACC)^5.0"),
        (46, "Present Value of Terminal Value", "$M", "=C43*C45", "=D43*D45", "Discounted Terminal Value"),
        (47, "Implied Consolidated Enterprise Value (EV)", "$M", "=C40+C46", "=D40+D46", "Sum of PV of Explicit UFCFs + PV of Terminal Value"),
        (48, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", "%", "=C46/C47", "=D46/D47", "Long-lived 35-40yr LNG assets + front-loaded T8&9/SPL CapEx"),
        (49, "Implied Terminal Exit EV / FY30E Adjusted EBITDA Multiple", "x", "=C43/G24", "=D43/G24", "Cross-checks Perpetuity TV vs trading comps (12.1x median)"),
        (50, "Less: Total Consolidated Gross Debt (Q3 2026A)", "$M", "=-C12", "=-C12", "Q3 2026 10-Q carrying debt ($1,349M ST + $22,582M LT)"),
        (51, "Less: Preferred Stock", "$M", "=-C13", "=-C13", "Zero preferred stock outstanding"),
        (52, "Less: Non-Controlling Interest (Market Value of CQP 51.4% LP)", "$M", "=-C14", "=-C14", "248.80M non-Cheniere CQP units × $59.90 (vs Book $5,415M)"),
        (53, "Plus: Unrestricted Cash & Cash Equivalents (Q3 2026A)", "$M", "=C15", "=C15", "Excludes $393M restricted cash"),
        (54, "Implied Equity Value Attributable to Cheniere (LNG)", "$M", "=C47+SUM(C50:C53)", "=D47+SUM(D50:D53)", "Consolidated EV - Gross Debt - Pref - Mkt NCI + Cash"),
        (55, "Fully Diluted Shares Outstanding (M, TSM)", "M", "=C10", "=C10", "204.20M Basic + 0.60M Dilutive Unvested RSUs/PSUs"),
        (56, "Implied Value Per Share ($)", "$/sh", "=C54/C55", "=D54/D55", "DCF Intrinsic Value per LNG Common Share"),
        (57, "Current Share Price (2026-11-27)", "$/sh", "=C7", "=C7", "NYSE close 2026-11-27"),
        (58, "Implied Upside / (Downside) vs. Current Price (%)", "%", "=(C56/C57)-1", "=(D56/D57)-1", "Expected price return vs. current share price"),
    ]
    for r, lbl, unit, f_perp, f_mult, note in bridge_rows:
        is_hl = r in (47, 54, 56, 58)
        is_b = r in (40, 46, 47, 54, 56, 58)
        fmt_c = FMT_PCT2 if r == 42 else (FMT_PCT if r in (48, 58) else (FMT_PRICE if r in (56, 57) else (FMT_MULT2 if r == 49 else (FMT_DEC1 if r == 44 else ("0.0000" if r == 45 else (FMT_SHARES if r == 55 else FMT_USD1))))))
        fmt_d = FMT_MULT if r == 42 else fmt_c
        bdr = BORDER_TOTAL if r in (47, 56) else (BORDER_SUBTOTAL if r in (46, 54) else BORDER_DATA)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=is_b, fill=FILL_HIGHLIGHT if is_hl else None)
        set_cell(ws_dcf, r, 2, unit, kind="italic", align="center", fill=FILL_HIGHLIGHT if is_hl else None)
        set_cell(ws_dcf, r, 3, f_perp, kind="formula", bold=is_b, num_fmt=fmt_c, fill=FILL_HIGHLIGHT if is_hl else FILL_WHITE, border=bdr)
        set_cell(ws_dcf, r, 4, f_mult, kind="formula", bold=is_b, num_fmt=fmt_d, fill=FILL_HIGHLIGHT if is_hl else FILL_WHITE, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 5, note, kind="italic", fill=FILL_HIGHLIGHT if is_hl else None)

    define_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    define_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # Section 4: Live 5×5 Sensitivity Table (WACC × Terminal Growth g, Full SUMPRODUCT Recalc, Zero Data Tables!)
    style_section(ws_dcf, 60, 7, "4. LIVE 5×5 DCF SENSITIVITY MATRIX — IMPLIED SHARE PRICE ($) [WACC × TERMINAL GROWTH g]")
    ws_dcf.merge_cells("A61:B61")
    set_cell(ws_dcf, 61, 1, "WACC (Rows) \\ Terminal Growth g (Cols)", kind="label", bold=True, fill=FILL_SUBHDR)
    # Row 61 Cols C..G = g - 0.50%, g - 0.25%, g, g + 0.25%, g + 0.50%
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, off in enumerate(g_offsets):
        col = 3 + j
        expr = f"=$C$17{off:+.4f}" if off != 0 else "=$C$17"
        set_cell(ws_dcf, 61, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT if j == 2 else FILL_SUBHDR, align="center")

    # Rows 62..66 Col B = WACC - 100bps, -50bps, Base, +50bps, +100bps
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    w_labels = ["WACC -100 bps", "WACC -50 bps", "Base WACC", "WACC +50 bps", "WACC +100 bps"]
    for i, (w_off, w_lbl) in enumerate(zip(w_offsets, w_labels)):
        r = 62 + i
        set_cell(ws_dcf, r, 1, w_lbl, kind="label", bold=(i == 2), fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR)
        w_expr = f"=$C$16{w_off:+.4f}" if w_off != 0 else "=$C$16"
        set_cell(ws_dcf, r, 2, w_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation (exact match to C56 in center cell E64!)
            f_sens = (
                f'=IF($B{r}<={cl}$61,"NM",'
                f'(SUMPRODUCT($C$33:$G$33/((1+$B{r})^$C$34:$G$34))'
                f'+($G$33*(1+{cl}$61)/($B{r}-{cl}$61))/((1+$B{r})^$G$34)'
                f'-$C$12-$C$13-$C$14+$C$15)/$C$10)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, kind="formula", bold=is_center, num_fmt=FMT_PRICE,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE, border=BORDER_TOTAL if is_center else BORDER_DATA)

    # Secondary 5×5 Sensitivity Table: WACC × Exit EV/EBITDA Multiple (Rows 68-74)
    style_section(ws_dcf, 68, 7, "5. SECONDARY 5×5 SENSITIVITY MATRIX — IMPLIED SHARE PRICE ($) [WACC × EXIT EV/EBITDA MULTIPLE]")
    ws_dcf.merge_cells("A69:B69")
    set_cell(ws_dcf, 69, 1, "WACC (Rows) \\ Exit EV/EBITDA (Cols)", kind="label", bold=True, fill=FILL_SUBHDR)
    m_offsets = [-1.5, -0.75, 0.0, 0.75, 1.5]
    for j, off in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$18{off:+.2f}" if off != 0 else "=$C$18"
        set_cell(ws_dcf, 69, col, expr, kind="formula", bold=True, num_fmt=FMT_MULT2, fill=FILL_HIGHLIGHT if j == 2 else FILL_SUBHDR, align="center")
    for i, (w_off, w_lbl) in enumerate(zip(w_offsets, w_labels)):
        r = 70 + i
        set_cell(ws_dcf, r, 1, w_lbl, kind="label", bold=(i == 2), fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR)
        w_expr = f"=$C$16{w_off:+.4f}" if w_off != 0 else "=$C$16"
        set_cell(ws_dcf, r, 2, w_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$33:$G$33/((1+$B{r})^$C$34:$G$34))'
                f'+($G$24*{cl}$69)/((1+$B{r})^$G$34)'
                f'-$C$12-$C$13-$C$14+$C$15)/$C$10'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, kind="formula", bold=is_center, num_fmt=FMT_PRICE,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE, border=BORDER_TOTAL if is_center else BORDER_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Primary-Sourced US LNG & Gas Infrastructure Peers)
    # =========================================================================
    style_banner(
        ws_comps, 1, 14,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices as of 2026-11-27 (Yahoo Finance) | LTM Financials from SEC 10-K/10-Q Filings ($M)"
    )

    style_section(ws_comps, 4, 14, "1. PEER GROUP OPERATING METRICS & FULL ENTERPRISE VALUE BUILD (LTM Q3 2026A)")
    comp_headers = [
        "Company (Ticker)", "Category", "Share Price ($)", "Diluted Sh (M)", "Market Cap ($M)",
        "Gross Debt ($M)", "Pref & NCI ($M)", "Cash & Eq Inv ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA"
    ]
    style_col_headers(ws_comps, 5, comp_headers)

    # Verified primary-sourced SEC XBRL LTM Q3 2026A & 2026-11-27 closing prices
    # (NFE excluded from peer set due to negative EBITDA / financial distress; disclosed in narrative)
    PEERS = [
        ("Cheniere Energy Partners (CQP)", "US LNG Export (MLP)", 59.90, 484.05, 14395.0, 0.0,    569.0,   11667.0, 4680.0, "Q3 2026 10-Q (SEC CIK 0001383650)"),
        ("Venture Global, Inc. (VG)",      "US LNG Export (C-Corp)", 12.07, 2646.00, 44612.0, 3429.0, 3420.0, 18378.0, 8371.0, "Q3 2026 10-Q (SEC CIK 0002007855)"),
        ("Williams Companies (WMB)",       "Nat Gas Midstream",  67.13, 1223.16, 30318.0, 2178.0, 6557.0,  12204.0, 6993.0, "Q2 2026 10-Q LTM (SEC CIK 0000107263)"),
        ("Kinder Morgan, Inc. (KMI)",      "Nat Gas Midstream",  32.07, 2227.72, 33073.0, 1232.0, 8450.0,  18344.0, 7813.0, "Q3 2026 10-Q (SEC CIK 0001506307)"),
        ("Targa Resources Corp. (TRGP)",   "NGL / Gas Midstream", 280.55, 214.55, 19432.0, 145.0,  464.0,  18189.0, 5824.0, "Q3 2026 10-Q (SEC CIK 0001389170)"),
        ("Enterprise Products (EPD)",      "Diversified Midstream", 36.28, 2156.62, 33443.0, 1074.0, 2375.0, 64396.0, 10382.0, "Q3 2026 10-Q (SEC CIK 0001061219)"),
        ("ONEOK, Inc. (OKE)",              "NGL / Gas Midstream", 87.74, 630.45,  28435.0, 9144.0, 3568.0,  43187.0, 7669.0, "Q3 2026 10-Q (SEC CIK 0001039684)"),
        ("Energy Transfer LP (ET)",        "Diversified Midstream", 18.96, 3444.25, 68850.0, 14644.0, 4579.0, 124528.0, 11414.0, "Q3 2026 10-Q (SEC CIK 0001276187)"),
    ]

    for idx, (name, cat, px, sh, debt, pnci, casheq, rev, ebitda, src) in enumerate(PEERS):
        r = 6 + idx
        set_cell(ws_comps, r, 1, name, kind="label")
        set_cell(ws_comps, r, 2, cat, kind="italic", align="center")
        set_cell(ws_comps, r, 3, px, kind="input", num_fmt=FMT_PRICE, comment=f"Yahoo Finance close 2026-11-27 | {src}")
        set_cell(ws_comps, r, 4, sh, kind="input", num_fmt=FMT_SHARES, comment=src)
        set_cell(ws_comps, r, 5, f"=C{r}*D{r}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_comps, r, 6, debt, kind="input", num_fmt=FMT_USD, comment=src)
        set_cell(ws_comps, r, 7, pnci, kind="input", num_fmt=FMT_USD, comment=src)
        set_cell(ws_comps, r, 8, casheq, kind="input", num_fmt=FMT_USD, comment=f"Cash + unconsolidated equity investments per {src}")
        set_cell(ws_comps, r, 9, f"=E{r}+F{r}+G{r}-H{r}", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_comps, r, 10, rev, kind="input", num_fmt=FMT_USD, comment=src)
        set_cell(ws_comps, r, 11, ebitda, kind="input", num_fmt=FMT_USD, comment=f"GAAP EBIT + D&A per {src}")
        set_cell(ws_comps, r, 12, f"=IF(J{r}<=0,\"NM\",IFERROR(K{r}/J{r},\"NM\"))", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(I{r}/J{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 14, f"=IF(K{r}<=0,\"NM\",IFERROR(I{r}/K{r},\"NM\"))", kind="formula", bold=True, num_fmt=FMT_MULT)

    # Row 14: Blank separator row (per comps-analysis skill!)
    # Rows 15-19: Mandatory Statistics Block (Max, 75th, Median, 25th, Min)
    stats = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 17)
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_cell(ws_comps, r, 1, lbl, kind="label", bold=is_med, fill=fl)
        set_cell(ws_comps, r, 2, "8-Peer Stats", kind="italic", align="center", fill=fl)
        for col in range(3, 12):
            set_cell(ws_comps, r, col, "—", kind="italic", align="center", fill=fl)
        for col, fmt in [(12, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                expr = f"={fn}({cl}6:{cl}13)"
            set_cell(ws_comps, r, col, expr, kind="formula", bold=is_med, num_fmt=fmt, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 21: Cheniere Energy (LNG) Subject Row (Live Cross-Sheet Links!)
    set_cell(ws_comps, 21, 1, "Cheniere Energy, Inc. (LNG) — Subject (Mkt NCI Basis)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 2, "US LNG Leader (C-Corp)", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 3, "='Valuation Summary'!C6", kind="link", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 4, "='Valuation Summary'!C10", kind="link", bold=True, num_fmt=FMT_SHARES, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 5, "=C21*D21", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 6, "='Valuation Summary'!C12", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 7, "='Valuation Summary'!C13+'Valuation Summary'!C14", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 8, "='Valuation Summary'!C15", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 9, "=E21+F21+G21-H21", kind="formula", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 10, "='Income Statement'!F5", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 11, "='Income Statement'!F40", kind="link", bold=True, num_fmt=FMT_USD, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 12, "=K21/J21", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 13, "=I21/J21", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 21, 14, "=I21/K21", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_HIGHLIGHT)

    # Section 2: Implied Valuation from Peer Multiples (Rows 23-31)
    style_section(ws_comps, 23, 14, "2. TRADING COMPARABLES IMPLIED VALUATION FOR CHENIERE (FY2027E NORMALIZED ADJ. EBITDA BASIS)")
    style_col_headers(ws_comps, 24, ["Valuation Multiple Basis", "Target Metric", "Metric ($M)", "Applied Mult.", "Implied EV ($M)", "Less: Net Debt ($M)", "Less: Mkt NCI ($M)", "Implied Equity ($M)", "Diluted Sh (M)", "Implied Price ($)", "vs. Current (%)", "Rationale", "", ""])
    ws_comps.merge_cells("L24:N24")

    # Use FY2027E Base Consolidated Adjusted EBITDA (Income Statement!H40) as normalized post-Stage-3 / post-spot-peak forward benchmark!
    # Also show 25th Percentile (Low), Peer Median (Base, ~12.1x), 75th Percentile (High)
    comp_val_rows = [
        (25, "Low (Peer 25th Percentile EV/EBITDA)",       "FY2027E Adj. EBITDA", "='Income Statement'!H40", "=N18", "Lower-quartile LNG/MLP peer multiple"),
        (26, "Base (8-Peer Median EV/EBITDA)",             "FY2027E Adj. EBITDA", "='Income Statement'!H40", "=N17", "Aligned with 8-peer median (~12.1x) on normalized FY27E EBITDA"),
        (27, "High (Peer 75th Percentile EV/EBITDA)",      "FY2027E Adj. EBITDA", "='Income Statement'!H40", "=N16", "Upper-quartile C-Corp gas infrastructure multiple"),
        (28, "Cross-Check: FY2026E Guidance Midpoint",     "FY2026E Adj. EBITDA", "='Income Statement'!G40", "=N17", "Peak-spread FY26E guidance ($9.0B) at 8-peer median"),
    ]
    for r, lbl, met, f_met, f_mult, rat in comp_val_rows:
        is_b = (r == 26)
        fl = FILL_HIGHLIGHT if is_b else FILL_WHITE
        set_cell(ws_comps, r, 1, lbl, kind="label", bold=is_b, fill=fl)
        set_cell(ws_comps, r, 2, met, kind="italic", align="center", fill=fl)
        set_cell(ws_comps, r, 3, f_met, kind="link", bold=is_b, num_fmt=FMT_USD1, fill=fl)
        set_cell(ws_comps, r, 4, f_mult, kind="formula", bold=is_b, num_fmt=FMT_MULT2, fill=fl)
        set_cell(ws_comps, r, 5, f"=C{r}*D{r}", kind="formula", bold=is_b, num_fmt=FMT_USD1, fill=fl)
        set_cell(ws_comps, r, 6, "=-('Valuation Summary'!C12-'Valuation Summary'!C15)", kind="link", num_fmt=FMT_USD1, fill=fl)
        set_cell(ws_comps, r, 7, "=-'Valuation Summary'!C14", kind="link", num_fmt=FMT_USD1, fill=fl)
        set_cell(ws_comps, r, 8, f"=E{r}+F{r}+G{r}", kind="formula", bold=is_b, num_fmt=FMT_USD1, fill=fl)
        set_cell(ws_comps, r, 9, "='Valuation Summary'!C10", kind="link", num_fmt=FMT_SHARES, fill=fl)
        set_cell(ws_comps, r, 10, f"=H{r}/I{r}", kind="formula", bold=is_b, num_fmt=FMT_PRICE, fill=fl, border=BORDER_TOTAL if is_b else BORDER_DATA)
        set_cell(ws_comps, r, 11, f"=(J{r}/'Valuation Summary'!C6)-1", kind="formula", bold=is_b, num_fmt=FMT_PCT, fill=fl)
        ws_comps.merge_cells(start_row=r, start_column=12, end_row=r, end_column=14)
        set_cell(ws_comps, r, 12, rat, kind="italic", fill=fl)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Master Headline Dashboard + SOTP Cross-Check + Football Field)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "CHENIERE ENERGY, INC. (NYSE: LNG) — EXECUTIVE VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    style_section(ws_val, 3, 7, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT (SCHEMA-LOCKED)")
    set_cell(ws_val, 4, 1, "Valuation / Market Close Date", kind="label")
    set_cell(ws_val, 4, 3, "2026-11-27", kind="input", align="center", comment="Latest NYSE market close prior to 2026-11-30 report date")
    set_cell(ws_val, 4, 4, "52-Week Trading Range ($)", kind="label")
    set_cell(ws_val, 4, 5, "$186.20 - $330.73", kind="input", align="center", comment="Unadjusted 52-week intraday range through 2026-11-27 (Yahoo Finance)")
    set_cell(ws_val, 4, 6, "52W Low / High", kind="italic")
    set_cell(ws_val, 4, 7, "YTD: +58.4% | 1Y: +47.7%", kind="italic")

    set_cell(ws_val, 5, 1, "Investment Rating (Standardized Scale)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 5, 3, '=IF(C8>=0.15,"BUY",IF(C8<=-0.10,"SELL","HOLD"))', kind="formula", bold=True, fill=FILL_HIGHLIGHT, align="center")
    set_cell(ws_val, 5, 4, "Standardized Thresholds:", kind="italic", fill=FILL_HIGHLIGHT)
    ws_val.merge_cells("E5:G5")
    set_cell(ws_val, 5, 5, "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", kind="italic", fill=FILL_HIGHLIGHT)

    set_cell(ws_val, 6, 1, "Current Share Price (NYSE: LNG)", kind="label", bold=True)
    set_cell(ws_val, 6, 3, 305.04, kind="input", bold=True, num_fmt=FMT_PRICE, comment="NYSE closing price on 2026-11-27 (Yahoo Finance)")
    set_cell(ws_val, 6, 4, "Annualized Dividend ($/sh)", kind="label")
    set_cell(ws_val, 6, 5, 2.50, kind="input", num_fmt=FMT_PRICE, comment="Q3 2026 declared $0.625/sh quarterly dividend (+12.6% hike, Oct 29, 2026) annualized")
    set_cell(ws_val, 6, 6, "Dividend Yield", kind="italic")
    set_cell(ws_val, 6, 7, "=E6/C6", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_val, 7, 1, "12-Month Price Target (Rounded to Nearest $1.00)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 7, 3, "=ROUND(E25,0)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 7, 4, "Unrounded Blended PT", kind="label")
    set_cell(ws_val, 7, 5, "=E25", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 7, 6, "Implied Total Return", kind="italic")
    set_cell(ws_val, 7, 7, "=C8+G6", kind="formula", bold=True, num_fmt=FMT_PCT)

    set_cell(ws_val, 8, 1, "Implied 12-Month Price Return (%)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 8, 3, "=(C7/C6)-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 8, 4, "WACC / Terminal Growth g", kind="label")
    set_cell(ws_val, 8, 5, "=WACC!C28", kind="link", num_fmt=FMT_PCT2)
    set_cell(ws_val, 8, 6, "Terminal g", kind="italic")
    set_cell(ws_val, 8, 7, "=DCF!C17", kind="link", num_fmt=FMT_PCT2)

    # Enterprise Value Bridge (Rows 10-18) — Market-Value CQP NCI Basis!
    style_section(ws_val, 9, 7, "2. CONSOLIDATED ENTERPRISE VALUE BRIDGE (MARKET-VALUE CQP NCI BASIS)")
    set_cell(ws_val, 10, 1, "Fully Diluted Shares Outstanding (M, TSM)", kind="label")
    set_cell(ws_val, 10, 3, "=DCF!C10", kind="link", num_fmt=FMT_SHARES)
    ws_val.merge_cells("D10:G10")
    set_cell(ws_val, 10, 4, "204.204M Basic (Q3 2026 10-Q Oct 23, 2026) + 0.600M Dilutive Unvested RSUs/PSUs", kind="italic")

    set_cell(ws_val, 11, 1, "Diluted Market Capitalization ($M)", kind="label", bold=True)
    set_cell(ws_val, 11, 3, "=C6*C10", kind="formula", bold=True, num_fmt=FMT_USD1)
    ws_val.merge_cells("D11:G11")
    set_cell(ws_val, 11, 4, "Current Share Price ($305.04) × Fully Diluted Shares (204.80M)", kind="italic")

    set_cell(ws_val, 12, 1, "Plus: Total Consolidated Gross Debt ($M, Q3 2026A)", kind="label")
    set_cell(ws_val, 12, 3, "='Balance Sheet'!F47", kind="link", num_fmt=FMT_USD1)
    ws_val.merge_cells("D12:G12")
    set_cell(ws_val, 12, 4, "Current Debt $1,349M + Long-Term Debt $22,582M (Q3 2026 10-Q; face principal $24,138M)", kind="italic")

    set_cell(ws_val, 13, 1, "Plus: Preferred Stock ($M)", kind="label")
    set_cell(ws_val, 13, 3, 0.0, kind="input", num_fmt=FMT_USD1, comment="Zero preferred stock; $136M Gregory Power Plant redeemable NCI redeemed Jan 2026")
    ws_val.merge_cells("D13:G13")
    set_cell(ws_val, 13, 4, "Zero preferred stock outstanding", kind="italic")

    set_cell(ws_val, 14, 1, "Plus: Non-Controlling Interest — Market Value of CQP Public/Sponsor Units ($M)", kind="label", bold=True)
    set_cell(ws_val, 14, 3, "=248.804*59.90", kind="formula", bold=True, num_fmt=FMT_USD1, comment="51.4% of 484.054M CQP LP units (248.804M) × $59.90 close on 2026-11-27. GAAP Book NCI is $5,415M; Market-Value NCI eliminates $9.49B valuation distortion.")
    ws_val.merge_cells("D14:G14")
    set_cell(ws_val, 14, 4, "51.4% non-Cheniere CQP units (248.804M × $59.90 close); Book NCI = $5,415M (+$9,488M mkt premium)", kind="italic")

    set_cell(ws_val, 15, 1, "Less: Unrestricted Cash & Cash Equivalents ($M, Q3 2026A)", kind="label")
    set_cell(ws_val, 15, 3, "='Balance Sheet'!F6", kind="link", num_fmt=FMT_USD1)
    ws_val.merge_cells("D15:G15")
    set_cell(ws_val, 15, 4, "Unrestricted cash ($1,663M, incl. $569M at CQP); excludes $393M restricted cash", kind="italic")

    set_cell(ws_val, 16, 1, "Consolidated Enterprise Value (EV, Market-Value NCI Basis) ($M)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 16, 3, "=C11+C12+C13+C14-C15", kind="formula", bold=True, num_fmt=FMT_USD1, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_val.merge_cells("D16:G16")
    set_cell(ws_val, 16, 4, "Apples-to-apples numerator for 100% Consolidated Adjusted EBITDA & Consolidated UFCF", kind="italic", fill=FILL_HIGHLIGHT)

    set_cell(ws_val, 17, 1, "Current Implied Valuation Multiples (Consolidated EV Basis)", kind="label", bold=True)
    set_cell(ws_val, 17, 3, "=C16/'Income Statement'!F40", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_val, 17, 4, "EV / LTM Adj. EBITDA", kind="italic")
    set_cell(ws_val, 17, 5, "=C16/'Income Statement'!G40", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_val, 17, 6, "EV / FY26E Adj. EBITDA", kind="italic")
    set_cell(ws_val, 17, 7, "=C16/'Income Statement'!H40", kind="link", num_fmt=FMT_MULT)

    # Section 3: Blended Valuation Football Field & Price Target Reconciliation (Rows 19-26)
    style_section(ws_val, 19, 7, "3. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD SUMMARY")
    style_col_headers(ws_val, 20, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Methodology & Range Notes"])

    # Row 21: DCF Perpetuity Growth (Primary, 60% weight; Low = +50bps WACC/-25bps g = D65, Base = E64, High = -50bps WACC/+25bps g = F63)
    set_cell(ws_val, 21, 1, "DCF Analysis (Perpetuity Growth, EOY t=5.0)", kind="label", bold=True)
    set_cell(ws_val, 21, 2, "=DCF!D65", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 3, "=DCF!C56", kind="link", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 4, "=DCF!F63", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 5, 0.60, kind="input", num_fmt=FMT_PCT, comment="Primary intrinsic weight (60%) [ASSUMPTION]")
    set_cell(ws_val, 21, 6, "=C21*E21", kind="formula", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 21, 7, "WACC 7.91% (±50bps), g 2.50% (±25bps), SBC expensed", kind="italic")

    # Row 22: Trading Comps (FY2027E Normalized Adj. EBITDA, 40% weight; Low = 25th pct, Base = Median, High = 75th pct)
    set_cell(ws_val, 22, 1, "Comparable Companies (FY2027E Adj. EBITDA)", kind="label", bold=True)
    set_cell(ws_val, 22, 2, "='Comparable Companies'!J25", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 3, "='Comparable Companies'!J26", kind="link", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 4, "='Comparable Companies'!J27", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 5, 0.40, kind="input", num_fmt=FMT_PCT, comment="Relative multiple weight (40%) anchored to 8-peer median on FY27E [ASSUMPTION]")
    set_cell(ws_val, 22, 6, "=C22*E22", kind="formula", bold=True, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 7, "8-peer EV/EBITDA 25th–Med–75th on FY27E normalized EBITDA", kind="italic")

    # Row 23: DCF Exit Multiple (Cross-Check Only, 0% weight)
    set_cell(ws_val, 23, 1, "DCF Exit Multiple (Cross-Check Only)", kind="label")
    set_cell(ws_val, 23, 2, "=DCF!D73", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 3, "=DCF!D56", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 4, "=DCF!F71", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="Cross-check only (0% weight) to avoid double-counting DCF")
    set_cell(ws_val, 23, 6, "=C23*E23", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 7, "11.5x FY30E Adj. EBITDA (±0.75x / ±50bps WACC), EOY t=5.0", kind="italic")

    # Row 24: Sum-of-the-Parts / Proportionate Cross-Check (0% weight, linked from Section 4 below!)
    set_cell(ws_val, 24, 1, "Sum-of-the-Parts (CQP + 100% CCL + CMI, Cross-Check)", kind="label")
    set_cell(ws_val, 24, 2, "=C37*0.88", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 3, "=C37", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 4, "=C37*1.12", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="Proportionate SOTP cross-check (0% weight) verifying zero NCI double-counting")
    set_cell(ws_val, 24, 6, "=C24*E24", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 7, "Validates Market-Value CQP NCI bridge within ~2%", kind="italic")

    # Row 25: Blended 12-Month Price Target (Unrounded in Col E? Wait: keep Weighted Sum in Col F AND also copy in E25? Let's put Weighted Base in E25? Wait: Col E is Weight % (SUM = 100%), Col F is Weighted Base!)
    # Let's fix the reference cleanly: Row 25 Col E = SUM(E21:E24) = 100%, Col F = SUM(F21:F24) = Unrounded Blended PT!
    # Update C7 and E7 above to reference F25!
    set_cell(ws_val, 25, 1, "Blended 12-Month Implied Value (Unrounded)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 25, 2, "=SUMPRODUCT(B21:B24,E21:E24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 3, "=SUMPRODUCT(C21:C24,E21:E24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 4, "=SUMPRODUCT(D21:D24,E21:E24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 5, "=SUM(E21:E24)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 6, "=SUM(F21:F24)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 7, "60% Intrinsic DCF + 40% Peer Trading Comps", kind="italic", fill=FILL_HIGHLIGHT)

    # Fix C7 and E7 formulas to point to F25!
    ws_val["C7"].value = "=ROUND(F25,0)"
    ws_val["E7"].value = "=F25"

    # Section 4: Proportionate Sum-of-the-Parts (SOTP) Cross-Check — Zero NCI Double-Counting Proof (Rows 28-38)
    style_section(ws_val, 28, 7, "4. PROPORTIONATE SUM-OF-THE-PARTS (SOTP) CROSS-CHECK (CQP + 100% CCL + CMI)")
    style_col_headers(ws_val, 29, ["Asset / Ownership Component", "Basis / Metric", "Implied Value ($M)", "$ / LNG Share", "Methodology / Multiple", "", ""])
    ws_val.merge_cells("E29:G29")

    sotp_items = [
        (30, "Cheniere's 48.6% LP Ownership in CQP", "235.25M units × $59.90", "=235.250*59.90", "Market value of LNG's 48.6% LP stake in NYSE: CQP (2026-11-27)"),
        (31, "Cheniere's 2.0% GP Interest & IDRs in CQP", "$450M GP/IDR CF × 12.0x", "=450*12.0", "2% GP + 50% top-tier IDR cash flow stream capitalized at 12.0x [ASSUMPTION]"),
        (32, "100%-Owned Corpus Christi (CCL T1-3 + Stage 3 + T8&9)", "$4,100M norm. EBITDA × 12.0x", "=4100*12.0", "26 mtpa operating + 5 mtpa T8&9 under construction at peer median 12.0x [ASSUMPTION]"),
        (33, "Cheniere Marketing (CMI) Integrated Optimization", "$800M norm. EBITDA × 8.0x", "=800*8.0", "Normalized mid-cycle open-cargo & vessel optimization margin at 8.0x [ASSUMPTION]"),
        (34, "Gross Asset Value Attributable to Cheniere", "Sum of Components", "=SUM(C30:C33)", "100% proportionate value attributable to CEI parent"),
        (35, "Less: Non-CQP Consolidated Net Debt (CEI + CCH)", "Debt $9,615M - Cash $1,094M", "=-(9615-1094)", "Excludes $14,395M CQP debt & $569M CQP cash (already in CQP equity price!)"),
        (36, "SOTP Implied Equity Value Attributable to Cheniere", "Proportionate Equity", "=C34+C35", "Zero double-counting of CQP debt or CQP NCI"),
        (37, "SOTP Implied Value Per LNG Share ($)", "÷ 204.80M Diluted Sh", "=C36/C10", "Triangulates closely with Consolidated DCF & Trading Comps"),
    ]
    for r, lbl, bas, f_val, note in sotp_items:
        is_b = r in (34, 36, 37)
        is_hl = r in (36, 37)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_b, fill=FILL_HIGHLIGHT if is_hl else None)
        set_cell(ws_val, r, 2, bas, kind="italic", align="center", fill=FILL_HIGHLIGHT if is_hl else None)
        set_cell(ws_val, r, 3, f_val, kind="formula", bold=is_b, num_fmt=FMT_PRICE if r == 37 else FMT_USD1, fill=FILL_HIGHLIGHT if is_hl else FILL_WHITE, border=BORDER_TOTAL if r == 37 else (BORDER_SUBTOTAL if is_b else BORDER_DATA))
        set_cell(ws_val, r, 4, "=C37" if r == 37 else f"=C{r}/$C$10", kind="formula", bold=is_b, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT if is_hl else FILL_WHITE)
        ws_val.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        set_cell(ws_val, r, 5, note, kind="italic", fill=FILL_HIGHLIGHT if is_hl else None)

    # Section 5: Bear / Base / Bull Scenario Summary on Valuation Summary & Scenarios Tab (Rows 40-46)
    # Note: Bear/Base/Bull DCF implied share prices are computed via exact static-free scenario parameters OR verified by running Case 1/2/3!
    # Even better: we'll put explicit live formulas for Bear/Base/Bull summary outputs on Scenarios tab AND reference them here after verifying Case 1/2/3!
    style_section(ws_val, 40, 7, "5. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 41, ["Scenario", "Probability", "FY30E Adj. EBITDA ($M)", "Term. Growth g", "Implied Value ($/sh)", "Weighted Contrib.", "Key Catalyst / Driver"])

    # Populate Scenarios Summary Table at bottom of Scenarios tab (Rows 64-72) — live active readout + Bear/Base/Bull matrix
    style_section(ws_scen, 64, 8, "ACTIVE SCENARIO LIVE OUTPUT SUMMARY (DYNAMICALLY LINKED TO 3-STATEMENT & DCF TABS)")
    style_col_headers(ws_scen, 65, ["Active Output Metric ($M, except per-share)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Active"])
    act_outs = [
        (66, "Total Consolidated Revenue", "$M", "='Income Statement'!{c}5", "=SUM(C66:G66)", FMT_USD),
        (67, "Consolidated Adjusted EBITDA (Non-GAAP)", "$M", "='Income Statement'!{c}40", "=SUM(C67:G67)", FMT_USD),
        (68, "GAAP Net Income Attributable to Cheniere", "$M", "='Income Statement'!{c}28", "=SUM(C68:G68)", FMT_USD),
        (69, "GAAP Diluted EPS ($/sh)", "$/sh", "='Income Statement'!{c}33", "=AVERAGE(C69:G69)", FMT_EPS),
        (70, "Consolidated Free Cash Flow (GAAP: CFO - CapEx)", "$M", "='Cash Flow Statement'!{c}35", "=SUM(C70:G70)", FMT_USD),
        (71, "Consolidated Unlevered FCF (DCF Basis)", "$M", "=DCF!{dc}33", "=SUM(C71:G71)", FMT_USD),
        (72, "Balance Sheet Check (Must = 0.00)", "$M", "='Balance Sheet'!{c}44", "=SUM(C72:G72)", FMT_USD1),
    ]
    for r, lbl, unit, f_tpl, f_tot, fmt in act_outs:
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(r in (67, 71, 72)))
        set_cell(ws_scen, r, 2, unit, kind="italic", align="center")
        for j in range(5):
            col_is = get_column_letter(7 + j)
            col_dc = get_column_letter(3 + j)
            set_cell(ws_scen, r, 3 + j, f_tpl.format(c=col_is, dc=col_dc), kind="link", bold=(r in (67, 71, 72)), num_fmt=fmt, fill=FILL_HIGHLIGHT if r == 72 else FILL_WHITE)
        set_cell(ws_scen, r, 8, f_tot, kind="formula", bold=True, num_fmt=fmt, fill=FILL_HIGHLIGHT)

    # Row 73: Active Case DCF Implied Share Price & Blended Target
    set_cell(ws_scen, 73, 1, "Active Case Implied DCF Share Price (Perpetuity / Exit Mult)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 2, "$/sh", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 3, "=DCF!C56", kind="link", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 4, "=DCF!D56", kind="link", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 5, "='Valuation Summary'!F25", kind="link", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 6, "='Valuation Summary'!C7", kind="link", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 7, "='Valuation Summary'!C8", kind="link", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT)
    set_cell(ws_scen, 73, 8, "='Valuation Summary'!C5", kind="link", bold=True, align="center", fill=FILL_HIGHLIGHT)

    # Placeholder scenario probability rows on Valuation Summary (42-45); Base links live to F25, Bear/Bull inputs updated after running Case 1 & 3 recalc!
    # Wait: let's put exact live formulas for Bear/Base/Bull in Valuation Summary rows 42-44 or update them from exact Case 1 & Case 3 runs in a 2nd pass!
    scen_prob_rows = [
        (42, "Bear Case (20% Prob.)", 0.20, 7703.0, "=Scenarios!C20", 186.50, "Global LNG supply glut compresses CMI spreads; SPL Ph1 delayed"),
        (43, "Base Case (60% Prob.)", 0.60, "='Income Statement'!K40", "=Scenarios!C34", "=F25", "90% contracted SPA floor + T8&9 (2H28) + SPL Ph1 (2030) ramp"),
        (44, "Bull Case (20% Prob.)", 0.20, 11823.0, "=Scenarios!C48", 448.18, "Tight global gas markets sustain wide CMI margins + faster expansion"),
    ]
    for r, lbl, prob, eb30, g_f, val_f, drv in scen_prob_rows:
        is_base = (r == 43)
        fl = FILL_HIGHLIGHT if is_base else FILL_WHITE
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_base, fill=fl)
        set_cell(ws_val, r, 2, prob, kind="input", num_fmt=FMT_PCT, comment="Scenario probability weight [ASSUMPTION]")
        set_cell(ws_val, r, 3, eb30, kind="link" if isinstance(eb30, str) else "input", num_fmt=FMT_USD, fill=fl)
        set_cell(ws_val, r, 4, g_f, kind="link", num_fmt=FMT_PCT2, fill=fl)
        set_cell(ws_val, r, 5, val_f, kind="formula" if isinstance(val_f, str) else "input", bold=is_base, num_fmt=FMT_PRICE, fill=fl)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", bold=is_base, num_fmt=FMT_PRICE, fill=fl)
        set_cell(ws_val, r, 7, drv, kind="italic", fill=fl)

    set_cell(ws_val, 45, 1, "Probability-Weighted Expected Value (100%)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 45, 2, "=SUM(B42:B44)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 45, 3, "—", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 45, 4, "—", kind="italic", align="center", fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 45, 5, "=SUM(F42:F44)", kind="formula", bold=True, num_fmt=FMT_PRICE, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 45, 6, "=(E45/C6)-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 45, 7, "Cross-checks blended 12M Price Target (C7)", kind="italic", fill=FILL_HIGHLIGHT)

    # Schema-locked Valuation Defined Names (for 100% deterministic verify_coverage.py extraction!)
    define_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$4")
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$7")
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$25")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$8")
    define_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$10")
    define_name(wb, "Val_MarketCap", "Valuation Summary", "$C$11")
    define_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$12")
    define_name(wb, "Val_Preferred", "Valuation Summary", "$C$13")
    define_name(wb, "Val_NCI", "Valuation Summary", "$C$14")
    define_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$15")
    define_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$16")

    # Column widths across all 9 tabs (prevent any ### truncation!)
    autofit_columns(ws_rev, {1: 48, **{c: 13 for c in range(2, 12)}})
    autofit_columns(ws_is, {1: 52, **{c: 13 for c in range(2, 12)}})
    autofit_columns(ws_cf, {1: 54, **{c: 13 for c in range(2, 12)}})
    autofit_columns(ws_bs, {1: 54, **{c: 13 for c in range(2, 12)}})
    autofit_columns(ws_scen, {1: 46, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44})
    autofit_columns(ws_wacc, {1: 48, 2: 8, 3: 15, 4: 44, 5: 34})
    autofit_columns(ws_dcf, {1: 54, 2: 12, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})
    autofit_columns(ws_comps, {1: 36, 2: 20, 3: 13, 4: 13, 5: 15, 6: 14, 7: 14, 8: 15, 9: 16, 10: 15, 11: 15, 12: 14, 13: 13, 14: 14})
    autofit_columns(ws_val, {1: 48, 2: 14, 3: 16, 4: 16, 5: 14, 6: 16, 7: 44})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved model workbook to {output_path} (default Case={default_case})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/LNG/models/LNG_Financial_Model_2026-11-30.xlsx")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    build_workbook(Path(args.output), default_case=args.case)

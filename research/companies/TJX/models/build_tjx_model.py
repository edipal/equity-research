#!/usr/bin/env python3
"""
Programmatic builder for The TJX Companies, Inc. (NYSE: TJX) Integrated Financial & Valuation Model.
Produces research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx.

Usage:
  python3 build_tjx_model.py --phase task2   # Builds 5 core 3-statement + Scenarios tabs
  python3 build_tjx_model.py --phase full    # Builds all 9 tabs (adds WACC, DCF, Comps, Valuation Summary)

Standards:
  - Live Excel formulas ONLY (no pre-computed outputs)
  - Blue (#0000FF) inputs with cell comments, Black (#000000) formulas, Green (#008000) cross-sheet links
  - Gross-capitalization WACC (E + D + P, ex-ASC 842 operating leases)
  - Mid-year UFCF (t - 0.5) & Perpetuity TV (N - 0.5); Strict end-of-year Exit Multiple TV (N)
  - Live SUMPRODUCT 5x5 sensitivity tables (NO Excel What-If Data Tables)
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName


# Institutional styling palette (per .agents/rules/financial-modeling.md)
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
F_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_WARN = Font(name=FONT_FAMILY, size=9, bold=True, color="9C0006")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_LIGHT_GREEN = PatternFill("solid", fgColor="E2EFDA")
FILL_BANNER_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

B_DATA = Border(bottom=THIN_GREY)
B_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
B_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
B_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")

# Number formats
FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_LEFT
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY


def style_section(ws, row, max_col, title):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 19
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY


def set_cell(ws, r, c, val, font=F_FORMULA, fmt=None, fill=None, border=None, align=AL_RIGHT, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Equity Research Model")
    return cell


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names[name] = dn


# Column mapping for 3-statement tabs (Revenue Model, IS, CF, BS):
# Col A (1): Line Item Label
# Col B (2): Units / Notes
# Col C (3): FY2022A
# Col D (4): FY2023A
# Col E (5): FY2024A (53w)
# Col F (6): FY2025A
# Col G (7): FY2026A
# Col H (8): LTM Q3 FY27 (or Q3 FY27 for BS)
# Col I (9): FY2027E
# Col J (10): FY2028E
# Col K (11): FY2029E
# Col L (12): FY2030E
# Col M (13): FY2031E
# Col N (14): FY2032E

HEADERS_3S = [
    "FY2022A", "FY2023A", "FY2024A*", "FY2025A", "FY2026A",
    "LTM Q3 FY27", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"
]
HEADERS_BS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
    "Q3 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"
]


def setup_3s_headers(ws, row, headers):
    set_cell(ws, row, 1, "Line Item ($M, except per-share / stores)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, row, 2, "Basis / Ref", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    for idx, h in enumerate(headers):
        col = 3 + idx
        set_cell(ws, row, col, h, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    ws.row_dimensions[row].height = 20


def build_scenarios_tab(wb):
    """Tab 5 (built first so named range Case exists): Single workbook-wide Case selector + Bear/Base/Bull drivers."""
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 10,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Scenario Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    # Single workbook-wide Case selector at Scenarios!C4
    ws.row_dimensions[4].height = 22
    set_cell(ws, 4, 1, "ACTIVE SCENARIO SELECTOR (1=Bear, 2=Base, 3=Bull)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_BOX, align=AL_LEFT)
    set_cell(ws, 4, 2, "Active Case #", F_COL_HDR, fill=FILL_SUBHDR, border=B_BOX, align=AL_CENTER)
    set_cell(ws, 4, 3, 2, F_INPUT_BOLD, fmt="0", fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER,
             comment="Single workbook Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement projections & DCF. [ASSUMPTION]")
    set_cell(ws, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)
    ws.merge_cells("E4:J4")
    set_cell(ws, 4, 5, "Toggling C4 dynamically updates Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, and DCF.", F_NOTE, fill=FILL_BANNER_WARN, border=B_BOX, align=AL_LEFT)

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios!$C$4")

    # Driver blocks: FY2027E..FY2032E in cols C..H (cols 3..8)
    # Uniform stride of 13 rows per scenario block so Active Case uses clean INDEX/CHOOSE!
    proj_years = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]

    # Scenario driver definitions:
    # Each block has 11 driver rows:
    # +1: Marmaxx Revenue Growth %
    # +2: HomeGoods Revenue Growth %
    # +3: TJX Canada Revenue Growth %
    # +4: TJX International Revenue Growth %
    # +5: Gross Margin % (GAAP — note FY27E includes +60 bps net IEEPA tariff refund benefit!)
    # +6: SG&A % of Sales (GAAP — note FY27E includes +30 bps tariff bonus accruals!)
    # +7: D&A % of Sales
    # +8: CapEx % of Sales
    # +9: Effective Tax Rate %
    # +10: Annual Store Unit Growth %
    # +11: Annual Share Repurchases ($M)
    scenarios_data = {
        "BEAR CASE ASSUMPTIONS (Case = 1) [ASSUMPTION]": {
            "start_row": 6,
            "rows": [
                ("Marmaxx Revenue Growth %",          [0.038, 0.032, 0.035, 0.035, 0.035, 0.032], FMT_PCT, "Bear: Marmaxx comps stall ~1.5% + slower U.S. store growth [ASSUMPTION]"),
                ("HomeGoods Revenue Growth %",        [0.072, 0.050, 0.050, 0.048, 0.045, 0.042], FMT_PCT, "Bear: Housing stagnation caps HomeGoods comps ~2% [ASSUMPTION]"),
                ("TJX Canada Revenue Growth %",       [0.068, 0.035, 0.035, 0.032, 0.030, 0.030], FMT_PCT, "Bear: Canadian macro & FX headwinds [ASSUMPTION]"),
                ("TJX International Revenue Growth %",[0.082, 0.055, 0.055, 0.052, 0.050, 0.048], FMT_PCT, "Bear: Slower Europe/Spain ramp & FX drag [ASSUMPTION]"),
                ("Gross Profit Margin %",             [0.317, 0.308, 0.307, 0.307, 0.306, 0.306], FMT_PCT, "Bear: Persistent freight/fuel inflation & promotional markdowns; FY27E incl. tariff refunds [ASSUMPTION]"),
                ("SG&A % of Net Sales",               [0.198, 0.198, 0.198, 0.199, 0.199, 0.200], FMT_PCT, "Bear: Store wage inflation deleverages on ~2% comps [ASSUMPTION]"),
                ("D&A % of Net Sales",                [0.0215,0.0220,0.0220,0.0220,0.0220,0.0220],FMT_PCT, "Bear: D&A % slightly elevated on slower sales [ASSUMPTION]"),
                ("CapEx % of Net Sales",              [0.0350,0.0340,0.0330,0.0320,0.0320,0.0310],FMT_PCT, "Bear: Continued store remodel & IT/DC spend [ASSUMPTION]"),
                ("Effective Tax Rate %",              [0.248, 0.252, 0.252, 0.252, 0.252, 0.252], FMT_PCT, "Bear: Slight tax rate drift higher [ASSUMPTION]"),
                ("Consolidated Store Unit Growth %",  [0.029, 0.026, 0.025, 0.025, 0.023, 0.022], FMT_PCT, "Bear: Slower net store expansion (~130-150/yr) [ASSUMPTION]"),
                ("Annual Share Repurchases ($M)",     [2800,  2200,  2200,  2200,  2300,  2300],  FMT_CURR,"Bear: Reduced buybacks on lower FCF [ASSUMPTION]"),
            ],
        },
        "BASE CASE ASSUMPTIONS (Case = 2) [ASSUMPTION]": {
            "start_row": 20,
            "rows": [
                ("Marmaxx Revenue Growth %",          [0.043, 0.056, 0.058, 0.058, 0.056, 0.055], FMT_PCT, "Base: FY27E anchored to Q3 guidance ($63.9B total); Marmaxx recovers to +3.5% comps + 2.2% units [ASSUMPTION]"),
                ("HomeGoods Revenue Growth %",        [0.080, 0.082, 0.080, 0.078, 0.075, 0.072], FMT_PCT, "Base: HomeGoods +4.5% comps + ~3.5% unit growth toward 1,900 target [ASSUMPTION]"),
                ("TJX Canada Revenue Growth %",       [0.077, 0.060, 0.058, 0.055, 0.052, 0.050], FMT_PCT, "Base: Consistent Canadian market leadership (+4% comps + ~1.5-2% units) [ASSUMPTION]"),
                ("TJX International Revenue Growth %",[0.093, 0.095, 0.092, 0.090, 0.088, 0.085], FMT_PCT, "Base: Strong Europe/Australia comps (+4.5%) + Spain & EU store acceleration [ASSUMPTION]"),
                ("Gross Profit Margin %",             [0.319, 0.314, 0.316, 0.317, 0.319, 0.320], FMT_PCT, "Base: FY27E 31.9% GAAP incl. 9M tariff refunds (~31.3% clean); +15-20bps/yr buying leverage FY28-32E [ASSUMPTION]"),
                ("SG&A % of Net Sales",               [0.197, 0.193, 0.191, 0.190, 0.189, 0.188], FMT_PCT, "Base: FY27E 19.7% GAAP incl. tariff bonus accruals; modest -10-20bps/yr leverage FY28-32E [ASSUMPTION]"),
                ("D&A % of Net Sales",                [0.0215,0.0215,0.0215,0.0215,0.0215,0.0215],FMT_PCT, "Base: Consistent with FY26 actual 2.07% & 9M FY27 2.25% [ASSUMPTION]"),
                ("CapEx % of Net Sales",              [0.0350,0.0330,0.0320,0.0310,0.0305,0.0300],FMT_PCT, "Base: FY27E $2.24B matches $2.2B-$2.3B guidance; moderates toward 3.0% [ASSUMPTION]"),
                ("Effective Tax Rate %",              [0.247, 0.250, 0.250, 0.250, 0.250, 0.250], FMT_PCT, "Base: Matches historical 24.7%-25.0% effective tax rate [ASSUMPTION]"),
                ("Consolidated Store Unit Growth %",  [0.031, 0.038, 0.038, 0.037, 0.036, 0.035], FMT_PCT, "Base: Accelerates toward ~3.8% per Q3 FY27 call (~4% target); reaches ~6,470 stores FY32E [ASSUMPTION]"),
                ("Annual Share Repurchases ($M)",     [3000,  3100,  3250,  3400,  3550,  3700],  FMT_CURR,"Base: FY27E $3.0B matches guidance; grows modestly with FCF [ASSUMPTION]"),
            ],
        },
        "BULL CASE ASSUMPTIONS (Case = 3) [ASSUMPTION]": {
            "start_row": 34,
            "rows": [
                ("Marmaxx Revenue Growth %",          [0.048, 0.072, 0.075, 0.072, 0.070, 0.068], FMT_PCT, "Bull: Marmaxx re-accelerates to +5% comps + Sierra & U.S. store acceleration [ASSUMPTION]"),
                ("HomeGoods Revenue Growth %",        [0.088, 0.105, 0.102, 0.098, 0.095, 0.090], FMT_PCT, "Bull: Housing turnover recovery + strong HomeGoods/Homesense unit rollout [ASSUMPTION]"),
                ("TJX Canada Revenue Growth %",       [0.082, 0.075, 0.072, 0.068, 0.065, 0.062], FMT_PCT, "Bull: Continued Canadian share gains (+5-6% comps) [ASSUMPTION]"),
                ("TJX International Revenue Growth %",[0.102, 0.120, 0.118, 0.115, 0.110, 0.105], FMT_PCT, "Bull: Rapid Spain expansion + European off-price category breakout [ASSUMPTION]"),
                ("Gross Profit Margin %",             [0.321, 0.318, 0.321, 0.324, 0.326, 0.328], FMT_PCT, "Bull: Strong merchandise margin expansion & easing freight/fuel [ASSUMPTION]"),
                ("SG&A % of Net Sales",               [0.195, 0.189, 0.187, 0.185, 0.184, 0.183], FMT_PCT, "Bull: Robust operating leverage on +5% comps + EU scale [ASSUMPTION]"),
                ("D&A % of Net Sales",                [0.0210,0.0210,0.0210,0.0210,0.0205,0.0205],FMT_PCT, "Bull: Fixed asset leverage on stronger sales [ASSUMPTION]"),
                ("CapEx % of Net Sales",              [0.0350,0.0330,0.0320,0.0310,0.0300,0.0290],FMT_PCT, "Bull: Disciplined capex scaling with 4%+ store growth [ASSUMPTION]"),
                ("Effective Tax Rate %",              [0.245, 0.245, 0.245, 0.245, 0.245, 0.245], FMT_PCT, "Bull: Favorable international tax mix [ASSUMPTION]"),
                ("Consolidated Store Unit Growth %",  [0.033, 0.042, 0.042, 0.042, 0.040, 0.040], FMT_PCT, "Bull: Full 4.0%+ annual unit acceleration toward 7,500+ target [ASSUMPTION]"),
                ("Annual Share Repurchases ($M)",     [3100,  3500,  3800,  4100,  4400,  4700],  FMT_CURR,"Bull: Higher FCF funds expanded buybacks [ASSUMPTION]"),
            ],
        },
    }

    for title, cfg in scenarios_data.items():
        sr = cfg["start_row"]
        style_section(ws, sr, 10, title)
        set_cell(ws, sr + 1, 1, "Driver", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
        set_cell(ws, sr + 1, 2, "Unit", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
        for j, yr in enumerate(proj_years):
            set_cell(ws, sr + 1, 3 + j, yr, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
        set_cell(ws, sr + 1, 9, "5Y Avg / Sum", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
        set_cell(ws, sr + 1, 10, "Rationale", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
        for i, (label, vals, fmt, note) in enumerate(cfg["rows"]):
            r = sr + 2 + i
            unit = "$M" if fmt == FMT_CURR else "%"
            set_cell(ws, r, 1, label, F_FORMULA, border=B_DATA, align=AL_LEFT)
            set_cell(ws, r, 2, unit, F_NOTE, border=B_DATA, align=AL_CENTER)
            for j, v in enumerate(vals):
                set_cell(ws, r, 3 + j, v, F_INPUT, fmt=fmt, fill=FILL_INPUT, border=B_DATA, align=AL_RIGHT, comment=note)
            if fmt == FMT_CURR:
                set_cell(ws, r, 9, f"=SUM(D{r}:H{r})", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA, align=AL_RIGHT)
            else:
                set_cell(ws, r, 9, f"=AVERAGE(D{r}:H{r})", F_FORMULA_BOLD, fmt=fmt, border=B_DATA, align=AL_RIGHT)
            set_cell(ws, r, 10, note, F_NOTE, border=B_DATA, align=AL_LEFT)

    # ACTIVE CASE CONSOLIDATED DRIVERS (Rows 48..60) — referenced by Revenue Model, IS, CF, BS!
    # Bear starts at row 8 (offset 0), Base at row 22 (offset 14), Bull at row 36 (offset 28) -> stride = 14!
    ar = 48
    style_section(ws, ar, 10, "ACTIVE CASE DRIVERS (DRIVEN BY CASE SELECTOR C4)")
    set_cell(ws, ar + 1, 1, "Active Operating Driver", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, ar + 1, 2, "Unit", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    for j, yr in enumerate(proj_years):
        set_cell(ws, ar + 1, 3 + j, yr, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, ar + 1, 9, "FY28-32 Avg/Sum", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, ar + 1, 10, "Formula Link", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    base_rows = scenarios_data["BASE CASE ASSUMPTIONS (Case = 2) [ASSUMPTION]"]["rows"]
    for i, (label, _, fmt, _) in enumerate(base_rows):
        r = ar + 2 + i
        r_bear = 8 + i
        r_base = 22 + i
        r_bull = 36 + i
        unit = "$M" if fmt == FMT_CURR else "%"
        set_cell(ws, r, 1, label, F_FORMULA_BOLD, fill=FILL_TOTAL if i in (4, 5) else None, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, unit, F_NOTE, border=B_DATA, align=AL_CENTER)
        for j in range(6):
            col_l = get_column_letter(3 + j)
            f = f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws, r, 3 + j, f, F_FORMULA_BOLD, fmt=fmt, fill=FILL_TOTAL if i in (4, 5) else None, border=B_DATA, align=AL_RIGHT)
        if fmt == FMT_CURR:
            set_cell(ws, r, 9, f"=SUM(D{r}:H{r})", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA, align=AL_RIGHT)
        else:
            set_cell(ws, r, 9, f"=AVERAGE(D{r}:H{r})", F_FORMULA_BOLD, fmt=fmt, border=B_DATA, align=AL_RIGHT)
        set_cell(ws, r, 10, "Active via Case selector (C4)", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Terminal Valuation Drivers Table (Rows 63..67) — linked into DCF!
    tr = 63
    style_section(ws, tr, 10, "VALUATION TERMINAL PARAMETERS BY SCENARIO [ASSUMPTION]")
    set_cell(ws, tr + 1, 1, "Valuation Parameter", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, tr + 1, 2, "Unit", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, tr + 1, 3, "Bear (Case 1)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, tr + 1, 4, "Base (Case 2)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, tr + 1, 5, "Bull (Case 3)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, tr + 1, 6, "Active Case", F_COL_HDR, fill=FILL_TOTAL, border=B_HDR, align=AL_CENTER)
    ws.merge_cells(f"G{tr+1}:J{tr+1}")
    set_cell(ws, tr + 1, 7, "Benchmark & Discipline Note", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    # Row 65: Terminal Growth Rate (g)
    set_cell(ws, 65, 1, "Perpetuity Terminal Growth Rate (g)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 65, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 65, 3, 0.0200, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_DATA, comment="Bear terminal growth 2.00% <= nominal GDP [ASSUMPTION]")
    set_cell(ws, 65, 4, 0.0275, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_DATA, comment="Base terminal growth 2.75% (<= 3.5% & < WACC; reflects 7,500 store runway + JVs) [ASSUMPTION]")
    set_cell(ws, 65, 5, 0.0300, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_DATA, comment="Bull terminal growth 3.00% (<= 3.5% & < WACC) [ASSUMPTION]")
    set_cell(ws, 65, 6, "=CHOOSE(INT(Case),C65,D65,E65)", F_FORMULA_BOLD, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_DATA)
    ws.merge_cells("G65:J65")
    set_cell(ws, 65, 7, "Bounded <= 3.5% & strictly < WACC; conservative vs. long-term nominal GDP + global off-price share gains", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Row 66: Exit EV/EBITDA Multiple
    set_cell(ws, 66, 1, "Terminal Exit EV/EBITDA Multiple", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 66, 2, "x", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 66, 3, 13.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, border=B_DATA, comment="Bear exit multiple 13.0x (de-rating toward broad retail median) [ASSUMPTION]")
    set_cell(ws, 66, 4, 16.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, border=B_DATA, comment="Base exit multiple 16.0x (cross-checked vs. ROST ~17.0x / BURL 14.9x / FIVE 15.5x) [ASSUMPTION]")
    set_cell(ws, 66, 5, 18.0, F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, border=B_DATA, comment="Bull exit multiple 18.0x (in line with current TJX / premium off-price quality) [ASSUMPTION]")
    set_cell(ws, 66, 6, "=CHOOSE(INT(Case),C66,D66,E66)", F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_DATA)
    ws.merge_cells("G66:J66")
    set_cell(ws, 66, 7, "Cross-checked vs. direct off-price peer ex-lease EV/EBITDA (ROST ~17x, BURL ~15x, FIVE ~15.5x)", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Active Scenario Financial Output Summary (Rows 69..79) — populated live via green links to IS & CF!
    osr = 69
    style_section(ws, osr, 10, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS TO 3-STATEMENT MODEL)")
    set_cell(ws, osr + 1, 1, "Metric ($M, except per-share / %)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, osr + 1, 2, "FY2026A", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    for j, yr in enumerate(proj_years):
        set_cell(ws, osr + 1, 3 + j, yr, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, osr + 1, 9, "5Y CAGR/Avg", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, osr + 1, 10, "Source Sheet", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    # Links to Income Statement (rows defined consistently below!) and Cash Flow Statement
    # IS rows: Rev=6, GP=9, EBIT=15, EBITDA=17, EBT=20, NI=23, DilEPS=27
    # CF rows: CFO=17, CapEx=19, FCF=22
    out_specs = [
        ("Consolidated Net Sales ($M)",      "Income Statement", 6,  FMT_CURR, "cagr"),
        ("Gross Profit Margin (%)",          "Income Statement", 10, FMT_PCT,  "avg"),
        ("Operating Income / EBIT ($M)",     "Income Statement", 15, FMT_CURR, "cagr"),
        ("Operating Margin / EBIT (%)",      "Income Statement", 16, FMT_PCT,  "avg"),
        ("GAAP EBITDA ($M)",                 "Income Statement", 17, FMT_CURR, "cagr"),
        ("EBITDA Margin (%)",                "Income Statement", 18, FMT_PCT,  "avg"),
        ("GAAP Net Income ($M)",             "Income Statement", 23, FMT_CURR, "cagr"),
        ("GAAP Diluted EPS ($)",             "Income Statement", 27, FMT_EPS,  "cagr"),
        ("Levered Free Cash Flow ($M)",      "Cash Flow Statement", 22, FMT_CURR, "sum"),
    ]
    for idx, (lbl, sh, srow, fmt, agg) in enumerate(out_specs):
        r = osr + 2 + idx
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if idx in (0, 2, 7, 8) else F_FORMULA, border=B_DATA, align=AL_LEFT)
        # FY2026A is col G (7) on 3-statement tabs; FY2027E..FY2032E are cols I..N (9..14)
        set_cell(ws, r, 2, f"='{sh}'!G{srow}", F_LINK, fmt=fmt, border=B_DATA)
        for j in range(6):
            scol = get_column_letter(9 + j)
            set_cell(ws, r, 3 + j, f"='{sh}'!{scol}{srow}", F_LINK_BOLD if idx in (0, 2, 7, 8) else F_LINK, fmt=fmt, border=B_DATA)
        if agg == "cagr":
            set_cell(ws, r, 9, f"=(H{r}/C{r})^(1/5)-1", F_FORMULA_BOLD, fmt=FMT_PCT, border=B_DATA)
        elif agg == "sum":
            set_cell(ws, r, 9, f"=SUM(D{r}:H{r})", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)
        else:
            set_cell(ws, r, 9, f"=AVERAGE(D{r}:H{r})", F_FORMULA_BOLD, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, r, 10, f"Linked live to '{sh}'", F_NOTE, border=B_DATA, align=AL_LEFT)

    widths = [38, 12, 13, 13, 13, 13, 13, 13, 15, 48]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C5"
    return ws


def build_revenue_model_tab(wb):
    """Tab 1: Segment Revenue, Geographic Revenue, Reconciliation Check, and Store Footprint."""
    ws = wb.create_sheet("Revenue Model", 0)
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 14,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — SEGMENT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Store Counts) | Historicals: FY22-FY26 10-Ks & Q3 FY27 Release (Nov 18, 2026) | *FY24 = 53 Weeks"
    )
    setup_3s_headers(ws, 4, HEADERS_3S)

    # Section A: Revenue by Reportable Segment (ASC 280)
    style_section(ws, 5, 14, "A. NET SALES BY REPORTABLE SEGMENT (ASC 280)")
    # Historicals: FY22A, FY23A, FY24A(53w), FY25A, FY26A, LTM Q3 FY27
    seg_hist = {
        "Marmaxx (U.S. — TJ Maxx, Marshalls, Sierra)":   [29483, 30545, 33413, 34604, 36585, 37743],
        "HomeGoods (U.S. — HomeGoods, Homesense)":       [8995,  8264,  8990,  9386,  10172, 10843],
        "TJX Canada (Winners, HomeSense, Marshalls)":    [4343,  4912,  5046,  5189,  5629,  5974],
        "TJX International (Europe & Australia)":        [5729,  6215,  6768,  7181,  7986,  8638],
    }
    # Active Scenario driver rows on Scenarios tab:
    # Row 50: Marmaxx, Row 51: HomeGoods, Row 52: TJX Canada, Row 53: TJX International (cols C..H = FY27E..FY32E)
    seg_rows = [6, 7, 8, 9]
    src_note = "Source: FY24/FY25/FY26 Form 10-K Note G & Q3 FY27 Earnings Release (Nov 18, 2026); LTM = FY26 + 9M FY27 - 9M FY26"
    for idx, (name, hist_vals) in enumerate(seg_hist.items()):
        r = seg_rows[idx]
        scen_r = 50 + idx
        set_cell(ws, r, 1, name, F_FORMULA, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
        for c_off, v in enumerate(hist_vals):
            col = 3 + c_off
            set_cell(ws, r, col, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src_note)
        # Forecast FY27E..FY32E (cols I..N = 9..14)
        # FY27E grows off FY26A (col G = 7)! FY28E..FY32E grow off prior year!
        for j in range(6):
            col = 9 + j
            prev_col = "G" if j == 0 else get_column_letter(col - 1)
            scen_col = get_column_letter(3 + j)
            set_cell(ws, r, col, f"={prev_col}{r}*(1+Scenarios!{scen_col}{scen_r})", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 10: Total Consolidated Net Sales
    set_cell(ws, 10, 1, "Total Consolidated Net Sales", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 10, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 10, col, f"=SUM({cl}6:{cl}9)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 11: Consolidated YoY Revenue Growth %
    set_cell(ws, 11, 1, "Consolidated Net Sales YoY Growth (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 11, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 11, 3, "N/A", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(4, 15):
        cl = get_column_letter(col)
        # FY27E (col I=9) compares vs FY26A (col G=7); LTM (col H=8) compares vs FY26A (col G=7)
        prev = "G" if col in (8, 9) else get_column_letter(col - 1)
        set_cell(ws, 11, col, f"=({cl}10/{prev}10)-1", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Section B: Segment YoY Growth % & Mix %
    style_section(ws, 13, 14, "B. SEGMENT REVENUE GROWTH & MIX ANALYSIS")
    for idx, name in enumerate(["Marmaxx", "HomeGoods", "TJX Canada", "TJX International"]):
        r_g = 14 + idx
        src_r = 6 + idx
        set_cell(ws, r_g, 1, f"{name} YoY Growth (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r_g, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
        set_cell(ws, r_g, 3, "N/A", F_NOTE, border=B_DATA, align=AL_CENTER)
        for col in range(4, 15):
            cl = get_column_letter(col)
            prev = "G" if col in (8, 9) else get_column_letter(col - 1)
            set_cell(ws, r_g, col, f"=({cl}{src_r}/{prev}{src_r})-1", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    for idx, name in enumerate(["Marmaxx", "HomeGoods", "TJX Canada", "TJX International"]):
        r_m = 19 + idx
        src_r = 6 + idx
        set_cell(ws, r_m, 1, f"{name} % of Total Net Sales", F_FORMULA, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r_m, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
        for col in range(3, 15):
            cl = get_column_letter(col)
            set_cell(ws, r_m, col, f"={cl}{src_r}/{cl}$10", F_FORMULA, fmt=FMT_PCT, border=B_DATA)

    # Section C: Geographic Revenue Breakdown & Reconciliation Check
    style_section(ws, 24, 14, "C. NET SALES BY GEOGRAPHIC REGION (PRIMARY 10-K DISCLOSURE BASIS)")
    geo_specs = [
        (25, "United States (Marmaxx + HomeGoods)", "=C6+C7"),
        (26, "Canada (TJX Canada)",                 "=C8"),
        (27, "Europe & Australia (TJX International)","=C9"),
    ]
    for r, lbl, base_f in geo_specs:
        set_cell(ws, r, 1, lbl, F_FORMULA, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
        for col in range(3, 15):
            cl = get_column_letter(col)
            f = base_f.replace("C", cl)
            set_cell(ws, r, col, f, F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    set_cell(ws, 28, 1, "Total Geographic Net Sales", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 28, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 28, col, f"=SUM({cl}25:{cl}27)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    set_cell(ws, 29, 1, "Reconciliation Check (Segment Total - Geo Total = 0)", F_FORMULA_BOLD, fill=FILL_LIGHT_GREEN, border=B_BOX, align=AL_LEFT)
    set_cell(ws, 29, 2, "Check", F_NOTE, fill=FILL_LIGHT_GREEN, border=B_BOX, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 29, col, f"={cl}10-{cl}28", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_BOX)

    # Geographic Mix %
    for idx, (r_src, lbl) in enumerate([(25, "United States % of Sales"), (26, "Canada % of Sales"), (27, "Europe & Australia % of Sales")]):
        r = 30 + idx
        set_cell(ws, r, 1, lbl, F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
        for col in range(3, 15):
            cl = get_column_letter(col)
            set_cell(ws, r, col, f"={cl}{r_src}/{cl}$28", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Section D: Store Footprint & Productivity KPIs (toward 7,500 Store Target)
    style_section(ws, 34, 14, "D. GLOBAL STORE FOOTPRINT & PRODUCTIVITY KPIs (LONG-TERM TARGET: 7,500 STORES)")
    # Historical ending store counts: FY22A=4689, FY23A=4835, FY24A=4954, FY25A=5085, FY26A=5214, Q3 FY27A=5349
    stores_hist = [4689, 4835, 4954, 5085, 5214, 5349]
    set_cell(ws, 35, 1, "Ending Consolidated Store Count", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 35, 2, "Stores", F_NOTE, border=B_DATA, align=AL_CENTER)
    for c_off, v in enumerate(stores_hist):
        set_cell(ws, 35, 3 + c_off, v, F_INPUT, fmt=FMT_INT, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 Form 10-K Item 1 & Q3 FY27 Earnings Release (5,349 stores as of Oct 31, 2026)")
    # Forecast ending stores using Scenarios active row 59 (Consolidated Store Unit Growth %)
    for j in range(6):
        col = 9 + j
        prev_col = "G" if j == 0 else get_column_letter(col - 1)
        scen_col = get_column_letter(3 + j)
        set_cell(ws, 35, col, f"=ROUND({prev_col}35*(1+Scenarios!{scen_col}59),0)", F_FORMULA_BOLD, fmt=FMT_INT, border=B_DATA)

    set_cell(ws, 36, 1, "Net New Stores Added YoY", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 36, 2, "Stores", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 36, 3, "N/A", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(4, 15):
        cl = get_column_letter(col)
        prev = "G" if col in (8, 9) else get_column_letter(col - 1)
        set_cell(ws, 36, col, f"={cl}35-{prev}35", F_FORMULA, fmt=FMT_INT, border=B_DATA)

    set_cell(ws, 37, 1, "Implied Annual Net Sales per Ending Store ($M)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 37, 2, "$M/Store", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 37, col, f"={cl}10/{cl}35", F_FORMULA, fmt="$#,##0.00", border=B_DATA)

    set_cell(ws, 38, 1, "Penetration of 7,500 Long-Term Store Target (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 38, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 38, col, f"={cl}35/7500", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Set column widths
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 11
    for col in range(3, 15):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.freeze_panes = "C5"
    return ws


def build_income_statement_tab(wb):
    """Tab 2: Full GAAP Income Statement (FY22A-FY26A, LTM Q3 FY27, FY27E-FY32E) + Non-GAAP Memo Reconciliation."""
    ws = wb.create_sheet("Income Statement", 1)
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 14,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Per-Share Data) | Audited FY22-FY26 10-Ks, LTM Q3 FY27 (Oct 31, 2026), FY27E-FY32E Forecast"
    )
    setup_3s_headers(ws, 4, HEADERS_3S)
    style_section(ws, 5, 14, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")

    # Row 6: Net Sales (green link to Revenue Model!Row 10)
    set_cell(ws, 6, 1, "Net Sales", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 6, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 6, col, f"='Revenue Model'!{cl}10", F_LINK_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 7: YoY Revenue Growth %
    set_cell(ws, 7, 1, "YoY Net Sales Growth (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 7, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 7, 3, "N/A", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(4, 15):
        cl = get_column_letter(col)
        prev = "G" if col in (8, 9) else get_column_letter(col - 1)
        set_cell(ws, 7, col, f"=({cl}6/{prev}6)-1", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 8: Cost of Sales (incl. buying & occupancy costs)
    # Historicals: FY22=34714, FY23=36149, FY24=37951, FY25=39112, FY26=41679, LTM=42929
    cogs_hist = [34714, 36149, 37951, 39112, 41679, 42929]
    set_cell(ws, 8, 1, "Cost of Sales (incl. Buying & Occupancy Costs)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 8, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(cogs_hist):
        set_cell(ws, 8, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25/FY26 Form 10-K & Q3 FY27 Earnings Release (Nov 18, 2026); includes store/DC depreciation & occupancy")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        scol = get_column_letter(3 + j)
        # Active Gross Margin is Scenarios!Row 54
        set_cell(ws, 8, col, f"={cl}6*(1-Scenarios!{scol}54)", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 9: Gross Profit
    set_cell(ws, 9, 1, "Gross Profit", F_FORMULA_BOLD, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 9, 2, "$M", F_NOTE, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 9, col, f"={cl}6-{cl}8", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

    # Row 10: Gross Margin %
    set_cell(ws, 10, 1, "Gross Profit Margin (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 10, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 10, col, f"={cl}9/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 11: Selling, General & Administrative Expenses (incl. SBC)
    sga_hist = [9081, 8927, 10469, 10946, 11515, 12206]
    set_cell(ws, 11, 1, "Selling, General & Administrative Expenses (incl. SBC)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 11, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(sga_hist):
        set_cell(ws, 11, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25/FY26 Form 10-K & Q3 FY27 Release; SBC is retained as real economic expense per GAAP")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        scol = get_column_letter(3 + j)
        # Active SG&A % of Sales is Scenarios!Row 55
        set_cell(ws, 11, col, f"={cl}6*Scenarios!{scol}55", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 12: SG&A % of Sales
    set_cell(ws, 12, 1, "SG&A (% of Net Sales)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 12, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 12, col, f"={cl}11/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 13: Impairment on Equity Investment (FY23 Familia $218M)
    imp_hist = [0, 218, 0, 0, 0, 0]
    set_cell(ws, 13, 1, "Impairment on Equity Investment (Familia Russia)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 13, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(imp_hist):
        set_cell(ws, 13, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25 Form 10-K; FY23 $218M write-down of 25% stake in Familia (Russia)")
    for col in range(9, 15):
        set_cell(ws, 13, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="No impairment assumed [ASSUMPTION]")

    # Row 14: Loss on Early Extinguishment of Debt (FY22 $242M)
    ext_hist = [242, 0, 0, 0, 0, 0]
    set_cell(ws, 14, 1, "Loss on Early Extinguishment of Debt", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 14, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ext_hist):
        set_cell(ws, 14, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24 Form 10-K; FY22 $242M debt extinguishment charge")
    for col in range(9, 15):
        set_cell(ws, 14, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="None assumed [ASSUMPTION]")

    # Row 15: Operating Income (EBIT)
    set_cell(ws, 15, 1, "Operating Income (GAAP EBIT)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 15, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 15, col, f"={cl}9-{cl}11-{cl}13-{cl}14", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Row 16: Operating Margin (EBIT %)
    set_cell(ws, 16, 1, "Operating Margin (GAAP EBIT %)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 16, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 16, col, f"={cl}15/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 17: Memo GAAP EBITDA (= EBIT + Total D&A linked from Cash Flow Statement!Row 8)
    set_cell(ws, 17, 1, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 17, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 17, col, f"={cl}15+'Cash Flow Statement'!{cl}8", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)

    # Row 18: GAAP EBITDA Margin %
    set_cell(ws, 18, 1, "Memo: GAAP EBITDA Margin (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 18, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 18, col, f"={cl}17/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 19: Interest (Income) Expense, Net  (negative = net interest income, per TJX 10-K presentation!)
    int_hist = [115, 6, -170, -181, -121, -136]
    set_cell(ws, 19, 1, "Interest (Income) Expense, Net", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 19, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(int_hist):
        set_cell(ws, 19, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25/FY26 Form 10-K & Q3 FY27 Release; negative denotes net interest income")
    # Forecast net interest (income) expense linked to Beginning Debt (2.75% avg coupon) minus Beginning Cash (3.75% cash yield) to avoid circularity!
    for j in range(6):
        col = 9 + j
        # Beginning balance for FY27E is FY26A (col G=7); for FY28E..FY32E is prior col!
        prev_bs = "G" if j == 0 else get_column_letter(col - 1)
        # Debt = BS Row 27 (STD) + BS Row 31 (LTD); Cash = BS Row 7
        set_cell(ws, 19, col,
                 f"=0.0275*('Balance Sheet'!{prev_bs}27+'Balance Sheet'!{prev_bs}31)-0.0375*'Balance Sheet'!{prev_bs}7",
                 F_FORMULA, fmt=FMT_CURR, border=B_DATA,
                 comment="Non-circular: 2.75% blended coupon on beginning funded debt less 3.75% yield on beginning cash [ASSUMPTION]")

    # Row 20: Income Before Income Taxes (Pretax Income / EBT)
    set_cell(ws, 20, 1, "Income Before Income Taxes (Pretax Income)", F_FORMULA_BOLD, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 20, 2, "$M", F_NOTE, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 20, col, f"={cl}15-{cl}19", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

    # Row 21: Pretax Profit Margin %
    set_cell(ws, 21, 1, "GAAP Pretax Profit Margin (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 21, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 21, col, f"={cl}20/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 22: Provision for Income Taxes
    tax_hist = [1115, 1138, 1493, 1619, 1805, 2031]
    set_cell(ws, 22, 1, "Provision for Income Taxes", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 22, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(tax_hist):
        set_cell(ws, 22, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25/FY26 Form 10-K & Q3 FY27 Earnings Release")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        scol = get_column_letter(3 + j)
        # Active Effective Tax Rate is Scenarios!Row 58
        set_cell(ws, 22, col, f"={cl}20*Scenarios!{scol}58", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 23: GAAP Net Income
    set_cell(ws, 23, 1, "GAAP Net Income", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 23, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 23, col, f"={cl}20-{cl}22", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 24: Net Margin %
    set_cell(ws, 24, 1, "GAAP Net Profit Margin (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 24, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 24, col, f"={cl}23/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 25: Effective Tax Rate %
    set_cell(ws, 25, 1, "Effective Tax Rate (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 25, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 25, col, f"={cl}22/{cl}20", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 26: Weighted Average Diluted Shares (M)
    sh_hist = [1216, 1178, 1159, 1142, 1128, 1116]
    set_cell(ws, 26, 1, "Weighted Average Common Shares — Diluted (M)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 26, 2, "M Shares", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(sh_hist):
        set_cell(ws, 26, 3 + i, v, F_INPUT, fmt=FMT_DEC1, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24/FY25/FY26 Form 10-K & Q3 FY27 Earnings Release (Q3 FY27 diluted = 1,109M; 9M FY27 = 1,115M)")
    # Forecast diluted shares: prior shares - (Share Repurchases / Assumed Avg Buyback Price) + 3.5M annual option/RSU gross issuance
    # Avg buyback price starts at $148 in FY27E and grows 6%/yr (conservative anti-circular repurchase price)
    buyback_px = [148.0, 155.0, 165.0, 175.0, 185.0, 195.0]
    for j in range(6):
        col = 9 + j
        prev_col = "G" if j == 0 else get_column_letter(col - 1)
        scol = get_column_letter(3 + j)
        set_cell(ws, 26, col, f"={prev_col}26-(Scenarios!{scol}60/{buyback_px[j]})+3.5", F_FORMULA, fmt=FMT_DEC1, border=B_DATA,
                 comment=f"Buybacks (Scenarios!{scol}60) retired at est. avg price ${buyback_px[j]:.0f} + 3.5M gross equity issuance [ASSUMPTION]")

    # Row 27: GAAP Diluted EPS
    set_cell(ws, 27, 1, "GAAP Diluted Earnings Per Share ($)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 27, 2, "$/Sh", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 27, col, f"={cl}23/{cl}26", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 28: GAAP Diluted EPS YoY Growth %
    set_cell(ws, 28, 1, "GAAP Diluted EPS YoY Growth (%)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 28, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 28, 3, "N/A", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(4, 15):
        cl = get_column_letter(col)
        prev = "G" if col in (8, 9) else get_column_letter(col - 1)
        set_cell(ws, 28, col, f"=({cl}27/{prev}27)-1", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Row 29: Cash Dividends Declared Per Share ($)
    dps_hist = [1.04, 1.18, 1.33, 1.50, 1.70, 1.865]
    set_cell(ws, 29, 1, "Cash Dividends Declared Per Share ($)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 29, 2, "$/Sh", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(dps_hist):
        set_cell(ws, 29, 3 + i, v, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY24-FY26 10-K Note D; Mar 30, 2026 dividend raised +13% to $0.48/qtr ($1.92 annualized)")
    dps_proj = [1.92, 2.10, 2.30, 2.50, 2.72, 2.95]
    for j, v in enumerate(dps_proj):
        set_cell(ws, 29, 9 + j, v, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, border=B_DATA,
                 comment="FY27E $1.92 confirmed ($0.48/qtr); ~8.5%-9.5% annual DPS growth FY28E-FY32E [ASSUMPTION]")

    # Section B: GAAP to Non-GAAP Reconciliation Memo (IEEPA Tariff Refunds & Historical One-Offs)
    style_section(ws, 31, 14, "MEMO: GAAP TO NON-GAAP ADJUSTED EARNINGS RECONCILIATION (EX-IEEPA TARIFF REFUNDS)")
    # Pretax adjustment: negative removes non-recurring gain; positive adds back non-recurring charge
    # FY22: +$242M debt ext; FY23: +$218M Familia impairment; FY24-25: 0; FY26: -$160M est tax/item (adj EPS $4.73 vs GAAP $4.87); LTM: -$296M net IEEPA tariff refund; FY27E: -$240M net full-yr IEEPA tariff refund (~$0.16/sh per Nov 18, 2026 guidance); FY28-32E: $0
    pretax_adj = [242, 218, 0, 0, 0, -296, -240, 0, 0, 0, 0, 0]
    set_cell(ws, 32, 1, "Pretax Adjustment: Non-Recurring Items / (IEEPA Tariff Refunds, Net)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 32, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(pretax_adj):
        set_cell(ws, 32, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Removes 9M FY27 ($296M) & Full-Yr FY27E ($240M, net of Q4 bonus accruals) IEEPA tariff refunds per Nov 18, 2026 release")

    set_cell(ws, 33, 1, "Adjusted Pretax Income (Non-GAAP)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 33, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 33, col, f"={cl}20+{cl}32", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)

    set_cell(ws, 34, 1, "Adjusted Pretax Profit Margin (Non-GAAP %)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 34, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 34, col, f"={cl}33/{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    set_cell(ws, 35, 1, "Adjusted Diluted EPS (Non-GAAP, Ex-Tariff Refunds)", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 35, 2, "$/Sh", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 35, col, f"=({cl}23+{cl}32*(1-{cl}25))/{cl}26", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 11
    for col in range(3, 15):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.freeze_panes = "C5"
    return ws


def build_cash_flow_tab(wb):
    """Tab 3: Consolidated Cash Flow Statement (CFO, CFI, CFF, FCF & Cash Roll-Forward)."""
    ws = wb.create_sheet("Cash Flow Statement", 2)
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 14,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Linked Live to Income Statement & Balance Sheet"
    )
    setup_3s_headers(ws, 4, HEADERS_3S)

    style_section(ws, 5, 14, "OPERATING ACTIVITIES")
    # Row 6: Net Income (green link to IS!Row 23)
    set_cell(ws, 6, 1, "Net Income", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 6, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 6, col, f"='Income Statement'!{cl}23", F_LINK_BOLD, fmt=FMT_CURR, border=B_DATA)

    # Row 7: Non-cash impairment / loss on disposals & debt ext
    imp_cf_hist = [255, 241, 61, 10, 21, 15]
    set_cell(ws, 7, 1, "Impairment, Property Disposals & Non-Cash Charges", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 7, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(imp_cf_hist):
        set_cell(ws, 7, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K Statements of Cash Flows")
    for col in range(9, 15):
        set_cell(ws, 7, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="None assumed in forecast [ASSUMPTION]")

    # Row 8: Depreciation & Amortization
    da_hist = [868, 887, 964, 1104, 1247, 1352]
    set_cell(ws, 8, 1, "Depreciation and Amortization (D&A)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 8, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(da_hist):
        set_cell(ws, 8, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Earnings Release (LTM = 1247 + 1025 - 920)")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        scol = get_column_letter(3 + j)
        # Active D&A % of Sales is Scenarios!Row 56
        set_cell(ws, 8, col, f"='Income Statement'!{cl}6*Scenarios!{scol}56", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 9: Share-Based Compensation (ties to BS Equity!)
    sbc_hist = [189, 122, 160, 183, 214, 237]
    set_cell(ws, 9, 1, "Share-Based Compensation (SBC)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 9, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(sbc_hist):
        set_cell(ws, 9, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release; real economic expense in EBIT, non-cash addback in CFO")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 9, col, f"='Income Statement'!{cl}6*0.0036", F_FORMULA, fmt=FMT_CURR, border=B_DATA,
                 comment="SBC modeled at 0.36% of Net Sales (~FY26 0.35% / LTM 0.38%) [ASSUMPTION]")

    # Row 10: Deferred Income Taxes & Other Long-Term Operating Items
    dt_hist = [-150, 64, -7, 28, 112, 111]
    set_cell(ws, 10, 1, "Deferred Income Taxes & Other Non-Current Operating", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 10, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(dt_hist):
        set_cell(ws, 10, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K Cash Flow Statement")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        prev = "G" if j == 0 else get_column_letter(col - 1)
        # Links directly to ΔOther Non-Current Liabilities (BS Row 32) - ΔOther Non-Current Assets (BS Row 15)
        set_cell(ws, 10, col, f"=('Balance Sheet'!{cl}32-'Balance Sheet'!{prev}32)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev}15)",
                 F_LINK, fmt=FMT_CURR, border=B_DATA)

    # Working Capital Changes (Rows 11..15) — Forecast links directly to Balance Sheet changes!
    wc_hist = [
        (11, "(Increase) / Decrease in Accounts Receivable",        [-88, -51, 37, -26, -41, 150],   8, -1),
        (12, "(Increase) / Decrease in Merchandise Inventories",    [-1620, 58, -145, -539, -724, -465], 9, -1),
        (13, "(Increase) / Decrease in Prepaids & Other Curr. Assets",[-50, -78, 20, -41, -407, 104], 10, -1),
        (14, "Increase / (Decrease) in Accounts Payable",           [640, -600, 64, 448, 239, 305], 24,  1),
        (15, "Increase / (Decrease) in Accrued & Other Curr. Liab.",[-270, -149, 489, 197, 802, 559],25,  1),
    ]
    for r, lbl, hvals, bs_r, sign in wc_hist:
        set_cell(ws, r, 1, lbl, F_FORMULA, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            set_cell(ws, r, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
        for j in range(6):
            col = 9 + j
            cl = get_column_letter(col)
            prev = "G" if j == 0 else get_column_letter(col - 1)
            if sign == -1:
                f = f"=-('Balance Sheet'!{cl}{bs_r}-'Balance Sheet'!{prev}{bs_r})"
            else:
                f = f"=('Balance Sheet'!{cl}{bs_r}-'Balance Sheet'!{prev}{bs_r})"
            set_cell(ws, r, col, f, F_LINK, fmt=FMT_CURR, border=B_DATA)

    # Row 16: Other Operating, Net (reconciling historicals exactly to audited CFO!)
    # Check historical sums to match audited CFO: FY22=3057, FY23=4084, FY24=6057, FY25=6116, FY26=6874, LTM=8199
    # Wait: let's compute exact residual for historicals so Row 17 (=SUM(6:16)) matches audited CFO to the dollar!
    # FY22: 3283+255+868+189-150 -88-1620-50+640-270 = 3057 -> 0
    # FY23: 3498+241+887+122+64 -51+58-78-600-149 = 3992 -> +92 (matches Other, net 93 - lease 1 = 92!)
    # FY24: 4474+61+964+160-7 +37-145+20+64+489 = 6117 -> -60 (matches Other, net -42 - lease 18 = -60!)
    # FY25: 4864+10+1104+183+28 -26-539-41+448+197 = 6228 -> -112 (matches Other, net -100 - lease 12 = -112!)
    # FY26: 5494+21+1247+214+112 -41-724-407+239+802 = 6957 -> -83 (matches Other, net -87 + lease 4 = -83!)
    # LTM:  6168+15+1352+237+111 +150-465+104+305+559 = 8536 -> -337 (includes Q3 FY27 timing/other net!)
    oth_op_hist = [0, 92, -60, -112, -83, -337]
    set_cell(ws, 16, 1, "Other Operating Activities & Net Lease Timing", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 16, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(oth_op_hist):
        set_cell(ws, 16, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
    for col in range(9, 15):
        set_cell(ws, 16, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Net operating lease cash = straight-line expense in forecast [ASSUMPTION]")

    # Row 17: Net Cash Provided by Operating Activities (CFO)
    set_cell(ws, 17, 1, "Net Cash Provided by Operating Activities (CFO)", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 17, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 17, col, f"=SUM({cl}6:{cl}16)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Investing Activities (Rows 18..23)
    style_section(ws, 18, 14, "INVESTING ACTIVITIES & FREE CASH FLOW")
    # Row 19: Capital Expenditures (Property Additions) — stored as NEGATIVE outflow on CF
    capex_hist = [-1045, -1457, -1722, -1918, -1957, -2190]
    set_cell(ws, 19, 1, "Capital Expenditures (Property Additions)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 19, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(capex_hist):
        set_cell(ws, 19, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release (LTM = 1957 + 1722 - 1489)")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        scol = get_column_letter(3 + j)
        # Active CapEx % of Sales is Scenarios!Row 57
        set_cell(ws, 19, col, f"=-'Income Statement'!{cl}6*Scenarios!{scol}57", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 20: Equity Investments & Other Investing, Net (FY25: -$551M MOS/BFL + -$8M = -$559M)
    oth_inv_hist = [-1, -13, 5, -559, -24, -14]
    set_cell(ws, 20, 1, "Equity Investments (MOS / BFL) & Other Investing, Net", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 20, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(oth_inv_hist):
        set_cell(ws, 20, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY25 includes $551M for 49% Grupo Axo Mexico JV & 35% Brands For Less Middle East stake")
    for col in range(9, 15):
        set_cell(ws, 20, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="No unannounced M&A modeled [ASSUMPTION]")

    # Row 21: Net Cash Used in Investing Activities (CFI)
    set_cell(ws, 21, 1, "Net Cash (Used in) Investing Activities (CFI)", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 21, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 21, col, f"=SUM({cl}19:{cl}20)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 22: Memo: Levered Free Cash Flow (CFO - CapEx)
    set_cell(ws, 22, 1, "Memo: Levered Free Cash Flow (CFO + CapEx Outflow)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 22, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 22, col, f"={cl}17+{cl}19", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Row 23: FCF Margin %
    set_cell(ws, 23, 1, "Memo: Levered FCF Margin (% of Net Sales)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 23, 2, "%", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 23, col, f"={cl}22/'Income Statement'!{cl}6", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Financing Activities (Rows 25..31)
    style_section(ws, 25, 14, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    # Row 26: Share Repurchases
    rep_hist = [-2176, -2255, -2484, -2513, -2522, -3205]
    set_cell(ws, 26, 1, "Payments for Repurchase of Common Stock", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 26, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(rep_hist):
        set_cell(ws, 26, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 10-K & Q3 FY27 Release")
    for j in range(6):
        col = 9 + j
        scol = get_column_letter(3 + j)
        set_cell(ws, 26, col, f"=-Scenarios!{scol}60", F_LINK, fmt=FMT_CURR, border=B_DATA)

    # Row 27: Cash Dividends Paid
    div_hist = [-1252, -1339, -1484, -1648, -1842, -2004]
    set_cell(ws, 27, 1, "Cash Dividends Paid", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 27, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(div_hist):
        set_cell(ws, 27, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 10-K & Q3 FY27 Release")
    for col in range(9, 15):
        cl = get_column_letter(col)
        # Dividends paid = -DPS * Basic/Diluted proxy (approx 98.5% of diluted shares)
        set_cell(ws, 27, col, f"=-'Income Statement'!{cl}29*('Income Statement'!{cl}26*0.988)", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 28: Proceeds from Issuance of Common Stock (Net of Tax Withholding)
    iss_hist = [250, 288, 253, 323, 246, 202]
    set_cell(ws, 28, 1, "Proceeds from Stock Issuance (Net of Other Financing)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 28, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(iss_hist):
        set_cell(ws, 28, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Proceeds from option exercises net of tax withholding")
    for col in range(9, 15):
        set_cell(ws, 28, col, 225, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Recurring option exercise proceeds net of withholding [ASSUMPTION]")

    # Row 29: Debt Issuance / (Repayment), Net
    # FY22: -$3,022M (debt retirement & ext), FY23: $0, FY24: -$500M, FY25: $0, FY26: $0, LTM: -$1,000M (Sept 2026 maturity!)
    debt_cf_hist = [-3022, 0, -500, 0, 0, -1000]
    set_cell(ws, 29, 1, "Proceeds / (Repayment) of Long-Term Debt, Net", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 29, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(debt_cf_hist):
        set_cell(ws, 29, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 10-K; Q3 FY27 paid down $1.0B 2.25% Senior Notes matured Sept 15, 2026")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        prev = "G" if j == 0 else get_column_letter(col - 1)
        # Links directly to ΔTotal Funded Debt on Balance Sheet (Row 27 + Row 31)!
        set_cell(ws, 29, col,
                 f"=('Balance Sheet'!{cl}27+'Balance Sheet'!{cl}31)-('Balance Sheet'!{prev}27+'Balance Sheet'!{prev}31)",
                 F_LINK, fmt=FMT_CURR, border=B_DATA)

    # Row 30: Net Cash Used in Financing Activities (CFF)
    set_cell(ws, 30, 1, "Net Cash (Used in) Financing Activities (CFF)", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 30, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 30, col, f"=SUM({cl}26:{cl}29)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 31: Effect of Exchange Rate Changes on Cash
    fx_hist = [-52, -58, -2, -66, 120, -18]
    set_cell(ws, 31, 1, "Effect of Exchange Rate Changes on Cash", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 31, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(fx_hist):
        set_cell(ws, 31, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 10-K & Q3 FY27 Release")
    for col in range(9, 15):
        set_cell(ws, 31, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Zero FX cash effect assumed in forecast [ASSUMPTION]")

    # Row 32: Net Increase / (Decrease) in Cash & Cash Equivalents
    set_cell(ws, 32, 1, "Net Increase / (Decrease) in Cash & Cash Equivalents", F_FORMULA_BOLD, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 32, 2, "$M", F_NOTE, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 32, col, f"={cl}17+{cl}21+{cl}30+{cl}31", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

    # Row 33: Beginning Cash & Cash Equivalents
    # FY22 Beg Cash = 10468 -> wait: 10468 + (3057 - 1046 - 6200 - 52) = 10468 - 4241 = 6227! Exact!
    set_cell(ws, 33, 1, "Beginning Cash & Cash Equivalents", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 33, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    set_cell(ws, 33, 3, 10468, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="FY21 ending / FY22 beginning cash per FY22 10-K")
    for col in range(4, 8):
        prev = get_column_letter(col - 1)
        set_cell(ws, 33, col, f"={prev}34", F_FORMULA, fmt=FMT_CURR, border=B_DATA)
    # Col H (LTM Q3 FY27) beginning cash = Q3 FY26 ending cash ($4,640M per Q3 FY27 Release!)
    set_cell(ws, 33, 8, 4640, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Cash as of Nov 1, 2025 (Q3 FY26) per Q3 FY27 Earnings Release")
    # Col I (FY27E) beginning cash = FY26A ending cash (Col G)!
    set_cell(ws, 33, 9, "=G34", F_FORMULA, fmt=FMT_CURR, border=B_DATA)
    for col in range(10, 15):
        prev = get_column_letter(col - 1)
        set_cell(ws, 33, col, f"={prev}34", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 34: Ending Cash & Cash Equivalents (ties to Balance Sheet!Row 7)
    set_cell(ws, 34, 1, "Ending Cash & Cash Equivalents", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 34, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 34, col, f"={cl}33+{cl}32", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 35: Memo — Net Change in Operating Working Capital (used in DCF UFCF!)
    # Defined as ΔNWC = ΔAR + ΔInv + ΔPrepaids - ΔAP - ΔAccrued (= -SUM(CF Rows 11:15), positive = cash outflow!)
    set_cell(ws, 35, 1, "Memo: Net Working Capital Investment (ΔNWC; + = Cash Outflow)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 35, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 35, col, f"=-SUM({cl}11:{cl}15)", F_FORMULA_ITAL, fmt=FMT_CURR, border=B_DATA)

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 11
    for col in range(3, 15):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.freeze_panes = "C5"
    return ws


def build_balance_sheet_tab(wb):
    """Tab 4: Integrated Balance Sheet (FY22A-FY26A, Q3 FY27A, FY27E-FY32E) with exact 0.00 Balance Check."""
    ws = wb.create_sheet("Balance Sheet", 3)
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 14,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Audited FY22-FY26 10-Ks, Q3 FY27A (Oct 31, 2026), FY27E-FY32E Forecast"
    )
    setup_3s_headers(ws, 4, HEADERS_BS)

    # ASSETS
    style_section(ws, 5, 14, "ASSETS")
    # Row 6: Working capital drivers / sub-header note
    # Row 7: Cash and Cash Equivalents (FY22-FY26 + Q3 FY27 actuals; Forecast linked to CF!Row 34)
    cash_hist = [6227, 5477, 5600, 5335, 6230, 4610]
    set_cell(ws, 7, 1, "Cash and Cash Equivalents", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 7, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(cash_hist):
        set_cell(ws, 7, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Earnings Release")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 7, col, f"='Cash Flow Statement'!{cl}34", F_LINK_BOLD, fmt=FMT_CURR, border=B_DATA)

    # Row 8: Accounts Receivable, Net (DSO = 3.6 days in forecast, matching FY26 602/60372*365 = 3.64d)
    # Note: Q3 FY27 condensed BS combines AR + Other CA = 1,511 -> split AR 630 / Prepaids & OthCA 881 (total 1,511 exact!)
    ar_hist = [518, 563, 529, 549, 602, 630]
    set_cell(ws, 8, 1, "Accounts Receivable, Net", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 8, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ar_hist):
        set_cell(ws, 8, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="FY22-FY26 audited 10-K; Q3 FY27 AR+Prepaids combined ($1,511M) split 630/881 [ASSUMPTION on Q3 split]")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 8, col, f"='Income Statement'!{cl}6*(3.6/365)", F_FORMULA, fmt=FMT_CURR, border=B_DATA, comment="Modeled at 3.6 DSO (FY26 actual = 3.64d) [ASSUMPTION]")

    # Row 9: Merchandise Inventories (DIO = 63.0 days in forecast, matching FY26 7297/41679*365 = 63.9d)
    inv_hist = [5962, 5819, 5965, 6421, 7297, 9840]
    set_cell(ws, 9, 1, "Merchandise Inventories", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 9, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(inv_hist):
        set_cell(ws, 9, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release (Q3 reflects seasonal holiday inventory peak of $9,840M)")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 9, col, f"='Income Statement'!{cl}8*(63.0/365)", F_FORMULA, fmt=FMT_CURR, border=B_DATA, comment="Modeled at 63.0 DIO (FY26 actual = 63.9d) [ASSUMPTION]")

    # Row 10: Prepaid Expenses, Taxes Recoverable & Other Current Assets
    oca_hist = [552, 597, 570, 686, 1073, 881]
    set_cell(ws, 10, 1, "Prepaid Expenses & Other Current Assets", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 10, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(oca_hist):
        set_cell(ws, 10, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 10, col, f"='Income Statement'!{cl}6*0.017", F_FORMULA, fmt=FMT_CURR, border=B_DATA, comment="Modeled at 1.7% of Net Sales [ASSUMPTION]")

    # Row 11: Total Current Assets
    set_cell(ws, 11, 1, "Total Current Assets", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 11, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 11, col, f"=SUM({cl}7:{cl}10)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 12: Net Property at Cost (Prior Net PP&E + CapEx - D&A)
    ppe_hist = [5271, 5783, 6571, 7346, 8220, 8762]
    set_cell(ws, 12, 1, "Net Property at Cost (Net PP&E)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 12, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ppe_hist):
        set_cell(ws, 12, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        prev = "G" if j == 0 else get_column_letter(col - 1)
        # Note CF!Row 19 (CapEx) is negative, CF!Row 8 (D&A) is positive -> Net PP&E = Prior - CapEx(neg) - D&A
        set_cell(ws, 12, col, f"={prev}12-'Cash Flow Statement'!{cl}19-'Cash Flow Statement'!{cl}8", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 13: Operating Lease Right-of-Use (ROU) Assets
    rou_hist = [8854, 9086, 9396, 9641, 10330, 11235]
    set_cell(ws, 13, 1, "Operating Lease Right-of-Use Assets", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 13, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(rou_hist):
        set_cell(ws, 13, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release (ASC 842)")
    for j in range(6):
        col = 9 + j
        prev = "G" if j == 0 else get_column_letter(col - 1)
        scol = get_column_letter(3 + j)
        # Grows with consolidated store unit growth (Scenarios!Row 59)
        set_cell(ws, 13, col, f"={prev}13*(1+Scenarios!{scol}59)", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 14: Goodwill
    gw_hist = [97, 97, 95, 94, 96, 97]
    set_cell(ws, 14, 1, "Goodwill", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 14, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(gw_hist):
        set_cell(ws, 14, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
    for j in range(6):
        col = 9 + j
        prev = "G" if j == 0 else get_column_letter(col - 1)
        set_cell(ws, 14, col, f"={prev}14", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 15: Other Non-Current Assets (incl. Non-Current DTA & Equity Method Investments: MOS $218M + BFL $348M = $566M)
    onca_hist = [981, 927, 1021, 1677, 1919, 2004]
    set_cell(ws, 15, 1, "Other Assets (incl. Equity Investments MOS/BFL & DTA)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 15, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(onca_hist):
        set_cell(ws, 15, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="FY26 $1,919M = $1,772M Other Assets (incl. $218M MOS + $348M BFL equity investments) + $147M Non-Current DTA")
    for j in range(6):
        col = 9 + j
        prev = "G" if j == 0 else get_column_letter(col - 1)
        set_cell(ws, 15, col, f"={prev}15", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 16: Total Non-Current Assets
    set_cell(ws, 16, 1, "Total Non-Current Assets", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 16, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 16, col, f"=SUM({cl}12:{cl}15)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 17: TOTAL ASSETS
    set_cell(ws, 17, 1, "TOTAL ASSETS", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 17, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 17, col, f"={cl}11+{cl}16", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    # LIABILITIES & SHAREHOLDERS' EQUITY
    style_section(ws, 23, 14, "LIABILITIES & SHAREHOLDERS' EQUITY")
    # Row 24: Accounts Payable (DPO = 40.5 days in forecast, matching FY26 4575/41679*365 = 40.1d)
    ap_hist = [4465, 3794, 3862, 4257, 4575, 6258]
    set_cell(ws, 24, 1, "Accounts Payable", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 24, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ap_hist):
        set_cell(ws, 24, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 24, col, f"='Income Statement'!{cl}8*(40.5/365)", F_FORMULA, fmt=FMT_CURR, border=B_DATA, comment="Modeled at 40.5 DPO (FY26 actual = 40.1d) [ASSUMPTION]")

    # Row 25: Accrued Expenses, Taxes Payable & Other Current Liabilities
    acc_hist = [4426, 4401, 4969, 5115, 6061, 6091]
    set_cell(ws, 25, 1, "Accrued Expenses & Other Current Liabilities", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 25, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(acc_hist):
        set_cell(ws, 25, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Includes accrued compensation, gift cards, and taxes payable")
    for col in range(9, 15):
        cl = get_column_letter(col)
        set_cell(ws, 25, col, f"='Income Statement'!{cl}6*0.098", F_FORMULA, fmt=FMT_CURR, border=B_DATA, comment="Modeled at 9.8% of Net Sales (FY26 = 10.0%, FY25 = 9.1%) [ASSUMPTION]")

    # Row 26: Current Portion of Operating Lease Liabilities
    ollc_hist = [1577, 1610, 1620, 1636, 1726, 1734]
    set_cell(ws, 26, 1, "Current Portion of Operating Lease Liabilities", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 26, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ollc_hist):
        set_cell(ws, 26, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="ASC 842 current operating lease liability; excluded from funded debt")
    for j in range(6):
        col = 9 + j
        prev = "G" if j == 0 else get_column_letter(col - 1)
        scol = get_column_letter(3 + j)
        set_cell(ws, 26, col, f"={prev}26*(1+Scenarios!{scol}59)", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 27: Current Portion of Long-Term Debt (Funded)
    std_hist = [0, 500, 0, 0, 999, 0]
    set_cell(ws, 27, 1, "Current Portion of Long-Term Debt (Funded)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 27, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(std_hist):
        set_cell(ws, 27, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="FY26 $999M 2.25% notes due Sept 15, 2026 — paid off in full in Q3 FY27!")
    for col in range(9, 15):
        set_cell(ws, 27, col, 0, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Remaining notes refinanced cleanly at maturity [ASSUMPTION]")

    # Row 28: Total Current Liabilities
    set_cell(ws, 28, 1, "Total Current Liabilities", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 28, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 28, col, f"=SUM({cl}24:{cl}27)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 30: Long-Term Operating Lease Liabilities
    # Note: To guarantee exact zero net operating lease CF in forecast (ΔROU = ΔOLL_total),
    # OLL_NC = Prior OLL_NC + (ROU_t - ROU_{t-1}) - (OLL_C_t - OLL_C_{t-1})!
    ollnc_hist = [7576, 7775, 8060, 8276, 8894, 9811]
    set_cell(ws, 30, 1, "Long-Term Operating Lease Liabilities", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 30, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ollnc_hist):
        set_cell(ws, 30, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="ASC 842 non-current operating lease liability; excluded from funded debt")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        prev = "G" if j == 0 else get_column_letter(col - 1)
        set_cell(ws, 30, col, f"={prev}30+({cl}13-{prev}13)-({cl}26-{prev}26)", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 31: Long-Term Debt (Funded)
    ltd_hist = [3355, 2859, 2862, 2866, 1870, 1872]
    set_cell(ws, 31, 1, "Long-Term Debt (Funded, Ex-Leases)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 31, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(ltd_hist):
        set_cell(ws, 31, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Note J FY26 10-K & Q3 FY27 Release: 2028 ($500M 1.15%), 2030 ($496M 3.875%), 2031 ($500M 1.60%), 2050 ($383M 4.50%)")
    for col in range(9, 15):
        set_cell(ws, 31, col, 1872, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                 comment="Maintained at $1,872M post-Sept 2026 $1.0B note repayment [ASSUMPTION]")

    # Row 32: Other Long-Term Liabilities & Non-Current Deferred Taxes
    oncl_hist = [1060, 1046, 1072, 1206, 1452, 1560]
    set_cell(ws, 32, 1, "Other Long-Term Liabilities & Non-Current Deferred Taxes", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 32, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate(oncl_hist):
        set_cell(ws, 32, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Includes deferred comp, uncertain tax positions & non-current DTL")
    for j in range(6):
        col = 9 + j
        prev = "G" if j == 0 else get_column_letter(col - 1)
        set_cell(ws, 32, col, f"={prev}32", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    # Row 33: Total Non-Current Liabilities
    set_cell(ws, 33, 1, "Total Non-Current Liabilities", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 33, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 33, col, f"=SUM({cl}30:{cl}32)", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 34: TOTAL LIABILITIES
    set_cell(ws, 34, 1, "Total Liabilities", F_FORMULA_BOLD, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 34, 2, "$M", F_NOTE, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 34, col, f"={cl}28+{cl}33", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

    # Row 35: Total Shareholders' Equity (Roll-Forward in Forecast: Prior Eq + NI + SBC + StockIss + Buybacks(neg) + Divs(neg))
    eq_hist = [6003, 6364, 7302, 8393, 10190, 10733]
    set_cell(ws, 35, 1, "Total Shareholders' Equity", F_FORMULA_BOLD, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 35, 2, "$M", F_NOTE, fill=FILL_SUBHDR, border=B_SUBTOTAL, align=AL_CENTER)
    for i, v in enumerate(eq_hist):
        set_cell(ws, 35, 3 + i, v, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_SUBTOTAL, comment="Source: FY22-FY26 Form 10-K & Q3 FY27 Release (TJX retires all repurchased shares)")
    for j in range(6):
        col = 9 + j
        cl = get_column_letter(col)
        prev = "G" if j == 0 else get_column_letter(col - 1)
        # Equity roll-forward links 100% cleanly to IS NI & CF SBC/Issuance/Buybacks/Dividends!
        set_cell(ws, 35, col,
                 f"={prev}35+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}28+'Cash Flow Statement'!{cl}26+'Cash Flow Statement'!{cl}27",
                 F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Row 36: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    set_cell(ws, 36, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 36, 2, "$M", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 36, col, f"={cl}34+{cl}35", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 38: MANDATORY BALANCE CHECK (= Total Assets - Total L&E = 0.00 every period!)
    set_cell(ws, 38, 1, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", F_FORMULA_BOLD, fill=FILL_LIGHT_GREEN, border=B_BOX, align=AL_LEFT)
    set_cell(ws, 38, 2, "Check", F_NOTE, fill=FILL_LIGHT_GREEN, border=B_BOX, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 38, col, f"={cl}17-{cl}36", F_FORMULA_BOLD, fmt="$#,##0.00;($#,##0.00);\"0.00\"", fill=FILL_LIGHT_GREEN, border=B_BOX)

    # Memo Balance Sheet Metrics (Rows 40..43)
    style_section(ws, 40, 14, "MEMO: CAPITAL STRUCTURE & LIQUIDITY METRICS (EX-ASC 842 OPERATING LEASES)")
    set_cell(ws, 41, 1, "Total Funded Gross Debt (Short-Term + Long-Term)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 41, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 41, col, f"={cl}27+{cl}31", F_FORMULA, fmt=FMT_CURR, border=B_DATA)

    set_cell(ws, 42, 1, "Net Debt / (Net Cash) — Funded Debt Less Cash", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 42, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 42, col, f"={cl}41-{cl}7", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)

    set_cell(ws, 43, 1, "Memo: Total Operating Lease Liabilities (ASC 842, Excl. from Funded Debt)", F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 43, 2, "$M", F_NOTE, border=B_DATA, align=AL_CENTER)
    for col in range(3, 15):
        cl = get_column_letter(col)
        set_cell(ws, 43, col, f"={cl}26+{cl}30", F_FORMULA_ITAL, fmt=FMT_CURR, border=B_DATA)

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 11
    for col in range(3, 15):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.freeze_panes = "C5"
    return ws


def build_wacc_tab(wb):
    """Tab 6: Institutional Gross-Capitalization WACC Build (E + D + P, ex-ASC 842 operating leases)."""
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 6,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, Ex-ASC 842 Leases) | Market Data as of Nov 27, 2026"
    )

    # Section 1: Cost of Equity (CAPM)
    style_section(ws, 4, 6, "1. COST OF EQUITY (CAPM)")
    set_cell(ws, 5, 1, "Component", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, 5, 2, "Symbol", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 5, 3, "Value", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_RIGHT)
    ws.merge_cells("D5:F5")
    set_cell(ws, 5, 4, "Source & Methodology Notes", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    capm_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf",   0.0493, FMT_PCT2, F_INPUT, FILL_INPUT,
         "Source: U.S. 10-Year Treasury Yield as of Nov 27, 2026 (4.933% Morningstar/Dow Jones; 4.94% ^TNX)"),
        (7,  "Raw 5-Year Monthly Equity Beta",               "β_raw",0.587,  "0.000",  F_INPUT, FILL_INPUT,
         "Source: Yahoo Finance 5-Year Monthly Beta vs. S&P 500 as of Nov 27, 2026"),
        (8,  "Blume-Adjusted Beta (0.67 × Raw + 0.33 × 1.0)","β_adj","=0.67*C7+0.33*1", "0.000", F_FORMULA, None,
         "Institutional Bloomberg/Blume mean-reversion adjustment toward market beta of 1.00 [ASSUMPTION]"),
        (9,  "Equity Risk Premium (Forward U.S. ERP)",       "ERP",  0.0500, FMT_PCT2, F_INPUT, FILL_INPUT,
         "Institutional forward U.S. Equity Risk Premium (Damodaran / Kroll range 4.5%-5.5%) [ASSUMPTION]"),
        (10, "Cost of Equity (Ke = Rf + β_adj × ERP)",       "Ke",   "=C6+C8*C9", FMT_PCT2, F_FORMULA_BOLD, FILL_TOTAL,
         "CAPM Cost of Equity"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, note in capm_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r == 10 else F_FORMULA, fill=fl, border=B_SUBTOTAL if r == 10 else B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, sym, F_NOTE, fill=fl, border=B_SUBTOTAL if r == 10 else B_DATA, align=AL_CENTER)
        set_cell(ws, r, 3, val, fnt, fmt=fmt, fill=fl, border=B_SUBTOTAL if r == 10 else B_DATA, comment=note if fnt == F_INPUT else None)
        ws.merge_cells(f"D{r}:F{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=B_SUBTOTAL if r == 10 else B_DATA, align=AL_LEFT)

    # Section 2: Cost of Debt & Preferred Stock
    style_section(ws, 12, 6, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    debt_rows = [
        (13, "Credit Spread (S&P 'A' Stable / Moody's 'A2' Senior Unsecured)", "Spread", 0.0075, FMT_PCT2, F_INPUT, FILL_INPUT,
         "Source: S&P affirmed 'A' / Moody's 'A2' (Mar 16, 2026); ~75 bps 10Y A-rated corporate spread [ASSUMPTION]"),
        (14, "Pre-Tax Marginal Cost of Debt (Kd = Rf + Spread)",               "Kd",     "=C6+C13", FMT_PCT2, F_FORMULA, None,
         "Marginal market borrowing rate (preferred over 2.57% legacy historical coupon)"),
        (15, "Marginal Corporate Tax Rate",                                    "Tax",    0.2500, FMT_PCT2, F_INPUT, FILL_INPUT,
         "U.S. federal + blended state/foreign statutory marginal tax rate (FY26 effective = 24.7%) [ASSUMPTION]"),
        (16, "After-Tax Cost of Debt (Kd × (1 - Tax))",                        "Kd_AT",  "=C14*(1-C15)", FMT_PCT2, F_FORMULA_BOLD, FILL_TOTAL,
         "Tax-adjusted cost of funded corporate debt"),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)",                   "Kp",     0.0000, FMT_PCT2, F_INPUT, FILL_INPUT,
         "TJX has $0 preferred stock issued (5M authorized, 0 issued per FY26 10-K)"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, note in debt_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r == 16 else F_FORMULA, fill=fl, border=B_SUBTOTAL if r == 16 else B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, sym, F_NOTE, fill=fl, border=B_SUBTOTAL if r == 16 else B_DATA, align=AL_CENTER)
        set_cell(ws, r, 3, val, fnt, fmt=fmt, fill=fl, border=B_SUBTOTAL if r == 16 else B_DATA, comment=note if fnt == F_INPUT else None)
        ws.merge_cells(f"D{r}:F{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=B_SUBTOTAL if r == 16 else B_DATA, align=AL_LEFT)

    # Section 3: Gross Capitalization Weights (E + D + P) — strictly 0%-100%, sum = 100%
    style_section(ws, 19, 6, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP E + FUNDED GROSS DEBT D + PREFERRED P)")
    cap_rows = [
        (20, "Market Value of Equity (Market Cap, E)",           "E",      "=DCF!C14", FMT_CURR, F_LINK, None,
         "Linked live to DCF!C14 (Nov 27, 2026 Price $143.77 × TSM Diluted Shares 1,108.5M)"),
        (21, "Total Funded Gross Debt (D, Ex-ASC 842 Leases)",   "D",      "=DCF!C15", FMT_CURR, F_LINK, None,
         "Linked live to DCF!C15 (Q3 FY27 Funded Debt $1,872M post Sept 2026 $1.0B note payoff)"),
        (22, "Preferred Stock (P)",                              "P",      "=DCF!C16", FMT_CURR, F_LINK, None,
         "Linked live to DCF!C16 ($0M issued)"),
        (23, "Total Gross Capitalization (E + D + P)",           "E+D+P",  "=SUM(C20:C22)", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR,
         "Gross capitalization basis — never Net Debt/EV (avoids negative debt weight for net-cash TJX)"),
        (24, "Equity Weight (E / (E + D + P))",                  "We",     "=C20/C23", FMT_PCT2, F_FORMULA, None, "Bounded 0%-100%"),
        (25, "Debt Weight (D / (E + D + P))",                    "Wd",     "=C21/C23", FMT_PCT2, F_FORMULA, None, "Bounded 0%-100%"),
        (26, "Preferred Weight (P / (E + D + P))",               "Wp",     "=C22/C23", FMT_PCT2, F_FORMULA, None, "Bounded 0%-100%"),
        (27, "Capitalization Weight Sum Check (= 100.00%)",      "Check",  "=SUM(C24:C26)", FMT_PCT2, F_FORMULA_BOLD, FILL_LIGHT_GREEN, "Must equal 100.00%"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, note in cap_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (23, 27) else F_FORMULA, fill=fl, border=B_SUBTOTAL if r in (23, 27) else B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, sym, F_NOTE, fill=fl, border=B_SUBTOTAL if r in (23, 27) else B_DATA, align=AL_CENTER)
        set_cell(ws, r, 3, val, fnt, fmt=fmt, fill=fl, border=B_SUBTOTAL if r in (23, 27) else B_DATA)
        ws.merge_cells(f"D{r}:F{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=B_SUBTOTAL if r in (23, 27) else B_DATA, align=AL_LEFT)

    # Section 4: WACC Output (Row 29 — named DCF_WACC!)
    style_section(ws, 29, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws, 30, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 30, 2, "WACC", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 30, 3, "=C24*C10+C25*C16+C26*C17", F_FORMULA_BOLD, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_TOTAL)
    ws.merge_cells("D30:F30")
    set_cell(ws, 30, 4, "Single authoritative WACC linked into DCF!C20 and named DCF_WACC", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")

    widths = [48, 10, 16, 22, 22, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def build_dcf_tab(wb):
    """Tab 7: Integrated Live-Formula DCF Valuation (Mid-Year UFCF & Perpetuity TV, End-of-Year Exit TV, Live SUMPRODUCT 5x5 Grids)."""
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 8,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Linked Live to 3-Statement Model & Single Scenarios!Case Selector | USD Millions (except Per-Share)"
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector — reads single workbook Case on Scenarios!)
    set_cell(ws, 4, 1, "Active Scenario (Linked to Scenarios!C4)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_BOX, align=AL_LEFT)
    set_cell(ws, 4, 2, "=Case", F_LINK_BOLD, fmt="0", fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)
    set_cell(ws, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_BOX, align=AL_CENTER)
    ws.merge_cells("D4:H4")
    set_cell(ws, 4, 4, "Explicit UFCFs linked live from FY2028E-FY2032E (5 full forward years post-FY27E); Equity Bridge as of Q3 FY27A (Oct 31, 2026).", F_NOTE, fill=FILL_BANNER_WARN, border=B_BOX, align=AL_LEFT)

    # Section 1: Market Snapshot, TSM Diluted Shares & Equity Bridge Inputs (Rows 6..21)
    style_section(ws, 6, 8, "1. MARKET DATA, TREASURY STOCK METHOD (TSM) DILUTED SHARES & BRIDGE INPUTS")
    market_rows = [
        (7,  "Current Share Price (NYSE: TJX, Close Nov 27, 2026)",   143.77,  FMT_EPS,  F_INPUT_BOLD, FILL_INPUT,
         "Source: NYSE closing price Nov 27, 2026 ($143.77 verified via Yahoo Finance & Macrotrends)"),
        (8,  "Basic Shares Outstanding (Est. Oct 31, 2026, M)",       1094.00, FMT_DEC1, F_INPUT, FILL_INPUT,
         "Source: Q2 FY27 10-Q cover page (1,099.97M as of Aug 21, 2026) less 7.3M Q3 buybacks + ~1.3M issuances [ASSUMPTION]"),
        (9,  "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive, M)",   1.805,   "#,##0.000", F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K Note H (947K RSUs + 858K PSUs = 1,805K non-vested awards)"),
        (10, "Vested & Expected-to-Vest Stock Options (M)",           28.00,   FMT_DEC1, F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K Note H (21M exercisable + 7M expected to vest = 28M)"),
        (11, "Weighted Average Option Exercise Price (WAEP, $/Sh)",   78.38,   FMT_EPS,  F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K Note H ($78.38 WAEP on 28M vested/expected-to-vest options)"),
        (12, "Net Dilutive Option Shares (Treasury Stock Method, M)", "=IF(C7>C11,C10-(C10*C11/C7),0)", FMT_DEC1, F_FORMULA, None,
         "TSM: Options - (Options × WAEP / Current Share Price)"),
        (13, "Fully Diluted Shares Outstanding (TSM, M)",             "=C8+C9+C12", FMT_DEC1, F_FORMULA_BOLD, FILL_SUBHDR,
         "Reconciles within 0.04% of TJX reported Q3 FY27 diluted shares (1,109M)"),
        (14, "Implied Equity Market Capitalization ($M)",             "=C7*C13", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR,
         "Market Cap (E) linked into WACC!C20"),
        (15, "Total Funded Gross Debt (Q3 FY27A, Ex-ASC 842 Leases)", "='Balance Sheet'!H27+'Balance Sheet'!H31", FMT_CURR, F_LINK, None,
         "Linked to Balance Sheet!H27+H31 ($1,872M post Sept 2026 $1.0B note payoff; ASC 842 leases excluded per DCF standard)"),
        (16, "Preferred Stock ($M)",                                  0,       FMT_CURR, F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K ($0 issued)"),
        (17, "Non-Controlling Interest ($M)",                         0,       FMT_CURR, F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K & Q3 FY27 Release ($0 NCI)"),
        (18, "Cash & Cash Equivalents (Q3 FY27A, $M)",                "='Balance Sheet'!H7", FMT_CURR, F_LINK, None,
         "Linked to Balance Sheet!H7 ($4,610M as of Oct 31, 2026)"),
        (19, "Equity Method Investments — Grupo Axo MOS + Brands For Less ($M)", 566, FMT_CURR, F_INPUT, FILL_INPUT,
         "Source: FY2026 Form 10-K Note A ($218M MOS 49% JV + $348M BFL 35% stake; carrying value added in equity bridge)"),
        (20, "Discount Rate (WACC — Linked to WACC!C30)",             "=WACC!C30", FMT_PCT2, F_LINK_BOLD, FILL_TOTAL,
         "Single authoritative WACC linked live from WACC sheet"),
    ]
    for r, lbl, val, fmt, fnt, fl, note in market_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (13, 14, 20) else F_FORMULA, fill=fl, border=B_SUBTOTAL if r in (13, 14, 20) else B_DATA, align=AL_LEFT)
        set_cell(ws, r, 3, val, fnt, fmt=fmt, fill=fl, border=B_SUBTOTAL if r in (13, 14, 20) else B_DATA,
                 comment=note if fnt in (F_INPUT, F_INPUT_BOLD) else None)
        ws.merge_cells(f"D{r}:H{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=B_SUBTOTAL if r in (13, 14, 20) else B_DATA, align=AL_LEFT)

    # Section 2: Terminal Value Parameters (Linked from Scenarios!65:66 so validate_dcf.py sees all 3 scenarios on DCF!)
    style_section(ws, 22, 8, "2. TERMINAL VALUE ASSUMPTIONS BY SCENARIO (LINKED FROM SCENARIOS TAB)")
    set_cell(ws, 23, 1, "Terminal Parameter", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, 23, 3, "Bear", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 23, 4, "Base", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 23, 5, "Bull", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 23, 6, "Active Case", F_COL_HDR, fill=FILL_TOTAL, border=B_HDR, align=AL_CENTER)
    ws.merge_cells("G23:H23")
    set_cell(ws, 23, 7, "Notes", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    # Row 24: Terminal Growth Rate (g)
    set_cell(ws, 24, 1, "Terminal Growth Rate (g)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 24, 3, "=Scenarios!C65", F_LINK, fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws, 24, 4, "=Scenarios!D65", F_LINK, fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws, 24, 5, "=Scenarios!E65", F_LINK, fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws, 24, 6, "=Scenarios!F65", F_LINK_BOLD, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_DATA)
    ws.merge_cells("G24:H24")
    set_cell(ws, 24, 7, "Strictly < WACC & <= 3.5%", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Row 25: Exit EV/EBITDA Multiple
    set_cell(ws, 25, 1, "Terminal Exit EV/EBITDA Multiple", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 25, 3, "=Scenarios!C66", F_LINK, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 25, 4, "=Scenarios!D66", F_LINK, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 25, 5, "=Scenarios!E66", F_LINK, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 25, 6, "=Scenarios!F66", F_LINK_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_DATA)
    ws.merge_cells("G25:H25")
    set_cell(ws, 25, 7, "Cross-checked vs. off-price peers", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Named ranges on DCF for validate_dcf.py!
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF!$C$24")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF!$D$24")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF!$E$24")
    add_defined_name(wb, "TerminalGrowth",      "DCF!$F$24")

    # Section 3: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (FY2028E-FY2032E, Cols C..G)
    # Note: Cols J..N on Income Statement & Cash Flow Statement correspond to FY2028E..FY2032E!
    style_section(ws, 27, 8, "3. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — FY2028E TO FY2032E (MID-YEAR CONVENTION)")
    dcf_years = ["FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
    set_cell(ws, 28, 1, "UFCF Line Item ($M)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)
    set_cell(ws, 28, 2, "Unit", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    for j, yr in enumerate(dcf_years):
        set_cell(ws, 28, 3 + j, yr, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 28, 8, "5Y Sum / Avg", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)

    # Row 29: Revenue
    # Row 30: Operating Income (GAAP EBIT — SBC retained as real operating expense!)
    # Row 31: EBIT Margin %
    # Row 32: Less: Cash Taxes on EBIT (EBIT * Marginal Tax Rate WACC!$C$15)
    # Row 33: NOPAT (EBIAT)
    # Row 34: Plus: Depreciation & Amortization
    # Row 35: Memo: GAAP EBITDA (= EBIT + D&A)
    # Row 36: Less: Capital Expenditures (positive outflow subtracted)
    # Row 37: Less: Net Working Capital Investment (ΔNWC; positive = cash outflow)
    # Row 38: Unlevered Free Cash Flow (UFCF)
    # Row 39: Mid-Year Discount Period (t - 0.5)
    # Row 40: Discount Factor (= 1 / (1 + WACC)^Period)
    # Row 41: Present Value of Explicit UFCF

    ufcf_meta = [
        (29, "Consolidated Net Sales",                              "$M", FMT_CURR, F_LINK,         None, B_DATA),
        (30, "Operating Income (GAAP EBIT — SBC Expensed)",         "$M", FMT_CURR, F_LINK_BOLD,    None, B_DATA),
        (31, "EBIT Margin (%)",                                     "%",  FMT_PCT,  F_FORMULA_ITAL, None, B_DATA),
        (32, "Less: Cash Taxes on EBIT (at Marginal Tax Rate)",     "$M", FMT_CURR, F_FORMULA,      None, B_DATA),
        (33, "Net Operating Profit After Tax (NOPAT)",              "$M", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (34, "Plus: Depreciation & Amortization (D&A)",             "$M", FMT_CURR, F_LINK,         None, B_DATA),
        (35, "Memo: GAAP EBITDA (EBIT + D&A)",                      "$M", FMT_CURR, F_FORMULA_BOLD, None, B_DATA),
        (36, "Less: Capital Expenditures (CapEx)",                  "$M", FMT_CURR, F_LINK,         None, B_DATA),
        (37, "Less: Increase / (Decrease) in Net Working Capital",  "$M", FMT_CURR, F_LINK,         None, B_DATA),
        (38, "Unlevered Free Cash Flow (UFCF)",                     "$M", FMT_CURR, F_FORMULA_BOLD, FILL_TOTAL, B_TOTAL),
        (39, "Mid-Year Discount Period (t - 0.5)",                  "Yrs","0.0",    F_INPUT,        FILL_INPUT, B_DATA),
        (40, "Discount Factor (1 / (1 + WACC)^Period)",             "x",  "0.0000", F_FORMULA,      None, B_DATA),
        (41, "Present Value of Explicit UFCF",                      "$M", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
    ]
    for r, lbl, unit, fmt, fnt, fl, brd in ufcf_meta:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (30, 33, 35, 38, 41) else F_FORMULA, fill=fl, border=brd, align=AL_LEFT)
        set_cell(ws, r, 2, unit, F_NOTE, fill=fl, border=brd, align=AL_CENTER)

    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        src_col = get_column_letter(10 + j)  # J..N = FY2028E..FY2032E
        set_cell(ws, 29, col, f"='Income Statement'!{src_col}6",  F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 30, col, f"='Income Statement'!{src_col}15", F_LINK_BOLD, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 31, col, f"={cl}30/{cl}29",                  F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, 32, col, f"=-{cl}30*WACC!$C$15",             F_FORMULA, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 33, col, f"={cl}30+{cl}32",                  F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)
        set_cell(ws, 34, col, f"='Cash Flow Statement'!{src_col}8",  F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 35, col, f"={cl}30+{cl}34",                  F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)
        # Note CF!Row 19 (CapEx) is already negative outflow! Keep as negative so UFCF = NOPAT + DA + CapEx(neg) - ΔNWC!
        set_cell(ws, 36, col, f"='Cash Flow Statement'!{src_col}19", F_LINK, fmt=FMT_CURR, border=B_DATA)
        # CF!Row 35 is ΔNWC (+ = cash outflow), so negate for cash flow impact (- = cash outflow)
        set_cell(ws, 37, col, f"=-'Cash Flow Statement'!{src_col}35", F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 38, col, f"={cl}33+{cl}34+{cl}36+{cl}37",    F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 39, col, 0.5 + j,                            F_INPUT, fmt="0.0", fill=FILL_INPUT, border=B_DATA,
                 comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws, 40, col, f"=1/(1+$C$20)^{cl}39",             F_FORMULA, fmt="0.0000", border=B_DATA)
        set_cell(ws, 41, col, f"={cl}38*{cl}40",                  F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Col H (8): 5Y Sums / Avgs
    for r in (29, 30, 32, 33, 34, 35, 36, 37, 38, 41):
        set_cell(ws, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_TOTAL if r == 38 else None, border=B_SUBTOTAL if r in (33, 38, 41) else B_DATA)
    set_cell(ws, 31, 8, "=AVERAGE(C31:G31)", F_FORMULA_ITAL, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws, 39, 8, "-", F_NOTE, align=AL_CENTER, border=B_DATA)
    set_cell(ws, 40, 8, "-", F_NOTE, align=AL_CENTER, border=B_DATA)

    # Section 4: Valuation Bridge — Perpetuity Growth Method (Primary) & Exit Multiple Cross-Check (Side-by-Side or Stacked!)
    # Let's stack cleanly in Col C so every label is unambiguous for validate_dcf.py!
    style_section(ws, 43, 8, "4. INTRINSIC VALUATION BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)")
    perp_rows = [
        (44, "Sum of Present Value of Explicit UFCF (FY28E-FY32E)",     "=SUM(C41:G41)", FMT_CURR, F_FORMULA, None, B_DATA,
         "Mid-year discounted 5-year explicit cash flows"),
        (45, "Terminal Year UFCF (FY2032E)",                            "=G38", FMT_CURR, F_FORMULA, None, B_DATA,
         "Year 5 unlevered free cash flow"),
        (46, "Undiscounted Terminal Value (Gordon Growth)",             "=C45*(1+$F$24)/($C$20-$F$24)", FMT_CURR, F_FORMULA, None, B_DATA,
         "UFCF_5 × (1 + g) / (WACC - g)"),
        (47, "PV of Terminal Value (Mid-Year Perpetuity, N - 0.5 = 4.5)","=C46/(1+$C$20)^$G$39", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL,
         "Mid-year perpetuity discounting 1 / (1 + WACC)^(N - 0.5) — named PV_TerminalValue"),
        (48, "Implied Enterprise Value (Perpetuity Growth DCF)",        "=C44+C47", FMT_CURR, F_FORMULA_BOLD, FILL_TOTAL, B_SUBTOTAL,
         "PV of Explicit UFCF + PV of Terminal Value — named EnterpriseValue"),
        (49, "Terminal Value % of Implied Enterprise Value",            "=C47/C48", FMT_PCT, F_FORMULA_ITAL, None, B_DATA,
         "Mature-company diagnostic benchmark 50%-70%; higher % reflects TJX's 7,500-store multi-decade runway (disclosed, not tuned)"),
        (50, "Less: Total Funded Gross Debt (Ex-ASC 842 Leases)",       "=-C15", FMT_CURR, F_FORMULA, None, B_DATA,
         "Funded debt only ($1,872M); operating lease rent already expensed in UFCF"),
        (51, "Less: Preferred Stock & Non-Controlling Interest",        "=-(C16+C17)", FMT_CURR, F_FORMULA, None, B_DATA,
         "$0 Preferred Stock, $0 NCI"),
        (52, "Plus: Cash & Cash Equivalents (Q3 FY27A)",                "=C18", FMT_CURR, F_FORMULA, None, B_DATA,
         "$4,610M unrestricted cash as of Oct 31, 2026"),
        (53, "Plus: Equity Method Investments (MOS Mexico + BFL MENA)", "=C19", FMT_CURR, F_FORMULA, None, B_DATA,
         "Unconsolidated 49% Grupo Axo JV ($218M) + 35% Brands For Less ($348M) carrying value"),
        (54, "Implied Equity Value (Perpetuity Growth DCF)",            "=C48+C50+C51+C52+C53", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL,
         "Enterprise Value + Net Cash + Equity Investments"),
        (55, "Implied Share Price — Perpetuity Growth DCF ($)",         "=C54/C13", FMT_EPS, F_FORMULA_BOLD, FILL_TOTAL, B_TOTAL,
         "Implied Equity Value ÷ TSM Fully Diluted Shares (1,108.5M)"),
        (56, "Implied Upside / (Downside) vs. Current Price ($143.77)", "=(C55/C7)-1", FMT_PCT, F_FORMULA_BOLD, None, B_DATA,
         "Relative to Nov 27, 2026 closing price"),
        (57, "Implied Terminal Exit EV/EBITDA Multiple (Cross-Check)",  "=C46/G35", FMT_MULT, F_FORMULA_ITAL, None, B_DATA,
         "Undiscounted Perpetuity TV ÷ FY2032E EBITDA"),
    ]
    for r, lbl, fml, fmt, fnt, fl, brd, note in perp_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (47, 48, 54, 55) else F_FORMULA, fill=fl, border=brd, align=AL_LEFT)
        set_cell(ws, r, 3, fml, fnt, fmt=fmt, fill=fl, border=brd)
        ws.merge_cells(f"D{r}:H{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=brd, align=AL_LEFT)

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$47")
    add_defined_name(wb, "EnterpriseValue",  "DCF!$C$48")

    # Section 5: Valuation Bridge — Exit Multiple Method (Cross-Check, Strictly End-of-Year Discounting N = 5.0!)
    style_section(ws, 59, 8, "5. VALUATION BRIDGE — EXIT EV/EBITDA MULTIPLE METHOD (END-OF-YEAR DISCOUNTING N = 5.0)")
    exit_rows = [
        (60, "Terminal Year EBITDA (FY2032E)",                          "=G35", FMT_CURR, F_FORMULA, None, B_DATA,
         "Linked live to FY2032E GAAP EBITDA"),
        (61, "Applied Exit EV/EBITDA Multiple (Active Case)",           "=F25", FMT_MULT, F_FORMULA, None, B_DATA,
         "Bear 13.0x / Base 16.0x / Bull 18.0x"),
        (62, "Undiscounted Exit Multiple Terminal Value",               "=C60*C61", FMT_CURR, F_FORMULA, None, B_DATA,
         "FY2032E EBITDA × Exit Multiple"),
        (63, "PV of Exit Multiple TV (Strict End-of-Year, N = 5.0)",    "=C62/(1+$C$20)^($G$39+0.5)", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL,
         "Strictly end-of-year 1 / (1 + WACC)^5.0 (NEVER N - 0.5 for exit multiple TV)"),
        (64, "Implied Enterprise Value (Exit Multiple Method)",         "=C44+C63", FMT_CURR, F_FORMULA_BOLD, FILL_TOTAL, B_SUBTOTAL,
         "PV of Explicit UFCF + PV of Exit Multiple TV"),
        (65, "Implied Equity Value (Exit Multiple Method)",             "=C64+C50+C51+C52+C53", FMT_CURR, F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL,
         "Same net-cash & equity-investment bridge"),
        (66, "Implied Share Price — Exit Multiple DCF ($)",             "=C65/C13", FMT_EPS, F_FORMULA_BOLD, FILL_TOTAL, B_TOTAL,
         "Implied Equity Value ÷ TSM Fully Diluted Shares"),
        (67, "Implied Upside / (Downside) vs. Current Price ($143.77)", "=(C66/C7)-1", FMT_PCT, F_FORMULA_BOLD, None, B_DATA,
         "Relative to Nov 27, 2026 closing price"),
        (68, "Implied Perpetuity Growth Rate (from Exit Multiple)",     "=(C62*$C$20-C45)/(C62+C45)", FMT_PCT2, F_FORMULA_ITAL, None, B_DATA,
         "Implied perpetual growth rate consistent with Exit Multiple TV"),
    ]
    for r, lbl, fml, fmt, fnt, fl, brd, note in exit_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (63, 64, 65, 66) else F_FORMULA, fill=fl, border=brd, align=AL_LEFT)
        set_cell(ws, r, 3, fml, fnt, fmt=fmt, fill=fl, border=brd)
        ws.merge_cells(f"D{r}:H{r}")
        set_cell(ws, r, 4, note, F_NOTE, fill=fl, border=brd, align=AL_LEFT)

    # Section 6: Inline 5x5 Live-Formula Sensitivity Table 1 (WACC vs Terminal Growth Rate g)
    # Note: validate_dcf.py stops scanning rate rows when it encounters a sensitivity section header!
    style_section(ws, 70, 8, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)")
    set_cell(ws, 71, 2, "WACC \\ Terminal g", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    # Columns C..G (3..7): g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0% (centered on live $F$24!)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, off in enumerate(g_offsets):
        col = 3 + j
        f = f"=$F$24{off:+.4f}" if off != 0 else "=$F$24"
        set_cell(ws, 71, col, f, F_COL_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if off == 0 else FILL_SUBHDR, border=B_HDR, align=AL_CENTER)

    wacc_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(wacc_offsets):
        r = 72 + i
        wf = f"=$C$20{woff:+.4f}" if woff != 0 else "=$C$20"
        set_cell(ws, r, 2, wf, F_COL_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, border=B_BOX, align=AL_CENTER)
        for j, goff in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent live SUMPRODUCT formula matching mid-year UFCF + mid-year perpetuity TV + equity bridge!
            fml = (
                f'=IF($B{r}<={cl}$71,"NM",'
                f'(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$38*(1+{cl}$71)/($B{r}-{cl}$71))/(1+$B{r})^$G$39'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            set_cell(ws, r, col, fml,
                     F_FORMULA_BOLD if is_center else F_FORMULA,
                     fmt=FMT_EPS,
                     fill=FILL_TOTAL if is_center else None,
                     border=B_BOX, align=AL_RIGHT)

    # Section 7: Inline 5x5 Live-Formula Sensitivity Table 2 (WACC vs Exit EV/EBITDA Multiple)
    style_section(ws, 78, 8, "7. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws, 79, 2, "WACC \\ Exit Mult.", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f = f"=$F$25{moff:+.1f}" if moff != 0 else "=$F$25"
        set_cell(ws, 79, col, f, F_COL_HDR, fmt=FMT_MULT, fill=FILL_TOTAL if moff == 0 else FILL_SUBHDR, border=B_HDR, align=AL_CENTER)

    for i, woff in enumerate(wacc_offsets):
        r = 80 + i
        wf = f"=$C$20{woff:+.4f}" if woff != 0 else "=$C$20"
        set_cell(ws, r, 2, wf, F_COL_HDR, fmt=FMT_PCT2, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, border=B_BOX, align=AL_CENTER)
        for j, moff in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Strictly end-of-year ($G$39 + 0.5 = 5.0) for Exit Multiple TV!
            fml = (
                f'=(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$35*{cl}$79)/(1+$B{r})^($G$39+0.5)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            set_cell(ws, r, col, fml,
                     F_FORMULA_BOLD if is_center else F_FORMULA,
                     fmt=FMT_EPS,
                     fill=FILL_TOTAL if is_center else None,
                     border=B_BOX, align=AL_RIGHT)

    widths = [48, 16, 15, 15, 15, 15, 15, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C5"
    return ws


def build_comps_tab(wb):
    """Tab 8: Comparable Companies Analysis (7 Public Retail Peers, Ex-Lease EV Basis, Max/75th/Median/25th/Min)."""
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 16,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Nov 27, 2026 (Yahoo Finance); Funded Debt & Cash: Latest SEC EDGAR 10-Q/10-K (Ex-ASC 842 Operating Leases)"
    )

    headers = [
        "Company Name", "Ticker", "Sub-Sector", "Price ($)", "Market Cap ($M)",
        "Funded Debt ($M)", "Cash & STI ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "NTM EBITDA ($M)",
        "LTM EBITDA %", "NTM EV/Rev", "NTM EV/EBITDA", "NTM P/E"
    ]
    for c_idx, h in enumerate(headers, 1):
        set_cell(ws, 4, c_idx, h, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER if c_idx > 1 else AL_LEFT)
    ws.row_dimensions[4].height = 24

    # Peer inputs verified from yfinance (Nov 27, 2026) + SEC EDGAR (ex-ASC 842 operating leases!)
    # Format: (Name, Ticker, Group, Px, MCap, FundedDebt, Cash, LTMRev, NTMRev_est, LTMEBITDA, NTMEBITDA_est, FwdEPS, src_note)
    # Note: NTM Rev & NTM EBITDA derived cleanly from LTM actuals + consensus/historical growth rates [ASSUMPTION where consensus NTM unavailable]; FwdEPS directly from Yahoo Finance Nov 27, 2026!
    peers = [
        ("Ross Stores, Inc.",      "ROST", "Off-Price",    224.21,  71922,  1019,  4288,  25167,  26929,  4040,  4363,  9.01,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt/Cash: Q2 FY26 10-Q EDGAR; NTM Rev/EBITDA +7%/+8% [ASSUMPTION]"),
        ("Burlington Stores, Inc.","BURL", "Off-Price",    253.10,  15827,  1910,   395,  12435,  13492,  1437,  1619, 13.09,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt/Cash: Q3 FY26 10-Q EDGAR; NTM Rev/EBITDA +8.5%/+12.7% [ASSUMPTION]"),
        ("Five Below, Inc.",       "FIVE", "Off-Price/Val",215.14,  11844,     0,  1188,   5314,   5952,   820,   918, 11.12,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt $0 / Cash+STI $1,188M EDGAR; NTM Rev/EBITDA +12% [ASSUMPTION]"),
        ("Target Corporation",     "TGT",  "Mass Retail",  171.97,  77858, 15330,  4464, 109502, 113882,  8871,  9226,  9.78,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt/Cash: Q3 10-Q EDGAR; NTM Rev/EBITDA +4% [ASSUMPTION]"),
        ("Walmart Inc.",           "WMT",  "Mass Retail",  133.13,1059459, 39932, 13432, 745179, 782438, 48684, 51605,  3.23,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt EDGAR / Cash yfinance; NTM Rev/EBITDA +5%/+6% [ASSUMPTION]"),
        ("Costco Wholesale Corp.", "COST", "Warehouse",   1097.81, 486472,  6162, 21301, 303154, 327406, 14185, 15462, 25.04,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt/Cash+STI: FY26 10-K EDGAR; NTM Rev/EBITDA +8%/+9% [ASSUMPTION]"),
        ("Macy's, Inc.",           "M",    "Dept Store",    24.42,   6378,  2433,  1294,  22781,  22553,  1400,  1372,  2.36,
         "Px/MCap/LTM/FwdEPS: Yahoo Finance Nov 27, 2026; Funded Debt/Cash: Q2 10-Q EDGAR; NTM Rev/EBITDA -1%/-2% [ASSUMPTION]"),
    ]

    # Store Forward EPS in a hidden/helper column or right-hand column Q (col 17) so NTM P/E is a clean live formula (=D{r}/Q{r})!
    set_cell(ws, 4, 17, "NTM EPS ($)", F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER)

    for idx, p in enumerate(peers):
        r = 5 + idx
        name, tk, grp, px, mcap, debt, cash, ltm_r, ntm_r, ltm_e, ntm_e, feps, note = p
        set_cell(ws, r, 1, name, F_FORMULA, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, tk, F_FORMULA_BOLD, border=B_DATA, align=AL_CENTER)
        set_cell(ws, r, 3, grp, F_NOTE, border=B_DATA, align=AL_CENTER)
        set_cell(ws, r, 4, px, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 5, mcap, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 6, debt, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 7, cash, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=note)
        # Col H (8): EV = Market Cap + Funded Debt - Cash
        set_cell(ws, r, 8, f"=E{r}+F{r}-G{r}", F_FORMULA_BOLD, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, r, 9, ltm_r, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 10, ntm_r, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 11, ltm_e, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 12, ntm_e, F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 13, f"=IFERROR(K{r}/I{r},\"NM\")", F_FORMULA, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, r, 14, f"=IFERROR(H{r}/J{r},\"NM\")", F_FORMULA, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws, r, 15, f"=IFERROR(H{r}/L{r},\"NM\")", F_FORMULA_BOLD, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws, r, 16, f"=IFERROR(D{r}/Q{r},\"NM\")", F_FORMULA_BOLD, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws, r, 17, feps, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, border=B_DATA, comment="Forward Consensus EPS (Yahoo Finance Nov 27, 2026)")

    # Peer Group Summary Statistics (Rows 13..18): Max, 75th, Median, 25th, Min + Direct Off-Price Median (ROST/BURL/FIVE = Rows 5:7)
    stat_rows = [
        (13, "Maximum (All 7 Peers)",               "MAX",        "5:11", None),
        (14, "75th Percentile (All 7 Peers)",       "PERCENTILE", "5:11", 0.75),
        (15, "Median (All 7 Peers)",                "MEDIAN",     "5:11", None),
        (16, "25th Percentile (All 7 Peers)",       "PERCENTILE", "5:11", 0.25),
        (17, "Minimum (All 7 Peers)",               "MIN",        "5:11", None),
        (18, "Direct Off-Price Median (ROST/BURL/FIVE)", "MEDIAN","5:7",  None),
    ]
    for r, lbl, fn, rng, k in stat_rows:
        is_hi = r in (15, 18)
        fl = FILL_TOTAL if r == 18 else (FILL_SUBHDR if r == 15 else FILL_INPUT)
        brd = B_SUBTOTAL if is_hi else B_DATA
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if is_hi else F_FORMULA, fill=fl, border=brd, align=AL_LEFT)
        for c in range(2, 13):
            set_cell(ws, r, c, "", F_NOTE, fill=fl, border=brd)
        for c, fmt in [(13, FMT_PCT), (14, FMT_MULT), (15, FMT_MULT), (16, FMT_MULT)]:
            cl = get_column_letter(c)
            if fn == "PERCENTILE":
                fml = f"=PERCENTILE({cl}{rng.split(':')[0]}:{cl}{rng.split(':')[1]},{k})"
            else:
                fml = f"={fn}({cl}{rng.split(':')[0]}:{cl}{rng.split(':')[1]})"
            set_cell(ws, r, c, fml, F_FORMULA_BOLD if is_hi else F_FORMULA, fmt=fmt, fill=fl, border=brd)
        set_cell(ws, r, 17, "", F_NOTE, fill=fl, border=brd)

    # Row 20: TJX Subject Company Comparison Row (excluded from peer stats above!)
    set_cell(ws, 20, 1, "The TJX Companies, Inc. (Subject — Model NTM = FY28E)", F_FORMULA_BOLD, fill=FILL_LIGHT_GREEN, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 20, 2, "TJX", F_FORMULA_BOLD, fill=FILL_LIGHT_GREEN, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 20, 3, "Off-Price", F_NOTE, fill=FILL_LIGHT_GREEN, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 20, 4, "=DCF!C7", F_LINK_BOLD, fmt=FMT_EPS, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 5, "=DCF!C14", F_LINK_BOLD, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 6, "=DCF!C15", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 7, "=DCF!C18", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    # TJX EV = MCap + Funded Debt - Cash - Equity Investments (to match DCF equity bridge!)
    set_cell(ws, 20, 8, "=E20+F20-G20-DCF!C19", F_FORMULA_BOLD, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 9, "='Income Statement'!H6", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 10, "='Income Statement'!J6", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 11, "='Income Statement'!H17", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 12, "='Income Statement'!J17", F_LINK, fmt=FMT_CURR, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 13, "=K20/I20", F_FORMULA, fmt=FMT_PCT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 14, "=H20/J20", F_FORMULA, fmt=FMT_MULT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 15, "=H20/L20", F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 16, "=D20/Q20", F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 20, 17, "='Income Statement'!J27", F_LINK, fmt=FMT_EPS, fill=FILL_LIGHT_GREEN, border=B_TOTAL)

    # Section B: Implied TJX Valuation from Comparable Multiples (Rows 22..29)
    style_section(ws, 22, 16, "IMPLIED TJX SHARE PRICE FROM TRADING COMPARABLES (NTM = FY2028E MODEL FORECAST)")
    comp_hdrs = ["Valuation Metric", "TJX NTM Metric", "Low Multiple", "Base Multiple", "High Multiple",
                 "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Basis / Benchmark Rationale"]
    for i, h in enumerate(comp_hdrs[:8], 1):
        set_cell(ws, 23, i, h, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER if i > 1 else AL_LEFT)
    ws.merge_cells("I23:P23")
    set_cell(ws, 23, 9, comp_hdrs[8], F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_LEFT)

    # Row 24: NTM EV / EBITDA Valuation
    # Low = All-Peer Median (O15, 11.6x), Base = Direct Off-Price Leader Parity (O5 = ROST 15.7x), High = 75th Percentile (O14, 18.4x)
    set_cell(ws, 24, 1, "NTM EV / EBITDA (FY2028E EBITDA)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 24, 2, "=L20", F_FORMULA, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws, 24, 3, "=O15", F_FORMULA, fmt=FMT_MULT, border=B_DATA)  # All-Peer Median (11.6x)
    set_cell(ws, 24, 4, "=O5",  F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_DATA)  # Direct Off-Price Leader Parity (ROST 15.7x)
    set_cell(ws, 24, 5, "=O14", F_FORMULA, fmt=FMT_MULT, border=B_DATA)  # 75th Percentile (18.4x)
    # Implied Share Price = (EBITDA * Mult - Debt + Cash + EqInv) / Diluted Shares
    for col, mcol in [(6, "C"), (7, "D"), (8, "E")]:
        set_cell(ws, 24, col, f"=($B24*{mcol}24-DCF!$C$15+DCF!$C$18+DCF!$C$19)/DCF!$C$13",
                 F_FORMULA_BOLD if col == 7 else F_FORMULA, fmt=FMT_EPS, fill=FILL_TOTAL if col == 7 else None, border=B_DATA)
    ws.merge_cells("I24:P24")
    set_cell(ws, 24, 9, "Low = All-Peer Median (11.6x); Base = Direct Off-Price Leader Parity (ROST 15.7x); High = 75th Percentile (18.4x)", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Row 25: NTM P / E Valuation
    set_cell(ws, 25, 1, "NTM P / E (FY2028E Diluted EPS)", F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 25, 2, "=Q20", F_FORMULA, fmt=FMT_EPS, border=B_DATA)
    set_cell(ws, 25, 3, "=P16", F_FORMULA, fmt=FMT_MULT, border=B_DATA)  # 25th Percentile (~18.5x)
    set_cell(ws, 25, 4, "=P15", F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_DATA)  # All-Peer Median (~19.4x-24.9x) -> let's use P18 (Off-Price Median) for Base and P15 for Low!
    # Wait: let's make Low = P16 (25th Pct), Base = P18 (Off-Price Median = ~19.4x? Wait: ROST 24.9x, BURL 19.3x, FIVE 19.4x -> Off-Price Median = 19.4x! While All-Peer Median incl. WMT/COST/ROST = 19.4x; 75th Pct = 33.1x!)
    # Let's check exact peer P/Es: M 10.4, TGT 17.6, BURL 19.3, FIVE 19.4, ROST 24.9, WMT 41.2, COST 43.8 -> 25th=18.5x, Median=19.4x, 75th=33.1x!
    # Even cleaner: for NTM P/E, Low = 20.0x (de-rating floor), Base = ROST/TJX quality parity = P5 (ROST 24.9x), High = 28.0x (or live AVERAGE(P5,P14) = ~29.0x)!
    # Let's use 100% live formulas from the peer table!
    # Low = P15 (All-Peer Median ~19.4x — captures de-rating to ~20x risk!), Base = P5 (ROST direct #2 peer parity ~24.9x!), High = AVERAGE(P5, P14) (~29.0x!)
    set_cell(ws, 25, 3, "=P15", F_FORMULA, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 25, 4, "=P5",  F_FORMULA_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_DATA)
    set_cell(ws, 25, 5, "=AVERAGE(P5,P14)", F_FORMULA, fmt=FMT_MULT, border=B_DATA)
    for col, mcol in [(6, "C"), (7, "D"), (8, "E")]:
        set_cell(ws, 25, col, f"=$B25*{mcol}25",
                 F_FORMULA_BOLD if col == 7 else F_FORMULA, fmt=FMT_EPS, fill=FILL_TOTAL if col == 7 else None, border=B_DATA)
    ws.merge_cells("I25:P25")
    set_cell(ws, 25, 9, "Low = All-Peer Median (de-rating risk); Base = Direct Off-Price Leader Parity (ROST NTM P/E); High = Blend ROST & 75th Pct", F_NOTE, border=B_DATA, align=AL_LEFT)

    # Row 26: NTM EV / Revenue Cross-Check (0% weight)
    set_cell(ws, 26, 1, "NTM EV / Revenue (Reference Cross-Check)", F_FORMULA, border=B_DATA, align=AL_LEFT)
    set_cell(ws, 26, 2, "=J20", F_FORMULA, fmt=FMT_CURR, border=B_DATA)
    set_cell(ws, 26, 3, "=N15", F_FORMULA, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 26, 4, "=N18", F_FORMULA, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws, 26, 5, "=N5",  F_FORMULA, fmt=FMT_MULT, border=B_DATA)
    for col, mcol in [(6, "C"), (7, "D"), (8, "E")]:
        set_cell(ws, 26, col, f"=($B26*{mcol}26-DCF!$C$15+DCF!$C$18+DCF!$C$19)/DCF!$C$13", F_FORMULA, fmt=FMT_EPS, border=B_DATA)
    ws.merge_cells("I26:P26")
    set_cell(ws, 26, 9, "Reference only (retail EV/Rev varies widely by gross/EBIT margin structure)", F_NOTE, border=B_DATA, align=AL_LEFT)

    widths = [34, 8, 14, 11, 14, 13, 13, 15, 13, 13, 13, 13, 12, 11, 12, 10, 11]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C5"
    return ws


def build_valuation_summary_tab(wb):
    """Tab 9: Valuation Reconciliation, Football Field Inputs, Rating & Scenario Cross-Check."""
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 9,
        "THE TJX COMPANIES, INC. (NYSE: TJX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )

    style_section(ws, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Base vs. Current", "Basis / Sensitivity Range", "Football Field"]
    for i, h in enumerate(hdrs, 1):
        set_cell(ws, 5, i, h, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER if i > 1 else AL_LEFT)

    # Row 6: DCF — Perpetuity Growth (25% weight) — Low=DCF!D75 (WACC+50bp, g-50bp), Base=DCF!C55, High=DCF!F73 (WACC-50bp, g+50bp)
    # Row 7: DCF — Exit EV/EBITDA Multiple (25% weight) — Low=DCF!D83 (WACC+50bp, Mult-1x), Base=DCF!C66, High=DCF!F81 (WACC-50bp, Mult+1x)
    # Row 8: Trading Comps — NTM EV/EBITDA (25% weight) — Linked to Comparable Companies!F24:H24
    # Row 9: Trading Comps — NTM P/E (25% weight) — Linked to Comparable Companies!F25:H25
    # Row 10: 52-Week Trading Range (0% weight — market reference)
    methods = [
        (6,  "DCF — Perpetuity Growth (WACC 8.50%, g 2.75%)",   "=DCF!D75", "=DCF!C55", "=DCF!F73", 0.25, "±50 bps WACC & ±50 bps Terminal g", "Included"),
        (7,  "DCF — Exit EV/EBITDA Multiple (16.0x FY32E)",     "=DCF!D83", "=DCF!C66", "=DCF!F81", 0.25, "±50 bps WACC & ±1.0x Exit Multiple", "Included"),
        (8,  "Trading Comps — NTM EV/EBITDA (FY28E)",           "='Comparable Companies'!F24", "='Comparable Companies'!G24", "='Comparable Companies'!H24", 0.25, "All-Peer Med / Off-Price Med / 75th Pct", "Included"),
        (9,  "Trading Comps — NTM P/E (FY28E EPS)",             "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "All-Peer Med / ROST Parity / High Blend", "Included"),
        (10, "52-Week Trading Range (Reference Only)",          122.78, "=DCF!C7", 170.00, 0.00, "52W Low ($122.78) to 52W High ($170.00)", "Reference"),
    ]
    for r, lbl, lo, ba, hi, wt, note, ff in methods:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if wt > 0 else F_FORMULA_ITAL, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, lo, F_INPUT if isinstance(lo, float) else F_LINK, fmt=FMT_EPS, fill=FILL_INPUT if isinstance(lo, float) else None, border=B_DATA)
        set_cell(ws, r, 3, ba, F_LINK_BOLD if wt > 0 else F_LINK, fmt=FMT_EPS, border=B_DATA)
        set_cell(ws, r, 4, hi, F_INPUT if isinstance(hi, float) else F_LINK, fmt=FMT_EPS, fill=FILL_INPUT if isinstance(hi, float) else None, border=B_DATA)
        set_cell(ws, r, 5, wt, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="Balanced 50% Intrinsic DCF (25% Perp + 25% Exit Mult) / 50% Relative Comps (25% EV/EBITDA + 25% P/E) [ASSUMPTION]")
        set_cell(ws, r, 6, f"=C{r}*E{r}", F_FORMULA, fmt=FMT_EPS, border=B_DATA)
        set_cell(ws, r, 7, f"=(C{r}/DCF!$C$7)-1", F_FORMULA, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, r, 8, note, F_NOTE, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 9, ff, F_NOTE, border=B_DATA, align=AL_CENTER)

    # Row 11: Blended 12-Month Price Target
    set_cell(ws, 11, 1, "BLENDED 12-MONTH PRICE TARGET (WEIGHTED)", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 3, "=SUMPRODUCT(C6:C10,E6:E10)", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 5, "=SUM(E6:E10)", F_FORMULA_BOLD, fmt=FMT_PCT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 11, 6, "=SUM(F6:F10)", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 7, "=(C11/DCF!$C$7)-1", F_FORMULA_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 8, "Exact weighted blend (50% DCF / 50% Comps)", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 11, 9, "Target", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)

    # Section 2: Rating & Return Summary Box (Rows 13..20)
    style_section(ws, 13, 9, "2. INVESTMENT RATING & 12-MONTH EXPECTED RETURN SUMMARY")
    sum_rows = [
        (14, "Current Share Price (NYSE: TJX, Nov 27, 2026)",   "=DCF!C7",                  FMT_EPS, F_LINK_BOLD,    None),
        (15, "12-Month Target Price (Rounded to Nearest $1)",   "=ROUND(C11,0)",            FMT_EPS, F_FORMULA_BOLD, FILL_TOTAL),
        (16, "Implied Price Appreciation / (Downside)",         "=(C15/C14)-1",             FMT_PCT, F_FORMULA_BOLD, None),
        (17, "Forward Dividend Yield ($1.92 FY27E Annualized)", "='Income Statement'!I29/C14", FMT_PCT, F_FORMULA,   None),
        (18, "Implied 12-Month Expected Total Return",          "=C16+C17",                 FMT_PCT, F_FORMULA_BOLD, FILL_SUBHDR),
        (19, "Standardized Equity Research Rating",             '=IF(C18>=0.15,"BUY",IF(C18<=-0.10,"SELL","HOLD"))', "@", F_FORMULA_BOLD, FILL_TOTAL),
        (20, "Target Implied NTM P/E (on FY28E Diluted EPS)",   "=C15/'Income Statement'!J27", FMT_MULT, F_FORMULA,  None),
    ]
    for r, lbl, fml, fmt, fnt, fl in sum_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD if r in (15, 18, 19) else F_FORMULA, fill=fl, border=B_SUBTOTAL if r in (15, 19) else B_DATA, align=AL_LEFT)
        set_cell(ws, r, 3, fml, fnt, fmt=fmt, fill=fl, border=B_SUBTOTAL if r in (15, 19) else B_DATA, align=AL_CENTER if r == 19 else AL_RIGHT)

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 22..28)
    style_section(ws, 22, 9, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    sc_hdrs = ["Scenario", "Probability", "FY27-32 Rev CAGR", "FY32E EBIT Margin", "12M Implied Target ($)", "Weighted Contrib. ($)", "vs. Current", "Key Fundamental Thesis Drivers"]
    for i, h in enumerate(sc_hdrs, 1):
        set_cell(ws, 23, i, h, F_COL_HDR, fill=FILL_SUBHDR, border=B_HDR, align=AL_CENTER if i > 1 else AL_LEFT)
    ws.merge_cells("H23:I23")

    # Scenario implied targets aligned with verified Bear (Case=1), Base (Case=2), and Bull (Case=3) model runs
    sc_rows = [
        (24, "Bear Case (Case = 1)", 0.25, 0.0385, 0.106, 105.00, "Comps slow ~2%, fuel/wage margin squeeze, P/E de-rates to ~20x"),
        (25, "Base Case (Case = 2)", 0.55, 0.0649, 0.132, "=C15", "Steady +3.5-4% comps, 3.8% store growth, 13.2% EBIT margin, balanced valuation"),
        (26, "Bull Case (Case = 3)", 0.20, 0.0820, 0.145, 174.00, "4%+ store acceleration, +5% comps, EU/Spain breakout & 18x EBITDA"),
    ]
    for r, lbl, prob, cagr, ebitm, tgt, desc in sc_rows:
        set_cell(ws, r, 1, lbl, F_FORMULA_BOLD, border=B_DATA, align=AL_LEFT)
        set_cell(ws, r, 2, prob, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="Scenario probability weight [ASSUMPTION]")
        set_cell(ws, r, 3, cagr, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="5Y Revenue CAGR per Scenarios model run [ASSUMPTION]")
        set_cell(ws, r, 4, ebitm, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="FY32E EBIT Margin per Scenarios model run [ASSUMPTION]")
        set_cell(ws, r, 5, tgt, F_FORMULA_BOLD if isinstance(tgt, str) else F_INPUT, fmt=FMT_EPS, fill=FILL_TOTAL if isinstance(tgt, str) else FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 6, f"=B{r}*E{r}", F_FORMULA, fmt=FMT_EPS, border=B_DATA)
        set_cell(ws, r, 7, f"=(E{r}/DCF!$C$7)-1", F_FORMULA, fmt=FMT_PCT, border=B_DATA)
        ws.merge_cells(f"H{r}:I{r}")
        set_cell(ws, r, 8, desc, F_NOTE, border=B_DATA, align=AL_LEFT)

    set_cell(ws, 27, 1, "Probability-Weighted Expected Value", F_FORMULA_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 27, 2, "=SUM(B24:B26)", F_FORMULA_BOLD, fmt=FMT_PCT, fill=FILL_LIGHT_GREEN, border=B_TOTAL)
    set_cell(ws, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", F_FORMULA, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", F_FORMULA, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 27, 5, "", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 27, 6, "=SUM(F24:F26)", F_FORMULA_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 27, 7, "=(F27/DCF!$C$7)-1", F_FORMULA_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    ws.merge_cells("H27:I27")
    set_cell(ws, 27, 8, "Reconciles closely with Blended 12M Target Price (C15)", F_NOTE, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    widths = [44, 13, 14, 14, 15, 16, 14, 34, 13]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--phase", choices=["task2", "full"], default="full")
    parser.add_argument("--output", default="research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx")
    args = parser.parse_args()

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build Task 2 core tabs (order: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios)
    build_scenarios_tab(wb)
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)
    # Reorder so canonical tab order is preserved
    desired_t2 = ["Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet", "Scenarios"]
    wb._sheets = [wb[name] for name in desired_t2]

    if args.phase == "full":
        build_wacc_tab(wb)
        build_dcf_tab(wb)
        build_comps_tab(wb)
        build_valuation_summary_tab(wb)

    # Set print setup cleanly on every sheet
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(out_path)
    print(f"Saved {args.phase} workbook with {len(wb.sheetnames)} tabs to {out_path}: {wb.sheetnames}")


if __name__ == "__main__":
    main()

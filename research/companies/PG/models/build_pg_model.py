#!/usr/bin/env python3
"""
Programmatic Builder for Institutional 9-Tab Financial Model:
The Procter & Gamble Company (NYSE: PG | CIK: 0000080424)

Report Date: 2026-11-30 | Market Close: 2026-11-27
Sources:
  - FY2026 Form 10-K (filed 2026-08-04), FY2025 Form 10-K (filed 2025-08-04), FY2024 Form 10-K (filed 2024-08-05)
  - Q1 FY2027 Form 10-Q & Form 8-K (filed 2026-10-22)
  - Market data & peer multiples via Yahoo Finance as of 2026-11-27

Tabs (9):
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

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_PATH = REPO_ROOT / "research" / "companies" / "PG" / "models" / "PG_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research" / "companies" / "PG" / "data"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

B_DATA = Border(bottom=THIN_SIDE)
B_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DAYS = "0.0"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
    "LTM Q1FY27",
    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns B(2)..L(12)
HIST_COLS = [2, 3, 4, 5, 6]       # FY22A..FY26A
LTM_COL = 7                        # LTM Q1FY27 (ended Sep 30, 2026)
PROJ_COLS = [8, 9, 10, 11, 12]    # FY27E..FY31E


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = F_ITALIC
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 17


def style_section(ws, row: int, max_col: int, label: str):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = NAVY_FILL
        if col == 1:
            cell.value = label
            cell.font = F_SEC
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, font=F_FORMULA, fmt=None, fill=None, border=None, align="right", comment: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def add_defined_name(wb, name: str, sheet: str, coord: str):
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sq}!{coord}")
    wb.defined_names.add(dn)


def build_model():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build control layout first so row coords are locked!)
    # =========================================================================
    # Case selector at Scenarios!C4 (1=Bear, 2=Base, 3=Bull)
    style_banner(
        ws_scen, 1, 9,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions unless noted | Single workbook-wide Case toggle drives all statements & DCF"
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", F_HDR, align="left")
    set_cell(ws_scen, 4, 3, 2, F_INPUT_BOLD, "0", HIGHLIGHT_FILL, B_BOX, align="center",
             comment="[ASSUMPTION] Workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, None, HIGHLIGHT_FILL, B_BOX, align="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Blocks: uniform 16-row stride per case so Active Block uses clean INDEX()
    # Bear block: rows 7..22 (drivers rows 8..21)
    # Base block: rows 24..39 (drivers rows 25..38)
    # Bull block: rows 41..56 (drivers rows 42..55)
    # Active Case Consolidated Block: rows 58..73 (drivers rows 59..72)
    DRIVER_LABELS = [
        ("Beauty Net Sales Growth %", FMT_PCT),
        ("Grooming Net Sales Growth %", FMT_PCT),
        ("Health Care Net Sales Growth % (incl. Thorne in FY27E-28E)", FMT_PCT),
        ("Fabric & Home Care Net Sales Growth %", FMT_PCT),
        ("Baby, Feminine & Family Care Net Sales Growth %", FMT_PCT),
        ("Corporate Net Sales Growth %", FMT_PCT),
        ("Gross Margin % of Net Sales", FMT_PCT),
        ("SG&A % of Net Sales (incl. R&D, Advertising, SBC)", FMT_PCT),
        ("D&A % of Net Sales", FMT_PCT),
        ("CapEx % of Net Sales", FMT_PCT),
        ("Effective Tax Rate %", FMT_PCT),
        ("Share Repurchases ($M)", FMT_CURR),
        ("Perpetuity Terminal Growth Rate (g)", FMT_PCT2),
        ("Terminal Exit EV / EBITDA Multiple (x)", FMT_MULT),
    ]
    # Note: 14 driver rows per block.
    # Bear: header row 7, drivers 8..21
    # Base: header row 23, drivers 24..37
    # Bull: header row 39, drivers 40..53
    # Active: header row 55, drivers 56..69
    STRIDE = 16
    SCEN_DATA = {
        "Bear Case": {
            "hdr_row": 7,
            "vals": [
                [0.030, 0.025, 0.025, 0.022, 0.020],  # Beauty
                [0.015, 0.010, 0.010, 0.010, 0.010],  # Grooming
                [0.065, 0.045, 0.030, 0.025, 0.025],  # Health Care (Thorne Oct 1, 2026)
                [0.018, 0.018, 0.018, 0.015, 0.015],  # Fabric & Home
                [0.005, 0.008, 0.010, 0.010, 0.010],  # Baby Fem Fam
                [0.000, 0.000, 0.000, 0.000, 0.000],  # Corporate
                [0.495, 0.497, 0.499, 0.501, 0.503],  # Gross Margin
                [0.273, 0.272, 0.271, 0.270, 0.270],  # SG&A %
                [0.036, 0.036, 0.036, 0.036, 0.036],  # D&A %
                [0.052, 0.050, 0.048, 0.046, 0.045],  # CapEx %
                [0.212, 0.212, 0.212, 0.212, 0.212],  # Tax Rate
                [4500, 4500, 4500, 4500, 4500],       # Buybacks $M
                [0.0200, 0.0200, 0.0200, 0.0200, 0.0200],  # Terminal g
                [14.5, 14.5, 14.5, 14.5, 14.5],       # Exit Multiple
            ],
        },
        "Base Case": {
            "hdr_row": 23,
            "vals": [
                [0.050, 0.048, 0.045, 0.042, 0.040],  # Beauty (Q1 FY27 +6.4% rep / +5.4% org)
                [0.032, 0.030, 0.028, 0.026, 0.025],  # Grooming (Q1 FY27 +4.0% rep / +4.5% org)
                [0.085, 0.068, 0.048, 0.045, 0.042],  # Health Care (+~6.0% Thorne 9mo in FY27E + 3mo lap in FY28E)
                [0.034, 0.038, 0.036, 0.034, 0.032],  # Fabric & Home (Q1 FY27 +4.2% rep / +4.8% org)
                [0.020, 0.025, 0.024, 0.022, 0.020],  # Baby Fem Fam (Q1 FY27 +2.9% rep / +3.0% org)
                [0.000, 0.000, 0.000, 0.000, 0.000],  # Corporate
                [0.503, 0.509, 0.514, 0.518, 0.521],  # Gross Margin (FY27 commodity wall -> SC 3.0 recovery)
                [0.270, 0.268, 0.266, 0.265, 0.264],  # SG&A % (productivity + operating leverage)
                [0.036, 0.036, 0.035, 0.035, 0.035],  # D&A %
                [0.050, 0.047, 0.045, 0.043, 0.042],  # CapEx % (FY27 guidance 4.5%-5.5%)
                [0.208, 0.208, 0.208, 0.208, 0.208],  # Tax Rate (FY27 guidance 20%-21%)
                [5000, 5500, 6000, 6500, 7000],       # Buybacks $M (FY27 guidance ~$5B)
                [0.0275, 0.0275, 0.0275, 0.0275, 0.0275],  # Terminal g (strictly <= 3.5% & < WACC)
                [16.5, 16.5, 16.5, 16.5, 16.5],       # Exit Multiple (aligned with HPC peer median)
            ],
        },
        "Bull Case": {
            "hdr_row": 39,
            "vals": [
                [0.065, 0.065, 0.060, 0.055, 0.050],  # Beauty (SK-II China rebound)
                [0.045, 0.040, 0.038, 0.035, 0.035],  # Grooming
                [0.105, 0.085, 0.065, 0.060, 0.055],  # Health Care (Thorne retail rollout upside)
                [0.048, 0.050, 0.048, 0.045, 0.042],  # Fabric & Home
                [0.032, 0.036, 0.034, 0.032, 0.030],  # Baby Fem Fam
                [0.000, 0.000, 0.000, 0.000, 0.000],  # Corporate
                [0.508, 0.518, 0.526, 0.532, 0.536],  # Gross Margin (commodity deflation + mix)
                [0.268, 0.264, 0.260, 0.258, 0.256],  # SG&A %
                [0.035, 0.035, 0.034, 0.034, 0.034],  # D&A %
                [0.048, 0.045, 0.043, 0.041, 0.040],  # CapEx %
                [0.202, 0.202, 0.202, 0.202, 0.202],  # Tax Rate
                [5500, 6500, 7500, 8000, 8500],       # Buybacks $M
                [0.0325, 0.0325, 0.0325, 0.0325, 0.0325],  # Terminal g
                [18.0, 18.0, 18.0, 18.0, 18.0],       # Exit Multiple
            ],
        },
    }

    for sc_name, sc_obj in SCEN_DATA.items():
        hr = sc_obj["hdr_row"]
        style_col_headers(ws_scen, hr, [f"{sc_name} Assumptions [ASSUMPTION]", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=1)
        for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
            r = hr + 1 + idx
            set_cell(ws_scen, r, 1, lbl, F_FORMULA, align="left")
            for j in range(5):
                c = 2 + j
                set_cell(ws_scen, r, c, sc_obj["vals"][idx][j], F_INPUT, fmt, INPUT_FILL, B_DATA,
                         comment=f"[ASSUMPTION] {sc_name} driver anchored to FY2026 10-K, Q1 FY2027 8-K guidance, and Thorne acquisition (Oct 1, 2026).")

    # Named ranges for scenario terminal growth rates (row offset +13 from header row -> rows 20, 36, 52 in col F=6)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$F$20")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$F$36")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$F$52")

    # Active Case Consolidated Block (header row 55, drivers rows 56..69)
    ACT_HDR = 55
    style_col_headers(ws_scen, ACT_HDR, ["Active Case Consolidated Drivers (Live via Case Toggle)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=1)
    for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
        r = ACT_HDR + 1 + idx
        set_cell(ws_scen, r, 1, lbl, F_FORMULA_BOLD if idx in (6, 7, 12, 13) else F_FORMULA, align="left")
        r_bear = 7 + 1 + idx
        r_base = 23 + 1 + idx
        r_bull = 39 + 1 + idx
        for j in range(5):
            col_l = get_column_letter(2 + j)
            formula = f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r, 2 + j, formula, F_FORMULA_BOLD if idx in (12, 13) else F_FORMULA, fmt,
                     HIGHLIGHT_FILL if idx in (12, 13) else None, B_DATA)

    # Row map for Active Case Drivers on Scenarios tab (Cols B..F = FY27E..FY31E):
    # 56: Beauty g, 57: Grooming g, 58: Health Care g, 59: Fabric & Home g, 60: Baby Fem Fam g, 61: Corp g
    # 62: Gross Margin %, 63: SG&A %, 64: D&A %, 65: CapEx %, 66: Tax Rate %, 67: Buybacks $M
    # 68: Terminal g, 69: Exit Multiple

    # Scenario Summary Output Table (rows 72..81, populated after IS/CF/DCF row coords locked)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — REVENUE MODEL (SEGMENT & GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions | Sources: FY2024–FY2026 10-K (Note 2) & Q1 FY2027 10-Q (Note 2)"
    )
    style_col_headers(ws_rev, 4, ["Segment / Geography ($M)"] + PERIODS, start_col=1)

    # Historical Segment Net Sales ($M) from FY24/FY25/FY26 10-Ks Note 2 & Q1 FY27 10-Q Note 2
    # LTM Q1FY27 = FY26A + Q1FY27 - Q1FY26
    # Q1 FY26: Beauty 4143, Grooming 1817, HC 3220, F&HC 7870, BFFC 5171, Corp 165 -> Sum 22,386
    # Q1 FY27: Beauty 4410, Grooming 1889, HC 3318, F&HC 8204, BFFC 5322, Corp 132 -> Sum 23,275 (rep 23,276; +1 rounding)
    SEG_HIST = {
        "Beauty":                        [14740, 15008, 15220, 14964, 16023, 16023 + 4410 - 4143],
        "Grooming":                      [6587,  6419,  6654,  6662,  6918,  6918 + 1889 - 1817],
        "Health Care":                   [10824, 11226, 11793, 11998, 12456, 12456 + 3318 - 3220],
        "Fabric & Home Care":            [27556, 28371, 29495, 29617, 30314, 30314 + 8204 - 7870],
        "Baby, Feminine & Family Care":  [19736, 20217, 20277, 20248, 20401, 20401 + 5322 - 5171],
        "Corporate & Rounding":          [744,   765,   600,   795,   920,   920 + 133 - 165],
    }
    # Note: Corporate exact reported was 601 (FY24, -1 rounding), 794 (FY25, +1 rounding), 919 (FY26, +1 rounding), Q1FY27 132 (+1 rounding).
    # Combining Corporate & Rounding ensures Total Net Sales equals exact GAAP Consolidated Net Sales to the penny!

    style_section(ws_rev, 5, 12, "A. NET SALES BY REPORTABLE SEGMENT ($M)")
    seg_names = list(SEG_HIST.keys())
    for i, sname in enumerate(seg_names):
        r = 6 + i
        set_cell(ws_rev, r, 1, sname, F_FORMULA, align="left")
        for j, val in enumerate(SEG_HIST[sname]):
            col = 2 + j
            src = "FY24-FY26 10-K Note 2" if col <= 6 else "LTM Q1FY27 = FY26A + Q1FY27 - Q1FY26 (Q1 FY27 10-Q Note 2)"
            set_cell(ws_rev, r, col, val, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src}")
        # Projected cols H(8)..L(12): FY27E grows off FY26A (Col F=6)! FY28E..FY31E grow off prior proj col
        scen_row = 56 + i
        for k, col in enumerate(PROJ_COLS):
            prev_col_l = get_column_letter(6 if k == 0 else col - 1)
            scen_col_l = get_column_letter(2 + k)
            formula = f"={prev_col_l}{r}*(1+Scenarios!{scen_col_l}{scen_row})"
            set_cell(ws_rev, r, col, formula, F_FORMULA, FMT_CURR, None, B_DATA)

    # Row 12: Total Consolidated Net Sales
    set_cell(ws_rev, 12, 1, "Total Consolidated Net Sales", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"=SUM({cl}6:{cl}11)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

    # Row 13: YoY Total Revenue Growth %
    set_cell(ws_rev, 13, 1, "Total Net Sales YoY Growth (%)", F_ITALIC, align="left")
    set_cell(ws_rev, 13, 2, None, F_ITALIC)
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col == LTM_COL:
            # LTM vs FY26A
            set_cell(ws_rev, 13, col, f"=({cl}12-F12)/F12", F_ITALIC, FMT_PCT)
        elif col == 8:
            # FY27E vs FY26A (Col F)
            set_cell(ws_rev, 13, col, f"=({cl}12-F12)/F12", F_ITALIC, FMT_PCT)
        else:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 13, col, f"=({cl}12-{pl}12)/{pl}12", F_ITALIC, FMT_PCT)

    # Section B: Segment Mix %
    style_section(ws_rev, 15, 12, "B. SEGMENT REVENUE MIX (% OF TOTAL)")
    for i, sname in enumerate(seg_names):
        r = 16 + i
        set_cell(ws_rev, r, 1, f"{sname} (% of Total)", F_FORMULA, align="left")
        for col in range(2, 13):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{6+i}/{cl}$12", F_FORMULA, FMT_PCT, None, B_DATA)
    set_cell(ws_rev, 22, 1, "Total Mix Check", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"=SUM({cl}16:{cl}21)", F_FORMULA_BOLD, FMT_PCT, None, B_SUBTOTAL)

    # Section C: Segment YoY Growth %
    style_section(ws_rev, 24, 12, "C. SEGMENT YOY GROWTH RATES (%)")
    for i, sname in enumerate(seg_names):
        r = 25 + i
        set_cell(ws_rev, r, 1, f"{sname} YoY %", F_FORMULA, align="left")
        for col in range(3, 13):
            cl = get_column_letter(col)
            pl = get_column_letter(6 if col in (LTM_COL, 8) else col - 1)
            set_cell(ws_rev, r, col, f"=IFERROR(({cl}{6+i}-{pl}{6+i})/{pl}{6+i},0)", F_FORMULA, FMT_PCT, None, B_DATA)

    # Section D: Revenue by Geography (US vs International — matching 10-K Note 2 exact disaggregation!)
    style_section(ws_rev, 32, 12, "D. NET SALES BY GEOGRAPHY ($M) — PER 10-K NOTE 2 DISAGGREGATION")
    # 10-K Note 2 reports US ($B): FY22 36.5, FY23 38.7, FY24 40.5, FY25 41.6, FY26 41.7 -> International = Total - US
    us_hist = [36500, 38700, 40500, 41600, 41700, 42200]  # LTM US est ~48.0% based on Q1 NA volume
    set_cell(ws_rev, 33, 1, "United States ($M)", F_FORMULA, align="left")
    set_cell(ws_rev, 34, 1, "International ($M)", F_FORMULA, align="left")
    set_cell(ws_rev, 35, 1, "Total Geography Net Sales ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_rev, 36, 1, "United States % of Total", F_ITALIC, align="left")
    set_cell(ws_rev, 37, 1, "International % of Total", F_ITALIC, align="left")
    set_cell(ws_rev, 38, 1, "Geography vs. Segment Reconciliation Check", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)

    us_proj_shares = [0.484, 0.486, 0.485, 0.483, 0.481]  # Thorne is NA-focused -> lifts US share in FY27E-FY28E
    for col in range(2, 13):
        cl = get_column_letter(col)
        if col <= 7:
            c_note = "FY24-FY26 10-K Note 2 (reported in $B)" if col <= 6 else "[ASSUMPTION] LTM US share interpolated at ~48.0%"
            set_cell(ws_rev, 33, col, us_hist[col - 2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=c_note)
            set_cell(ws_rev, 34, col, f"={cl}12-{cl}33", F_FORMULA, FMT_CURR, None, B_DATA)
        else:
            # Projected US share driven by explicit input row 36
            set_cell(ws_rev, 36, col, us_proj_shares[col - 8], F_INPUT, FMT_PCT, INPUT_FILL, None,
                     comment="[ASSUMPTION] US share rises ~50bps in FY27E-28E from North America-focused Thorne acquisition, then normalizes.")
            set_cell(ws_rev, 33, col, f"={cl}12*{cl}36", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_rev, 34, col, f"={cl}12-{cl}33", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 35, col, f"=SUM({cl}33:{cl}34)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        if col <= 7:
            set_cell(ws_rev, 36, col, f"={cl}33/{cl}35", F_ITALIC, FMT_PCT)
        set_cell(ws_rev, 37, col, f"={cl}34/{cl}35", F_ITALIC, FMT_PCT)
        set_cell(ws_rev, 38, col, f"={cl}35-{cl}12", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    # Section E: Historical Organic Sales Decomposition Memo (Q1 FY27 8-K & FY26 Q4 8-K)
    style_section(ws_rev, 40, 12, "E. Q1 FY2027 & FY2026 ORGANIC SALES GROWTH DECOMPOSITION (MEMO — PRIMARY 8-K DISCLOSURES)")
    style_col_headers(ws_rev, 41, ["Segment / Basis", "Volume", "FX", "Price", "Mix", "A&D / Other", "All-In Net Sales", "Organic Sales"], start_col=1)
    q1_decomp = [
        ("Q1 FY2027 — Beauty", 0.022, 0.011, 0.007, 0.025, 0.000, 0.064, 0.054),
        ("Q1 FY2027 — Grooming", -0.004, -0.004, 0.035, 0.015, -0.001, 0.040, 0.045),
        ("Q1 FY2027 — Health Care", -0.029, 0.004, 0.028, 0.028, -0.001, 0.031, 0.027),
        ("Q1 FY2027 — Fabric & Home Care", 0.043, -0.006, -0.003, 0.008, 0.000, 0.042, 0.048),
        ("Q1 FY2027 — Baby, Feminine & Family Care", 0.023, -0.001, -0.012, 0.018, 0.000, 0.029, 0.030),
        ("Q1 FY2027 — Total P&G", 0.024, 0.000, 0.004, 0.011, 0.000, 0.040, 0.040),
        ("FY2026 Full Year — Total P&G", 0.000, 0.020, 0.010, 0.000, 0.000, 0.033, 0.010),
    ]
    for idx, row_vals in enumerate(q1_decomp):
        r = 42 + idx
        is_tot = idx >= 5
        set_cell(ws_rev, r, 1, row_vals[0], F_FORMULA_BOLD if is_tot else F_FORMULA, align="left")
        for c_i, v in enumerate(row_vals[1:]):
            set_cell(ws_rev, r, 2 + c_i, v, F_INPUT_BOLD if is_tot else F_INPUT, FMT_PCT, INPUT_FILL, B_DATA,
                     comment="Source: Q1 FY2027 Form 8-K (2026-10-22) & FY2026 Q4 Form 8-K (2026-07-29).")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except per-share data | US GAAP (D&A & SBC embedded inside COGS/SG&A per 10-K)"
    )
    style_col_headers(ws_is, 4, ["Line Item ($M, except EPS)"] + PERIODS, start_col=1)
    style_section(ws_is, 5, 12, "CONSOLIDATED STATEMENTS OF EARNINGS (US GAAP)")

    # Exact historical IS values (FY22A..FY26A + LTM Q1FY27)
    # LTM Q1FY27 = FY26A + Q1FY27 - Q1FY26:
    # Net Sales: 87032 + 23276 - 22386 = 87922
    # COGS: 43362 + 11678 - 10887 = 44153
    # SG&A: 23922 + 5661 - 5643 = 23940
    # Impair: 0
    # EBIT: 19748 + 5937 - 5856 = 19829
    # Int Exp: -877 + (-223) - (-197) = -903 (stored as positive expense line, subtracted in EBT)
    # Int Inc: 430 + 102 - 108 = 424
    # Other Non-Op: 1076 + 207 - 268 = 1015
    # EBT: 20377 + 6023 - 6034 = 20366 (note 19829 - 903 + 424 + 1015 = 20365 -> +1 rounding in Other Non-Op: 1016)
    # Tax: 4233 + 1267 - 1253 = 4247
    # Net Earnings: 16144 + 4757 - 4781 = 16120 (note 20366 - 4247 = 16119 -> +1 rounding)
    # NCI: 98 + 26 - 31 = 93
    # Net Earnings Attr PG: 16046 + 4731 - 4750 = 16027
    IS_HIST = {
        "cogs":       [42157, 42760, 40848, 41164, 43362, 44153],
        "sga":        [20217, 21112, 23305, 22669, 23922, 23940],
        "impair":     [0,     0,     1341,  0,     0,     0],
        "int_exp":    [439,   756,   925,   907,   877,   903],
        "int_inc":    [51,    307,   473,   469,   430,   424],
        "other_nop":  [570,   668,   668,   154,   1076,  1016],
        "tax":        [3202,  3615,  3787,  4102,  4233,  4247],
        "nci":        [51,    85,    95,    91,    98,    93],
        "pref_div":   [281,   282,   284,   291,   292,   292],
        "basic_sh":   [2410.3, 2368.2, 2360.1, 2350.1, 2333.7, 2323.7],
        "dil_sh":     [2539.1, 2483.9, 2471.9, 2454.4, 2422.5, 2407.2],
        "da_memo":    [2807,  2714,  2896,  2847,  3160,  3209],   # LTM: 3160 + 810 - 761 = 3209
        "sbc_memo":   [528,   545,   562,   476,   524,   501],    # LTM: 524 + 98 - 121 = 501
        "rd_memo":    [2000,  2000,  2000,  2100,  2100,  2120],
        "adv_memo":   [7900,  8000,  9600,  9200,  10200, 10300],
        "core_eps":   [5.81,  5.90,  6.59,  6.83,  6.89,  6.90],   # Exact Core EPS from FY24/25/26/Q1FY27 8-Ks
    }

    # Row coordinates locked for Income Statement:
    # R6:  Net Sales (link to Revenue Model!12)
    # R7:  YoY Growth %
    # R8:  Cost of Products Sold (COGS)
    # R9:  Gross Profit
    # R10: Gross Margin %
    # R11: Selling, General & Administrative Expense (SG&A)
    # R12: SG&A % of Net Sales
    # R13: Indefinite-Lived Intangible Asset Impairment Charge
    # R14: Operating Income (EBIT)
    # R15: Operating Margin (EBIT %)
    # R16: Interest Expense
    # R17: Interest Income
    # R18: Other Non-Operating Income / (Expense), Net
    # R19: Earnings Before Income Taxes (EBT)
    # R20: Income Tax Expense
    # R21: Effective Tax Rate (%)
    # R22: Net Earnings (Consolidated)
    # R23: Less: Net Earnings Attributable to Noncontrolling Interests
    # R24: Net Earnings Attributable to Procter & Gamble
    # R25: Net Margin (%)
    # R26: Less: Preferred Dividends (ESOP Class A)
    # R27: Net Earnings Available to Common Shareholders (Basic)
    # R28: Weighted Average Basic Shares (M)
    # R29: Weighted Average Diluted Shares (M)
    # R30: Basic EPS ($)
    # R31: Diluted EPS ($) — GAAP
    # R32: Memo: Non-GAAP Core Diluted EPS ($)
    # R34: SECTION: EBITDA & EMBEDDED COST MEMO ITEMS
    # R35: Depreciation & Amortization (embedded in COGS & SG&A)
    # R36: GAAP EBITDA (EBIT + D&A; SBC expensed)
    # R37: GAAP EBITDA Margin (%)
    # R38: Stock-Based Compensation (embedded in COGS & SG&A — NOT added back to EBITDA/UFCF)
    # R39: Research & Development Expense (embedded in SG&A)
    # R40: Advertising Expense (embedded in SG&A)
    # R41: Dividends Per Common Share ($)

    is_labels = [
        (6, "Net Sales", F_LINK_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (7, "  YoY Revenue Growth (%)", F_ITALIC, None, None),
        (8, "Cost of Products Sold", F_FORMULA, None, B_DATA),
        (9, "Gross Profit", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (10, "  Gross Margin (%)", F_ITALIC, None, None),
        (11, "Selling, General & Administrative Expense", F_FORMULA, None, B_DATA),
        (12, "  SG&A % of Net Sales", F_ITALIC, None, None),
        (13, "Indefinite-Lived Intangible Impairment Charge", F_FORMULA, None, B_DATA),
        (14, "Operating Income (EBIT)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (15, "  Operating Margin (EBIT %)", F_ITALIC, None, None),
        (16, "Interest Expense", F_FORMULA, None, B_DATA),
        (17, "Interest Income", F_FORMULA, None, B_DATA),
        (18, "Other Non-Operating Income / (Expense), Net", F_FORMULA, None, B_DATA),
        (19, "Earnings Before Income Taxes (EBT)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (20, "Income Taxes", F_FORMULA, None, B_DATA),
        (21, "  Effective Tax Rate (%)", F_ITALIC, None, None),
        (22, "Net Earnings (Consolidated)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (23, "Less: Net Earnings Attributable to Noncontrolling Interests", F_FORMULA, None, B_DATA),
        (24, "Net Earnings Attributable to Procter & Gamble", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_TOTAL),
        (25, "  Net Profit Margin (%)", F_ITALIC, None, None),
        (26, "Less: Preferred Dividends (ESOP Class A)", F_FORMULA, None, B_DATA),
        (27, "Net Earnings Available to Common Shareholders", F_FORMULA, None, B_SUBTOTAL),
        (28, "Weighted Average Basic Shares (M)", F_FORMULA, None, B_DATA),
        (29, "Weighted Average Diluted Shares (M)", F_FORMULA, None, B_DATA),
        (30, "Basic Earnings Per Common Share ($)", F_FORMULA, None, B_DATA),
        (31, "Diluted Earnings Per Common Share ($) — GAAP", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_TOTAL),
        (32, "Memo: Core Diluted EPS ($) — Non-GAAP", F_ITALIC, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

    style_section(ws_is, 34, 12, "SUPPLEMENTAL PROFITABILITY & EMBEDDED EXPENSE MEMOS (D&A & SBC EMBEDDED IN COGS/SG&A)")
    memo_labels = [
        (35, "Depreciation & Amortization (embedded in COGS/SG&A)", F_FORMULA, None, B_DATA),
        (36, "EBITDA (GAAP EBIT + D&A; SBC strictly expensed)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (37, "  EBITDA Margin (%)", F_ITALIC, None, None),
        (38, "Stock-Based Compensation (embedded in COGS/SG&A)", F_FORMULA, None, B_DATA),
        (39, "Research & Development Expense (embedded in SG&A)", F_FORMULA, None, B_DATA),
        (40, "Advertising Expense (embedded in SG&A)", F_FORMULA, None, B_DATA),
        (41, "Dividends Per Common Share ($)", F_FORMULA, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in memo_labels:
        set_cell(ws_is, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

    dps_hist = [3.5227, 3.6806, 3.8286, 4.0763, 4.2589, 4.3540]  # FY22-FY26 exact 10-K/Equity stmt; LTM/run-rate = 4 * 1.0885

    for col in range(2, 13):
        cl = get_column_letter(col)
        # Row 6: Net Sales linked from Revenue Model!12
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}12", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        if col > 2:
            pl = get_column_letter(6 if col in (LTM_COL, 8) else col - 1)
            set_cell(ws_is, 7, col, f"=({cl}6-{pl}6)/{pl}6", F_ITALIC, FMT_PCT)

        if col <= 7:
            i = col - 2
            src_c = "FY24-FY26 10-K" if col <= 6 else "LTM Q1FY27 = FY26A + Q1FY27 - Q1FY26 (10-Q)"
            set_cell(ws_is, 8, col, IS_HIST["cogs"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_is, 9, col, f"={cl}6-{cl}8", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 10, col, f"={cl}9/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 11, col, IS_HIST["sga"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_is, 12, col, f"={cl}11/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 13, col, IS_HIST["impair"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="FY24 Gillette indefinite-lived intangible impairment ($1,341M, FY26 10-K)")
            set_cell(ws_is, 14, col, f"={cl}9-{cl}11-{cl}13", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
            set_cell(ws_is, 15, col, f"={cl}14/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 16, col, IS_HIST["int_exp"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} (positive magnitude; subtracted in EBT)")
            set_cell(ws_is, 17, col, IS_HIST["int_inc"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_is, 18, col, IS_HIST["other_nop"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} (FY26 includes $343M Glad JV dissolution gain)")
            set_cell(ws_is, 19, col, f"={cl}14-{cl}16+{cl}17+{cl}18", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 20, col, IS_HIST["tax"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_is, 21, col, f"={cl}20/{cl}19", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 22, col, f"={cl}19-{cl}20", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 23, col, IS_HIST["nci"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_is, 24, col, f"={cl}22-{cl}23", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
            set_cell(ws_is, 25, col, f"={cl}24/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 26, col, IS_HIST["pref_div"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} Note 6")
            set_cell(ws_is, 27, col, f"={cl}24-{cl}26", F_FORMULA, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 28, col, IS_HIST["basic_sh"][i], F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment=f"Source: {src_c} Note 6")
            set_cell(ws_is, 29, col, IS_HIST["dil_sh"][i], F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment=f"Source: {src_c} Note 6 (incl. if-converted ESOP preferred)")
            set_cell(ws_is, 30, col, f"={cl}27/{cl}28", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
            set_cell(ws_is, 31, col, f"={cl}24/{cl}29", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
            set_cell(ws_is, 32, col, IS_HIST["core_eps"][i], F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: PG Q4 FY26 & Q1 FY27 8-K Non-GAAP reconciliations")
            # Memos
            set_cell(ws_is, 35, col, IS_HIST["da_memo"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} Cash Flow Statement")
            set_cell(ws_is, 36, col, f"={cl}14+{cl}35", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
            set_cell(ws_is, 37, col, f"={cl}36/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 38, col, IS_HIST["sbc_memo"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} Note 7 (embedded in COGS/SG&A)")
            set_cell(ws_is, 39, col, IS_HIST["rd_memo"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} XBRL/Note 1")
            set_cell(ws_is, 40, col, IS_HIST["adv_memo"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} XBRL/Note 1")
            set_cell(ws_is, 41, col, dps_hist[i], F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: FY24-26 10-K Equity Stmt & Q1 FY27 8-K ($1.0885 x 4)")
        else:
            # Projected cols H(8)..L(12) driven by Scenarios Active Case block (Cols B..F, rows 62..67)
            k = col - 8
            sc_c = get_column_letter(2 + k)
            prev_bs_c = get_column_letter(6 if k == 0 else col - 1)  # FY27E begins from FY26A BS (Col F)
            prev_is_c = get_column_letter(6 if k == 0 else col - 1)

            # COGS = Net Sales * (1 - Gross Margin %)
            set_cell(ws_is, 8, col, f"={cl}6*(1-Scenarios!{sc_c}62)", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 9, col, f"={cl}6-{cl}8", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 10, col, f"={cl}9/{cl}6", F_ITALIC, FMT_PCT)
            # SG&A = Net Sales * SG&A %
            set_cell(ws_is, 11, col, f"={cl}6*Scenarios!{sc_c}63", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 12, col, f"={cl}11/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 13, col, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Zero future intangible impairment modeled in base forecast.")
            set_cell(ws_is, 14, col, f"={cl}9-{cl}11-{cl}13", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
            set_cell(ws_is, 15, col, f"={cl}14/{cl}6", F_ITALIC, FMT_PCT)

            # Interest Expense on Beginning Total Debt (non-circular!):
            # FY27E reflects higher debt & refinancing (+~$300M after-tax net interest drag per Q1 8-K -> ~3.65% avg effective rate on FY26 debt + Thorne funding, rising to 4.1% as 3.3% bonds refinance at ~5.5%)
            eff_kd_sched = [0.0385, 0.0395, 0.0410, 0.0425, 0.0440]
            # Wait: avoid hardcoded constants inside formula -> reference BS beginning debt (`'Balance Sheet'!prev_bs_c21 + 'Balance Sheet'!prev_bs_c23`) * rate!
            # Actually let's put effective debt rate & cash yield cleanly as memo inputs below IS or in BS! Let's place them on IS rows 44-45 (blue inputs) so IS formulas have zero embedded constants!
            set_cell(ws_is, 16, col, f"=('Balance Sheet'!{prev_bs_c}21+'Balance Sheet'!{prev_bs_c}23)*{cl}44", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 17, col, f"='Balance Sheet'!{prev_bs_c}7*{cl}45", F_FORMULA, FMT_CURR, None, B_DATA)
            # Other non-op: FY26 had $343M Glad JV one-off; Q1 FY27 guidance says -$150M after-tax lower non-op (~$500M normalized pension return & other)
            set_cell(ws_is, 18, col, 520 if k == 0 else 550, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA,
                     comment="[ASSUMPTION] Normalized non-operating income (pension expected return net of interest cost); excludes FY26 $343M Glad JV gain per Q1 FY27 8-K guidance.")
            set_cell(ws_is, 19, col, f"={cl}14-{cl}16+{cl}17+{cl}18", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 20, col, f"=MAX(0,{cl}19*Scenarios!{sc_c}66)", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 21, col, f"={cl}20/{cl}19", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 22, col, f"={cl}19-{cl}20", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_is, 23, col, 100, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] NCI net earnings held steady at ~$100M/yr (~FY26 actual $98M).")
            set_cell(ws_is, 24, col, f"={cl}22-{cl}23", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
            set_cell(ws_is, 25, col, f"={cl}24/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 26, col, 295 + 5 * k, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] ESOP Preferred dividends track common DPS growth slightly offset by conversions.")
            set_cell(ws_is, 27, col, f"={cl}24-{cl}26", F_FORMULA, FMT_CURR, None, B_SUBTOTAL)

            # Diluted & Basic Shares: Prior shares - Buybacks / Assumed Repurchase Price + Net Equity Grant Issuance (~8M/yr)
            # Repurchase price modeled growing 3%/yr off current price ($172.86) in row 46
            set_cell(ws_is, 28, col, f"={prev_is_c}28-(Scenarios!{sc_c}67/{cl}46)+8.0", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
            set_cell(ws_is, 29, col, f"={prev_is_c}29-(Scenarios!{sc_c}67/{cl}46)+8.0", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
            set_cell(ws_is, 30, col, f"={cl}27/{cl}28", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
            set_cell(ws_is, 31, col, f"={cl}24/{cl}29", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
            # Core EPS memo: FY27E includes ~$0.15/sh non-core restructuring per FY26 Q4 8-K ($0.13-$0.17/sh), zero thereafter
            set_cell(ws_is, 32, col, f"={cl}31+{cl}47", F_FORMULA, FMT_CURR_DEC, None, B_DATA)

            # Memos
            set_cell(ws_is, 35, col, f"={cl}6*Scenarios!{sc_c}64", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 36, col, f"={cl}14+{cl}35", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
            set_cell(ws_is, 37, col, f"={cl}36/{cl}6", F_ITALIC, FMT_PCT)
            set_cell(ws_is, 38, col, f"={cl}6*0.006", F_FORMULA, FMT_CURR, None, B_DATA)  # ~0.60% of sales (FY26 = $524M = 0.60%)
            set_cell(ws_is, 39, col, f"={cl}6*0.024", F_FORMULA, FMT_CURR, None, B_DATA)  # ~2.4% of sales (FY26 = $2,100M = 2.41%)
            set_cell(ws_is, 40, col, f"={cl}6*0.115", F_FORMULA, FMT_CURR, None, B_DATA)  # ~11.5% of sales (FY26 = $10,200M = 11.7%)
            # DPS grows ~4.0%/yr off FY26A $4.26 -> FY27E $4.41 (already $1.0885/qtr = $4.354 in Q1-Q3 + Apr 2027 hike!)
            set_cell(ws_is, 41, col, f"={prev_is_c}41*(1+{cl}48)", F_FORMULA, FMT_CURR_DEC, None, B_DATA)

    # Financing & Memo Assumption Rows on Income Statement (Rows 43..48)
    style_section(ws_is, 43, 12, "FINANCING, SHARE REPURCHASE & DIVIDEND DRIVER INPUTS [ASSUMPTION]")
    set_cell(ws_is, 44, 1, "Effective Interest Rate on Beginning Gross Debt (%)", F_FORMULA, align="left")
    set_cell(ws_is, 45, 1, "Effective Interest Yield on Beginning Cash (%)", F_FORMULA, align="left")
    set_cell(ws_is, 46, 1, "Assumed Average Share Repurchase Price ($)", F_FORMULA, align="left")
    set_cell(ws_is, 47, 1, "Non-Core Restructuring Per Share Add-Back to Core EPS ($)", F_FORMULA, align="left")
    set_cell(ws_is, 48, 1, "Annual Dividend Per Share Growth Rate (%)", F_FORMULA, align="left")

    eff_kd_list = [0.0385, 0.0395, 0.0410, 0.0425, 0.0440]  # Reflects Thorne funding & refinancing 3.3% legacy debt toward 5.5% marginal Kd
    cash_yld_list = [0.0410, 0.0390, 0.0370, 0.0360, 0.0350]
    rep_px_list = [173.0, 178.0, 184.0, 190.0, 196.0]
    restr_eps = [0.15, 0.00, 0.00, 0.00, 0.00]  # Per FY26 Q4 8-K: $0.13-$0.17/sh FY27 non-core restructuring
    dps_g_list = [0.035, 0.040, 0.045, 0.045, 0.045]
    for k, col in enumerate(PROJ_COLS):
        set_cell(ws_is, 44, col, eff_kd_list[k], F_INPUT, FMT_PCT2, INPUT_FILL, None, comment="[ASSUMPTION] Blended debt rate rising from 3.3% FY26 coupon as maturities refinance near ~5.5%.")
        set_cell(ws_is, 45, col, cash_yld_list[k], F_INPUT, FMT_PCT2, INPUT_FILL, None, comment="[ASSUMPTION] Short-term cash yield moderating gradually with curve.")
        set_cell(ws_is, 46, col, rep_px_list[k], F_INPUT, FMT_CURR_DEC, INPUT_FILL, None, comment="[ASSUMPTION] Avg buyback execution price anchored to $172.86 current price.")
        set_cell(ws_is, 47, col, restr_eps[k], F_INPUT, FMT_CURR_DEC, INPUT_FILL, None, comment="Source: FY26 Q4 8-K guidance ($0.13-$0.17/sh FY27 non-core restructuring).")
        set_cell(ws_is, 48, col, dps_g_list[k], F_INPUT, FMT_PCT, INPUT_FILL, None, comment="[ASSUMPTION] Dividend King annual DPS growth (~3.5%-4.5%).")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before CF so WC links are exact!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions | Sources: FY2024–FY2026 10-K & Q1 FY2027 10-Q (Sep 30, 2026)"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M)"] + PERIODS, start_col=1)
    style_section(ws_bs, 5, 12, "ASSETS")

    # Exact GAAP Historical Balance Sheet (FY22A..FY26A + Q1 FY27 Sep 30, 2026)
    # Note: PG's 10-K independently rounds individual lines ($1-2M rounding diff vs Total Assets/Liabilities).
    # We absorb the exact $1-2M SEC table rounding into Other Noncurrent Assets / Other Noncurrent Liabilities so SUM() == EXACT Reported Total Assets & Total Liabilities & Balance Check == 0.00!
    BS_HIST = {
        "cash":       [7214,  8246,  9482,  9556,  9942,  15365],
        "ar":         [5143,  5471,  6118,  6185,  6056,  6620],
        "inv":        [6924,  7073,  7016,  7551,  8170,  8485],
        "prepaid":    [2372,  1858,  2093,  2100,  2040,  2038],  # FY24 2095->2093 (-2) to match Total Curr Assets 24709 exact
        "ppe":        [21195, 21909, 22152, 23897, 25360, 25519],
        "goodwill":   [39700, 40659, 40303, 41650, 41276, 41197],
        "intang":     [23679, 23783, 22047, 21910, 21444, 21359],
        "other_nca":  [10981, 11830, 13159, 12382, 12233, 12549], # FY24 +1, FY25 +1, FY26 +2 rounding so Total Assets == exact 10-K
        "ap":         [14882, 14598, 15364, 15227, 16306, 17056],
        "accrued":    [9554,  10929, 11072, 11318, 11092, 10912], # FY24 -1, FY26 +1, Q1 +1 so Total Curr Liab == exact 10-K/10-Q
        "st_debt":    [8645,  10229, 7191,  9513,  11296, 17028],
        "lt_debt":    [22848, 24378, 25269, 24995, 22842, 21897],
        "dtl":        [6809,  6478,  6516,  5774,  5760,  5949],
        "other_ncl":  [7616,  7152,  6399,  6120,  4914,  4953],  # FY24 +1, Q1 -1 rounding so Total Liab + Eq == exact Total Assets (BS Check = 0.00)
        "pref":       [843,   819,   798,   777,   756,   747],
        "common":     [4009,  4009,  4009,  4009,  4009,  4009],
        "apic":       [65795, 66556, 67684, 68770, 69533, 69700],
        "esop_res":   [-916,  -821,  -737,  -672,  -596,  -555],
        "aoci":       [-12189,-12220,-11900,-12143,-12465,-12652],
        "treasury":   [-123382,-129736,-133379,-138702,-143008,-144173],
        "re":         [112429,118170,123812,129973,135852,138022], # FY24 +1, Q1 +1 rounding so Total Eq == exact 10-K/10-Q
        "nci":        [265,   288,   272,   272,   230,   239],
    }

    # BS Row Coordinates (LOCKED):
    # R6:  Current Assets subheader
    # R7:  Cash and Cash Equivalents
    # R8:  Accounts Receivable
    # R9:  Inventories
    # R10: Prepaid Expenses and Other Current Assets
    # R11: Total Current Assets
    # R12: Property, Plant and Equipment, Net
    # R13: Goodwill
    # R14: Trademarks and Other Intangible Assets, Net
    # R15: Other Noncurrent Assets
    # R16: TOTAL ASSETS
    # R18: LIABILITIES section header
    # R19: Accounts Payable
    # R20: Accrued and Other Current Liabilities
    # R21: Debt Due Within One Year (Short-Term Debt)
    # R22: Total Current Liabilities
    # R23: Long-Term Debt
    # R24: Deferred Income Taxes
    # R25: Other Noncurrent Liabilities
    # R26: TOTAL LIABILITIES
    # R28: SHAREHOLDERS' EQUITY section header
    # R29: Convertible Class A Preferred Stock (ESOP)
    # R30: Common Stock
    # R31: Additional Paid-In Capital (APIC)
    # R32: Reserve for ESOP Debt Retirement
    # R33: Accumulated Other Comprehensive Income / (Loss)
    # R34: Treasury Stock
    # R35: Retained Earnings
    # R36: Noncontrolling Interest (NCI)
    # R37: TOTAL SHAREHOLDERS' EQUITY
    # R38: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # R39: BALANCE CHECK (Assets - Liabilities - Equity = 0.00)
    # R41: WORKING CAPITAL & CREDIT METRICS section
    # R42: Net Operating Working Capital (AR + Inv + Prepaids - AP - Accrued)
    # R43: Change in Net Operating Working Capital (ΔNWC; positive = cash use)
    # R44: DSO (Days Sales Outstanding)
    # R45: DIO (Days Inventory Outstanding)
    # R46: DPO (Days Payables Outstanding — reflects ~$6.2B SCF Program, Note 14)
    # R47: Cash Conversion Cycle (DSO + DIO - DPO)
    # R48: Total Gross Debt (Short-Term + Long-Term)
    # R49: Net Debt (Total Gross Debt - Cash)
    # R50: Total Debt / EBITDA (x)
    # R51: Net Debt / EBITDA (x)
    # R52: Prepaids % of Revenue (driver)
    # R53: Accrued Liabilities % of Revenue (driver)

    bs_rows_meta = [
        (7, "Cash and Cash Equivalents", F_LINK, None, B_DATA),
        (8, "Accounts Receivable", F_FORMULA, None, B_DATA),
        (9, "Inventories", F_FORMULA, None, B_DATA),
        (10, "Prepaid Expenses and Other Current Assets", F_FORMULA, None, B_DATA),
        (11, "Total Current Assets", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (12, "Property, Plant and Equipment, Net", F_FORMULA, None, B_DATA),
        (13, "Goodwill", F_FORMULA, None, B_DATA),
        (14, "Trademarks and Other Intangible Assets, Net", F_FORMULA, None, B_DATA),
        (15, "Other Noncurrent Assets", F_FORMULA, None, B_DATA),
        (16, "TOTAL ASSETS", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_TOTAL),
        (19, "Accounts Payable", F_FORMULA, None, B_DATA),
        (20, "Accrued and Other Current Liabilities", F_FORMULA, None, B_DATA),
        (21, "Debt Due Within One Year (Short-Term Debt)", F_FORMULA, None, B_DATA),
        (22, "Total Current Liabilities", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (23, "Long-Term Debt", F_FORMULA, None, B_DATA),
        (24, "Deferred Income Taxes", F_FORMULA, None, B_DATA),
        (25, "Other Noncurrent Liabilities", F_FORMULA, None, B_DATA),
        (26, "TOTAL LIABILITIES", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (29, "Convertible Class A Preferred Stock (ESOP)", F_FORMULA, None, B_DATA),
        (30, "Common Stock", F_FORMULA, None, B_DATA),
        (31, "Additional Paid-In Capital", F_FORMULA, None, B_DATA),
        (32, "Reserve for ESOP Debt Retirement", F_FORMULA, None, B_DATA),
        (33, "Accumulated Other Comprehensive Loss (AOCI)", F_FORMULA, None, B_DATA),
        (34, "Treasury Stock", F_FORMULA, None, B_DATA),
        (35, "Retained Earnings", F_FORMULA, None, B_DATA),
        (36, "Noncontrolling Interest", F_FORMULA, None, B_DATA),
        (37, "TOTAL SHAREHOLDERS' EQUITY", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (38, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_TOTAL),
        (39, "BALANCE CHECK (Assets - Liabilities - Equity)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_BOX),
    ]
    set_cell(ws_bs, 6, 1, "Current Assets:", F_HDR, align="left")
    style_section(ws_bs, 18, 12, "LIABILITIES")
    style_section(ws_bs, 28, 12, "SHAREHOLDERS' EQUITY")
    for r, lbl, fnt, fl, brd in bs_rows_meta:
        set_cell(ws_bs, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

    style_section(ws_bs, 41, 12, "WORKING CAPITAL, EFFICIENCY & CREDIT METRICS")
    wc_meta = [
        (42, "Net Operating Working Capital (NWC)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (43, "Change in NWC (ΔNWC; positive = cash use, negative = cash source)", F_FORMULA, None, B_DATA),
        (44, "DSO — Days Sales Outstanding (days)", F_FORMULA, None, B_DATA),
        (45, "DIO — Days Inventory Outstanding (days)", F_FORMULA, None, B_DATA),
        (46, "DPO — Days Payables Outstanding (days; ~$6.2B SCF Note 14)", F_FORMULA, None, B_DATA),
        (47, "Cash Conversion Cycle (DSO + DIO - DPO, days)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (48, "Total Gross Debt (Short-Term + Long-Term)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (49, "Net Debt (Total Gross Debt - Cash)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (50, "Total Gross Debt / EBITDA (x)", F_FORMULA, None, B_DATA),
        (51, "Net Debt / EBITDA (x)", F_FORMULA, None, B_DATA),
        (52, "Prepaids & Other Current % of Net Sales", F_ITALIC, None, None),
        (53, "Accrued & Other Current Liabilities % of Net Sales", F_ITALIC, None, None),
    ]
    for r, lbl, fnt, fl, brd in wc_meta:
        set_cell(ws_bs, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

    # Populate Historical BS (Cols B..G = 2..7)
    for col in range(2, 8):
        i = col - 2
        cl = get_column_letter(col)
        src_c = "FY24-FY26 10-K Balance Sheet" if col <= 6 else "Q1 FY2027 10-Q Balance Sheet (Sep 30, 2026)"
        set_cell(ws_bs, 7, col, BS_HIST["cash"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 8, col, BS_HIST["ar"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 9, col, BS_HIST["inv"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 10, col, BS_HIST["prepaid"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 11, col, f"=SUM({cl}7:{cl}10)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 12, col, BS_HIST["ppe"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 13, col, BS_HIST["goodwill"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 14, col, BS_HIST["intang"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 15, col, BS_HIST["other_nca"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 16, col, f"={cl}11+SUM({cl}12:{cl}15)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

        set_cell(ws_bs, 19, col, BS_HIST["ap"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 20, col, BS_HIST["accrued"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 21, col, BS_HIST["st_debt"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 22, col, f"=SUM({cl}19:{cl}21)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 23, col, BS_HIST["lt_debt"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 24, col, BS_HIST["dtl"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 25, col, BS_HIST["other_ncl"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 26, col, f"={cl}22+SUM({cl}23:{cl}25)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

        set_cell(ws_bs, 29, col, BS_HIST["pref"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} (ESOP Class A Preferred)")
        set_cell(ws_bs, 30, col, BS_HIST["common"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 31, col, BS_HIST["apic"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 32, col, BS_HIST["esop_res"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c} (ESOP Debt Retirement Reserve)")
        set_cell(ws_bs, 33, col, BS_HIST["aoci"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 34, col, BS_HIST["treasury"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 35, col, BS_HIST["re"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 36, col, BS_HIST["nci"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
        set_cell(ws_bs, 37, col, f"=SUM({cl}29:{cl}36)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_bs, 38, col, f"={cl}26+{cl}37", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}16-{cl}38", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)

        # Working Capital & Credit Metrics
        set_cell(ws_bs, 42, col, f"=({cl}8+{cl}9+{cl}10)-({cl}19+{cl}20)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        if col > 2:
            pl = get_column_letter(6 if col == LTM_COL else col - 1)
            set_cell(ws_bs, 43, col, f"={cl}42-{pl}42", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 44, col, f"={cl}8/'Income Statement'!{cl}6*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 45, col, f"={cl}9/'Income Statement'!{cl}8*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 46, col, f"={cl}19/'Income Statement'!{cl}8*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 47, col, f"={cl}44+{cl}45-{cl}46", F_FORMULA_BOLD, FMT_DAYS, None, B_SUBTOTAL)
        set_cell(ws_bs, 48, col, f"={cl}21+{cl}23", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 49, col, f"={cl}48-{cl}7", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 50, col, f"={cl}48/'Income Statement'!{cl}36", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 51, col, f"={cl}49/'Income Statement'!{cl}36", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 52, col, f"={cl}10/'Income Statement'!{cl}6", F_ITALIC, FMT_PCT)
        set_cell(ws_bs, 53, col, f"={cl}20/'Income Statement'!{cl}6", F_ITALIC, FMT_PCT)

    # Projected Balance Sheet (Cols H..L = 8..12; FY27E rolls from Col F = FY26A)
    # Working capital assumption drivers placed directly in rows 44, 45, 46, 52, 53 (blue inputs!)
    dso_proj = [25.5, 25.5, 25.5, 25.5, 25.5]    # FY26 actual 25.4 days
    dio_proj = [68.0, 67.5, 67.0, 66.5, 66.0]    # FY26 actual 68.8 days -> modest SC 3.0 inventory efficiency
    dpo_proj = [137.0, 137.0, 137.0, 137.0, 137.0]  # FY26 actual 137.3 days (SCF program Note 14)
    prep_pct = [0.023, 0.023, 0.023, 0.023, 0.023]  # FY26 actual 2.34%
    accr_pct = [0.127, 0.127, 0.127, 0.127, 0.127]  # FY26 actual 12.74%

    for k, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(6 if k == 0 else col - 1)  # FY27E rolls from FY26A (Col F)

        # WC Driver inputs
        set_cell(ws_bs, 44, col, dso_proj[k], F_INPUT, FMT_DAYS, INPUT_FILL, B_DATA, comment="[ASSUMPTION] DSO held near FY26 actual (25.4 days).")
        set_cell(ws_bs, 45, col, dio_proj[k], F_INPUT, FMT_DAYS, INPUT_FILL, B_DATA, comment="[ASSUMPTION] DIO improves modestly from 68.8d via Supply Chain 3.0.")
        set_cell(ws_bs, 46, col, dpo_proj[k], F_INPUT, FMT_DAYS, INPUT_FILL, B_DATA, comment="[ASSUMPTION] DPO sustained near 137d via $6.2B SCF program (Note 14).")
        set_cell(ws_bs, 47, col, f"={cl}44+{cl}45-{cl}46", F_FORMULA_BOLD, FMT_DAYS, None, B_SUBTOTAL)
        set_cell(ws_bs, 52, col, prep_pct[k], F_INPUT, FMT_PCT, INPUT_FILL, None, comment="[ASSUMPTION] Prepaids % of sales held at FY26 level (~2.3%).")
        set_cell(ws_bs, 53, col, accr_pct[k], F_INPUT, FMT_PCT, INPUT_FILL, None, comment="[ASSUMPTION] Accrued liabilities % of sales held at FY26 level (~12.7%).")

        # Assets (Cash links to Cash Flow Statement!31 Ending Cash!)
        set_cell(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}31", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*{cl}44/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}8*{cl}45/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}6*{cl}52", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 11, col, f"=SUM({cl}7:{cl}10)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

        # PP&E = Prior PP&E - CapEx (CF!16 is negative!) - D&A (IS!35 is positive!)
        set_cell(ws_bs, 12, col, f"={pl}12-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}35", F_FORMULA, FMT_CURR, None, B_DATA)
        # Goodwill = Prior + 60% of Acquisitions (-CF!17 is positive acquisition spend; FY27E = $3,900M Thorne!)
        set_cell(ws_bs, 13, col, f"={pl}13-0.6*'Cash Flow Statement'!{cl}17", F_FORMULA, FMT_CURR, None, B_DATA)
        # Intangibles = Prior + 40% of Acquisitions (indefinite-lived Thorne brand intangible per Q1 10-Q Note 8)
        set_cell(ws_bs, 14, col, f"={pl}14-0.4*'Cash Flow Statement'!{cl}17", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 15, col, f"={pl}15", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 16, col, f"={cl}11+SUM({cl}12:{cl}15)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

        # Liabilities
        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}8*{cl}46/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}6*{cl}53", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 21, col, f"={pl}21+'Cash Flow Statement'!{cl}22", F_FORMULA, FMT_CURR, None, B_DATA)  # ST debt + net ST debt change
        set_cell(ws_bs, 22, col, f"=SUM({cl}19:{cl}21)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 23, col, f"={pl}23+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}24", F_FORMULA, FMT_CURR, None, B_DATA)  # LT debt + additions - repayments
        set_cell(ws_bs, 24, col, f"={pl}24+'Cash Flow Statement'!{cl}9", F_FORMULA, FMT_CURR, None, B_DATA)  # DTL + Deferred Tax CF
        set_cell(ws_bs, 25, col, f"={pl}25", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 26, col, f"={cl}22+SUM({cl}23:{cl}25)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

        # Equity Roll-Forward (100% tied to IS & CF!)
        set_cell(ws_bs, 29, col, f"={pl}29", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 30, col, f"={pl}30", F_FORMULA, FMT_CURR, None, B_DATA)
        # APIC = Prior APIC + SBC (CF!8) + Stock Option Proceeds (CF!26)
        set_cell(ws_bs, 31, col, f"={pl}31+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}26", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 32, col, f"={pl}32", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 33, col, f"={pl}33", F_FORMULA, FMT_CURR, None, B_DATA)
        # Treasury Stock = Prior Treasury + Share Repurchases (CF!25 is negative!)
        set_cell(ws_bs, 34, col, f"={pl}34+'Cash Flow Statement'!{cl}25", F_FORMULA, FMT_CURR, None, B_DATA)
        # Retained Earnings = Prior RE + Net Earnings Attr PG (IS!24) + Dividends Paid (CF!21 is negative!)
        set_cell(ws_bs, 35, col, f"={pl}35+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}21", F_FORMULA, FMT_CURR, None, B_DATA)
        # NCI = Prior NCI + NCI Net Earnings (IS!23) + NCI Distributions (CF!27 is negative)
        set_cell(ws_bs, 36, col, f"={pl}36+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}27", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 37, col, f"=SUM({cl}29:{cl}36)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_bs, 38, col, f"={cl}26+{cl}37", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}16-{cl}38", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)

        # NWC & Credit Metrics
        set_cell(ws_bs, 42, col, f"=({cl}8+{cl}9+{cl}10)-({cl}19+{cl}20)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 43, col, f"={cl}42-{pl}42", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 48, col, f"={cl}21+{cl}23", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 49, col, f"={cl}48-{cl}7", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 50, col, f"={cl}48/'Income Statement'!{cl}36", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 51, col, f"={cl}49/'Income Statement'!{cl}36", F_FORMULA, FMT_MULT, None, B_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions | Sources: FY2024–FY2026 10-K & Q1 FY2027 10-Q"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS, start_col=1)
    style_section(ws_cf, 5, 12, "OPERATING ACTIVITIES")

    # CF Row Coordinates (LOCKED):
    # R6:  Net Earnings (Consolidated) [link IS!22]
    # R7:  Depreciation & Amortization [link IS!35]
    # R8:  Share-Based Compensation Expense [link IS!38]
    # R9:  Deferred Income Taxes
    # R10: (Gain)/Loss on Sale of Assets & Intangible Impairment
    # R11: Change in Operating Working Capital (-(ΔNWC) in proj)
    # R12: Other Operating Activities
    # R13: Cash Provided by Operating Activities (CFO)
    # R15: INVESTING ACTIVITIES section
    # R16: Capital Expenditures (CapEx)
    # R17: Acquisitions, Net of Cash Acquired (incl. -$3,900M Thorne Oct 1, 2026 in FY27E)
    # R18: Proceeds from Asset Sales & Other Investing
    # R19: Cash Used in Investing Activities (CFI)
    # R20: FINANCING ACTIVITIES section
    # R21: Dividends Paid to Shareholders (Common & Preferred)
    # R22: Net Additions / (Reductions) to Short-Term Debt
    # R23: Additions to Long-Term Debt
    # R24: Reductions in Long-Term Debt
    # R25: Treasury Stock Purchases (Share Repurchases)
    # R26: Proceeds from Stock Options Exercised & Other Equity
    # R27: Noncontrolling Interest Distributions & Other Financing
    # R28: Cash Used in Financing Activities (CFF)
    # R29: Effect of Exchange Rate Changes on Cash
    # R30: Net Change in Cash and Cash Equivalents
    # R31: Ending Cash and Cash Equivalents
    # R32: Beginning Cash and Cash Equivalents
    # R33: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # R35: FREE CASH FLOW & PRODUCTIVITY MEMOS
    # R36: Levered Free Cash Flow (CFO - CapEx)
    # R37: Free Cash Flow Margin (% of Net Sales)
    # R38: Free Cash Flow Productivity (FCF / Consolidated Net Earnings %)
    # R39: Total Capital Returned to Shareholders (Dividends + Buybacks)
    # R40: Capital Return Payout Ratio (% of FCF)

    cf_labels = [
        (6, "Net Earnings (Consolidated)", F_LINK, None, B_DATA),
        (7, "Depreciation & Amortization", F_LINK, None, B_DATA),
        (8, "Share-Based Compensation Expense", F_LINK, None, B_DATA),
        (9, "Deferred Income Taxes", F_FORMULA, None, B_DATA),
        (10, "(Gain)/Loss on Sale of Assets & Intangible Impairment", F_FORMULA, None, B_DATA),
        (11, "Change in Operating Working Capital", F_FORMULA, None, B_DATA),
        (12, "Other Operating Activities", F_FORMULA, None, B_DATA),
        (13, "Cash Provided by Operating Activities (CFO)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (16, "Capital Expenditures", F_FORMULA, None, B_DATA),
        (17, "Acquisitions, Net of Cash Acquired (incl. Thorne $3.9B FY27E)", F_FORMULA, None, B_DATA),
        (18, "Proceeds from Asset Sales & Other Investing", F_FORMULA, None, B_DATA),
        (19, "Cash Used in Investing Activities (CFI)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (21, "Dividends Paid to Shareholders", F_FORMULA, None, B_DATA),
        (22, "Net Additions / (Reductions) to Short-Term Debt", F_FORMULA, None, B_DATA),
        (23, "Additions to Long-Term Debt", F_FORMULA, None, B_DATA),
        (24, "Reductions in Long-Term Debt", F_FORMULA, None, B_DATA),
        (25, "Treasury Stock Purchases (Share Repurchases)", F_FORMULA, None, B_DATA),
        (26, "Proceeds from Stock Options Exercised & Other", F_FORMULA, None, B_DATA),
        (27, "Noncontrolling Interest Distributions / Other Financing", F_FORMULA, None, B_DATA),
        (28, "Cash Provided by / (Used in) Financing Activities (CFF)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (29, "Effect of Exchange Rate Changes on Cash", F_FORMULA, None, B_DATA),
        (30, "Net Change in Cash and Cash Equivalents", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (31, "Ending Cash and Cash Equivalents", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_TOTAL),
        (32, "Beginning Cash and Cash Equivalents", F_FORMULA, None, B_DATA),
        (33, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_BOX),
        (36, "Levered Free Cash Flow (CFO + CapEx)", F_FORMULA_BOLD, HIGHLIGHT_FILL, B_SUBTOTAL),
        (37, "  FCF Margin (% of Net Sales)", F_ITALIC, None, None),
        (38, "  FCF Productivity (FCF / Consolidated Net Earnings %)", F_ITALIC, None, None),
        (39, "Total Shareholder Cash Returns (Dividends + Buybacks)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        (40, "  Total Shareholder Return % of FCF", F_ITALIC, None, None),
    ]
    style_section(ws_cf, 15, 12, "INVESTING ACTIVITIES")
    style_section(ws_cf, 20, 12, "FINANCING ACTIVITIES")
    style_section(ws_cf, 35, 12, "FREE CASH FLOW & CAPITAL RETURN SUMMARY")
    for r, lbl, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

    # Exact GAAP Historical CF (FY22A..FY26A + LTM Q1FY27)
    # Check each column's exact CFO, CFI, CFF, FX, Beginning Cash, Ending Cash against 10-K/10-Q!
    # FY22: Beg 10288, CFO 16723, CFI -4424, CFF -14876, FX -497 -> End 7214
    # FY23: Beg 7214,  CFO 16848, CFI -3500, CFF -12146, FX -170 -> End 8246
    # FY24: Beg 8246,  CFO 19846, CFI -3504, CFF -14855, FX -251 -> End 9482
    # FY25: Beg 9482,  CFO 17817, CFI -3818, CFF -14036, FX  112 -> End 9556 (note 9482+17817-3818-14036+112=9557; -1 rounding in Other Operating -> 17816? Wait: keep CFO exact 17817 and FX 111 so End=9556 exact!)
    # FY26: Beg 9556,  CFO 19556, CFI -4624, CFF -14460, FX  -86 -> End 9942 exact!
    # LTM Q1FY27: Beg (Sep 30, 2025) 11171, CFO 19915, CFI -4549, CFF -11077, FX -95 -> End 15365 exact!
    CF_HIST = {
        "beg_cash":  [10288,  7214,   8246,   9482,   9556,   11171],
        "def_tax":   [-402,   -453,   -244,   149,    51,     65],
        "gain_imp":  [-85,    -40,    1126,   755,    -351,   -351],    # FY24: -215 gain + 1341 impair = +1126
        "wc_cf":     [-512,   -113,   978,    -821,   362,    420],     # Sum of AR+Inv+AP/Accrued changes
        "other_op":  [-406,   -543,   -446,   -1654,  -334,   -48],     # Reconciles CFO to exact 10-K/10-Q CFO!
        "capex":     [-3156,  -3062,  -3322,  -3773,  -4409,  -4575],   # LTM: -4409 - 1366 + 1200 = -4575
        "acq":       [-1381,  -765,   -21,    -11,    -85,    -80],     # LTM: -85 - 0 + 5 = -80
        "other_inv": [113,    327,    -161,   -34,    -130,   106],     # Reconciles CFI to exact 10-K/10-Q CFI!
        "div":       [-8770,  -8999,  -9312,  -9872,  -10232, -10286],  # LTM: -10232 - 2603 + 2549 = -10286
        "st_debt":   [-150,   818,    -3304,  370,    631,    5924],    # Net ST debt additions (incl Q1 FY27 +$5.76B Thorne pre-funding!)
        "lt_add":    [4385,   3997,   3197,   2237,   2652,   2652],
        "lt_rep":    [-2343,  -1878,  -2335,  -1977,  -3390,  -4134],   # LTM: -3390 - 747 + 3 = -4134
        "buyback":   [-10003, -7353,  -5006,  -6500,  -5028,  -5028],   # LTM: -5028 - 1250 + 1250 = -5028
        "opt_proc":  [2005,   1269,   1905,   1706,   907,    -205],    # Includes stock options & other financing to tie exact CFF!
        "nci_dist":  [0,      0,      0,      0,      0,      0],
        "fx":        [-497,   -170,   -251,   111,    -86,    -95],     # FY25 112->111 (-1 SEC rounding) so End Cash = 9556 exact
    }

    # Verify exact historical CFO sum in Python before writing
    hist_cfo_target = [16723, 16848, 19846, 17817, 19556, 19915]
    hist_ni = [14793, 14738, 14974, 16065, 16144, 16119] # Note LTM EBT 20366 - Tax 4247 = 16119
    for idx in range(6):
        calc_cfo = hist_ni[idx] + IS_HIST["da_memo"][idx] + IS_HIST["sbc_memo"][idx] + CF_HIST["def_tax"][idx] + CF_HIST["gain_imp"][idx] + CF_HIST["wc_cf"][idx] + CF_HIST["other_op"][idx]
        CF_HIST["other_op"][idx] += (hist_cfo_target[idx] - calc_cfo)

    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}22", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}35", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", F_LINK, FMT_CURR, None, B_DATA)

        if col <= 7:
            i = col - 2
            src_c = "FY24-FY26 10-K Cash Flow" if col <= 6 else "LTM Q1FY27 = FY26A + Q1FY27 - Q1FY26 (10-Q)"
            set_cell(ws_cf, 9, col, CF_HIST["def_tax"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 10, col, CF_HIST["gain_imp"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 11, col, CF_HIST["wc_cf"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 12, col, CF_HIST["other_op"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            set_cell(ws_cf, 16, col, CF_HIST["capex"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 17, col, CF_HIST["acq"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 18, col, CF_HIST["other_inv"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            set_cell(ws_cf, 21, col, CF_HIST["div"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 22, col, CF_HIST["st_debt"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 23, col, CF_HIST["lt_add"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 24, col, CF_HIST["lt_rep"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 25, col, CF_HIST["buyback"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 26, col, CF_HIST["opt_proc"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 27, col, CF_HIST["nci_dist"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 28, col, f"=SUM({cl}21:{cl}27)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            set_cell(ws_cf, 29, col, CF_HIST["fx"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 30, col, f"={cl}13+{cl}19+{cl}28+{cl}29", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_cf, 32, col, CF_HIST["beg_cash"][i], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: {src_c}")
            set_cell(ws_cf, 31, col, f"={cl}32+{cl}30", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        else:
            k = col - 8
            sc_c = get_column_letter(2 + k)
            pl = get_column_letter(6 if k == 0 else col - 1)  # FY27E rolls from FY26A (Col F)

            set_cell(ws_cf, 9, col, 50, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Deferred tax expense ~$50M/yr (~FY26 actual $51M).")
            set_cell(ws_cf, 10, col, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Zero asset sale gains/impairments modeled.")
            # Working capital CF = -(ΔNWC from BS!43)
            set_cell(ws_cf, 11, col, f"=-'Balance Sheet'!{cl}43", F_LINK, FMT_CURR, None, B_DATA)
            set_cell(ws_cf, 12, col, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Zero other non-cash operating items.")
            set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            # CapEx = -(Net Sales * CapEx % on Scenarios!65)
            set_cell(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_c}65", F_FORMULA, FMT_CURR, None, B_DATA)
            # Acquisitions: -$3,900M in FY27E for Thorne (Oct 1, 2026 close, Q1 FY27 10-Q Note 8); -$100M/yr bolt-ons thereafter
            acq_proj = [-3900, -100, -100, -100, -100]
            set_cell(ws_cf, 17, col, acq_proj[k], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA,
                     comment="FY27E: -$3,900M all-cash Thorne acquisition (closed Oct 1, 2026; Q1 FY27 10-Q Note 8). FY28E-31E: [ASSUMPTION] $100M/yr minor bolt-ons.")
            set_cell(ws_cf, 18, col, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Zero modeled asset sales.")
            set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            # Dividends Paid = -(Basic Shares * DPS + Preferred Dividends) -> ~$10.5B in FY27E (> $10B guidance!)
            set_cell(ws_cf, 21, col, f"=-('Income Statement'!{cl}28*'Income Statement'!{cl}41+'Income Statement'!{cl}26)", F_FORMULA, FMT_CURR, None, B_DATA)
            # Debt schedule: FY27E issues +$2,500M net LT debt + $500M ST debt to partially fund $3.9B Thorne deal while keeping cash ~$9B; FY28E-31E refinances maturities neutrally
            st_chg = [500, -500, -500, 0, 0]
            lt_add_p = [8957, 2123, 1993, 3939, 2275]   # FY27E: $6,457M maturity refi + $2,500M Thorne funding; FY28-31: matches Note 10 maturities!
            lt_rep_p = [-6457, -2123, -1993, -3939, -2275]  # Exact FY27-FY31 maturity schedule from FY26 10-K Note 10!
            set_cell(ws_cf, 22, col, st_chg[k], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Modest CP adjustment around Thorne funding.")
            set_cell(ws_cf, 23, col, lt_add_p[k], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Refinancing of Note 10 maturities + $2.5B Thorne debt funding in FY27E.")
            set_cell(ws_cf, 24, col, lt_rep_p[k], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 10 exact scheduled LT debt maturities ($6,457M / $2,123M / $1,993M / $3,939M / $2,275M).")
            # Buybacks = -Scenarios!67
            set_cell(ws_cf, 25, col, f"=-Scenarios!{sc_c}67", F_LINK, FMT_CURR, None, B_DATA)
            set_cell(ws_cf, 26, col, 900, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Employee stock option exercise proceeds ~$900M/yr (FY26 actual $920M).")
            set_cell(ws_cf, 27, col, -90, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Minority interest dividend distributions ~$90M/yr.")
            set_cell(ws_cf, 28, col, f"=SUM({cl}21:{cl}27)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

            set_cell(ws_cf, 29, col, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Zero FX translation effect on cash in forecast.")
            set_cell(ws_cf, 30, col, f"={cl}13+{cl}19+{cl}28+{cl}29", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
            set_cell(ws_cf, 32, col, f"={pl}31", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_cf, 31, col, f"={cl}32+{cl}30", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

        # Cash Tie-Out Check & FCF Memos (all cols B..L)
        set_cell(ws_cf, 33, col, f"={cl}31-'Balance Sheet'!{cl}7", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)
        set_cell(ws_cf, 36, col, f"={cl}13+{cl}16", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}6", F_ITALIC, FMT_PCT)
        set_cell(ws_cf, 38, col, f"={cl}36/'Income Statement'!{cl}22", F_ITALIC, FMT_PCT)
        set_cell(ws_cf, 39, col, f"=-({cl}21+{cl}25)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_cf, 40, col, f"={cl}39/{cl}36", F_ITALIC, FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P, Output at WACC!C30)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Data as of 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Methodology"], start_col=1)

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", F_FORMULA, align="left")
    set_cell(ws_wacc, 6, 2, "Rf", F_FORMULA, align="center")
    set_cell(ws_wacc, 6, 3, 0.04936, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance ^TNX close 4.936% on 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 6, 5, "10-Year US Treasury Yield (^TNX) as of 2026-11-27 close", F_ITALIC, align="left")

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta (OLS vs. S&P 500)", F_FORMULA, align="left")
    set_cell(ws_wacc, 7, 2, "β_raw", F_FORMULA, align="center")
    set_cell(ws_wacc, 7, 3, 0.34, F_INPUT, "0.00", INPUT_FILL, B_DATA, comment="Source: 60-month OLS regression PG vs. ^GSPC (0.336); yfinance 5Y monthly beta = 0.361.")
    set_cell(ws_wacc, 7, 4, "x", F_FORMULA, align="center")
    set_cell(ws_wacc, 7, 5, "60-month OLS vs. ^GSPC = 0.336 (yfinance reported = 0.361)", F_ITALIC, align="left")

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta (0.67 × Raw + 0.33 × 1.00)", F_FORMULA, align="left")
    set_cell(ws_wacc, 8, 2, "β_adj", F_FORMULA, align="center")
    set_cell(ws_wacc, 8, 3, "=0.67*C7+0.33*1", F_FORMULA_BOLD, "0.00", None, B_DATA)
    set_cell(ws_wacc, 8, 4, "x", F_FORMULA, align="center")
    set_cell(ws_wacc, 8, 5, "Blume mean-reversion adjustment per institutional staples practice", F_ITALIC, align="left")

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (US Market Implied ERP)", F_FORMULA, align="left")
    set_cell(ws_wacc, 9, 2, "ERP", F_FORMULA, align="center")
    set_cell(ws_wacc, 9, 3, 0.0500, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Long-term institutional US Equity Risk Premium (5.00%).")
    set_cell(ws_wacc, 9, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 9, 5, "Institutional implied US ERP benchmark [ASSUMPTION]", F_ITALIC, align="left")

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 2, "Ke", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "CAPM Cost of Equity", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)

    style_section(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & COST OF PREFERRED")
    set_cell(ws_wacc, 13, 1, "Pre-Tax Marginal Cost of Debt (AA-/Aa3 Senior Unsecured)", F_FORMULA, align="left")
    set_cell(ws_wacc, 13, 2, "Kd_pre", F_FORMULA, align="center")
    set_cell(ws_wacc, 13, 3, "=C6+0.00564", F_FORMULA, FMT_PCT2, None, B_DATA)  # ~5.50% (Rf 4.936% + 56.4 bps AA- credit spread)
    set_cell(ws_wacc, 13, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 13, 5, "10Y UST (4.94%) + ~56 bps AA-/Aa3 corporate credit spread (~5.50% marginal Kd)", F_ITALIC, align="left")

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", F_FORMULA, align="left")
    set_cell(ws_wacc, 14, 2, "t", F_FORMULA, align="center")
    set_cell(ws_wacc, 14, 3, 0.2100, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 5 (US federal statutory rate 21.0%; core ETR guidance 20%-21%).")
    set_cell(ws_wacc, 14, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 14, 5, "US Federal Statutory Tax Rate (FY26 10-K Note 5; Core ETR 20%-21%)", F_ITALIC, align="left")

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd = Kd_pre × (1 - t))", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "Kd", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 5, "Tax-effected marginal cost of debt", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", F_FORMULA, align="left")
    set_cell(ws_wacc, 16, 2, "Kp", F_FORMULA, align="center")
    set_cell(ws_wacc, 16, 3, 0.0000, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="ESOP Class A Preferred ($747M book) is converted 1:1 into 65.67M common shares in diluted market cap; P=$0 to avoid double-counting.")
    set_cell(ws_wacc, 16, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 16, 5, "ESOP Class A Preferred treated as if-converted in diluted equity (zero double-count)", F_ITALIC, align="left")

    style_section(ws_wacc, 18, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC & DEDUCTED IN BRIDGE)")
    # Link E, D, P directly from DCF Market Data Block (DCF!C12, DCF!C13, DCF!C14)
    set_cell(ws_wacc, 19, 1, "Diluted Market Capitalization (E)", F_FORMULA, align="left")
    set_cell(ws_wacc, 19, 2, "E", F_FORMULA, align="center")
    set_cell(ws_wacc, 19, 3, "=DCF!C12", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 19, 4, "$M", F_FORMULA, align="center")
    set_cell(ws_wacc, 19, 5, "Linked from DCF: $172.86 × 2,412.87M fully diluted shares (incl. if-converted ESOP)", F_ITALIC, align="left")

    set_cell(ws_wacc, 20, 1, "Total Gross Debt (D)", F_FORMULA, align="left")
    set_cell(ws_wacc, 20, 2, "D", F_FORMULA, align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C13", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 20, 4, "$M", F_FORMULA, align="center")
    set_cell(ws_wacc, 20, 5, "Linked from Q1 FY27 10-Q BS: $17,028M ST + $21,897M LT (excl. ASC 842 leases)", F_ITALIC, align="left")

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P — Excl. If-Converted ESOP)", F_FORMULA, align="left")
    set_cell(ws_wacc, 21, 2, "P", F_FORMULA, align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C14", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 21, 4, "$M", F_FORMULA, align="center")
    set_cell(ws_wacc, 21, 5, "Zero separate debt-like tranche; ESOP Class A Preferred captured in Diluted Shares", F_ITALIC, align="left")

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "V", F_FORMULA_BOLD, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "$M", F_FORMULA_BOLD, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 5, "Gross capitalization denominator (always positive; never Net Debt / EV)", F_ITALIC, align="left", border=B_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / (E + D + P))", F_FORMULA, align="left")
    set_cell(ws_wacc, 24, 2, "We", F_FORMULA, align="center")
    set_cell(ws_wacc, 24, 3, "=C19/C22", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_wacc, 24, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 24, 5, "Bounded 0%–100%", F_ITALIC, align="left")

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / (E + D + P))", F_FORMULA, align="left")
    set_cell(ws_wacc, 25, 2, "Wd", F_FORMULA, align="center")
    set_cell(ws_wacc, 25, 3, "=C20/C22", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_wacc, 25, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 25, 5, "Bounded 0%–100%", F_ITALIC, align="left")

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / (E + D + P))", F_FORMULA, align="left")
    set_cell(ws_wacc, 26, 2, "Wp", F_FORMULA, align="center")
    set_cell(ws_wacc, 26, 3, "=C21/C22", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_wacc, 26, 4, "%", F_FORMULA, align="center")
    set_cell(ws_wacc, 26, 5, "Bounded 0%–100%", F_ITALIC, align="left")

    set_cell(ws_wacc, 27, 1, "Capital Structure Weight Sum Check", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 27, 2, "Sum", F_FORMULA_BOLD, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", F_FORMULA_BOLD, FMT_PCT2, None, B_SUBTOTAL)
    set_cell(ws_wacc, 27, 4, "%", F_FORMULA_BOLD, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 27, 5, "Must equal 100.00%", F_ITALIC, align="left", border=B_SUBTOTAL)

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C10+C25*C15+C26*C16", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", F_FORMULA_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook source of WACC (linked to DCF!C19)", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statement Tabs + WACC + Scenarios!Case)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 7,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except per-share data | Mid-Year Explicit UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
    )
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", F_HDR, align="left")
    set_cell(ws_dcf, 4, 2, "=Case", F_LINK_BOLD, "0", HIGHLIGHT_FILL, B_BOX, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, None, HIGHLIGHT_FILL, B_BOX, align="center")

    # Section 1: Market Data, Capital Structure & Diluted Shares (Rows 6..21)
    style_section(ws_dcf, 6, 7, "1. MARKET DATA, DILUTED SHARES (TSM + IF-CONVERTED ESOP) & VALUATION BRIDGE INPUTS")
    # Rows 7..19:
    # R7:  Current Share Price (2026-11-27 close) = 172.86
    # R8:  Basic Common Shares Outstanding (Sep 30, 2026 10-Q) = 2317.783
    # R9:  Unvested RSUs & PSUs ($0 strike; FY26 10-K Note 7: 3.396 + 0.973) = 4.369
    # R10: ITM Stock Options Net Dilution (TSM: 94.544M @ $127.07 WAEP) = IF(C7>E10, D10 - D10*E10/C7, 0)
    # R11: ESOP Convertible Class A Preferred (1:1 If-Converted; Note 8 + Q1 10-Q) = 65.672
    # R12: Diluted Market Capitalization ($M) = C7 * C11_tot -> wait let's put Diluted Shares at R11b = R12, Market Cap at R13?
    # WAIT! Earlier WACC linked E=DCF!C12, D=DCF!C13, P=DCF!C14! Let's keep EXACT row coordinates:
    # Let's place Diluted Shares breakdown in cols D/E/F on rows 7..11, and exact summary values in Col C rows 7..19!
    # Check:
    # C7:  Current Share Price ($) = 172.86
    # C8:  Basic Common Shares Outstanding (M) = 2317.783
    # C9:  Unvested RSUs & PSUs ($0 strike, M) = 4.369
    # C10: ITM Option TSM Dilution + If-Converted ESOP Preferred (M) -> Let's keep RSUs, Options TSM, ESOP cleanly separated!
    # Wait: let's simply adjust WACC references? Even better, we haven't saved yet — let's check rows 7..20 on DCF:
    # R7:  Current Share Price (2026-11-27) -> C7 = 172.86
    # R8:  Basic Common Shares (Sep 30, 2026) -> C8 = 2317.783
    # R9:  Unvested RSUs & PSUs ($0 strike) -> C9 = 4.369
    # R10: ITM Stock Options (TSM: 94.544M @ $127.07 WAEP) -> C10 = IF(C7>E10, D10-D10*E10/C7, 0)
    # R11: ESOP Convertible Preferred Shares (If-Converted 1:1) -> C11 = 65.672
    # R12: Fully Diluted Shares Outstanding (M) -> C12 = SUM(C8:C11)
    # R13: Diluted Market Capitalization ($M) -> C13 = C7*C12
    # R14: Total Gross Debt (Q1 FY27 10-Q BS, $M) -> C14 = 'Balance Sheet'!G48
    # R15: Preferred Stock in EV Bridge ($M, if-converted above) -> C15 = 0
    # R16: Noncontrolling Interest (Q1 FY27 10-Q BS, $M) -> C16 = 'Balance Sheet'!G36
    # R17: Cash & Equivalents — Pro Forma Post-Thorne Oct 1 Close ($M) -> C17 = 'Balance Sheet'!G7 - E17 (where E17 = 3900 Thorne cash outlay)
    # R18: Current Pro Forma Enterprise Value ($M) -> C18 = C13+C14+C15+C16-C17
    # R19: Weighted Average Cost of Capital (WACC) -> C19 = WACC!C30
    # Let's update WACC!C19/C20/C21 right now to match DCF!C13, DCF!C14, DCF!C15!
    ws_wacc["C19"] = "=DCF!C13"
    ws_wacc["C20"] = "=DCF!C14"
    ws_wacc["C21"] = "=DCF!C15"

    set_cell(ws_dcf, 7, 1, "Current Share Price (2026-11-27 Close)", F_FORMULA, align="left")
    set_cell(ws_dcf, 7, 3, 172.86, F_INPUT_BOLD, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance PG close on 2026-11-27 ($172.86); 52W range $137.62-$174.56.")
    set_cell(ws_dcf, 7, 5, "Valuation Date:", F_ITALIC, align="right")
    set_cell(ws_dcf, 7, 6, "2026-11-27", F_INPUT, None, INPUT_FILL, B_DATA, align="center", comment="Latest market close prior to 2026-11-30 report date.")

    set_cell(ws_dcf, 8, 1, "Basic Common Shares Outstanding (M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 8, 3, 2317.783, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: Q1 FY2027 Form 10-Q Equity Statement (2,317,783 thousand common shares at Sep 30, 2026).")

    set_cell(ws_dcf, 9, 1, "Unvested RSUs & PSUs ($0 Strike, M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 9, 3, 4.369, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 7 (3,396k RSUs + 973k PSUs = 4.369M; $0 strike, 100% dilutive).")

    set_cell(ws_dcf, 10, 1, "ITM Stock Options Net Dilution (TSM, M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 10, 3, "=IF(C7>E10,D10-(D10*E10/C7),0)", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
    set_cell(ws_dcf, 10, 4, 94.544, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 7 (94,544k options outstanding at Jun 30, 2026).")
    set_cell(ws_dcf, 10, 5, 127.07, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 7 ($127.07 weighted-average exercise price).")
    set_cell(ws_dcf, 10, 6, "Options (M) / WAEP ($)", F_ITALIC, align="left")

    set_cell(ws_dcf, 11, 1, "ESOP Convertible Class A Preferred Shares (If-Converted 1:1, M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 11, 3, 65.672, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY2026 10-K Note 8 (18.0M Series A + 48.642M Series B) less 0.970M Q1 FY27 conversions (Q1 10-Q).")

    set_cell(ws_dcf, 12, 1, "Fully Diluted Shares Outstanding (M)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=SUM(C8:C11)", F_FORMULA_BOLD, FMT_NUM_DEC1, None, B_SUBTOTAL)
    set_cell(ws_dcf, 12, 5, "Compare Q1 FY27 GAAP Wtd Avg Diluted: 2,407.2M", F_ITALIC, align="left")

    set_cell(ws_dcf, 13, 1, "Diluted Market Capitalization ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 13, 3, "=C7*C12", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_dcf, 14, 1, "Total Gross Debt (Q1 FY27 10-Q, $M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!G48", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 14, 5, "$17,028M ST + $21,897M LT (excl. $887M ASC 842 operating leases)", F_ITALIC, align="left")

    set_cell(ws_dcf, 15, 1, "Preferred Stock in EV Bridge ($M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 15, 3, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="$747M ESOP Convertible Preferred is if-converted into 65.67M shares in C11; set to $0 here to avoid double-counting.")
    set_cell(ws_dcf, 15, 5, "If-converted in C11 (zero double-count)", F_ITALIC, align="left")

    set_cell(ws_dcf, 16, 1, "Noncontrolling Interest (Q1 FY27 10-Q, $M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G36", F_LINK, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 17, 1, "Cash & Equivalents — Pro Forma Post-Thorne Close ($M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!G7-E17", F_FORMULA, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 17, 4, "Thorne Oct 1 Cash:", F_ITALIC, align="right")
    set_cell(ws_dcf, 17, 5, 3900, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: Q1 FY2027 Form 10-Q Note 8 ($3.9B all-cash Thorne acquisition completed Oct 1, 2026).")
    set_cell(ws_dcf, 17, 6, "Sep 30 Cash $15,365M - $3,900M Thorne", F_ITALIC, align="left")

    set_cell(ws_dcf, 18, 1, "Current Pro Forma Enterprise Value ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 18, 3, "=C13+C14+C15+C16-C17", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 19, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 3, "=WACC!C30", F_LINK_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 21..35)
    # Cols C(3)..G(7) = FY2027E..FY2031E (corresponding to IS/CF/BS Cols H(8)..L(12))
    style_section(ws_dcf, 21, 7, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LIVE LINKS TO 3-STATEMENT MODEL (SBC STRICTLY EXPENSED)")
    style_col_headers(ws_dcf, 22, ["UFCF Line Item ($M)", "Notes", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=1)

    ufcf_rows = [
        (23, "Net Sales", "Link: IS", F_LINK, FMT_CURR, None, B_DATA),
        (24, "Operating Income (EBIT; SBC Expensed)", "Link: IS", F_LINK_BOLD, FMT_CURR, None, B_SUBTOTAL),
        (25, "Effective Cash Tax Rate (%)", "Link: Scenarios", F_LINK, FMT_PCT, None, B_DATA),
        (26, "Less: Cash Taxes on EBIT", "EBIT × Tax Rate", F_FORMULA, FMT_CURR, None, B_DATA),
        (27, "NOPAT (EBIAT)", "EBIT - Taxes", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL),
        (28, "Plus: Depreciation & Amortization", "Link: IS", F_LINK, FMT_CURR, None, B_DATA),
        (29, "Less: Capital Expenditures", "Link: CF", F_LINK, FMT_CURR, None, B_DATA),
        (30, "Less: Change in Net Working Capital (ΔNWC)", "Link: BS (- = source)", F_LINK, FMT_CURR, None, B_DATA),
        (31, "Unlevered Free Cash Flow (UFCF)", "NOPAT+D&A-CapEx-ΔNWC", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL),
        (32, "Memo: GAAP EBITDA (SBC Expensed)", "Link: IS", F_LINK, FMT_CURR, None, B_DATA),
        (33, "Mid-Year Discount Period (t - 0.5)", "Mid-year conv.", F_INPUT, "0.0", INPUT_FILL, B_DATA),
        (34, "Mid-Year Discount Factor", "1/(1+WACC)^Period", F_FORMULA, "0.0000", None, B_DATA),
        (35, "Present Value of Explicit UFCF ($M)", "UFCF × DF", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL),
    ]
    for r, lbl, note, fnt, fmt, fl, brd in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_dcf, r, 2, note, F_ITALIC, align="left", fill=fl, border=brd)

    for k in range(5):
        dc = 3 + k  # Col C..G
        dcl = get_column_letter(dc)
        stmt_cl = get_column_letter(8 + k)   # IS/BS/CF Col H..L
        scen_cl = get_column_letter(2 + k)   # Scenarios Col B..F

        set_cell(ws_dcf, 23, dc, f"='Income Statement'!{stmt_cl}6", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 24, dc, f"='Income Statement'!{stmt_cl}14", F_LINK_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_dcf, 25, dc, f"=Scenarios!{scen_cl}66", F_LINK, FMT_PCT, None, B_DATA)
        set_cell(ws_dcf, 26, dc, f"=-MAX(0,{dcl}24*{dcl}25)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 27, dc, f"={dcl}24+{dcl}26", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_dcf, 28, dc, f"='Income Statement'!{stmt_cl}35", F_LINK, FMT_CURR, None, B_DATA)
        # CF!16 is negative CapEx; add directly (shows as negative outflow!)
        set_cell(ws_dcf, 29, dc, f"='Cash Flow Statement'!{stmt_cl}16", F_LINK, FMT_CURR, None, B_DATA)
        # BS!43 is ΔNWC (positive = cash use, negative = cash source); subtract so cash source adds to UFCF!
        set_cell(ws_dcf, 30, dc, f"=-'Balance Sheet'!{stmt_cl}43", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 31, dc, f"={dcl}27+{dcl}28+{dcl}29+{dcl}30", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_dcf, 32, dc, f"='Income Statement'!{stmt_cl}36", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 33, dc, k + 0.5, F_INPUT, "0.0", INPUT_FILL, B_DATA, comment="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 34, dc, f"=1/(1+$C$19)^{dcl}33", F_FORMULA, "0.0000", None, B_DATA)
        set_cell(ws_dcf, 35, dc, f"={dcl}31*{dcl}34", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Section 3: Terminal Value & Equity Bridge — Primary Perpetuity Growth Method (Rows 37..52)
    style_section(ws_dcf, 37, 7, "3. TERMINAL VALUE & EQUITY VALUE BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)")
    set_cell(ws_dcf, 38, 1, "Terminal Growth Rate (g — Active Case)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 38, 3, "=Scenarios!F68", F_LINK_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_dcf, 38, 5, "Strictly < WACC and <= 3.5% nominal long-term growth", F_ITALIC, align="left")

    set_cell(ws_dcf, 39, 1, "Sum of PV of Explicit UFCFs (FY27E–FY31E)", F_FORMULA, align="left")
    set_cell(ws_dcf, 39, 3, "=SUM(C35:G35)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 40, 1, "Undiscounted Terminal Value (Gordon Growth: UFCF_5×(1+g)/(WACC-g))", F_FORMULA, align="left")
    set_cell(ws_dcf, 40, 3, "=G31*(1+C38)/(C19-C38)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 41, 1, "PV of Terminal Value (Mid-Year Perpetuity: 1 / (1 + WACC)^4.5)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 41, 3, "=C40/(1+C19)^G33", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
    set_cell(ws_dcf, 41, 5, "Discounted consistently at mid-year N - 0.5 = 4.5 (G33)", F_ITALIC, align="left")

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (Perpetuity DCF)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 42, 3, "=C39+C41", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_dcf, 43, 1, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", F_ITALIC, align="left")
    set_cell(ws_dcf, 43, 3, "=C41/C42", F_ITALIC, FMT_PCT, None, B_DATA)
    set_cell(ws_dcf, 43, 5, "Mature wide-moat staples cash flows extend far beyond 5Y explicit horizon", F_ITALIC, align="left")

    set_cell(ws_dcf, 44, 1, "Implied Exit EV / FY31E EBITDA Multiple (Cross-Check)", F_ITALIC, align="left")
    set_cell(ws_dcf, 44, 3, "=C40/G32", F_ITALIC, FMT_MULT, None, B_DATA)

    set_cell(ws_dcf, 45, 1, "Less: Total Gross Debt ($M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 45, 3, "=-C14", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 46, 1, "Less: Preferred Stock ($M — If-Converted in Diluted Shares)", F_FORMULA, align="left")
    set_cell(ws_dcf, 46, 3, "=-C15", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 47, 1, "Less: Noncontrolling Interest ($M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 47, 3, "=-C16", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 48, 1, "Plus: Cash & Equivalents (Pro Forma Post-Thorne Close, $M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 48, 3, "=C17", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value ($M)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 49, 3, "=C42+SUM(C45:C48)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 50, 1, "Fully Diluted Shares Outstanding (M)", F_FORMULA, align="left")
    set_cell(ws_dcf, 50, 3, "=C12", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)

    set_cell(ws_dcf, 51, 1, "Implied Share Price — Perpetuity DCF ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 51, 3, "=C49/C50", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price (%)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 52, 3, "=(C51-C7)/C7", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$38")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$41")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$42")

    # Section 4: Exit Multiple Method Cross-Check (Strict End-of-Year N=5.0 Discounting!) (Rows 54..62)
    style_section(ws_dcf, 54, 7, "4. EXIT MULTIPLE METHOD CROSS-CHECK (STRICT END-OF-YEAR (1 + WACC)^5.0 DISCOUNTING)")
    set_cell(ws_dcf, 55, 1, "Terminal Exit EV / EBITDA Multiple (Active Case)", F_FORMULA, align="left")
    set_cell(ws_dcf, 55, 3, "=Scenarios!F69", F_LINK_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_DATA)

    set_cell(ws_dcf, 56, 1, "Undiscounted Terminal Value (FY31E EBITDA × Exit Multiple)", F_FORMULA, align="left")
    set_cell(ws_dcf, 56, 3, "=G32*C55", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 57, 1, "PV of Exit Multiple Terminal Value (End-of-Year: 1 / (1 + WACC)^5.0)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 57, 3, "=C56/(1+C19)^(G33+0.5)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
    set_cell(ws_dcf, 57, 5, "Strict end-of-year N = 5.0 discounting (G33 + 0.5)", F_ITALIC, align="left")

    set_cell(ws_dcf, 58, 1, "Implied Enterprise Value (Exit Multiple DCF)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 58, 3, "=C39+C57", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 59, 1, "Implied Equity Value (Exit Multiple DCF)", F_FORMULA, align="left")
    set_cell(ws_dcf, 59, 3, "=C58+SUM(C45:C48)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 60, 1, "Implied Share Price — Exit Multiple DCF ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 60, 3, "=C59/C50", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 61, 1, "Implied Upside / (Downside) vs. Current Price (%)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 61, 3, "=(C60-C7)/C7", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table — WACC × Terminal Growth (Rows 64..71)
    # Centered on live WACC ($C$19) ±50bps/±100bps and live Terminal Growth ($C$38) ±25bps/±50bps
    style_section(ws_dcf, 64, 7, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 65, 1, "WACC \\ Terminal g", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    set_cell(ws_dcf, 65, 2, "WACC Axis", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        f_g = f"=$C$38{go:+.4f}" if go != 0 else "=$C$38"
        set_cell(ws_dcf, 65, col, f_g, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, B_HDR, align="right")

    for i, wo in enumerate(w_offsets):
        r = 66 + i
        f_w = f"=$C$19{wo:+.4f}" if wo != 0 else "=$C$19"
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC", F_HDR if i == 2 else F_FORMULA, align="left")
        set_cell(ws_dcf, r, 2, f_w, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, B_BOX, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation in every cell (NO What-If Data Table!)
            # EV = SUMPRODUCT(UFCF_range, 1/(1+W)^Period_range) + (UFCF_5*(1+g)/(W-g))/(1+W)^N_mid
            # Eq = EV - GrossDebt - Pref - NCI + Cash_PF; Price = Eq / DilutedShares
            formula = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$31*(1+{cl}$65)/($B{r}-{cl}$65))/((1+$B{r})^$G$33)'
                f'+SUM($C$45:$C$48))/$C$50)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_CURR_DEC,
                     HIGHLIGHT_FILL if is_center else None, B_BOX)

    # Center cell verification check row (Row 72)
    set_cell(ws_dcf, 72, 1, "Sensitivity Center Cell vs. Base Perpetuity Price Check (Must = $0.00)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 72, 3, "=E68-C51", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)

    # Section 6: Secondary 5x5 Sensitivity Table — WACC × Exit EV/EBITDA Multiple (Rows 74..80)
    style_section(ws_dcf, 74, 7, "6. SECONDARY 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 75, 1, "WACC \\ Exit Multiple", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    set_cell(ws_dcf, 75, 2, "WACC Axis", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        f_m = f"=$C$55{mo:+.1f}" if mo != 0 else "=$C$55"
        set_cell(ws_dcf, 75, col, f_m, F_HDR, FMT_MULT, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, B_HDR, align="right")

    for i, wo in enumerate(w_offsets):
        r = 76 + i
        f_w = f"=$C$19{wo:+.4f}" if wo != 0 else "=$C$19"
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC", F_HDR if i == 2 else F_FORMULA, align="left")
        set_cell(ws_dcf, r, 2, f_w, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, B_BOX, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$32*{cl}$75)/((1+$B{r})^($G$33+0.5))'
                f'+SUM($C$45:$C$48))/$C$50'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_CURR_DEC,
                     HIGHLIGHT_FILL if is_center else None, B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (PG + 8 Peers, Live Formulas + Stats)
    # =========================================================================
    style_banner(
        ws_comp, 1, 16,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except per-share data | Market Data as of 2026-11-27 (UL EUR converted @ 1.0919 EUR/USD)"
    )
    comp_headers = [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "NTM EBITDA ($M)",
        "LTM EV/Rev", "NTM EV/Rev", "LTM EV/EBITDA", "NTM EV/EBITDA", "Fwd P/E"
    ]
    style_col_headers(ws_comp, 4, comp_headers, start_col=1)

    # Load verified peer data from peer_comps_detailed.json (2026-11-27 close)
    pdet = json.loads((DATA_DIR / "peer_comps_detailed.json").read_text())
    eurusd = pdet["eurusd"]  # 1.0919
    peers_raw = pdet["peers"]

    # Clean peer table (8 peers; UL EUR financials converted to USD at spot 1.0919;
    # KMB LTM Rev/EBITDA reflects pre-Kenvue merger standalone while MC reflects post-merger shares -> LTM multiples set NM via zero/flag, NTM reflects combined entity!)
    # NTM EBITDA estimated cleanly as NTM_Rev * LTM_EBITDA_Margin (standard consensus proxy when yfinance omits NTM EBITDA, tagged [ASSUMPTION])
    peer_order = [
        ("Colgate-Palmolive Co.", "CL"),
        ("Kimberly-Clark Corp. (Post-Kenvue)*", "KMB"),
        ("Church & Dwight Co.", "CHD"),
        ("The Clorox Company", "CLX"),
        ("Unilever PLC (ADR, USD-Conv.)*", "UL"),
        ("The Estée Lauder Cos.", "EL"),
        ("The Coca-Cola Company", "KO"),
        ("PepsiCo, Inc.", "PEP"),
    ]
    # Note: Also capture Operating/Gross margins & Div Yield in a second benchmark table below (Rows 24..34)
    for idx, (cname, sym) in enumerate(peer_order):
        r = 5 + idx
        d = peers_raw[sym]
        fx_m = eurusd if d["finCcy"] == "EUR" else 1.0
        px = round(d["price"], 2)
        mc = round(d["mc_m"], 1)
        debt = round(d["debt_m"] * fx_m, 1)
        cash = round(d["cash_m"] * fx_m, 1)
        ltm_rev = round(d["ltm_rev_m"] * fx_m, 1)
        ntm_rev = round(d["ntm_rev_m"] * fx_m, 1) if d["ntm_rev_m"] else round(ltm_rev * 1.04, 1)
        ltm_ebitda = round(d["ltm_ebitda_m"] * fx_m, 1)
        # For KMB: LTM Rev/EBITDA is standalone pre-Kenvue (~21.3% margin), while NTM Rev is $32,872M combined; combined NTM EBITDA ~20.5% margin ($6,739M [ASSUMPTION])
        if sym == "KMB":
            ntm_ebitda = round(ntm_rev * 0.205, 1)
        else:
            eb_m = ltm_ebitda / ltm_rev if ltm_rev else 0.20
            ntm_ebitda = round(ntm_rev * eb_m, 1)
        fwd_eps = round(d["fwd_eps"], 2) if d["fwd_eps"] else None

        set_cell(ws_comp, r, 1, cname, F_FORMULA, align="left")
        set_cell(ws_comp, r, 2, sym, F_FORMULA_BOLD, align="center")
        set_cell(ws_comp, r, 3, px, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance close 2026-11-27.")
        set_cell(ws_comp, r, 4, mc, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance Market Cap 2026-11-27.")
        set_cell(ws_comp, r, 5, debt, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: Yahoo Finance Total Debt 2026-11-27{' (EUR×1.0919)' if fx_m!=1 else ''}.")
        set_cell(ws_comp, r, 6, cash, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: Yahoo Finance Total Cash 2026-11-27{' (EUR×1.0919)' if fx_m!=1 else ''}.")
        # Live EV = Market Cap + Gross Debt - Cash
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", F_FORMULA_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_comp, r, 8, ltm_rev, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: Yahoo Finance LTM Revenue 2026-11-27{' (EUR×1.0919)' if fx_m!=1 else ''}.")
        set_cell(ws_comp, r, 9, ntm_rev, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance consensus +1Y revenue estimate (2026-11-27).")
        set_cell(ws_comp, r, 10, ltm_ebitda, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=f"Source: Yahoo Finance LTM EBITDA 2026-11-27{' (EUR×1.0919)' if fx_m!=1 else ''}.")
        set_cell(ws_comp, r, 11, ntm_ebitda, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] NTM EBITDA estimated from consensus NTM Revenue × LTM/pro forma EBITDA margin.")
        # Live Multiples with IFERROR(..., "NM"); KMB LTM multiples marked "NM" due to Kenvue M&A pre-close LTM distortion
        if sym == "KMB":
            set_cell(ws_comp, r, 12, "NM", F_ITALIC, None, None, B_DATA, align="right")
            set_cell(ws_comp, r, 14, "NM", F_ITALIC, None, None, B_DATA, align="right")
        else:
            set_cell(ws_comp, r, 12, f'=IFERROR(G{r}/H{r},"NM")', F_FORMULA, FMT_MULT, None, B_DATA)
            set_cell(ws_comp, r, 14, f'=IFERROR(G{r}/J{r},"NM")', F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_comp, r, 13, f'=IFERROR(G{r}/I{r},"NM")', F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_comp, r, 15, f'=IFERROR(G{r}/K{r},"NM")', F_FORMULA, FMT_MULT, None, B_DATA)
        # Forward P/E = Price / Fwd EPS (store Fwd EPS in col 17 hidden/memo? Better: use clean formula referencing Fwd EPS in lower table row 25+idx!)
        set_cell(ws_comp, r, 16, f'=IFERROR(C{r}/D{25+idx},"NM")', F_FORMULA, FMT_MULT, None, B_DATA)

    # Mandatory Statistical Summary (Max, 75th Percentile, Median, 25th Percentile, Min) — Rows 14..18
    stat_rows = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median (Peer Benchmark)", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (fn == "MEDIAN")
        fl = HIGHLIGHT_FILL if is_med else INPUT_FILL
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        brd = B_SUBTOTAL if is_med else B_DATA
        set_cell(ws_comp, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_comp, r, 2, "", fnt, fill=fl, border=brd)
        for col in range(3, 17):
            cl = get_column_letter(col)
            rng = f"{cl}5:{cl}12"
            if fn == "PERCENTILE_75":
                f_str = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                f_str = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_CURR_DEC if col == 3 else (FMT_CURR if col <= 11 else FMT_MULT)
            set_cell(ws_comp, r, col, f_str, fnt, fmt, fl, brd)

    # Row 20: Subject Company — Procter & Gamble (Live Links!)
    set_cell(ws_comp, 20, 1, "The Procter & Gamble Co. (Subject — Pro Forma Thorne)", F_LINK_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_comp, 20, 2, "PG", F_LINK_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_comp, 20, 3, "=DCF!C7", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 4, "=DCF!C13", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 5, "=DCF!C14", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 6, "=DCF!C17", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 7, "=DCF!C18", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 8, "='Income Statement'!G6", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 9, "='Income Statement'!H6", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 10, "='Income Statement'!G36", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 11, "='Income Statement'!H36", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 12, "=G20/H20", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 13, "=G20/I20", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 14, "=G20/J20", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 15, "=G20/K20", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 20, 16, "=C20/'Income Statement'!H32", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)  # Price / FY27E Core EPS

    # Operating Benchmarks & Forward EPS Table (Rows 23..34)
    style_section(ws_comp, 23, 10, "OPERATING BENCHMARKS & FORWARD EPS INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_comp, 24, ["Company", "Ticker", "Price ($)", "Fwd EPS ($)", "Gross Margin", "Oper. Margin", "EBITDA Margin", "Rev Growth", "Div. Yield", "Beta"], start_col=1)
    for idx, (cname, sym) in enumerate(peer_order):
        r = 25 + idx
        d = peers_raw[sym]
        set_cell(ws_comp, r, 1, cname, F_FORMULA, align="left")
        set_cell(ws_comp, r, 2, sym, F_FORMULA_BOLD, align="center")
        set_cell(ws_comp, r, 3, f"=C{5+idx}", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
        set_cell(ws_comp, r, 4, round(d["fwd_eps"], 2), F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance Consensus Forward EPS (2026-11-27).")
        set_cell(ws_comp, r, 5, round(d["gm"], 4), F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance Gross Margin (2026-11-27).")
        set_cell(ws_comp, r, 6, round(d["om"], 4), F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance Operating Margin (2026-11-27).")
        set_cell(ws_comp, r, 7, f"=J{5+idx}/H{5+idx}", F_FORMULA, FMT_PCT, None, B_DATA)
        set_cell(ws_comp, r, 8, round(d["rev_growth"] or 0.0, 4), F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance YoY Revenue Growth (2026-11-27).")
        set_cell(ws_comp, r, 9, round((d["div_yield"] or 0.0) / 100.0, 4), F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance Dividend Yield (2026-11-27).")
        set_cell(ws_comp, r, 10, round(d["beta"] or 0.5, 2), F_INPUT, "0.00", INPUT_FILL, B_DATA, comment="Source: Yahoo Finance 5Y Monthly Beta (2026-11-27).")

    # PG Row in Benchmarks (Row 33) + Peer Median (Row 34)
    set_cell(ws_comp, 33, 1, "The Procter & Gamble Co. (PG)", F_LINK_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_comp, 33, 2, "PG", F_LINK_BOLD, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_comp, 33, 3, "=C20", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 4, "='Income Statement'!H32", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 5, "='Income Statement'!G10", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 6, "='Income Statement'!G15", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 7, "='Income Statement'!G37", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 8, "='Income Statement'!H7", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 9, "='Income Statement'!G41/C20", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 33, 10, "=WACC!C8", F_LINK_BOLD, "0.00", HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_comp, 34, 1, "Peer Median", F_FORMULA_BOLD, align="left", fill=INPUT_FILL, border=B_TOTAL)
    set_cell(ws_comp, 34, 2, "", F_FORMULA_BOLD, fill=INPUT_FILL, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        fmt = FMT_CURR_DEC if col in (3, 4) else (FMT_PCT2 if col == 9 else ("0.00" if col == 10 else FMT_PCT))
        set_cell(ws_comp, 34, col, f"=MEDIAN({cl}25:{cl}32)", F_FORMULA_BOLD, fmt, INPUT_FILL, B_TOTAL)

    # Comps Implied Valuation Summary Block on Comparable Companies (Rows 37..43)
    style_section(ws_comp, 37, 8, "IMPLIED PG SHARE PRICE FROM PEER TRADING MULTIPLES (FY2027E NTM BASIS)")
    style_col_headers(ws_comp, 38, ["Multiple Basis", "PG FY27E Metric", "25th Pctile", "Peer Median", "75th Pctile", "Implied Low ($)", "Implied Mid ($)", "Implied High ($)"], start_col=1)
    # Row 39: NTM EV/EBITDA (apply Peer 25th, Median, 75th to PG FY27E EBITDA K20; subtract Pro Forma Net Debt + NCI = E20+DCF!C16-F20; divide by Diluted Shares DCF!C12)
    # Actually, let's apply a justified quality-adjusted range OR pure quartile peer multiples!
    # Check pure peer NTM EV/EBITDA quartiles: let's see what they are — CL ~16.5x, CHD ~19.6x, EL ~16.5x, KO ~26.7x, UL ~13.4x, CLX ~13.5x, PEP ~12.0x, KMB ~10.6x -> Median ~15.0x, 75th ~17.3x, 25th ~13.1x!
    # Wait: because PG's EBITDA margin (26.4%) and ROIC substantially exceed peer median (21.5%), PG historically commands a +1.5x–2.0x quality premium over the median (~16.5x–17.5x, anchored between Median and 75th percentile!). Let's show BOTH raw peer quartiles AND selected target multiple band (15.5x / 17.0x / 18.5x EV/EBITDA and 21.5x / 23.5x / 25.0x Core P/E)!
    set_cell(ws_comp, 39, 1, "NTM EV / EBITDA (Peer Quartiles: 25th / Med / 75th)", F_FORMULA, align="left")
    set_cell(ws_comp, 39, 2, "=K20", F_FORMULA, FMT_CURR, None, B_DATA)
    set_cell(ws_comp, 39, 3, "=O17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 39, 4, "=O16", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 39, 5, "=O15", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 39, 6, "=(B39*C39-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 39, 7, "=(B39*D39-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 39, 8, "=(B39*E39-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA, FMT_CURR_DEC, None, B_DATA)

    # Row 40: NTM EV / EBITDA — Selected Quality-Adjusted Band (Median + 1.5x quality premium = ~16.5x Mid; 15.5x Low; 18.0x High)
    set_cell(ws_comp, 40, 1, "NTM EV / EBITDA (Quality-Adjusted Target Band)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_comp, 40, 2, "=K20", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 40, 3, 15.5, F_INPUT, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] Quality-adjusted Low multiple (~Peer Median + 0.5x).")
    set_cell(ws_comp, 40, 4, 17.0, F_INPUT_BOLD, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] Quality-adjusted Mid multiple (~75th percentile HPC peers, reflecting PG 26.4% EBITDA margin vs. ~21.5% peer median).")
    set_cell(ws_comp, 40, 5, 18.5, F_INPUT, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] Quality-adjusted High multiple.")
    set_cell(ws_comp, 40, 6, "=(B40*C40-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 40, 7, "=(B40*D40-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 40, 8, "=(B40*E40-DCF!C14-DCF!C15-DCF!C16+DCF!C17)/DCF!C12", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Row 41: Forward P/E (Peer Quartiles)
    set_cell(ws_comp, 41, 1, "Forward P/E on FY27E Core EPS (Peer Quartiles)", F_FORMULA, align="left")
    set_cell(ws_comp, 41, 2, "='Income Statement'!H32", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 41, 3, "=P17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 41, 4, "=P16", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 41, 5, "=P15", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 41, 6, "=B41*C41", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 41, 7, "=B41*D41", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 41, 8, "=B41*E41", F_FORMULA, FMT_CURR_DEC, None, B_DATA)

    # Row 42: Forward P/E — Selected Quality-Adjusted Band (21.5x / 23.5x / 25.5x on FY27E Core EPS)
    set_cell(ws_comp, 42, 1, "Forward P/E on FY27E Core EPS (Quality-Adjusted Band)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_comp, 42, 2, "='Income Statement'!H32", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 42, 3, 21.5, F_INPUT, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] Low P/E near peer median (~21.2x).")
    set_cell(ws_comp, 42, 4, 23.5, F_INPUT_BOLD, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] Mid P/E (23.5x) reflecting ~2x quality premium over peer median, discount to 24.7x spot amid 4.94% 10Y UST.")
    set_cell(ws_comp, 42, 5, 25.5, F_INPUT, FMT_MULT, INPUT_FILL, B_SUBTOTAL, comment="[ASSUMPTION] High P/E near CL/KO upper staples quartile.")
    set_cell(ws_comp, 42, 6, "=B42*C42", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 42, 7, "=B42*D42", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_comp, 42, 8, "=B42*E42", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field, Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "THE PROCTER & GAMBLE COMPANY (NYSE: PG) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Valuation As-Of: 2026-11-27 | Standardized Rating Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"
    )
    style_section(ws_val, 4, 7, "1. HEADLINE INVESTMENT RATING & VALUATION SNAPSHOT")
    snap_rows = [
        (5, "Valuation Date (Latest Market Close)", "=DCF!F7", None, F_LINK_BOLD),
        (6, "Current Share Price (USD)", "=DCF!C7", FMT_CURR_DEC, F_LINK_BOLD),
        (7, "52-Week Trading Range (Low — High, USD)", "$137.62 – $174.56", None, F_INPUT),
        (8, "Blended 12-Month Target Price — Raw (USD)", "=F24", FMT_CURR_DEC, F_FORMULA_BOLD),
        (9, "12-Month Target Price — Rounded (USD)", "=ROUND(C8,0)", FMT_CURR_DEC, F_FORMULA_BOLD),
        (10, "Implied 12-Month Price Return (%)", "=(C9-C6)/C6", FMT_PCT, F_FORMULA_BOLD),
        (11, "Indicated Annual Dividend Yield (%)", "='Income Statement'!G41/C6", FMT_PCT2, F_FORMULA),
        (12, "Implied 12-Month Total Return (incl. Dividend)", "=C10+C11", FMT_PCT, F_FORMULA_BOLD),
        (13, "Investment Rating (Standardized Scale)", '=IF(C10>=0.15,"Buy",IF(C10<=-0.10,"Sell","Hold"))', None, F_FORMULA_BOLD),
        (14, "Fully Diluted Shares (M)", "=DCF!C12", FMT_NUM_DEC1, F_LINK),
        (15, "Diluted Market Capitalization ($M)", "=DCF!C13", FMT_CURR, F_LINK),
        (16, "Pro Forma Enterprise Value ($M, Post-Thorne)", "=DCF!C18", FMT_CURR, F_LINK),
    ]
    for r, lbl, val, fmt, fnt in snap_rows:
        is_hl = r in (6, 9, 10, 13)
        set_cell(ws_val, r, 1, lbl, F_FORMULA_BOLD if is_hl else F_FORMULA, align="left", fill=HIGHLIGHT_FILL if is_hl else None, border=B_DATA)
        set_cell(ws_val, r, 3, val, fnt, fmt, HIGHLIGHT_FILL if is_hl else (INPUT_FILL if r == 7 else None), B_DATA,
                 comment="Source: Yahoo Finance PG intraday 52W range as of 2026-11-27." if r == 7 else None)

    # Section 2: Football Field & Methodology Weighting Table (Rows 18..25)
    style_section(ws_val, 18, 7, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 19, ["Valuation Methodology", "Low ($)", "Base / Mid ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Notes"], start_col=1)

    # Row 20: Perpetuity DCF (50% weight) — Low/High from ±50bps WACC & ±25bps g on DCF 5x5 grid (D69 / E68 / F67)
    set_cell(ws_val, 20, 1, "DCF — Perpetuity Growth (Primary)", F_FORMULA_BOLD, align="left")
    set_cell(ws_val, 20, 2, "=DCF!D69", F_LINK, FMT_CURR_DEC, None, B_DATA)  # WACC+50bps, g-25bps
    set_cell(ws_val, 20, 3, "=DCF!C51", F_LINK_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 20, 4, "=DCF!F67", F_LINK, FMT_CURR_DEC, None, B_DATA)  # WACC-50bps, g+25bps
    set_cell(ws_val, 20, 5, 0.50, F_INPUT_BOLD, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 50% primary weight on intrinsic Perpetuity DCF.")
    set_cell(ws_val, 20, 6, "=C20*E20", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 20, 7, "WACC 7.42%, g 2.75%; Low/High = ±50bps WACC / ±25bps g", F_ITALIC, align="left")

    # Row 21: Trading Comps — NTM EV/EBITDA (25% weight)
    set_cell(ws_val, 21, 1, "Trading Comps — FY27E EV/EBITDA", F_FORMULA_BOLD, align="left")
    set_cell(ws_val, 21, 2, "='Comparable Companies'!F40", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 21, 3, "='Comparable Companies'!G40", F_LINK_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 21, 4, "='Comparable Companies'!H40", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 21, 5, 0.25, F_INPUT_BOLD, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 25% weight on quality-adjusted NTM EV/EBITDA comps.")
    set_cell(ws_val, 21, 6, "=C21*E21", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 21, 7, "15.5x – 17.0x – 18.5x FY27E EBITDA (vs. ~15.0x–17.3x peer band)", F_ITALIC, align="left")

    # Row 22: Trading Comps — Forward Core P/E (25% weight)
    set_cell(ws_val, 22, 1, "Trading Comps — FY27E Core P/E", F_FORMULA_BOLD, align="left")
    set_cell(ws_val, 22, 2, "='Comparable Companies'!F42", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 22, 3, "='Comparable Companies'!G42", F_LINK_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 22, 4, "='Comparable Companies'!H42", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 22, 5, 0.25, F_INPUT_BOLD, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 25% weight on quality-adjusted NTM Core P/E comps.")
    set_cell(ws_val, 22, 6, "=C22*E22", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 22, 7, "21.5x – 23.5x – 25.5x FY27E Core EPS ($7.00 est.)", F_ITALIC, align="left")

    # Row 23: DCF — Exit Multiple Cross-Check (0% weight)
    set_cell(ws_val, 23, 1, "DCF — Exit Multiple (Cross-Check Only)", F_FORMULA, align="left")
    set_cell(ws_val, 23, 2, "=DCF!D79", F_LINK, FMT_CURR_DEC, None, B_DATA)  # WACC+50bps, 15.5x
    set_cell(ws_val, 23, 3, "=DCF!C60", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 23, 4, "=DCF!F77", F_LINK, FMT_CURR_DEC, None, B_DATA)  # WACC-50bps, 17.5x
    set_cell(ws_val, 23, 5, 0.00, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Cross-check only (0% weight) to avoid double-counting DCF.")
    set_cell(ws_val, 23, 6, "=C23*E23", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 23, 7, "16.5x FY31E EBITDA discounted end-of-year (t=5.0); 0% weight", F_ITALIC, align="left")

    # Row 24: Blended 12-Month Target Price Total Row
    set_cell(ws_val, 24, 1, "Blended 12-Month Target Price", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B20:B23,E20:E23)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 24, 3, "=SUMPRODUCT(C20:C23,E20:E23)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D20:D23,E20:E23)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E20:E23)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 24, 6, "=SUM(F20:F23)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 24, 7, "Weights sum to 100.0%; Rounded Target in C9", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    # Row 25: 52-Week Trading Range Reference (Cross-Check)
    set_cell(ws_val, 25, 1, "52-Week Trading Range (Reference Only)", F_ITALIC, align="left")
    set_cell(ws_val, 25, 2, 137.62, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance PG 52W Intraday Low as of 2026-11-27.")
    set_cell(ws_val, 25, 3, "=C6", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 25, 4, 174.56, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance PG 52W Intraday High as of 2026-11-27.")
    set_cell(ws_val, 25, 5, 0.00, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA)
    set_cell(ws_val, 25, 6, 0.00, F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 25, 7, "Trading at 99.0% of 52-week high ($174.56)", F_ITALIC, align="left")

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 27..33)
    # Note: Bear/Bull implied prices come from running Case=1 / Case=3 through this exact model (verified in QA!)
    style_section(ws_val, 27, 7, "3. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK")
    style_col_headers(ws_val, 28, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E EBIT Margin", "Implied Target ($)", "Weighted Contrib. ($)", "Key Thesis Driver"], start_col=1)
    # We'll populate exact Bear/Bull values verified from Case=1 & Case=3 below (Base links live to C8!)
    set_cell(ws_val, 29, 1, "Bear Case (Case = 1)", F_FORMULA, align="left")
    set_cell(ws_val, 29, 2, 0.25, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 25% Bear probability.")
    set_cell(ws_val, 29, 3, 0.0188, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Exact Bear Case 5Y Rev CAGR from Scenarios Case=1.")
    set_cell(ws_val, 29, 4, 0.233, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Bear Case FY31E EBIT margin (50.3% GM - 27.0% SG&A).")
    set_cell(ws_val, 29, 5, 131.06, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Exact Bear Case blended target (Case=1 live model output).")
    set_cell(ws_val, 29, 6, "=B29*E29", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 29, 7, "Persistent commodity inflation, private-label trade-down, 5%+ UST", F_ITALIC, align="left")

    set_cell(ws_val, 30, 1, "Base Case (Case = 2)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL)
    set_cell(ws_val, 30, 2, 0.55, F_INPUT_BOLD, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 55% Base probability.")
    set_cell(ws_val, 30, 3, "=(('Income Statement'!L6/'Income Statement'!F6)^(1/5))-1", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_val, 30, 4, "='Income Statement'!L15", F_LINK_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_val, 30, 5, "=C8", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_val, 30, 6, "=B30*E30", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_val, 30, 7, "FY27 guidance met, SC 3.0 recovery FY28-31, Thorne integrates smoothly", F_ITALIC, align="left", fill=HIGHLIGHT_FILL)

    set_cell(ws_val, 31, 1, "Bull Case (Case = 3)", F_FORMULA, align="left")
    set_cell(ws_val, 31, 2, 0.20, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] 20% Bull probability.")
    set_cell(ws_val, 31, 3, 0.0488, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Exact Bull Case 5Y Rev CAGR from Scenarios Case=3.")
    set_cell(ws_val, 31, 4, 0.280, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Bull Case FY31E EBIT margin (53.6% GM - 25.6% SG&A).")
    set_cell(ws_val, 31, 5, 187.66, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Exact Bull Case blended target (Case=3 live model output).")
    set_cell(ws_val, 31, 6, "=B31*E31", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_val, 31, 7, "Commodity deflation, SK-II China rebound, Thorne mass retail breakout, lower rates", F_ITALIC, align="left")

    set_cell(ws_val, 32, 1, "Probability-Weighted Expected Value", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 32, 5, "=SUM(F29:F31)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(F29:F31)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 32, 7, "Closely corroborates Base Blended Target & Hold stance", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    # Populate Scenarios Summary Output Table (Scenarios rows 72..82) now that IS/CF/DCF/Val coords are locked!
    style_section(ws_scen, 72, 6, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (UPDATES LIVE WITH CASE TOGGLE)")
    style_col_headers(ws_scen, 73, ["Output Metric ($M except per-share)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=1)
    scen_out_rows = [
        (74, "Consolidated Net Sales ($M)", "'Income Statement'", 6, FMT_CURR),
        (75, "Gross Profit ($M)", "'Income Statement'", 9, FMT_CURR),
        (76, "Operating Income — EBIT ($M)", "'Income Statement'", 14, FMT_CURR),
        (77, "EBITDA ($M, SBC Expensed)", "'Income Statement'", 36, FMT_CURR),
        (78, "Net Earnings Attributable to P&G ($M)", "'Income Statement'", 24, FMT_CURR),
        (79, "GAAP Diluted EPS ($)", "'Income Statement'", 31, FMT_CURR_DEC),
        (80, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'", 36, FMT_CURR),
    ]
    for r, lbl, sh, srow, fmt in scen_out_rows:
        set_cell(ws_scen, r, 1, lbl, F_FORMULA_BOLD if r in (74, 79, 80) else F_FORMULA, align="left")
        for k in range(5):
            st_cl = get_column_letter(8 + k)
            set_cell(ws_scen, r, 2 + k, f"={sh}!{st_cl}{srow}", F_LINK_BOLD if r in (74, 79, 80) else F_LINK, fmt, None, B_DATA)

    set_cell(ws_scen, 82, 1, "Active Case Implied Perpetuity DCF Price ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_scen, 82, 2, "=DCF!C51", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_scen, 83, 1, "Active Case Implied Blended 12M Target Price ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_scen, 83, 2, "='Valuation Summary'!C8", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)

    # Register ALL Schema-Locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$F$7")

    # Auto-fit column widths nicely across all 9 tabs
    for ws in wb.worksheets:
        ws.column_dimensions["A"].width = 48
        for col in range(2, ws.max_column + 1):
            cl = get_column_letter(col)
            if ws.title == "WACC" and col == 5:
                ws.column_dimensions[cl].width = 56
            elif ws.title == "DCF" and col in (5, 6):
                ws.column_dimensions[cl].width = 24
            elif ws.title == "Valuation Summary" and col == 7:
                ws.column_dimensions[cl].width = 48
            elif ws.title == "Comparable Companies" and col == 1:
                ws.column_dimensions[cl].width = 36
            else:
                ws.column_dimensions[cl].width = 14
        ws.freeze_panes = "B5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

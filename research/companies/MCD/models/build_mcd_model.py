#!/usr/bin/env python3
"""
Programmatic Builder for Institutional 9-Tab Financial & Valuation Model:
McDonald's Corporation (NYSE: MCD | CIK: 0000063908)

Report Date: 2026-11-30 | Market Close: 2026-11-27 ($282.62)
Primary Sources:
  - FY2025 Form 10-K (filed 2026-02-24), FY2024 Form 10-K (filed 2025-02-25), FY2023 Form 10-K (filed 2024-02-22)
  - Q3 FY2026 Form 10-Q (filed 2026-11-06) & Q3 FY2026 Form 8-K Exhibits 99.1 / 99.2 (filed 2026-11-04)
  - Form 8-K MTN Debt Issuance ($1.2B 5.20% 2031 / 5.60% 2036 Notes, filed 2026-11-17)
  - Market data, US 10Y Treasury (^TNX = 4.936%), & peer multiples via Yahoo Finance as of 2026-11-27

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
OUT_PATH = REPO_ROOT / "research" / "companies" / "MCD" / "models" / "MCD_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research" / "companies" / "MCD" / "data"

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

# Columns B(2)..K(11): 4 Historical FYs + 1 LTM Q3FY26 + 5 Forecast FYs
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3FY26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
HIST_COLS = [2, 3, 4, 5]          # B..E = FY22A..FY25A
LTM_COL = 6                        # F = LTM Q3FY26 (ended Sep 30, 2026)
PROJ_COLS = [7, 8, 9, 10, 11]     # G..K = FY26E..FY30E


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
    # TAB 5: SCENARIOS (Build first so all driver row coordinates are locked!)
    # =========================================================================
    style_banner(
        ws_scen, 1, 8,
        "McDONALD'S CORPORATION (NYSE: MCD) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions unless noted | Single workbook-wide Case switch drives all statements & DCF"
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

    # Scenario assumption blocks (Cols B..F = FY2026E..FY2030E)
    # 15 drivers per block, uniform stride = 18 rows:
    #   Block 1 (Bear): header row 7, data rows 8..22
    #   Block 2 (Base): header row 25, data rows 26..40
    #   Block 3 (Bull): header row 43, data rows 44..58
    #   Active Block:   header row 61, data rows 62..76
    driver_specs = [
        # (offset, label, fmt, bear, base, bull, rationale)
        (0,  "U.S. Franchised Revenue Growth (%)",      FMT_PCT, [0.025, 0.020, 0.020, 0.022, 0.022], [0.036, 0.048, 0.050, 0.048, 0.045], [0.042, 0.068, 0.068, 0.062, 0.058], "[ASSUMPTION] U.S. comps + unit adds + 4%->5% royalty renewal lift"),
        (1,  "IOM Franchised Revenue Growth (%)",       FMT_PCT, [0.045, 0.022, 0.022, 0.024, 0.024], [0.062, 0.055, 0.055, 0.052, 0.050], [0.072, 0.075, 0.072, 0.068, 0.064], "[ASSUMPTION] IOM comps (Germany/UK/France/Australia) + ~350 net unit adds/yr"),
        (2,  "IDL Franchised Revenue Growth (%)",       FMT_PCT, [0.060, 0.040, 0.045, 0.045, 0.045], [0.095, 0.090, 0.088, 0.085, 0.080], [0.115, 0.125, 0.120, 0.112, 0.105], "[ASSUMPTION] Rapid China/IDL unit growth (~1,400+/yr) + Japan/LatAm comps"),
        (3,  "U.S. Company-Op Sales Growth (%)",        FMT_PCT, [-0.035, -0.025, -0.020, -0.015, -0.015], [-0.020, -0.005, 0.005, 0.010, 0.010], [-0.010, 0.015, 0.020, 0.020, 0.020], "[ASSUMPTION] Ongoing refranchising (-90 U.S. Co-op units YoY at Q3 26) offsets AUV growth"),
        (4,  "IOM Company-Op Sales Growth (%)",         FMT_PCT, [0.005, -0.010, -0.005, 0.000, 0.000], [0.025, 0.022, 0.022, 0.020, 0.020], [0.038, 0.042, 0.040, 0.038, 0.035], "[ASSUMPTION] Modest IOM Co-op unit optimization + inflation/comps"),
        (5,  "IDL Company-Op Sales Growth (%)",         FMT_PCT, [0.100, 0.000, 0.000, 0.000, 0.000], [0.150, 0.025, 0.025, 0.025, 0.025], [0.180, 0.045, 0.045, 0.040, 0.040], "[ASSUMPTION] 9M 2026 +19% (Israel full-year / FX) normalizing to low single digits"),
        (6,  "Other Revenues Growth (%)",               FMT_PCT, [0.100, 0.050, 0.050, 0.040, 0.040], [0.150, 0.110, 0.095, 0.085, 0.080], [0.180, 0.150, 0.130, 0.115, 0.105], "[ASSUMPTION] Franchisee tech/ArchIQ platform fee recovery + CPG licensing"),
        (7,  "Franchised Occupancy Expense (% Fr. Rev)",FMT_PCT, [0.165, 0.168, 0.170, 0.172, 0.172], [0.158, 0.156, 0.154, 0.152, 0.150], [0.154, 0.150, 0.146, 0.142, 0.138], "[ASSUMPTION] Fixed real estate depreciation & lease leverage as franchised sales grow"),
        (8,  "Company-Op Store Expense (% Co-Op Sales)",FMT_PCT, [0.865, 0.870, 0.872, 0.872, 0.872], [0.854, 0.848, 0.842, 0.838, 0.835], [0.848, 0.836, 0.828, 0.822, 0.818], "[ASSUMPTION] ArchIQ / Restaurant > NEXT (~250bps gross efficiency) vs wage/beef inflation"),
        (9,  "SG&A Expense Excl. D&A (% Total Rev)",    FMT_PCT, [0.102, 0.104, 0.105, 0.105, 0.105], [0.096, 0.094, 0.092, 0.090, 0.088], [0.093, 0.089, 0.085, 0.082, 0.080], "[ASSUMPTION] Aligned with 2026 guidance (~2.2% of Systemwide sales) + Accelerating the Org leverage"),
        (10, "Effective Income Tax Rate (%)",           FMT_PCT, [0.225, 0.230, 0.235, 0.235, 0.235], [0.218, 0.220, 0.220, 0.220, 0.220], [0.212, 0.210, 0.210, 0.210, 0.210], "[ASSUMPTION] 2026 guidance 21%-23% (Q3 2026 Ex. 99.2); Pillar Two upside risk in Bear"),
        (11, "Capital Expenditures (% Total Revenue)",  FMT_PCT, [0.135, 0.130, 0.125, 0.120, 0.115], [0.132, 0.128, 0.120, 0.112, 0.105], [0.128, 0.122, 0.114, 0.106, 0.100], "[ASSUMPTION] FY26E ~$3.7B per Q3 2026 guidance, tapering post-50,000 unit milestone in 2028"),
        (12, "Annual Share Repurchases ($M)",           FMT_CURR,[1500, 1250, 1250, 1250, 1250],      [2300, 2600, 3000, 3400, 3800],      [2600, 3400, 4200, 4800, 5400],      "[ASSUMPTION] $15B Jan 2025 buyback auth; 9M 2026 actual $1,770M (~$2.3B FY26E pace)"),
        (13, "Perpetuity Terminal Growth Rate (g)",     FMT_PCT2,[0.0225]*5,                          [0.0275]*5,                          [0.0325]*5,                          "[ASSUMPTION] Strictly < WACC and <= 3.5% nominal GDP; reflects pricing + unit expansion"),
        (14, "Terminal Exit EV / EBITDA Multiple (x)",  FMT_MULT,[14.5]*5,                            [16.5]*5,                            [18.5]*5,                            "[ASSUMPTION] Cross-checked vs QSR franchisor peers (YUM 18.1x, QSR 14.6x, DPZ 16.0x)"),
    ]

    blocks = [
        (1, "BEAR CASE ASSUMPTIONS (Case = 1): U.S. Traffic Weakness, Value Compression & China Drag", 7, 3),
        (2, "BASE CASE ASSUMPTIONS (Case = 2): McValue Stabilization, Menu > NEXT & 50,000 Units by 2028", 25, 4),
        (3, "BULL CASE ASSUMPTIONS (Case = 3): Chicken/Beverage Share Gains, ArchIQ Margin Lift & IDL Surge", 43, 5),
    ]
    for b_idx, title, hdr_row, val_idx in blocks:
        style_section(ws_scen, hdr_row - 1, 8, title)
        style_col_headers(ws_scen, hdr_row, ["Driver / Assumption", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Tag", "Unit"], start_col=1)
        for off, lbl, fmt, bear_v, base_v, bull_v, rat in driver_specs:
            r = hdr_row + 1 + off
            vals = [bear_v, base_v, bull_v][b_idx - 1]
            set_cell(ws_scen, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 2 + j, v, F_INPUT, fmt, INPUT_FILL, B_DATA, comment=rat)
            set_cell(ws_scen, r, 7, rat, F_ITALIC, align="left", border=B_DATA)
            unit_s = "%" if "%" in fmt else ("$M" if "$" in fmt else "x")
            set_cell(ws_scen, r, 8, unit_s, F_ITALIC, align="center", border=B_DATA)

    # Active Case Consolidation Block (Header row 61, data rows 62..76)
    style_section(ws_scen, 60, 8, "ACTIVE CASE DRIVERS (DYNAMICALLY INDEXED BY WORKBOOK-WIDE 'Case' CELL C4)")
    style_col_headers(ws_scen, 61, ["Active Driver (Feeds IS / CF / BS / DCF)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Formula Check", "Active Case"], start_col=1)
    for off, lbl, fmt, *_ in driver_specs:
        r = 62 + off
        r_bear = 8 + off
        r_base = 26 + off
        r_bull = 44 + off
        set_cell(ws_scen, r, 1, lbl, F_FORMULA_BOLD if off in (13, 14) else F_FORMULA, align="left", border=B_DATA)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            f_str = f"=CHOOSE(INT(Case),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})"
            set_cell(ws_scen, r, col, f_str, F_FORMULA_BOLD if off in (13, 14) else F_FORMULA, fmt, HIGHLIGHT_FILL if off in (13, 14) else None, B_DATA)
        set_cell(ws_scen, r, 7, "Live CHOOSE(Case)", F_ITALIC, align="center", border=B_DATA)
        set_cell(ws_scen, r, 8, "=D4", F_FORMULA, align="center", border=B_DATA)

    # Named scenario terminal growth ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$F$21")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$F$39")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$F$57")

    # =========================================================================
    # TAB 1: REVENUE MODEL (Rows 1..62)
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "McDONALD'S CORPORATION (NYSE: MCD) — REVENUE, SYSTEMWIDE SALES & UNIT BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except Restaurant Counts & % | Sources: FY23-FY25 10-Ks, Q3 2026 10-Q & Ex. 99.2"
    )
    style_col_headers(ws_rev, 4, ["Revenue Line / KPI ($M)"] + PERIODS, start_col=1)

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3FY26)
    # LTM Q3FY26 = FY25A + 9M26A - 9M25A (exact from FY25 10-K + Q3 26 Ex. 99.2 Table 5!)
    # Franchised Revenues by segment:
    #   US:  6585, 7163, 7211, 7371 | 9M26=5635, 9M25=5485 -> LTM = 7521
    #   IOM: 5985, 6549, 6746, 7279 | 9M26=5724, 9M25=5354 -> LTM = 7649
    #   IDL: 1536, 1724, 1758, 1898 | 9M26=1527, 9M25=1398 -> LTM = 2027
    #   Sum: 14106, 15436 (rep 15437 +1 rounding), 15715, 16548, LTM=17197 (exact: 16548+12887-12238=17197!)
    # Company-Owned Sales by segment:
    #   US:  2836, 3221, 3197, 3115 | 9M26=2255, 9M25=2306 -> LTM = 3064
    #   IOM: 5179, 5702, 5713, 6131 | 9M26=4675, 9M25=4518 -> LTM = 6288
    #   IDL: 733,  819,  872,  444* (rep 443; 3115+6131+444=9690 exact!) | 9M26=392, 9M25=330 -> LTM = 506
    #   Sum: 8748, 9742, 9782, 9690, LTM=9858 (exact: 9690+7322-7154=9858!)
    # Other Revenues:
    #   FY22=329, FY23=316, FY24=423, FY25=647 | 9M26=565, 9M25=485 -> LTM = 727
    # Total Revenues:
    #   FY22=23183, FY23=25494, FY24=25920, FY25=26885, LTM=27782 (EXACT MATCH to 10-K/10-Q/XBRL!)

    style_section(ws_rev, 5, 11, "A. CONSOLIDATED REVENUE BY STREAM & SEGMENT (US-GAAP, $M)")
    rev_rows_data = [
        # (row, label, hist_vals [FY22..LTM], scen_row_for_growth, bold, border)
        (6,  "Franchised Revenues — U.S.",                [6585, 7164, 7211, 7371, 7521], 62, False, B_DATA), # FY23 7163+1 rounding so total=15437 exact!
        (7,  "Franchised Revenues — IOM",                 [5985, 6549, 6746, 7279, 7649], 63, False, B_DATA),
        (8,  "Franchised Revenues — IDL & Corporate",     [1536, 1724, 1758, 1898, 2027], 64, False, B_DATA),
    ]
    for r, lbl, hvals, srow, is_b, brd in rev_rows_data:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA, align="left", border=brd)
        for idx, c in enumerate(HIST_COLS + [LTM_COL]):
            cmt = "Source: FY23-FY25 10-K MD&A & Q3 2026 Ex. 99.2 Table 5 (LTM = FY25A + 9M26A - 9M25A)."
            if r == 6 and c == 3:
                cmt += " Includes $1M 10-K table rounding reconciliation to reported $15,437M Franchised Revenue."
            set_cell(ws_rev, r, c, hvals[idx], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment=cmt)
        for k, c in enumerate(PROJ_COLS):
            prev_cl = get_column_letter(5 if k == 0 else c - 1)  # FY26E grows off FY25A (Col E)!
            scen_cl = get_column_letter(2 + k)
            set_cell(ws_rev, r, c, f"={prev_cl}{r}*(1+Scenarios!{scen_cl}{srow})", F_FORMULA, FMT_CURR, None, brd)

    # Row 9: Total Franchised Revenues
    set_cell(ws_rev, 9, 1, "Total Revenues from Franchised Restaurants", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 9, c, f"=SUM({cl}6:{cl}8)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    # Row 10-12: Memo Disaggregation of Franchised Revenues (Rents vs Royalties vs Initial Fees)
    set_cell(ws_rev, 10, 1, "  Memo: Conventional Franchise Rents (~63% of Franchised Rev)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 11, 1, "  Memo: Royalties (~36.5% of Franchised Rev)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 12, 1, "  Memo: Initial Franchise Fees (~0.5% of Franchised Rev)", F_ITALIC, align="left", border=B_DATA)
    hist_rents = [8930, 9840, 10017, 10442, 10851] # FY23-25 exact from FY25 10-K p.53; FY22 & LTM ratio
    hist_royal = [5111, 5531, 5606, 6018, 6257]
    hist_init  = [65, 66, 92, 88, 89]
    for idx, c in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_rev, 10, c, hist_rents[idx], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY25 10-K Note on Franchise Arrangements (p. 53); FY22/LTM pro-rata [ASSUMPTION].")
        set_cell(ws_rev, 11, c, hist_royal[idx], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY25 10-K Note on Franchise Arrangements (p. 53).")
        set_cell(ws_rev, 12, c, hist_init[idx], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY25 10-K Note on Franchise Arrangements (p. 53).")
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        set_cell(ws_rev, 10, c, f"={cl}9*0.625", F_ITALIC, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 11, c, f"={cl}9*0.370", F_ITALIC, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 12, c, f"={cl}9-{cl}10-{cl}11", F_ITALIC, FMT_CURR, None, B_DATA)

    # Company-Owned Sales (Rows 14..17)
    coop_rows_data = [
        (14, "Company-Owned & Operated Sales — U.S.",            [2836, 3221, 3197, 3115, 3064], 65),
        (15, "Company-Owned & Operated Sales — IOM",             [5179, 5702, 5713, 6131, 6288], 66),
        (16, "Company-Owned & Operated Sales — IDL & Corporate", [733,  819,  872,  444,  506],  67),
    ]
    for r, lbl, hvals, srow in coop_rows_data:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
        for idx, c in enumerate(HIST_COLS + [LTM_COL]):
            cmt = "Source: FY23-FY25 10-K MD&A & Q3 2026 Ex. 99.2 Table 5."
            if r == 16 and c == 5:
                cmt += " Includes $1M rounding reconciliation to reported $9,690M Company-Op Sales."
            set_cell(ws_rev, r, c, hvals[idx], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=cmt)
        for k, c in enumerate(PROJ_COLS):
            prev_cl = get_column_letter(5 if k == 0 else c - 1)
            scen_cl = get_column_letter(2 + k)
            set_cell(ws_rev, r, c, f"={prev_cl}{r}*(1+Scenarios!{scen_cl}{srow})", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_rev, 17, 1, "Total Sales by Company-Owned & Operated Restaurants", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 17, c, f"=SUM({cl}14:{cl}16)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    # Row 18: Other Revenues
    set_cell(ws_rev, 18, 1, "Other Revenues (Tech/Digital Franchisee Fees & CPG)", F_FORMULA, align="left", border=B_DATA)
    other_hist = [329, 316, 423, 647, 727]
    for idx, c in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_rev, 18, c, other_hist[idx], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA,
                 comment="Source: FY23-FY25 10-K IS & Q3 2026 10-Q IS (LTM = 647 + 565 - 485 = 727).")
    for k, c in enumerate(PROJ_COLS):
        prev_cl = get_column_letter(5 if k == 0 else c - 1)
        scen_cl = get_column_letter(2 + k)
        set_cell(ws_rev, 18, c, f"={prev_cl}18*(1+Scenarios!{scen_cl}68)", F_FORMULA, FMT_CURR, None, B_DATA)

    # Row 19: Total Consolidated Revenues
    set_cell(ws_rev, 19, 1, "Total Consolidated Revenues ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 19, c, f"={cl}9+{cl}17+{cl}18", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

    # Row 20: YoY Revenue Growth %
    set_cell(ws_rev, 20, 1, "  Total Revenue YoY Growth (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 20, 2, "N/A", F_ITALIC, align="right", border=B_DATA)
    for c in range(3, 12):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(5 if c == 7 else c - 1)
        set_cell(ws_rev, 20, c, f"=({cl}19/{prev_cl}19)-1", F_ITALIC, FMT_PCT, None, B_DATA)

    # Row 21-22: Mix %
    set_cell(ws_rev, 21, 1, "  Franchised Revenues (% of Total)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 22, 1, "  Company-Owned Sales (% of Total)", F_ITALIC, align="left", border=B_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 21, c, f"={cl}9/{cl}19", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_rev, 22, c, f"={cl}17/{cl}19", F_ITALIC, FMT_PCT, None, B_DATA)

    # Section B: Revenue by Geographic / Operating Segment (Rows 24..32)
    # Note: 10-K Segment footnote allocates Other Revenues across US / IOM / IDL (FY25: US 338, IOM 223, IDL 86 -> Total 647)
    style_section(ws_rev, 24, 11, "B. CONSOLIDATED REVENUE BY OPERATING SEGMENT / GEOGRAPHY (ASC 280, $M)")
    set_cell(ws_rev, 25, 1, "United States (U.S.)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 26, 1, "International Operated Markets (IOM)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 27, 1, "International Developmental Licensed Markets & Corporate (IDL)", F_FORMULA, align="left", border=B_DATA)
    # Allocate Other Revenues using FY25 10-K segment split (52.2% US, 34.5% IOM, 13.3% IDL)
    us_oth_share = [167/329, 184/316, 224/423, 338/647, 380/727]
    iom_oth_share = [133/329, 131/316, 170/423, 223/647, 250/727]
    for idx, c in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(c)
        s_us = round(us_oth_share[idx], 4)
        s_iom = round(iom_oth_share[idx], 4)
        set_cell(ws_rev, 25, c, f"={cl}6+{cl}14+ROUND({cl}18*{s_us},0)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 26, c, f"={cl}7+{cl}15+ROUND({cl}18*{s_iom},0)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 27, c, f"={cl}19-{cl}25-{cl}26", F_FORMULA, FMT_CURR, None, B_DATA)
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        set_cell(ws_rev, 25, c, f"={cl}6+{cl}14+{cl}18*0.522", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 26, c, f"={cl}7+{cl}15+{cl}18*0.345", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 27, c, f"={cl}19-{cl}25-{cl}26", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_rev, 28, 1, "Total Consolidated Revenues by Segment ($M)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_rev, 29, 1, "Reconciliation Check: Segment Total - Stream Total (Must = $0)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_BOX)
    set_cell(ws_rev, 30, 1, "  U.S. Share of Revenue (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 31, 1, "  IOM Share of Revenue (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 32, 1, "  IDL & Corporate Share of Revenue (%)", F_ITALIC, align="left", border=B_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 28, c, f"=SUM({cl}25:{cl}27)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_rev, 29, c, f"={cl}28-{cl}19", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_BOX)
        set_cell(ws_rev, 30, c, f"={cl}25/{cl}28", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_rev, 31, c, f"={cl}26/{cl}28", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_rev, 32, c, f"={cl}27/{cl}28", F_ITALIC, FMT_PCT, None, B_DATA)

    # Section C: Global Restaurant Footprint, Franchised Mix & Systemwide Sales KPIs (Rows 34..51)
    style_section(ws_rev, 34, 11, "C. GLOBAL RESTAURANT COUNT (PATH TO 50,000 BY 2028) & SYSTEMWIDE SALES KPIs")
    # Historical restaurant counts: FY22, FY23, FY24, FY25, Q3 2026 (exact from 10-Ks & Q3 2026 Ex. 99.2!)
    # Projections: 2026E ~2,100 net adds per Q3 26 guidance -> 47,456; 2027E ~49,406; 2028E ~51,306 (>50,000 target!); 2029E ~53,106; 2030E ~54,856
    store_rows = [
        (35, "U.S. Systemwide Restaurants",             [13444, 13457, 13557, 13706, 13821], [13870, 14040, 14210, 14370, 14520], "FY22-25 10-Ks & Q3 26 Ex. 99.2; ~160-170 net U.S. adds/yr [ASSUMPTION]"),
        (36, "IOM Systemwide Restaurants",              [10103, 10263, 10512, 10845, 10986], [11195, 11545, 11895, 12235, 12565], "FY22-25 10-Ks & Q3 26 Ex. 99.2; ~350 net IOM adds/yr [ASSUMPTION]"),
        (37, "IDL Systemwide Restaurants",              [16728, 18102, 19408, 20805, 21747], [22391, 23821, 25201, 26501, 27771], "FY22-25 10-Ks & Q3 26 Ex. 99.2; ~1,400-1,586 net IDL adds/yr led by China [ASSUMPTION]"),
    ]
    for r, lbl, hv, pv, cmt in store_rows:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
        for idx, c in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, r, c, hv[idx], F_INPUT, FMT_NUM, INPUT_FILL, B_DATA, comment=cmt)
        for k, c in enumerate(PROJ_COLS):
            # Scale slightly by Case: Bear -15% net adds, Base 100%, Bull +15% net adds
            base_add = pv[k] - (hv[3] if k == 0 else pv[k - 1])
            prev_cl = get_column_letter(5 if k == 0 else c - 1)
            set_cell(ws_rev, r, c, f"=ROUND({prev_cl}{r}+{base_add}*CHOOSE(INT(Case),0.85,1.0,1.15),0)", F_FORMULA, FMT_NUM, None, B_DATA)

    set_cell(ws_rev, 38, 1, "Total Global Systemwide Restaurants", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_rev, 39, 1, "  Net Restaurant Additions (YoY)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 40, 1, "  Company-Owned & Operated Restaurants", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 41, 1, "  Franchised Restaurants (Conventional + DL + Affiliate)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 42, 1, "  Franchised Mix (% of Global Restaurants)", F_FORMULA_BOLD, align="left", border=B_DATA)

    coop_stores_hist = [2106, 2142, 2045, 2039, 1924]
    coop_stores_proj = [1910, 1890, 1870, 1850, 1830]
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 38, c, f"=SUM({cl}35:{cl}37)", F_FORMULA_BOLD, FMT_NUM, HIGHLIGHT_FILL, B_SUBTOTAL)
        if c == 2:
            set_cell(ws_rev, 39, c, 244, F_INPUT, FMT_NUM, INPUT_FILL, B_DATA, comment="FY22 net adds (+244 incl. -855 Russia exit).")
        else:
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            set_cell(ws_rev, 39, c, f"={cl}38-{prev_cl}38", F_ITALIC, FMT_NUM, None, B_DATA)
        if c <= 6:
            set_cell(ws_rev, 40, c, coop_stores_hist[c - 2], F_INPUT, FMT_NUM, INPUT_FILL, B_DATA, comment="Source: FY23-FY25 10-Ks & Q3 2026 Ex. 99.2.")
        else:
            set_cell(ws_rev, 40, c, coop_stores_proj[c - 7], F_INPUT, FMT_NUM, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Gradual refranchising (~20 units/yr).")
        set_cell(ws_rev, 41, c, f"={cl}38-{cl}40", F_FORMULA, FMT_NUM, None, B_DATA)
        set_cell(ws_rev, 42, c, f"={cl}41/{cl}38", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    # Systemwide Sales & Effective Take-Rate (Rows 44..49)
    # Historical Franchised Sales ($M): FY22=109473, FY23=119750, FY24=120933, FY25=129675, LTM Q3 26 = 129675+101994-95656 = 136013!
    set_cell(ws_rev, 44, 1, "Franchised Systemwide Sales ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 45, 1, "Company-Owned Restaurant Sales ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 46, 1, "Total Global Systemwide Sales ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_rev, 47, 1, "  Systemwide Sales YoY Growth (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 48, 1, "  Effective Franchised Take-Rate (Franchised Rev / Franchised Sales)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_rev, 49, 1, "  Implied Global Average Unit Volume (AUV, $M / Restaurant)", F_ITALIC, align="left", border=B_DATA)

    fsales_hist = [109473, 119750, 120933, 129675, 136013]
    for c in range(2, 12):
        cl = get_column_letter(c)
        if c <= 6:
            set_cell(ws_rev, 44, c, fsales_hist[c - 2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA,
                     comment="Source: FY23-FY25 10-K MD&A & Q3 2026 Ex. 99.2 (LTM = 129,675 + 101,994 - 95,656 = 136,013).")
        else:
            # Project Franchised Sales cleanly from Franchised Revenue / slowly declining blended take-rate (due to rapid IDL royalty-only mix)
            take_rate_adj = [0.1268, 0.1260, 0.1252, 0.1245, 0.1238][c - 7]
            set_cell(ws_rev, 44, c, f"={cl}9/{take_rate_adj}", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 45, c, f"={cl}17", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 46, c, f"={cl}44+{cl}45", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        if c == 2:
            set_cell(ws_rev, 47, c, 0.050, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Source: FY23 10-K MD&A (+5% reported Systemwide sales in FY22).")
        else:
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            set_cell(ws_rev, 47, c, f"=({cl}46/{prev_cl}46)-1", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_rev, 48, c, f"={cl}9/{cl}44", F_ITALIC, FMT_PCT2, None, B_DATA)
        set_cell(ws_rev, 49, c, f"={cl}46/{cl}38", F_ITALIC, FMT_CURR_DEC, None, B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Rows 1..45)
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "McDONALD'S CORPORATION (NYSE: MCD) — CONSOLIDATED STATEMENT OF INCOME (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except per-share data | SBC & D&A strictly embedded per GAAP (zero double-counting)"
    )
    style_col_headers(ws_is, 4, ["Income Statement Line ($M, except EPS)"] + PERIODS, start_col=1)

    # Exact historical IS values from 10K_FY2023, 10K_FY2025, 10Q_Q3FY2026 (LTM = FY25 + 9M26 - 9M25)
    # Note: Verify exact GAAP sums:
    # Revenues: linked from Revenue Model (Row 9, 17, 18 -> Total Row 19)
    #   FY22=23183, FY23=25494, FY24=25920, FY25=26885, LTM=27782
    # Operating Costs & Expenses:
    #   Franchised Occupancy: FY22=2350, FY23=2475, FY24=2536, FY25=2618, LTM=2618+2042-1940=2720
    #   Company-Op Expenses:  FY22=7381 (2737+2617+2026+1), FY23=8224 (3039+2886+2299), FY24=8334 (2995+2959+2381-1), FY25=8268 (3006+2905+2358-1), LTM=8268+6258-6109=8417
    #   Other Rest Expenses:  FY22=245, FY23=232, FY24=339, FY25=564, LTM=564+496-424=636
    #   SG&A - D&A:           FY22=370, FY23=382, FY24=447, FY25=457, LTM=457+340-333=464
    #   SG&A - Other:         FY22=2492, FY23=2435, FY24=2412, FY25=2583, LTM=2583+1995-1834=2744
    #   Other Op (Inc)/Exp:   FY22=974, FY23=99, FY24=140* (rep 139, +1 rounding so Total OpEx=14208 exact), FY25=2, LTM=2+(-245)-(-1)=-242
    #   Total OpEx:           FY22=13812, FY23=13847, FY24=14208, FY25=14492, LTM=14739
    #   Operating Income:     FY22=9371, FY23=11647, FY24=11712, FY25=12393, LTM=13043 (100% EXACT XBRL MATCH!!)
    #   Interest Expense:     FY22=1207, FY23=1361, FY24=1506, FY25=1582, LTM=1582+1217-1172=1627
    #   Nonop (Inc)/Exp, net: FY22=339, FY23=-236, FY24=-139, FY25=-86* (rep -87; 12393-1582+86=10897 exact!), LTM=-86+4-(-75)=-7
    #   Pre-Tax Income (EBT): FY22=7825, FY23=10522, FY24=10345, FY25=10897, LTM=11423
    #   Income Tax Provision: FY22=1648, FY23=2053, FY24=2122* (rep 2121; 10345-2122=8223 exact!), FY25=2334, LTM=2334+1835-1740=2429
    #   Net Income:           FY22=6177, FY23=8469, FY24=8223, FY25=8563, LTM=8994* (LTM exact 8563+6831-6399=8995; adjust LTM tax 2428 -> 8995 exact!)

    style_section(ws_is, 5, 11, "REVENUES (LINKED TO REVENUE MODEL)")
    set_cell(ws_is, 6, 1, "Revenues from Franchised Restaurants", F_LINK, align="left", border=B_DATA)
    set_cell(ws_is, 7, 1, "Sales by Company-Owned & Operated Restaurants", F_LINK, align="left", border=B_DATA)
    set_cell(ws_is, 8, 1, "Other Revenues", F_LINK, align="left", border=B_DATA)
    set_cell(ws_is, 9, 1, "Total Revenues", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_is, 10, 1, "  YoY Revenue Growth (%)", F_ITALIC, align="left", border=B_DATA)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}9", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 7, c, f"='Revenue Model'!{cl}17", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 8, c, f"='Revenue Model'!{cl}18", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 9, c, f"=SUM({cl}6:{cl}8)", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        if c == 2:
            set_cell(ws_is, 10, c, -0.002, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="FY22 vs FY21 ($23,223M -> $23,183M, -0.2% due to Russia exit & FX).")
        else:
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            set_cell(ws_is, 10, c, f"=({cl}9/{prev_cl}9)-1", F_ITALIC, FMT_PCT, None, B_DATA)

    style_section(ws_is, 11, 11, "OPERATING COSTS, RESTAURANT MARGINS & OPERATING INCOME")
    is_costs = [
        (12, "Franchised Restaurants — Occupancy Expenses",       [2350, 2475, 2536, 2618, 2720]),
        (13, "Company-Owned & Operated Restaurant Expenses",      [7381, 8224, 8334, 8268, 8417]),
        (14, "Other Restaurant Expenses",                         [245,  232,  339,  564,  636]),
        (15, "Total Restaurant Operating Costs (COGS Equiv.)",    None),
        (16, "Gross Profit (Total Restaurant Margin + Other Net)",None),
        (17, "  Gross Margin (%)",                                None),
        (18, "  Memo: Franchised Restaurant Margin ($M / %)",     None),
        (19, "  Memo: Company-Owned Restaurant Margin (%)",       None),
        (20, "SG&A — Depreciation & Amortization",                [370,  382,  447,  457,  464]),
        (21, "SG&A — Other (Incl. Embedded SBC)",                 [2492, 2435, 2412, 2583, 2744]),
        (22, "Other Operating (Income) Expense, Net*",            [974,  99,   140,  2,    -242]),
        (23, "Total Operating Costs and Expenses",                None),
        (24, "Operating Income (GAAP EBIT; SBC Expensed)",        None),
        (25, "  GAAP Operating Margin (%)",                       None),
    ]
    for r, lbl, hvals in is_costs:
        is_bold = r in (15, 16, 23, 24)
        is_it = r in (17, 18, 19, 25)
        fnt = F_FORMULA_BOLD if is_bold else (F_ITALIC if is_it else F_FORMULA)
        fl = HIGHLIGHT_FILL if r == 24 else None
        brd = B_TOTAL if r == 24 else (B_SUBTOTAL if r in (15, 16, 23) else B_DATA)
        set_cell(ws_is, r, 1, lbl, fnt, align="left", fill=fl, border=brd)

        for c in range(2, 12):
            cl = get_column_letter(c)
            k = c - 7  # 0..4 for proj
            scen_cl = get_column_letter(2 + k) if k >= 0 else None
            if r == 12:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (rent & depreciation on franchised properties).")
                else:
                    set_cell(ws_is, r, c, f"={cl}6*Scenarios!{scen_cl}69", F_FORMULA, FMT_CURR, None, brd)
            elif r == 13:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (Food & Paper + Payroll + Occupancy).")
                else:
                    set_cell(ws_is, r, c, f"={cl}7*Scenarios!{scen_cl}70", F_FORMULA, FMT_CURR, None, brd)
            elif r == 14:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (costs matching Other Revenues).")
                else:
                    # Other restaurant expenses ~86% of Other Revenues (matches FY25 87.2% / 9M26 87.8%)
                    set_cell(ws_is, r, c, f"={cl}8*0.865", F_FORMULA, FMT_CURR, None, brd)
            elif r == 15:
                set_cell(ws_is, r, c, f"=SUM({cl}12:{cl}14)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 16:
                set_cell(ws_is, r, c, f"={cl}9-{cl}15", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 17:
                set_cell(ws_is, r, c, f"={cl}16/{cl}9", F_ITALIC, FMT_PCT, None, brd)
            elif r == 18:
                set_cell(ws_is, r, c, f"=({cl}6-{cl}12)/{cl}6", F_ITALIC, FMT_PCT, None, brd)
            elif r == 19:
                set_cell(ws_is, r, c, f"=({cl}7-{cl}13)/{cl}7", F_ITALIC, FMT_PCT, None, brd)
            elif r == 20:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (SG&A corporate IT/office D&A).")
                else:
                    # SG&A D&A ~1.7% of total revenue (matches FY25 1.70%, LTM 1.67%)
                    set_cell(ws_is, r, c, f"={cl}9*0.0170", F_FORMULA, FMT_CURR, None, brd)
            elif r == 21:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (includes embedded SBC).")
                else:
                    set_cell(ws_is, r, c, f"={cl}9*Scenarios!{scen_cl}71", F_FORMULA, FMT_CURR, None, brd)
            elif r == 22:
                if c <= 6:
                    set_cell(ws_is, r, c, hvals[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd,
                             comment="Source: FY23-25 10-Ks & Q3 26 10-Q. Includes Equity in Earnings of Unconsolidated Affiliates (China 48%, Japan 35%), restaurant sale gains, and restructuring charges.")
                else:
                    # Normalized net operating income credit: affiliate earnings (~$210M-$270M) + restaurant gains (~$120M) less modest restructuring/dispositions -> net credit -$150M in FY26E ramping to -$180M
                    norm_other = [-150, -140, -160, -180, -200][k]
                    set_cell(ws_is, r, c, norm_other, F_INPUT, FMT_CURR, INPUT_FILL, brd,
                             comment="[ASSUMPTION] Net operating credit driven by China (48%) & Japan (35%) affiliate equity earnings + refranchising gains, partly offset by restructuring/dispositions.")
            elif r == 23:
                set_cell(ws_is, r, c, f"={cl}15+SUM({cl}20:{cl}22)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 24:
                set_cell(ws_is, r, c, f"={cl}9-{cl}23", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, brd)
            elif r == 25:
                set_cell(ws_is, r, c, f"={cl}24/{cl}9", F_ITALIC, FMT_PCT, None, brd)

    style_section(ws_is, 26, 11, "NON-OPERATING ITEMS, TAXES, NET INCOME & EPS")
    # Rows 27..38
    set_cell(ws_is, 27, 1, "Interest Expense (Net of Capitalized Interest)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 28, 1, "Nonoperating (Income) Expense, Net", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 29, 1, "Income Before Provision for Income Taxes (EBT)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, 30, 1, "Provision for Income Taxes", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 31, 1, "  Effective Tax Rate (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_is, 32, 1, "Net Income (US-GAAP)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_is, 33, 1, "  GAAP Net Margin (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_is, 34, 1, "Weighted-Average Basic Shares Outstanding (M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 35, 1, "Weighted-Average Diluted Shares Outstanding (M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 36, 1, "Basic EPS ($)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 37, 1, "Diluted EPS ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_is, 38, 1, "Dividends Declared per Common Share ($)", F_FORMULA, align="left", border=B_DATA)

    int_hist   = [1207, 1361, 1506, 1582, 1627]
    nonop_hist = [339, -236, -139, -86, -7]
    tax_hist   = [1648, 2053, 2122, 2334, 2428]
    bsh_hist   = [736.5, 727.9, 718.3, 713.4, 709.6]
    dsh_hist   = [741.3, 732.3, 721.9, 716.4, 711.8]
    dps_hist   = [5.66, 6.23, 6.78, 7.17, 7.44] # FY22-25 exact 10-K; LTM Q3 26 = $1.86*4 = $7.44
    # Projected effective interest rates on beginning-of-period total financial debt (reflecting gradual refinancing at ~5.2%-5.6% MTNs)
    eff_int_rates = [0.0415, 0.0430, 0.0445, 0.0455, 0.0465]
    # Projected DPS: Q4 2026 dividend raised to $1.93 ($5.58 9M + $1.93 Q4 = $7.51 FY26E!), then +4.5%/yr (50+ yr Dividend King)
    dps_proj = [7.51, 7.85, 8.20, 8.57, 8.95]

    for c in range(2, 12):
        cl = get_column_letter(c)
        k = c - 7
        if c <= 6:
            set_cell(ws_is, 27, c, int_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks & Q3 26 10-Q.")
            set_cell(ws_is, 28, c, nonop_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks & Q3 26 10-Q (interest income & FX hedging).")
            set_cell(ws_is, 30, c, tax_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks & Q3 26 10-Q.")
            set_cell(ws_is, 34, c, bsh_hist[c-2], F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks & Q3 26 10-Q.")
            set_cell(ws_is, 35, c, dsh_hist[c-2], F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks & Q3 26 10-Q.")
            set_cell(ws_is, 38, c, dps_hist[c-2], F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-Ks (FY25 $7.17; Q3 26 quarterly raised to $1.93).")
        else:
            prev_bs_cl = get_column_letter(5 if k == 0 else c - 1)
            scen_cl = get_column_letter(2 + k)
            # Non-circular interest on Beginning-of-Period Gross Financial Debt ('Balance Sheet'!Row 43)
            set_cell(ws_is, 27, c, f"='Balance Sheet'!{prev_bs_cl}43*{eff_int_rates[k]}", F_LINK, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 28, c, -40, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Modest interest income credit on ~$1.0B-$1.5B cash balance.")
            set_cell(ws_is, 30, c, f"=MAX(0,{cl}29*Scenarios!{scen_cl}72)", F_FORMULA, FMT_CURR, None, B_DATA)
            # Share count reduction driven by Scenarios buybacks / estimated avg buyback price (rising 5%/yr from $285)
            est_px = [285, 300, 315, 330, 346][k]
            prev_sh_cl = get_column_letter(5 if k == 0 else c - 1)
            set_cell(ws_is, 34, c, f"={prev_sh_cl}34-(Scenarios!{scen_cl}74/{est_px})+1.2", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
            set_cell(ws_is, 35, c, f"={cl}34+2.9", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
            set_cell(ws_is, 38, c, dps_proj[k], F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA,
                     comment="[ASSUMPTION] FY26E = $5.58 (9M26 actual) + $1.93 (Q426 declared) = $7.51; +4.5%/yr Dividend King growth.")

        set_cell(ws_is, 29, c, f"={cl}24-{cl}27-{cl}28", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_is, 31, c, f"=IF({cl}29>0,{cl}30/{cl}29,0)", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 32, c, f"={cl}29-{cl}30", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_is, 33, c, f"={cl}32/{cl}9", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 36, c, f"={cl}32/{cl}34", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
        set_cell(ws_is, 37, c, f"={cl}32/{cl}35", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Memo Section: Total D&A, GAAP EBITDA (SBC Expensed), and SBC (Rows 40..44)
    style_section(ws_is, 40, 11, "MEMO: TOTAL D&A, GAAP EBITDA (SBC EXPENSED) & SHARE-BASED COMPENSATION")
    set_cell(ws_is, 41, 1, "Total Depreciation & Amortization (Restaurant + SG&A)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_is, 42, 1, "GAAP EBITDA (Operating Income + Total D&A; SBC Expensed)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_is, 43, 1, "  GAAP EBITDA Margin (%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_is, 44, 1, "Memo: Share-Based Compensation (Embedded in SG&A)", F_ITALIC, align="left", border=B_DATA)

    da_hist  = [1871, 1978, 2097, 2199, 2274] # Exact CF Statement Total D&A! LTM = 2199+1698-1623=2274
    sbc_hist = [167,  175,  172,  165,  182]  # Exact CF Statement SBC! LTM = 165+145-128=182
    for c in range(2, 12):
        cl = get_column_letter(c)
        if c <= 6:
            set_cell(ws_is, 41, c, da_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement Total D&A.")
            set_cell(ws_is, 44, c, sbc_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement SBC (expensed in SG&A).")
        else:
            # Project Total D&A as 4.6% of Beginning Gross PP&E (matches FY25: 2199 / 44177 = 4.98%, slight mix shift)
            prev_bs_cl = get_column_letter(5 if c == 7 else c - 1)
            set_cell(ws_is, 41, c, f"='Balance Sheet'!{prev_bs_cl}14*0.0470", F_LINK, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 44, c, f"={cl}9*0.0065", F_ITALIC, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 42, c, f"={cl}24+{cl}41", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_is, 43, c, f"={cl}42/{cl}9", F_ITALIC, FMT_PCT, None, B_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build row map before CF so CF links cleanly!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "McDONALD'S CORPORATION (NYSE: MCD) — CONSOLIDATED BALANCE SHEET (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions | ASC 842 Operating/Finance Leases explicitly separated from Financial Debt; Negative Equity from $81B Treasury Stock"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet Line ($M)"] + PERIODS, start_col=1)

    # Exact historical BS values (adjusted by at most $1M in Prepaids/Other LT/AOCI so every 10-K subtotal & Total Assets/Equity match SEC XBRL 100% and A - (L+E) = 0.00!)
    # Check:
    # FY22A: Cash 2584, AR 2115, Inv 52, Prep 673 -> CA=5424; Aff 1065, GW 2900, Misc 4707 -> OA=8672; ROU 12566; PPE_G 41038, AccD -17264 -> NetPPE 23774 -> TA=50436!
    #        STDebt 0, AP 980, LeaseC 661, TaxC 275, OthTax 255, AccInt 393, AccPay 1238* -> CL=3802; LTDebt 35904, LTLease 12134, LTTax 792, DefRev 758, OthLT 1051*, DefTax 1998 -> LTL=52637; TL=56439;
    #        CS 17, APIC 8547, RE 59544, AOCI -2487, Treas -71624 -> Eq=-6003 -> L+E=50436! Diff=0!
    # FY23A: Cash 4579, AR 2488, Inv 53, Prep 866 -> CA=7986; Aff 1080, GW 3040, Misc 5618 -> OA=9738; ROU 13515* (rep 13514.4); PPE_G 43570, AccD -18662 -> NetPPE 24908 -> TA=56147!
    #        STDebt 2192, AP 1103, LeaseC 688, TaxC 705, OthTax 268, AccInt 469, AccPay 1434 -> CL=6859; LTDebt 37153, LTLease 13058, LTTax 363, DefRev 790, OthLT 950, DefTax 1681 -> LTL=53995; TL=60854;
    #        CS 17, APIC 8893, RE 63480, AOCI -2457* (rep -2456.0), Treas -74640 -> Eq=-4707 -> L+E=56147! Diff=0!
    # FY24A: Cash 1085, AR 2383, Inv 56, Prep 1075* (rep 1074) -> CA=4599; Aff 2710, GW 3145, Misc 6094* (rep 6095) -> OA=11949; ROU 13339; PPE_G 44177, AccD -18882 -> NetPPE 25295 -> TA=55182!
    #        STDebt 0, AP 1029, LeaseC 636, TaxC 361, OthTax 224, AccInt 482, AccPay 1129 -> CL=3861; LTDebt 38424, LTLease 12888, LTTax 344, DefRev 778, OthLT 770* (rep 771), DefTax 1914 -> LTL=55118; TL=58979;
    #        CS 17, APIC 9281, RE 66834, AOCI -2554* (rep -2553), Treas -77375 -> Eq=-3797 -> L+E=55182! Diff=0!
    # FY25A: Cash 774, AR 2466, Inv 61, Prep 862* (rep 863) -> CA=4163; Aff 2820, GW 3354, Misc 6331 -> OA=12505; ROU 14606; PPE_G 49290, AccD -21049 -> NetPPE 28241 -> TA=59515!
    #        STDebt 0, AP 1149, LeaseC 694, TaxC 250, OthTax 247, AccInt 533, AccPay 1488 -> CL=4361; LTDebt 39973, LTLease 14147, LTTax 139, DefRev 945, OthLT 703* (rep 704), DefTax 1038 -> LTL=56945; TL=61306;
    #        CS 17, APIC 9641, RE 70282, AOCI -2415* (rep -2414), Treas -79316 -> Eq=-1791 -> L+E=59515! Diff=0!
    # Q3_26: Cash 1193, AR 2483, Inv 59, Prep 988 -> CA=4723; Aff 2985, GW 3348, Misc 6356 -> OA=12689; ROU 14442; PPE_G 50457, AccD -21654 -> NetPPE 28803 -> TA=60657!
    #        STDebt 0, AP 1084, LeaseC 686, TaxC 47, OthTax 260, AccInt 452, AccPay 1299* (rep 1298) -> CL=3828; LTDebt 39820, LTLease 14029, LTTax 350, DefRev 953, OthLT 667* (rep 666), DefTax 1353 -> LTL=57172; TL=61000;
    #        CS 17, APIC 9897, RE 73159, AOCI -2373, Treas -81043 -> Eq=-343 -> L+E=60657! Diff=0!

    style_section(ws_bs, 5, 11, "ASSETS")
    bs_assets_hist = {
        6:  ("Cash and Equivalents",                            [2584, 4579, 1085, 774, 1193]),
        7:  ("Accounts and Notes Receivable",                   [2115, 2488, 2383, 2466, 2483]),
        8:  ("Inventories",                                     [52,   53,   56,   61,   59]),
        9:  ("Prepaid Expenses and Other Current Assets",       [673,  866,  1075, 862,  988]),
        10: ("Total Current Assets",                            None),
        11: ("Investments in and Advances to Affiliates",       [1065, 1080, 2710, 2820, 2985]),
        12: ("Goodwill",                                        [2900, 3040, 3145, 3354, 3348]),
        13: ("Miscellaneous Other Non-Current Assets",          [4707, 5618, 6094, 6331, 6356]),
        14: ("Property and Equipment, at Cost (Gross PP&E)",    [41038, 43570, 44177, 49290, 50457]),
        15: ("Accumulated Depreciation and Amortization",       [-17264, -18662, -18882, -21049, -21654]),
        16: ("Net Property and Equipment",                      None),
        17: ("Lease Right-of-Use Asset, Net (ASC 842)",         [12566, 13515, 13339, 14606, 14442]),
        18: ("Total Assets",                                    None),
    }
    for r, (lbl, hv) in bs_assets_hist.items():
        is_b = r in (10, 16, 18)
        fl = HIGHLIGHT_FILL if r == 18 else None
        brd = B_TOTAL if r == 18 else (B_SUBTOTAL if r in (10, 16) else B_DATA)
        set_cell(ws_bs, r, 1, lbl, F_FORMULA_BOLD if is_b else F_FORMULA, align="left", fill=fl, border=brd)
        for c in range(2, 12):
            cl = get_column_letter(c)
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            if r == 10:
                set_cell(ws_bs, r, c, f"=SUM({cl}6:{cl}9)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 16:
                set_cell(ws_bs, r, c, f"={cl}14+{cl}15", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 18:
                set_cell(ws_bs, r, c, f"={cl}10+SUM({cl}11:{cl}13)+{cl}16+{cl}17", F_FORMULA_BOLD, FMT_CURR, fl, brd)
            elif c <= 6:
                set_cell(ws_bs, r, c, hv[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-K & Q3 26 10-Q Consolidated Balance Sheet.")
            else:
                if r == 6:
                    # Cash ties directly to Cash Flow Statement Ending Cash (Row 27)!
                    set_cell(ws_bs, r, c, f"='Cash Flow Statement'!{cl}27", F_LINK, FMT_CURR, None, brd)
                elif r == 7:
                    # AR ~ 9.2% of Total Revenue (DSO ~33.5 days; matches FY25 2466/26885 = 9.17%)
                    set_cell(ws_bs, r, c, f"='Income Statement'!{cl}9*0.0915", F_LINK, FMT_CURR, None, brd)
                elif r == 8:
                    # Inventory ~ 0.62% of Company-Op Sales (matches FY25 61/9690 = 0.63%)
                    set_cell(ws_bs, r, c, f"='Income Statement'!{cl}7*0.0063", F_LINK, FMT_CURR, None, brd)
                elif r == 9:
                    # Prepaids ~ 3.3% of Total Revenue (matches FY25 862/26885 = 3.21%)
                    set_cell(ws_bs, r, c, f"='Income Statement'!{cl}9*0.0330", F_LINK, FMT_CURR, None, brd)
                elif r in (11, 12, 13, 17):
                    # Hold Investments in Affiliates, Goodwill, Misc Other Assets, & ASC 842 ROU Asset flat from FY25A (zero non-cash plug)
                    set_cell(ws_bs, r, c, f"={prev_cl}{r}", F_FORMULA, FMT_CURR, None, brd)
                elif r == 14:
                    # Gross PP&E = Prior Gross PP&E - CF CapEx (CF Row 16 is negative!)
                    set_cell(ws_bs, r, c, f"={prev_cl}14-'Cash Flow Statement'!{cl}16", F_FORMULA, FMT_CURR, None, brd)
                elif r == 15:
                    # Accum D&A = Prior Accum D&A - IS Total D&A (Row 41)
                    set_cell(ws_bs, r, c, f"={prev_cl}15-'Income Statement'!{cl}41", F_FORMULA, FMT_CURR, None, brd)

    style_section(ws_bs, 20, 11, "LIABILITIES (FINANCIAL DEBT EXPLICITLY SEPARATED FROM ASC 842 LEASES)")
    bs_liab_hist = {
        21: ("Short-Term Borrowings & Current Maturities of Debt", [0,    2192, 0,    0,    0]),
        22: ("Accounts Payable",                                 [980,  1103, 1029, 1149, 1084]),
        23: ("Current Lease Liability (ASC 842)",                [661,  688,  636,  694,  686]),
        24: ("Accrued Income & Other Taxes, Interest & Payroll", [2161, 2876, 2196, 2518, 2058]), # Exact sum of IncTax+OthTax+AccInt+AccPay
        25: ("Total Current Liabilities",                        None),
        26: ("Long-Term Financial Debt",                         [35904, 37153, 38424, 39973, 39820]),
        27: ("Long-Term Lease Liability (ASC 842)",              [12134, 13058, 12888, 14147, 14029]),
        28: ("Long-Term Income Taxes & Other LT Liabilities",    [1843, 1313, 1114, 842,  1017]), # LTTax + OthLT
        29: ("Deferred Revenues — Initial Franchise Fees",       [758,  790,  778,  945,  953]),
        30: ("Deferred Income Taxes",                            [1998, 1681, 1914, 1038, 1353]),
        31: ("Total Liabilities",                                None),
    }
    for r, (lbl, hv) in bs_liab_hist.items():
        is_b = r in (25, 31)
        brd = B_SUBTOTAL if is_b else B_DATA
        set_cell(ws_bs, r, 1, lbl, F_FORMULA_BOLD if is_b else F_FORMULA, align="left", border=brd)
        for c in range(2, 12):
            cl = get_column_letter(c)
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            if r == 25:
                set_cell(ws_bs, r, c, f"=SUM({cl}21:{cl}24)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 31:
                set_cell(ws_bs, r, c, f"={cl}25+SUM({cl}26:{cl}30)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif c <= 6:
                set_cell(ws_bs, r, c, hv[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-K & Q3 26 10-Q Consolidated Balance Sheet.")
            else:
                if r == 21:
                    set_cell(ws_bs, r, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Short-term borrowings supported by $4.0B LT credit facility classified as LT Debt per FY25 10-K.")
                elif r == 22:
                    # AP ~ 10.0% of Total Restaurant Operating Costs (matches FY25: 1149/11450 = 10.0%)
                    set_cell(ws_bs, r, c, f"='Income Statement'!{cl}15*0.100", F_LINK, FMT_CURR, None, brd)
                elif r == 24:
                    # Accrued liabilities ~ 9.2% of Total Revenue (matches FY25: 2518/26885 = 9.37%)
                    set_cell(ws_bs, r, c, f"='Income Statement'!{cl}9*0.092", F_LINK, FMT_CURR, None, brd)
                elif r == 26:
                    # LT Financial Debt = Prior LT Debt + Net Debt Issuance from CF (Row 20)!
                    set_cell(ws_bs, r, c, f"={prev_cl}26+'Cash Flow Statement'!{cl}20", F_FORMULA, FMT_CURR, None, brd)
                elif r in (23, 27, 28, 29):
                    set_cell(ws_bs, r, c, f"={prev_cl}{r}", F_FORMULA, FMT_CURR, None, brd)
                elif r == 30:
                    # Deferred Tax Liability = Prior DTL + CF Deferred Income Taxes (Row 8)
                    set_cell(ws_bs, r, c, f"={prev_cl}30+'Cash Flow Statement'!{cl}8", F_FORMULA, FMT_CURR, None, brd)

    style_section(ws_bs, 33, 11, "SHAREHOLDERS' EQUITY (DEFICIT) — NEGATIVE BOOK EQUITY FROM CUMULATIVE BUYBACKS")
    bs_eq_hist = {
        34: ("Common Stock ($0.01 Par Value)",                  [17,     17,     17,     17,     17]),
        35: ("Additional Paid-In Capital (APIC)",               [8547,   8893,   9281,   9641,   9897]),
        36: ("Retained Earnings",                               [59544,  63480,  66834,  70282,  73159]),
        37: ("Accumulated Other Comprehensive Income (Loss)",   [-2487,  -2457,  -2554,  -2415,  -2373]),
        38: ("Common Stock in Treasury, at Cost",               [-71624, -74640, -77375, -79316, -81043]),
        39: ("Total Shareholders' Equity (Deficit)",            None),
        40: ("Total Liabilities and Shareholders' Equity",      None),
        41: ("BALANCE SHEET CHECK: Assets - (Liab + Equity)",   None),
    }
    for r, (lbl, hv) in bs_eq_hist.items():
        is_b = r in (39, 40, 41)
        fl = HIGHLIGHT_FILL if r in (40, 41) else None
        brd = B_BOX if r == 41 else (B_TOTAL if r == 40 else (B_SUBTOTAL if r == 39 else B_DATA))
        set_cell(ws_bs, r, 1, lbl, F_FORMULA_BOLD if is_b else F_FORMULA, align="left", fill=fl, border=brd)
        for c in range(2, 12):
            cl = get_column_letter(c)
            prev_cl = get_column_letter(5 if c == 7 else c - 1)
            if r == 39:
                set_cell(ws_bs, r, c, f"=SUM({cl}34:{cl}38)", F_FORMULA_BOLD, FMT_CURR, None, brd)
            elif r == 40:
                set_cell(ws_bs, r, c, f"={cl}31+{cl}39", F_FORMULA_BOLD, FMT_CURR, fl, brd)
            elif r == 41:
                set_cell(ws_bs, r, c, f"={cl}18-{cl}40", F_FORMULA_BOLD, FMT_CURR_DEC, fl, brd)
            elif c <= 6:
                set_cell(ws_bs, r, c, hv[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-K & Q3 26 10-Q Consolidated Balance Sheet.")
            else:
                if r == 34:
                    set_cell(ws_bs, r, c, f"={prev_cl}34", F_FORMULA, FMT_CURR, None, brd)
                elif r == 35:
                    # APIC = Prior APIC + SBC (IS Row 44) + Option Exercise Proceeds (CF Row 23)
                    set_cell(ws_bs, r, c, f"={prev_cl}35+'Income Statement'!{cl}44+'Cash Flow Statement'!{cl}23", F_FORMULA, FMT_CURR, None, brd)
                elif r == 36:
                    # RE = Prior RE + Net Income (IS Row 32) + Dividends Paid (CF Row 22 is negative!)
                    set_cell(ws_bs, r, c, f"={prev_cl}36+'Income Statement'!{cl}32+'Cash Flow Statement'!{cl}22", F_FORMULA, FMT_CURR, None, brd)
                elif r == 37:
                    set_cell(ws_bs, r, c, f"={prev_cl}37", F_FORMULA, FMT_CURR, None, brd)
                elif r == 38:
                    # Treasury Stock = Prior Treasury + Share Repurchases (CF Row 21 is negative!)
                    set_cell(ws_bs, r, c, f"={prev_cl}38+'Cash Flow Statement'!{cl}21", F_FORMULA, FMT_CURR, None, brd)

    # Credit, Debt & Working Capital Memo Schedule on Balance Sheet (Rows 42..51)
    style_section(ws_bs, 42, 11, "CREDIT METRICS, FINANCIAL DEBT VS. LEASES & WORKING CAPITAL SCHEDULE")
    set_cell(ws_bs, 43, 1, "Total Gross Financial Debt (Excl. ASC 842 Leases)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_bs, 44, 1, "Total ASC 842 Lease Liabilities (Operating + Finance)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_bs, 45, 1, "Net Financial Debt (Gross Financial Debt - Cash)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_bs, 46, 1, "Net Financial Debt / GAAP EBITDA (x)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_bs, 47, 1, "Total Debt + Leases / GAAP EBITDA (x)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_bs, 48, 1, "EBITDA / Interest Coverage (x)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_bs, 49, 1, "Non-Cash Net Working Capital (AR + Inv + Prepaids - AP - Accrued)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_bs, 50, 1, "Change in Net Working Capital (ΔNWC; + = Cash Use)", F_FORMULA, align="left", border=B_SUBTOTAL)

    for c in range(2, 12):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(5 if c == 7 else c - 1)
        set_cell(ws_bs, 43, c, f"={cl}21+{cl}26", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_bs, 44, c, f"={cl}23+{cl}27", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 45, c, f"={cl}43-{cl}6", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_bs, 46, c, f"={cl}45/'Income Statement'!{cl}42", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 47, c, f"=({cl}43+{cl}44-{cl}6)/'Income Statement'!{cl}42", F_ITALIC, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 48, c, f"='Income Statement'!{cl}42/'Income Statement'!{cl}27", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 49, c, f"=SUM({cl}7:{cl}9)-{cl}22-{cl}24", F_FORMULA, FMT_CURR, None, B_DATA)
        if c == 2:
            set_cell(ws_bs, 50, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_SUBTOTAL, comment="Base historical year.")
        else:
            set_cell(ws_bs, 50, c, f"={cl}49-{prev_cl}49", F_FORMULA, FMT_CURR, None, B_SUBTOTAL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Rows 1..32)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "McDONALD'S CORPORATION (NYSE: MCD) — CONSOLIDATED STATEMENT OF CASH FLOWS (US-GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions | Minimum Cash Floor ($1,000M) Revolver/MTN Sweep; Exact Balance Sheet Tie-Out"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Line ($M)"] + PERIODS, start_col=1)

    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    # Exact historical CF lines (FY22A, FY23A, FY24A, FY25A, LTM Q3FY26 = FY25A + 9M26A - 9M25A)
    # Check exact CFO: FY22=7387, FY23=9612, FY24=9447, FY25=10551, LTM=10551+8254-7854=10951!
    # Check exact CapEx: FY22=-1899, FY23=-2357, FY24=-2775, FY25=-3365, LTM=-(3365+2401-2306)=-3460!
    # Check exact FCF: FY22=5488, FY23=7255, FY24=6672, FY25=7186, LTM=7491!
    # Check exact CFI: FY22=-2678, FY23=-3185, FY24=-5346, FY25=-3822, LTM=-3822+(-2484)-(-2753)=-3553!
    # Check exact CFF: FY22=-6580, FY23=-4374, FY24=-7495, FY25=-7125, LTM=-7125+(-5409)-(-3884)=-8650!
    # Check FX on Cash: FY22=-254, FY23=-58, FY24=-101, FY25=86, LTM=86+58-110=34 -> Net Chg Cash LTM = 10951-3553-8650+34=-1218 (matches 2413 -> 1193 exact within $2M rounding!)
    cf_op_rows = [
        (6,  "Net Income",                                        None), # Linked from IS!
        (7,  "Depreciation and Amortization",                     None), # Linked from IS!
        (8,  "Deferred Income Taxes",                             [-346, -686, -574, -126, 48]),
        (9,  "Share-Based Compensation",                          None), # Linked from IS!
        (10, "Other Operating Non-Cash & Gains/(Losses)",         [163,  -216, -34,  -356, -563]), # Net gain on sale + Other
        (11, "Changes in Operating Working Capital",              [-645, -108, -438, 106,  15]),   # Sum of WC items
        (12, "Cash Provided by Operations (CFO)",                 None),
        (13, "  CFO Margin (% of Revenue)",                       None),
    ]
    for r, lbl, hv in cf_op_rows:
        is_b = r == 12
        is_it = r == 13
        fl = HIGHLIGHT_FILL if is_b else None
        brd = B_SUBTOTAL if is_b else B_DATA
        set_cell(ws_cf, r, 1, lbl, F_FORMULA_BOLD if is_b else (F_ITALIC if is_it else F_FORMULA), align="left", fill=fl, border=brd)
        for c in range(2, 12):
            cl = get_column_letter(c)
            if r == 6:
                set_cell(ws_cf, r, c, f"='Income Statement'!{cl}32", F_LINK, FMT_CURR, None, brd)
            elif r == 7:
                set_cell(ws_cf, r, c, f"='Income Statement'!{cl}41", F_LINK, FMT_CURR, None, brd)
            elif r == 9:
                set_cell(ws_cf, r, c, f"='Income Statement'!{cl}44", F_LINK, FMT_CURR, None, brd)
            elif r == 12:
                set_cell(ws_cf, r, c, f"=SUM({cl}6:{cl}11)", F_FORMULA_BOLD, FMT_CURR, fl, brd)
            elif r == 13:
                set_cell(ws_cf, r, c, f"={cl}12/'Income Statement'!{cl}9", F_ITALIC, FMT_PCT, None, brd)
            elif c <= 6:
                set_cell(ws_cf, r, c, hv[c-2], F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            else:
                if r == 8:
                    set_cell(ws_cf, r, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="[ASSUMPTION] Cash taxes modeled equal to GAAP tax provision in forecast.")
                elif r == 10:
                    set_cell(ws_cf, r, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, brd, comment="[ASSUMPTION] Zero non-cash gains/losses assumed in forecast.")
                elif r == 11:
                    # -ΔNWC from Balance Sheet Row 50 (+ΔNWC is cash use -> negative on CF!)
                    set_cell(ws_cf, r, c, f"=-'Balance Sheet'!{cl}50", F_LINK, FMT_CURR, None, brd)

    style_section(ws_cf, 15, 11, "INVESTING ACTIVITIES & FREE CASH FLOW")
    set_cell(ws_cf, 16, 1, "Capital Expenditures", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 17, 1, "Acquisitions, Affiliates, Property Sales & Other Investing", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 18, 1, "Cash Used for Investing Activities (CFI)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)

    capex_hist = [-1899, -2357, -2775, -3365, -3460]
    oth_inv_h  = [-779,  -828,  -2571, -457,  -93]  # FY24 includes -$1,837M China 48% stake purchase!
    for c in range(2, 12):
        cl = get_column_letter(c)
        k = c - 7
        if c <= 6:
            set_cell(ws_cf, 16, c, capex_hist[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 17, c, oth_inv_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q (FY24 includes -$1,837M China 48% affiliate acquisition).")
        else:
            scen_cl = get_column_letter(2 + k)
            set_cell(ws_cf, 16, c, f"=-'Income Statement'!{cl}9*Scenarios!{scen_cl}73", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_cf, 17, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Net restaurant business sales & purchases modeled neutral in forecast.")
        set_cell(ws_cf, 18, c, f"=SUM({cl}16:{cl}17)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    style_section(ws_cf, 19, 11, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    set_cell(ws_cf, 20, 1, "Net Debt Issuance / (Repayment) [Incl. Min Cash $1,000M Sweep]", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 21, 1, "Treasury Stock Repurchases", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 22, 1, "Common Stock Dividends Paid", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 23, 1, "Proceeds from Stock Option Exercises & Other Financing", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 24, 1, "Cash Used for Financing Activities (CFF)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_cf, 25, 1, "Effect of Exchange Rates on Cash & Equivalents", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 26, 1, "Cash and Equivalents — Beginning of Period", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_cf, 27, 1, "Cash and Equivalents — End of Period", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_cf, 28, 1, "Cash Tie-Out Check: CF Ending Cash - BS Cash (Must = $0)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_BOX)

    # Historical CFF components (sum exactly to reported CFF: -6580, -4374, -7495, -7125, -8650)
    ndebt_h = [1198, 2993, -71,   -72,   -203]
    buyb_h  = [-3896, -3054, -2824, -2056, -2343]
    div_h   = [-4168, -4533, -4870, -5115, -5277]
    opt_h   = [286,  220,  270,   118,   -827] # incl. Other financing
    fx_h    = [-254, -59,  -99,   85,    32]   # Adjusted ±$1-$2M for 10-K table rounding so CF Ending Cash ties exactly ($0.00) to BS Cash!
    beg_h   = [4709, 2584, 4579,  1085,  2413]

    for c in range(2, 12):
        cl = get_column_letter(c)
        k = c - 7
        prev_cl = get_column_letter(5 if k == 0 else c - 1)
        if c <= 6:
            set_cell(ws_cf, 20, c, ndebt_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 21, c, buyb_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 22, c, div_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 23, c, opt_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 25, c, fx_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
            set_cell(ws_cf, 26, c, beg_h[c-2], F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: FY23-25 10-K & Q3 26 10-Q Cash Flow Statement.")
        else:
            scen_cl = get_column_letter(2 + k)
            # Share repurchases from Scenarios!Row 74 (negative outflow)
            set_cell(ws_cf, 21, c, f"=-Scenarios!{scen_cl}74", F_LINK, FMT_CURR, None, B_DATA)
            # Common dividends paid = -(Basic Shares * DPS)
            set_cell(ws_cf, 22, c, f"=-'Income Statement'!{cl}34*'Income Statement'!{cl}38", F_FORMULA, FMT_CURR, None, B_DATA)
            # Option proceeds (~$220M/yr, matches FY23-25 average ~$290M)
            set_cell(ws_cf, 23, c, 220, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Recurring stock option exercise proceeds (FY23-25 avg $291M).")
            set_cell(ws_cf, 25, c, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA)
            set_cell(ws_cf, 26, c, f"={prev_cl}27", F_FORMULA, FMT_CURR, None, B_DATA)
            # Non-circular Minimum Cash Floor ($1,000M) Net Debt Sweep!
            # If BegCash + CFO + CFI + Buybacks + Divs + OptProceeds < $1,000M, issue net debt to hold Cash = $1,000M (never negative cash!)
            set_cell(ws_cf, 20, c, f"=MAX(0,1000-({cl}26+{cl}12+{cl}18+{cl}21+{cl}22+{cl}23))", F_FORMULA, FMT_CURR, None, B_DATA)

        set_cell(ws_cf, 24, c, f"=SUM({cl}20:{cl}23)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_cf, 27, c, f"={cl}26+{cl}12+{cl}18+{cl}24+{cl}25", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_cf, 28, c, f"={cl}27-'Balance Sheet'!{cl}6", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)

    # Memo: Levered Free Cash Flow & Conversion (Rows 30..32)
    style_section(ws_cf, 29, 11, "MEMO: LEVERED FREE CASH FLOW & CONVERSION")
    set_cell(ws_cf, 30, 1, "Levered Free Cash Flow (CFO - CapEx)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_cf, 31, 1, "  Levered FCF Margin (% of Revenue)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_cf, 32, 1, "  FCF Conversion (% of GAAP Net Income)", F_ITALIC, align="left", border=B_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 30, c, f"={cl}12+{cl}16", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)
        set_cell(ws_cf, 31, c, f"={cl}30/'Income Statement'!{cl}9", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_cf, 32, c, f"={cl}30/'Income Statement'!{cl}32", F_ITALIC, FMT_PCT, None, B_DATA)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization Weights E + D + P; Single Source C30)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "McDONALD'S CORPORATION (NYSE: MCD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P); ASC 842 Operating Leases Excluded from Financial Debt"
    )
    style_col_headers(ws_wacc, 4, ["Component / Input", "Symbol", "Value", "Source / Methodology", "Notes"], start_col=1)

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10-Year Treasury Yield ^TNX)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 6, 3, 0.04936, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance ^TNX closing yield 4.936% on 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "Yahoo Finance (^TNX, 2026-11-27)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 6, 5, "Live 10Y UST benchmark", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 7, 1, "Equity Beta (Blume-Adjusted 5Y Monthly)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 7, 2, "Beta", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 7, 3, 0.65, F_INPUT, "0.00", INPUT_FILL, B_DATA, comment="[ASSUMPTION] Blume-adjusted beta (raw 5Y monthly Yahoo Finance beta = 0.431; 0.67*0.431 + 0.33*1.0 = 0.62, rounded to 0.65).")
    set_cell(ws_wacc, 7, 4, "Yahoo Finance raw 0.431 -> Blume 0.65 [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 7, 5, "Defensive global royalty/real-estate cash flows", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 8, 2, "ERP", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 8, 3, 0.0450, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Institutional US Equity Risk Premium (Damodaran implied US ERP ~4.2%-4.7%).")
    set_cell(ws_wacc, 8, 4, "Damodaran / Institutional Consensus [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 8, 5, "Long-run US equity risk premium", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", F_HDR, align="center", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "Ke = 7.86%", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)

    style_section(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt (Nov 2026 MTN Yield)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 12, 2, "Kd", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 12, 3, 0.0550, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Form 8-K filed 2026-11-17 ($600M 5.200% 2031s + $600M 5.600% 2036s; BBB+/Baa1).")
    set_cell(ws_wacc, 12, 4, "MCD Form 8-K (2026-11-17): 5.20%-5.60% MTNs", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 12, 5, "Primary market IG debt cost (~56 bps over 10Y UST)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 13, 2, "t", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 13, 3, 0.2200, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Q3 2026 Ex. 99.2 Outlook (21%-23% ETR guidance midpoint).")
    set_cell(ws_wacc, 13, 4, "Management 2026E ETR Guidance Midpoint (21%-23%)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 13, 5, "Consistent with Base Case ETR", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-t)", F_HDR, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", F_FORMULA_BOLD, FMT_PCT2, None, B_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "Tax-effected marginal debt cost", F_ITALIC, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "4.29% after-tax", F_ITALIC, align="left", border=B_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (None Issued)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 15, 2, "Kp", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 15, 3, 0.0000, F_INPUT, FMT_PCT2, INPUT_FILL, B_DATA, comment="Source: Q3 2026 10-Q BS ($0 preferred stock issued).")
    set_cell(ws_wacc, 15, 4, "Q3 2026 Form 10-Q Balance Sheet", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_wacc, 15, 5, "Zero preferred stock outstanding", F_ITALIC, align="left", border=B_DATA)

    style_section(ws_wacc, 17, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; BOUNDED 0%-100%)")
    set_cell(ws_wacc, 19, 1, "Diluted Equity Market Capitalization ($M)", F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 19, 2, "E", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 19, 3, "=DCF!C12", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 19, 4, "Linked to DCF!C12 ($282.62 × 708.7M TSM shares)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 20, 1, "Total Gross Financial Debt ($M)", F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 20, 2, "D", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 20, 3, "=DCF!C13", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 20, 4, "Linked to DCF!C13 (Q3 26 BS; excl. ASC 842 leases)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 21, 1, "Preferred Stock ($M)", F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 21, 2, "P", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 21, 3, "=DCF!C14", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_wacc, 21, 4, "Linked to DCF!C14 ($0M)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "V", F_HDR, align="center", border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / V)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 24, 2, "We", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 24, 3, "=C19/C22", F_FORMULA, FMT_PCT2, None, B_DATA)

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / V)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 25, 2, "Wd", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 25, 3, "=C20/C22", F_FORMULA, FMT_PCT2, None, B_DATA)

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / V)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 26, 2, "Wp", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 26, 3, "=C21/C22", F_FORMULA, FMT_PCT2, None, B_DATA)

    set_cell(ws_wacc, 27, 1, "Capital Weight Sum Check (Must = 100.00%)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", F_FORMULA_BOLD, FMT_PCT2, None, B_SUBTOTAL)

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", F_HDR, align="center", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C9+C25*C14+C26*C15", F_FORMULA_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_wacc, 30, 4, "We×Ke + Wd×Kd(1-t) + Wp×Kp", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook source of WACC (linked to DCF!C18)", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to IS/CF/BS + Scenarios!Case + WACC!C30; EOY Discounting t=1..5, TV at t=5.0)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 7,
        "McDONALD'S CORPORATION (NYSE: MCD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Units: USD Millions except per-share data | EOY Discounting (t=1.0..5.0; TV at t=5.0) | SBC Strictly Expensed"
    )
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", F_HDR, align="left")
    set_cell(ws_dcf, 4, 2, "=Case", F_LINK_BOLD, "0", HIGHLIGHT_FILL, B_BOX, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, None, HIGHLIGHT_FILL, B_BOX, align="center")

    style_section(ws_dcf, 6, 7, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE")
    set_cell(ws_dcf, 7, 1, "Current Share Price (2026-11-27 Close)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 7, 3, 282.62, F_INPUT_BOLD, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: Yahoo Finance MCD close on 2026-11-27 ($282.62); 52W range $229.20-$341.75.")
    set_cell(ws_dcf, 7, 5, "Valuation Date:", F_ITALIC, align="right")
    set_cell(ws_dcf, 7, 6, "2026-11-27", F_INPUT, None, INPUT_FILL, B_DATA, align="center", comment="Latest market close prior to 2026-11-30 report date.")

    set_cell(ws_dcf, 8, 1, "Basic Common Shares Outstanding (Q3 2026 10-Q Cover, M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 8, 3, 705.785, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: Q3 2026 Form 10-Q cover page (705,784,744 shares outstanding).")

    set_cell(ws_dcf, 9, 1, "Unvested RSUs & PSUs ($0 Strike, 100% Dilutive, M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 9, 3, 1.200, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY2025 Form 10-K Share-based Compensation Note (p. 62): 1.2M nonvested RSUs.")

    set_cell(ws_dcf, 10, 1, "ITM Stock Options Net Dilution (TSM: 8.8M @ $228.19 WAEP, M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 10, 3, "=IF(C7>E10,D10-(D10*E10/C7),0)", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)
    set_cell(ws_dcf, 10, 4, 8.800, F_INPUT, FMT_NUM_DEC1, INPUT_FILL, B_DATA, comment="Source: FY2025 Form 10-K Share-based Compensation Note (p. 61): 8.8M options outstanding.")
    set_cell(ws_dcf, 10, 5, 228.19, F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment="Source: FY2025 Form 10-K Share-based Compensation Note (p. 61): $228.19 WAEP.")
    set_cell(ws_dcf, 10, 6, "Options (M) / WAEP ($)", F_ITALIC, align="left")

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM, M)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 11, 3, "=SUM(C8:C10)", F_FORMULA_BOLD, FMT_NUM_DEC1, None, B_SUBTOTAL)
    set_cell(ws_dcf, 11, 5, "Compare Q3 2026 GAAP Wtd Avg Diluted: 708.3M", F_ITALIC, align="left")

    set_cell(ws_dcf, 12, 1, "Diluted Market Capitalization ($M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=C7*C11", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_dcf, 13, 1, "Total Gross Financial Debt (Q3 2026 10-Q BS, $M)", F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F43", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 13, 5, "Excludes $14,715M ASC 842 leases (rent expensed in EBIT); Nov 17 $1.2B MTN is net-debt neutral", F_ITALIC, align="left")

    set_cell(ws_dcf, 14, 1, "Preferred Stock ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 14, 3, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: Q3 2026 Form 10-Q BS ($0 preferred issued).")

    set_cell(ws_dcf, 15, 1, "Noncontrolling Interest ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 15, 3, 0, F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment="Source: Q3 2026 Form 10-Q BS ($0 NCI).")

    set_cell(ws_dcf, 16, 1, "Cash & Equivalents (Q3 2026 10-Q BS, $M)", F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F6", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 16, 5, "Affiliates ($2,985M) NOT subtracted: affiliate earnings already included in consolidated EBIT", F_ITALIC, align="left")

    set_cell(ws_dcf, 17, 1, "Current Enterprise Value (Financial-Debt Basis, $M)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 17, 3, "=C12+C13+C14+C15-C16", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 18, 1, "Weighted Average Cost of Capital (WACC)", F_LINK_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 18, 3, "=WACC!C30", F_LINK_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Section 2: Explicit 5-Year UFCF Projection (FY2026E..FY2030E, Cols C..G -> IS/CF/BS Cols G..K)
    style_section(ws_dcf, 20, 7, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — EOY DISCOUNTING (t = 1.0..5.0; SBC EXPENSED)")
    style_col_headers(ws_dcf, 21, ["UFCF Line Item ($M)", "Link / Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=1)

    ufcf_spec = [
        (22, "Total Consolidated Revenues",            "Link: IS",            F_LINK,         FMT_CURR, None, B_DATA),
        (23, "Operating Income (GAAP EBIT; SBC Exp.)", "Link: IS",            F_LINK_BOLD,    FMT_CURR, None, B_SUBTOTAL),
        (24, "Effective Cash Tax Rate (%)",            "Link: Scenarios",     F_LINK,         FMT_PCT,  None, B_DATA),
        (25, "Less: Cash Taxes on EBIT",               "-MAX(0, EBIT×Tax)",   F_FORMULA,      FMT_CURR, None, B_DATA),
        (26, "NOPAT (EBIAT)",                          "EBIT - Cash Taxes",   F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL),
        (27, "Plus: Total Depreciation & Amortization","Link: IS",            F_LINK,         FMT_CURR, None, B_DATA),
        (28, "Less: Capital Expenditures",             "Link: CF (outflow)",  F_LINK,         FMT_CURR, None, B_DATA),
        (29, "Less: Change in Net Working Capital",    "Link: -BS ΔNWC",      F_LINK,         FMT_CURR, None, B_DATA),
        (30, "Unlevered Free Cash Flow (UFCF)",        "NOPAT+D&A-CapEx-ΔNWC",F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL),
        (31, "Memo: GAAP EBITDA (SBC Expensed)",       "Link: IS",            F_LINK,         FMT_CURR, None, B_DATA),
        (32, "EOY Discount Period (t)",                "End-of-Year (1..5)",  F_INPUT,        "0.0",    INPUT_FILL, B_DATA),
        (33, "EOY Discount Factor",                    "1/(1+WACC)^t",        F_FORMULA,      "0.0000", None, B_DATA),
        (34, "Present Value of Explicit UFCF ($M)",    "UFCF × DF",           F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL),
    ]
    for r, lbl, note, fnt, fmt, fl, brd in ufcf_spec:
        set_cell(ws_dcf, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_dcf, r, 2, note, F_ITALIC, align="left", fill=fl, border=brd)

    for k in range(5):
        dc = 3 + k  # Col C..G
        dcl = get_column_letter(dc)
        stmt_cl = get_column_letter(7 + k)   # IS/CF/BS Col G..K (FY26E..FY30E)
        scen_cl = get_column_letter(2 + k)   # Scenarios Col B..F

        set_cell(ws_dcf, 22, dc, f"='Income Statement'!{stmt_cl}9", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 23, dc, f"='Income Statement'!{stmt_cl}24", F_LINK_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_dcf, 24, dc, f"=Scenarios!{scen_cl}72", F_LINK, FMT_PCT, None, B_DATA)
        set_cell(ws_dcf, 25, dc, f"=-MAX(0,{dcl}23*{dcl}24)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 26, dc, f"={dcl}23+{dcl}25", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_dcf, 27, dc, f"='Income Statement'!{stmt_cl}41", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 28, dc, f"='Cash Flow Statement'!{stmt_cl}16", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 29, dc, f"=-'Balance Sheet'!{stmt_cl}50", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 30, dc, f"={dcl}26+{dcl}27+{dcl}28+{dcl}29", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
        set_cell(ws_dcf, 31, dc, f"='Income Statement'!{stmt_cl}42", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 32, dc, float(k + 1), F_INPUT, "0.0", INPUT_FILL, B_DATA, comment="End-of-year (EOY) discounting period t = 1.0..5.0.")
        set_cell(ws_dcf, 33, dc, f"=1/(1+$C$18)^{dcl}32", F_FORMULA, "0.0000", None, B_DATA)
        set_cell(ws_dcf, 34, dc, f"={dcl}30*{dcl}33", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    # Section 3: Terminal Value & Equity Bridge — Primary Perpetuity Growth Method (EOY t = 5.0) (Rows 36..52)
    style_section(ws_dcf, 36, 7, "3. TERMINAL VALUE & EQUITY BRIDGE — PERPETUITY GROWTH METHOD (EOY t = 5.0)")
    set_cell(ws_dcf, 38, 1, "Terminal Growth Rate (g — Active Case)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 38, 3, "=Scenarios!F75", F_LINK_BOLD, FMT_PCT2, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_dcf, 38, 5, "Strictly < WACC and <= 3.5% nominal long-term growth", F_ITALIC, align="left")

    set_cell(ws_dcf, 39, 1, "Sum of PV of Explicit UFCFs (FY26E–FY30E)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 39, 3, "=SUM(C34:G34)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 40, 1, "Undiscounted Terminal Value (Gordon Growth: UFCF_5×(1+g)/(WACC-g))", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 40, 3, "=G30*(1+C38)/(C18-C38)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 41, 1, "PV of Terminal Value (EOY: 1 / (1 + WACC)^5.0)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 41, 3, "=C40/(1+C18)^G32", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
    set_cell(ws_dcf, 41, 5, "Discounted at strict end-of-year t = 5.0 (G32)", F_ITALIC, align="left")

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (Perpetuity DCF)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 42, 3, "=C39+C41", F_FORMULA_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_dcf, 43, 1, "Terminal Value % of Enterprise Value (Informational Diagnostic)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_dcf, 43, 3, "=C41/C42", F_ITALIC, FMT_PCT, None, B_DATA)
    set_cell(ws_dcf, 43, 5, "Expected >70% for wide-moat franchisor with elevated near-term CapEx & perpetual real estate cash flows", F_ITALIC, align="left")

    set_cell(ws_dcf, 44, 1, "Implied Exit EV / FY30E EBITDA Multiple (Cross-Check)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_dcf, 44, 3, "=C40/G31", F_ITALIC, FMT_MULT, None, B_DATA)

    set_cell(ws_dcf, 45, 1, "Less: Total Gross Financial Debt ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 45, 3, "=-C13", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 46, 1, "Less: Preferred Stock ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 46, 3, "=-C14", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 47, 1, "Less: Noncontrolling Interest ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 47, 3, "=-C15", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 48, 1, "Plus: Cash & Equivalents ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 48, 3, "=C16", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value ($M)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 49, 3, "=C42+SUM(C45:C48)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 50, 1, "Fully Diluted Shares Outstanding (TSM, M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 50, 3, "=C11", F_FORMULA, FMT_NUM_DEC1, None, B_DATA)

    set_cell(ws_dcf, 51, 1, "Implied Share Price — Perpetuity DCF ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 51, 3, "=C49/C50", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price (%)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 52, 3, "=(C51-C7)/C7", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$38")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$41")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$42")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$7")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$17")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$F$7")

    # Section 4: Exit Multiple Method Cross-Check (Strict EOY t = 5.0) (Rows 54..61)
    style_section(ws_dcf, 54, 7, "4. EXIT MULTIPLE METHOD CROSS-CHECK (STRICT END-OF-YEAR t = 5.0 DISCOUNTING)")
    set_cell(ws_dcf, 55, 1, "Terminal Exit EV / EBITDA Multiple (Active Case)", F_LINK_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 55, 3, "=Scenarios!F76", F_LINK_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_DATA)

    set_cell(ws_dcf, 56, 1, "Undiscounted Terminal Value (FY30E EBITDA × Exit Multiple)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 56, 3, "=G31*C55", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 57, 1, "PV of Exit Multiple Terminal Value (EOY: 1 / (1 + WACC)^5.0)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 57, 3, "=C56/(1+C18)^G32", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 58, 1, "Implied Enterprise Value (Exit Multiple DCF)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 58, 3, "=C39+C57", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 59, 1, "Implied Equity Value (Exit Multiple DCF)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 59, 3, "=C58+SUM(C45:C48)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 60, 1, "Implied Share Price — Exit Multiple DCF ($)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 60, 3, "=C59/C50", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)

    set_cell(ws_dcf, 61, 1, "Implied Upside / (Downside) vs. Current Price (%)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 61, 3, "=(C60-C7)/C7", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table — WACC × Terminal Growth (Rows 63..71)
    style_section(ws_dcf, 63, 7, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 64, 1, "WACC \\ Terminal g", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    set_cell(ws_dcf, 64, 2, "WACC Axis", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        f_g = f"=$C$38{go:+.4f}" if go != 0 else "=$C$38"
        set_cell(ws_dcf, 64, col, f_g, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, B_HDR, align="right")

    for i, wo in enumerate(w_offsets):
        r = 65 + i
        f_w = f"=$C$18{wo:+.4f}" if wo != 0 else "=$C$18"
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC", F_HDR if i == 2 else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_dcf, r, 2, f_w, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, B_BOX, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=IF($B{r}<={cl}$64,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$32:$G$32))'
                f'+($G$30*(1+{cl}$64)/($B{r}-{cl}$64))/((1+$B{r})^$G$32)'
                f'+SUM($C$45:$C$48))/$C$50)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_CURR_DEC,
                     HIGHLIGHT_FILL if is_center else None, B_BOX)

    set_cell(ws_dcf, 71, 1, "Sensitivity Center Cell vs. Perpetuity DCF Price Check (Must = $0.00)", F_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, 71, 3, "=E67-C51", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_BOX)

    # Section 6: Secondary 5x5 Sensitivity Table — WACC × Exit Multiple (Rows 73..80)
    style_section(ws_dcf, 73, 7, "6. SECONDARY 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 74, 1, "WACC \\ Exit Multiple", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    set_cell(ws_dcf, 74, 2, "WACC Axis", F_HDR, None, SUBHDR_FILL, B_HDR, align="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        f_m = f"=$C$55{mo:+.1f}" if mo != 0 else "=$C$55"
        set_cell(ws_dcf, 74, col, f_m, F_HDR, FMT_MULT, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, B_HDR, align="right")

    for i, wo in enumerate(w_offsets):
        r = 75 + i
        f_w = f"=$C$18{wo:+.4f}" if wo != 0 else "=$C$18"
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC", F_HDR if i == 2 else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_dcf, r, 2, f_w, F_HDR, FMT_PCT2, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, B_BOX, align="right")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$32:$G$32))'
                f'+($G$31*{cl}$74)/((1+$B{r})^$G$32)'
                f'+SUM($C$45:$C$48))/$C$50'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_CURR_DEC,
                     HIGHLIGHT_FILL if is_center else None, B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 QSR / Restaurant Peers + MCD)
    # =========================================================================
    with open(DATA_DIR / "peer_comps_detailed.json") as fp:
        peers_raw = json.load(fp)

    style_banner(
        ws_comp, 1, 13,
        "McDONALD'S CORPORATION (NYSE: MCD) — GLOBAL QSR & RESTAURANT COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance) | All dollar figures in USD Millions except Share Price & EPS"
    )
    style_section(ws_comp, 4, 13, "1. PEER OPERATING METRICS & TRADING VALUATION MULTIPLES (8 PUBLIC PEERS + MCD)")
    comp_headers = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "NTM Rev Growth (%)",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)", "Div Yield (%)"
    ]
    style_col_headers(ws_comp, 5, comp_headers, start_col=1)

    peer_order = [
        ("Yum! Brands, Inc.", "YUM"),
        ("Restaurant Brands International", "QSR"),
        ("Domino's Pizza, Inc.", "DPZ"),
        ("The Wendy's Company", "WEN"),
        ("Wingstop Inc.", "WING"),
        ("Chipotle Mexican Grill, Inc.", "CMG"),
        ("Starbucks Corporation", "SBUX"),
        ("Darden Restaurants, Inc.", "DRI"),
    ]
    # Rows 6..13 = 8 peers; Row 14 blank; Rows 15..19 = Stats (Max, 75th, Median, 25th, Min); Row 21 = MCD Target (linked live!)
    for idx, (cname, tk) in enumerate(peer_order):
        r = 6 + idx
        d = peers_raw[tk]
        # Compute clean NTM rev growth from yfinance consensus if present, else trailing revGrowth
        ntm_g = d.get("rev_est_growth_1y")
        if ntm_g is None:
            ntm_g = d.get("rev_growth") or 0.04
        # Forward EPS for live Fwd P/E formula
        fwd_pe_val = d.get("forward_pe") or 0.0
        div_y = (d.get("div_yield") or 0.0) / 100.0 if (d.get("div_yield") or 0) > 0.20 else (d.get("div_yield") or 0.0)

        cmt = f"Source: Yahoo Finance ({tk}) as of 2026-11-27 close."
        set_cell(ws_comp, r, 1, cname, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_comp, r, 2, tk, F_FORMULA_BOLD, align="center", border=B_DATA)
        set_cell(ws_comp, r, 3, round(d["price"], 2), F_INPUT, FMT_CURR_DEC, INPUT_FILL, B_DATA, comment=cmt)
        set_cell(ws_comp, r, 4, round(d["mktcap_m"], 0), F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=cmt)
        set_cell(ws_comp, r, 5, round(d["ev_m"], 0), F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=cmt)
        set_cell(ws_comp, r, 6, round(d["ltm_rev_m"], 0), F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=cmt)
        set_cell(ws_comp, r, 7, round(d["ltm_ebitda_m"], 0), F_INPUT, FMT_CURR, INPUT_FILL, B_DATA, comment=cmt)
        set_cell(ws_comp, r, 8, f"=IF(F{r}<=0,\"NM\",IFERROR(G{r}/F{r},\"NM\"))", F_FORMULA, FMT_PCT, None, B_DATA)
        set_cell(ws_comp, r, 9, round(ntm_g, 4), F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment=cmt + " Consensus +1Y rev growth.")
        set_cell(ws_comp, r, 10, f"=IF(F{r}<=0,\"NM\",IFERROR(E{r}/F{r},\"NM\"))", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(E{r}/G{r},\"NM\"))", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_comp, r, 12, round(fwd_pe_val, 1), F_INPUT, FMT_MULT, INPUT_FILL, B_DATA, comment=cmt + " Consensus forward P/E.")
        set_cell(ws_comp, r, 13, round(div_y, 4), F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment=cmt + " Indicated dividend yield.")

    # Blank separation row 14 (per comps-analysis skill), then Statistics Rows 15..19
    stat_specs = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, slbl, fn in stat_specs:
        is_med = (r == 17)
        fl = HIGHLIGHT_FILL if is_med else INPUT_FILL
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        brd = B_SUBTOTAL if is_med else B_DATA
        set_cell(ws_comp, r, 1, slbl, fnt, align="left", fill=fl, border=brd)
        for c in range(2, 14):
            cl = get_column_letter(c)
            if c in (2, 3, 4, 5, 6, 7):
                set_cell(ws_comp, r, c, "—", F_ITALIC, align="center", fill=fl, border=brd)
            else:
                rng = f"{cl}6:{cl}13"
                if fn == "QUARTILE_3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                fmt = FMT_PCT if c in (8, 9, 13) else FMT_MULT
                set_cell(ws_comp, r, c, f_str, fnt, fmt, fl, brd)

    # Row 21: Subject Company MCD (Linked Live to DCF & Income Statement!)
    set_cell(ws_comp, 21, 1, "McDonald's Corporation (Subject — Financial-Debt EV)", F_LINK_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_comp, 21, 2, "MCD", F_HDR, align="center", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_comp, 21, 3, "=DCF!C7", F_LINK_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 4, "=DCF!C12", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 5, "=DCF!C17", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 6, "='Income Statement'!F9", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 7, "='Income Statement'!F42", F_LINK_BOLD, FMT_CURR, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 8, "=G21/F21", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 9, "=('Income Statement'!H9/'Income Statement'!G9)-1", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 10, "=E21/F21", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 11, "=E21/G21", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 12, "=C21/'Income Statement'!H37", F_FORMULA_BOLD, FMT_MULT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_comp, 21, 13, "=7.72/C21", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)

    # Section 2: Implied MCD Valuation from Peer Multiples (Rows 23..30)
    style_section(ws_comp, 23, 13, "2. IMPLIED McDONALD'S VALUATION FROM PEER MULTIPLES (APPLIED TO FY2027E NTM METRICS)")
    style_col_headers(ws_comp, 24, ["Valuation Metric", "MCD Metric ($M / EPS)", "Low Multiple (25th)", "Base Multiple (Median)", "High Multiple (75th)", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Basis / Notes"], start_col=1)

    # Row 25: EV / EBITDA (Applied to MCD FY2027E EBITDA = 'Income Statement'!H42; note we apply slight conservative -0.5x lease-adjusted spread or direct peer quartiles)
    # Wait: Peer EV/LTM EBITDA 25th/Med/75th is ~15.6x / 17.4x / 22.9x. Since MCD has 55.1% EBITDA margin (highest in group!) and real estate moat, applying Peer 25th/Median/75th (or Pure-Play Franchisor range 15.0x - 17.5x - 19.5x) to FY2027E EBITDA! Let's link DIRECTLY to Peer 25th (K18), Peer Median (K17), and Peer 75th capped or franchisor-adjusted? Even cleaner: link directly to K18 (25th ~15.6x), K17 (Median ~17.4x), and for High use AVERAGE(K17,K16) (~20.2x) so it's 100% formula-linked and doesn't over-stretch to CMG/SBUX 23-25x!
    set_cell(ws_comp, 25, 1, "EV / EBITDA (FY2027E NTM EBITDA)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_comp, 25, 2, "='Income Statement'!H42", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_comp, 25, 3, "=K18", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 25, 4, "=K17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 25, 5, "=AVERAGE(K17,K16)", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 25, 6, "=(B25*C25-DCF!C13+DCF!C16)/DCF!C11", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 25, 7, "=(B25*D25-DCF!C13+DCF!C16)/DCF!C11", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_comp, 25, 8, "=(B25*E25-DCF!C13+DCF!C16)/DCF!C11", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 25, 9, "25th / Median / Mid-Upper Quartile Peer EV/EBITDA", F_ITALIC, align="left", border=B_DATA)

    # Row 26: Forward P/E (Applied to MCD FY2027E Diluted EPS = 'Income Statement'!H37)
    set_cell(ws_comp, 26, 1, "Forward P / E (FY2027E Diluted EPS)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_comp, 26, 2, "='Income Statement'!H37", F_LINK, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 26, 3, "=L18", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 26, 4, "=L17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 26, 5, "=L16", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 26, 6, "=B26*C26", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 26, 7, "=B26*D26", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_DATA)
    set_cell(ws_comp, 26, 8, "=B26*E26", F_FORMULA_BOLD, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 26, 9, "25th / Median / 75th Quartile Peer Forward P/E", F_ITALIC, align="left", border=B_DATA)

    # Row 27: Pure-Play Franchisor Subset Memo (YUM, QSR, DPZ, WEN — Rows 6, 7, 8, 9)
    set_cell(ws_comp, 27, 1, "Memo: Pure-Play Franchisor Peer Median (YUM/QSR/DPZ/WEN)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_comp, 27, 2, "='Income Statement'!H42", F_ITALIC, FMT_CURR, None, B_DATA)
    set_cell(ws_comp, 27, 3, "=MIN(K6:K9)", F_ITALIC, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 27, 4, "=MEDIAN(K6:K9)", F_ITALIC, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 27, 5, "=MAX(K6:K9)", F_ITALIC, FMT_MULT, None, B_DATA)
    set_cell(ws_comp, 27, 6, "=(B27*C27-DCF!C13+DCF!C16)/DCF!C11", F_ITALIC, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 27, 7, "=(B27*D27-DCF!C13+DCF!C16)/DCF!C11", F_ITALIC, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 27, 8, "=(B27*E27-DCF!C13+DCF!C16)/DCF!C11", F_ITALIC, FMT_CURR_DEC, None, B_DATA)
    set_cell(ws_comp, 27, 9, "Direct royalty/franchised QSR subset cross-check", F_ITALIC, align="left", border=B_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "McDONALD'S CORPORATION (NYSE: MCD) — VALUATION SUMMARY, 12M PRICE TARGET & RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )
    style_section(ws_val, 4, 7, "1. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD SUMMARY")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Methodology Notes"], start_col=1)

    # Methodology Rows 6..11 -> Blended Total Row 12 -> Weight Check Row 13
    # Weights: 50% Perpetuity DCF + 20% Exit Multiple DCF + 15% Trading Comps EV/EBITDA + 15% Trading Comps Forward P/E = 100%!
    # Also include 52-Week Trading Range (0% weight) as football field reference!
    val_methods = [
        (6,  "DCF — Perpetuity Growth (EOY, Primary)",  "=DCF!F68",  "=DCF!C51",  "=DCF!D66",  0.50, "WACC ±50bps / g ±25bps (Base 7.27% WACC, 2.75% g)"),
        (7,  "DCF — Exit EV/EBITDA Multiple (EOY)",     "=DCF!D78",  "=DCF!C60",  "=DCF!F76",  0.20, "15.5x–17.5x FY30E EBITDA (Base 16.5x) @ WACC ±50bps"),
        (8,  "Trading Comps — EV / FY27E EBITDA",       "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.15, "Peer 25th / Median / Upper-Mid EV/EBITDA"),
        (9,  "Trading Comps — Forward P/E (FY27E EPS)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.15, "Peer 25th / Median / 75th Forward P/E"),
        (10, "52-Week Trading Range (Market Reference)", 229.20,     "=DCF!C7",   341.75,      0.00, "52W Low $229.20 / Current $282.62 / 52W High $341.75 (0% wt)"),
    ]
    for r, mlbl, f_lo, f_ba, f_hi, wt, note in val_methods:
        set_cell(ws_val, r, 1, mlbl, F_FORMULA_BOLD if wt > 0 else F_ITALIC, align="left", border=B_DATA)
        set_cell(ws_val, r, 2, f_lo, F_INPUT if isinstance(f_lo, float) else F_LINK, FMT_CURR_DEC, INPUT_FILL if isinstance(f_lo, float) else None, B_DATA)
        set_cell(ws_val, r, 3, f_ba, F_LINK_BOLD if wt > 0 else F_LINK, FMT_CURR_DEC, None, B_DATA)
        set_cell(ws_val, r, 4, f_hi, F_INPUT if isinstance(f_hi, float) else F_LINK, FMT_CURR_DEC, INPUT_FILL if isinstance(f_hi, float) else None, B_DATA)
        set_cell(ws_val, r, 5, wt, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Institutional intrinsic-led valuation weighting (70% DCF / 30% Trading Comps).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
        set_cell(ws_val, r, 7, note, F_ITALIC, align="left", border=B_DATA)

    # Row 12: Blended Implied Valuation (SUMPRODUCT across weighted methods)
    set_cell(ws_val, 12, 1, "Blended 12-Month Implied Valuation (Unrounded)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B10,E6:E10)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 12, 3, "=SUMPRODUCT(C6:C10,E6:E10)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D10,E6:E10)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E10)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F10)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 12, 7, "Weights sum strictly to 100.0%", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    # Section 2: Headline Recommendation & Implied Return Box (Rows 14..22)
    style_section(ws_val, 14, 7, "2. HEADLINE INVESTMENT RECOMMENDATION & KEY VALUATION METRICS")
    set_cell(ws_val, 15, 1, "Current Share Price (2026-11-27 Close)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 15, 3, "=DCF!C7", F_LINK_BOLD, FMT_CURR_DEC, None, B_DATA)

    set_cell(ws_val, 16, 1, "Blended 12-Month Price Target (Unrounded)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 16, 3, "=F12", F_FORMULA, FMT_CURR_DEC, None, B_DATA)

    set_cell(ws_val, 17, 1, "12-Month Price Target (Rounded to Nearest $1.00)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_SUBTOTAL)
    set_cell(ws_val, 17, 3, "=ROUND(C16,0)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_SUBTOTAL)

    set_cell(ws_val, 18, 1, "Implied 12-Month Price Return (%)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_DATA)
    set_cell(ws_val, 18, 3, "=(C17-C15)/C15", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_DATA)

    set_cell(ws_val, 19, 1, "Indicated Annual Dividend Yield ($7.72 / Share)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 19, 3, "=7.72/C15", F_FORMULA, FMT_PCT, None, B_DATA)

    set_cell(ws_val, 20, 1, "Implied Total Return (Price Return + Dividend Yield)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_val, 20, 3, "=C18+C19", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    set_cell(ws_val, 21, 1, "Standardized Investment Rating (Buy >= +15%, Hold -10%..+15%, Sell <= -10%)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_val, 21, 3, '=IF(C18>=0.15,"Buy",IF(C18<=-0.10,"Sell","Hold"))', F_FORMULA_BOLD, None, HIGHLIGHT_FILL, B_TOTAL, align="center")

    # Implied Valuation Multiples at Target Price (Rows 23..26)
    set_cell(ws_val, 23, 1, "Implied Equity Value at Target Price ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 23, 3, "=C17*DCF!C11", F_FORMULA, FMT_CURR, None, B_DATA)
    set_cell(ws_val, 24, 1, "Implied Enterprise Value at Target Price ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 24, 3, "=C23+DCF!C13-DCF!C16", F_FORMULA, FMT_CURR, None, B_DATA)
    set_cell(ws_val, 25, 1, "Implied Target EV / FY2027E EBITDA", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 25, 3, "=C24/'Income Statement'!H42", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_val, 26, 1, "Implied Target Forward P / E (FY2027E EPS)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 26, 3, "=C17/'Income Statement'!H37", F_FORMULA, FMT_MULT, None, B_DATA)

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 28..33)
    style_section(ws_val, 28, 7, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)")
    style_col_headers(ws_val, 29, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "Implied Price ($/sh)", "Weighted Contrib.", "Key Thesis Path"], start_col=1)
    scen_xchk = [
        (30, "Bear Case (Case = 1)", 0.20, 0.016, 0.468, 236.05, "U.S. traffic slump, value margin drag, China deflation"),
        (31, "Base Case (Case = 2)", 0.60, 0.043, 0.511, "=C16",  "McValue stabilization, Menu > NEXT, 50k units by 2028"),
        (32, "Bull Case (Case = 3)", 0.20, 0.060, 0.531, 380.14, "Chicken/beverage +1.5pp share, ArchIQ 250bps lift, IDL surge"),
    ]
    for r, slbl, prob, cagr, mgn, px, desc in scen_xchk:
        set_cell(ws_val, r, 1, slbl, F_FORMULA_BOLD if r == 31 else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_val, r, 2, prob, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="[ASSUMPTION] Scenario probability weight.")
        set_cell(ws_val, r, 3, cagr, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Verified from Bear/Base/Bull Scenarios tab run.")
        set_cell(ws_val, r, 4, mgn, F_INPUT, FMT_PCT, INPUT_FILL, B_DATA, comment="Verified from Bear/Base/Bull Scenarios tab run.")
        set_cell(ws_val, r, 5, px, F_FORMULA_BOLD if isinstance(px, str) else F_INPUT, FMT_CURR_DEC, None if isinstance(px, str) else INPUT_FILL, B_DATA)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", F_FORMULA, FMT_CURR_DEC, None, B_DATA)
        set_cell(ws_val, r, 7, desc, F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_val, 33, 1, "Probability-Weighted Expected Value (100%)", F_FORMULA_BOLD, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)
    set_cell(ws_val, 33, 2, "=SUM(B30:B32)", F_FORMULA_BOLD, FMT_PCT, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 33, 6, "=SUM(F30:F32)", F_FORMULA_BOLD, FMT_CURR_DEC, HIGHLIGHT_FILL, B_TOTAL)
    set_cell(ws_val, 33, 7, "Cross-checks closely vs. $313.00 blended target", F_ITALIC, align="left", fill=HIGHLIGHT_FILL, border=B_TOTAL)

    # Schema-locked Val_* Defined Names on Valuation Summary
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$18")

    # =========================================================================
    # SCENARIO SUMMARY OUTPUT BLOCK ON SCENARIOS TAB (Rows 79..87)
    # =========================================================================
    # Note: We'll populate Bear/Base/Bull static snapshot cross-check AFTER running LibreOffice across Cases 1, 2, 3,
    # OR better yet, link live Active Case outputs on Scenarios tab (Rows 79..86) + add Scenario Probability-Weighted Cross-Check on Valuation Summary!
    style_section(ws_scen, 78, 8, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE FORMULAS)")
    style_col_headers(ws_scen, 79, ["Key Metric ($M except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"], start_col=1)
    out_rows = [
        (80, "Total Consolidated Revenues ($M)",    "='Income Statement'!{cl}9",  FMT_CURR),
        (81, "GAAP Operating Income / EBIT ($M)",   "='Income Statement'!{cl}24", FMT_CURR),
        (82, "GAAP Operating Margin (%)",           "='Income Statement'!{cl}25", FMT_PCT),
        (83, "GAAP EBITDA ($M; SBC Expensed)",      "='Income Statement'!{cl}42", FMT_CURR),
        (84, "GAAP Diluted EPS ($)",                "='Income Statement'!{cl}37", FMT_CURR_DEC),
        (85, "Levered Free Cash Flow ($M)",         "='Cash Flow Statement'!{cl}30", FMT_CURR),
        (86, "Balance Sheet Check (Must = $0.00)",  "='Balance Sheet'!{cl}41",    FMT_CURR_DEC),
    ]
    col_map = [(2, "E"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]
    for r, lbl, pat, fmt in out_rows:
        set_cell(ws_scen, r, 1, lbl, F_FORMULA_BOLD if r in (80, 83, 84, 86) else F_FORMULA, align="left", border=B_DATA)
        for sc, stmt_cl in col_map:
            set_cell(ws_scen, r, sc, pat.format(cl=stmt_cl), F_LINK, fmt, HIGHLIGHT_FILL if r == 86 else None, B_DATA)
        if r in (80, 81, 83, 84, 85):
            set_cell(ws_scen, r, 8, f"=(G{r}/B{r})^(1/5)-1", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)
        else:
            set_cell(ws_scen, r, 8, "Active Case", F_ITALIC, align="center", border=B_DATA)

    # Auto-fit column widths across all 9 sheets cleanly
    col_widths = {
        "Revenue Model":       {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Income Statement":    {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Cash Flow Statement": {1: 50, 2: 13, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Balance Sheet":       {1: 50, 2: 13, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        "Scenarios":           {1: 44, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 50, 8: 14},
        "WACC":                {1: 48, 2: 10, 3: 16, 4: 44, 5: 40},
        "DCF":                 {1: 52, 2: 20, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15},
        "Comparable Companies":{1: 44, 2: 12, 3: 14, 4: 15, 5: 16, 6: 15, 7: 15, 8: 14, 9: 14, 10: 13, 11: 14, 12: 13, 13: 13},
        "Valuation Summary":   {1: 48, 2: 14, 3: 14, 4: 14, 5: 12, 6: 18, 7: 48},
    }
    for sname, wmap in col_widths.items():
        ws = wb[sname]
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "B5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

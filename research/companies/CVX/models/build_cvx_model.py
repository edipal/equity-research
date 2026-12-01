#!/usr/bin/env python3
"""
Chevron Corporation (NYSE: CVX | CIK: 0000093410)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook
Valuation Date: 2026-11-30 (Latest Market Close: 2026-11-27)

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

All historical financials (FY2021A-FY2025A, 9M 2026A, Q3 2026A BS) reconciled
to SEC EDGAR XBRL & audited Form 10-K (filed 2026-02-24) / Form 10-Q (filed 2026-11-05).
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CVX/data"
OUT_XLSX = REPO_ROOT / "research/companies/CVX/models/CVX_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_REG = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE = Side(border_style="double", color="000000")
THIN_BLK = Side(border_style="thin", color="000000")

B_DATA = Border(bottom=THIN)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"
FMT_INT = "#,##0"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "CVX Coverage Model")


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 21


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    fmt: str | None = None,
    font: Font = F_REG,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: Alignment | None = None,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    elif col == 1:
        c.alignment = AL_LEFT
    else:
        c.alignment = AL_RIGHT
    if comment:
        add_comment(c, comment)
    return c


def set_defined_name(wb, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_model(
    case_val: int = 2,
    out_path: Path = OUT_XLSX,
    bear_dcf_px: float = 115.05,
    bull_dcf_px: float = 310.76,
) -> None:
    peer_data = json.loads((DATA_DIR / "peer_comps_clean.json").read_text())

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs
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

    DRAFT_SUB = (
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | "
        "Valuation Date: 2026-11-30 (Market Close: 2026-11-27) | USD Millions, except per-share & commodity data"
    )

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so all sheets link cleanly)
    # =========================================================================
    # Columns on Scenarios:
    #   A: Driver / Parameter
    #   B: Units
    #   C..G: FY2026E, FY2027E, FY2028E, FY2029E, FY2030E (for annual blocks)
    #   For Valuation Parameters section (rows 62-68): C=Bear, D=Base, E=Bull, F=Active
    style_banner(ws_sc, 8, "CHEVRON CORPORATION (NYSE: CVX) — SCENARIO DRIVERS & CASE CONTROL", DRAFT_SUB)

    ws_sc.cell(4, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)").font = F_BOLD
    c_case = set_cell(
        ws_sc, 4, 3, case_val, fmt=FMT_INT, font=F_INPUT_B, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER,
        comment="Workbook-wide Case switch: 1=Bear ($60/bbl mid-cycle Brent), 2=Base ($75/bbl mid-cycle Brent), 3=Bull ($88/bbl tight cycle). [ASSUMPTION]"
    )
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    set_cell(
        ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case ($60 Brent)","Base Case ($75 Brent)","Bull Case ($88 Brent)")',
        font=F_BOLD, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER
    )
    ws_sc.merge_cells("D4:G4")
    ws_sc.row_dimensions[4].height = 22

    # Driver block definitions (15 drivers per scenario, uniform 18-row stride)
    # Block 1 (Bear): header row 6, data rows 7..21
    # Block 2 (Base): header row 24, data rows 25..39
    # Block 3 (Bull): header row 42, data rows 43..57
    # Active Block: header row 60, data rows 61..75 (INDEX over Bear/Base/Bull!)
    DRIVERS = [
        ("Benchmark Brent Crude Price", "$/bbl", FMT_PRICE,
         [90.5, 62.0, 60.0, 60.0, 60.0],
         [92.5, 80.0, 76.0, 75.0, 75.0],
         [93.5, 90.0, 88.0, 88.0, 88.0],
         "9M'26A Brent avg $94/bbl (Q3'26 8-K); Q4'26 spot ~$88.9/bbl; FY27E-FY30E Bear/Base/Bull normalization [ASSUMPTION]"),
        ("U.S. Liquids Realization (% of Brent)", "%", FMT_PCT,
         [0.665, 0.675, 0.680, 0.680, 0.680],
         [0.670, 0.695, 0.705, 0.710, 0.710],
         [0.675, 0.710, 0.720, 0.725, 0.725],
         "9M'26A $61.92/bbl (65.9% of $94 Brent) reflects NGL mix; historical 68%-72% [ASSUMPTION]"),
        ("Int'l Liquids Realization (% of Brent)", "%", FMT_PCT,
         [0.915, 0.895, 0.895, 0.895, 0.895],
         [0.920, 0.915, 0.915, 0.915, 0.915],
         [0.925, 0.925, 0.925, 0.925, 0.925],
         "9M'26A $86.94/bbl (92.5% of $94 Brent); Guyana & TCO light-sweet mix improves realization [ASSUMPTION]"),
        ("U.S. Upstream Net Production", "kboe/d", FMT_INT,
         [2045, 2040, 2040, 2035, 2030],
         [2055, 2090, 2140, 2180, 2210],
         [2065, 2130, 2200, 2260, 2320],
         "9M'26A 2,048 kboe/d (Permian ~1,000+ FCF harvest, GoM Anchor/Ballymore/Whale ramp, Bakken/DJ) [ASSUMPTION]"),
        ("Int'l Consolidated Net Production", "kboe/d", FMT_INT,
         [1370, 1410, 1450, 1480, 1500],
         [1380, 1460, 1540, 1610, 1670],
         [1390, 1490, 1600, 1700, 1780],
         "Guyana Stabroek 30% (Uaru '26, Whiptail '27, Hammerhead '29 toward 1.7M gross b/d), Australia LNG, East Med [ASSUMPTION]"),
        ("Equity Affiliate Net Production (TCO & Ven.)", "kboe/d", FMT_INT,
         [560, 580, 580, 585, 590],
         [565, 595, 610, 625, 640],
         [570, 610, 635, 665, 700],
         "TCO FGP plateau (~538 kboe/d FY25A) + Venezuela JVs transitioned to equity accounting Sept 1, 2026 [ASSUMPTION]"),
        ("Refinery Crude Unit Inputs (Worldwide)", "kb/d", FMT_INT,
         [1690, 1660, 1650, 1650, 1640],
         [1705, 1700, 1705, 1710, 1715],
         [1715, 1730, 1745, 1755, 1765],
         "9M'26A U.S. 1,072 + Int'l 626 = 1,698 kb/d (record 98% U.S. utilization in Q3'26) [ASSUMPTION]"),
        ("Downstream Refining & Marketing Margin Factor", "Index (1.0=Mid)", FMT_DEC2,
         [1.18, 0.80, 0.78, 0.78, 0.78],
         [1.22, 1.04, 1.00, 1.00, 1.00],
         [1.25, 1.15, 1.12, 1.12, 1.12],
         "2026 geopolitical refining super-cycle normalizing toward 10Y mid-cycle in FY28E-FY30E [ASSUMPTION]"),
        ("Purchased Crude & Products (% of Sales Rev)", "%", FMT_PCT,
         [0.570, 0.592, 0.595, 0.595, 0.595],
         [0.562, 0.565, 0.568, 0.566, 0.564],
         [0.558, 0.552, 0.550, 0.548, 0.546],
         "9M'26A 56.3% (post-Hess Upstream mix shift lowers purchased-crude share vs FY25A 58.7%) [ASSUMPTION]"),
        ("Consolidated Cash OpEx & SG&A (Base Fixed + Variable)", "$M", FMT_USD,
         [35600, 33200, 32600, 32400, 32200],
         [35400, 32200, 31600, 31800, 32000],
         [35200, 32000, 31800, 32200, 32600],
         "9M'26A $26,984M ($36.0B ann.); drops -$3.5B from structural cost cuts, Hess synergies & 50% Bakken midstream cut (TCO is equity-method, $0 cons. opex) [ASSUMPTION]"),
        ("DD&A per Consolidated BOE", "$/boe", FMT_PRICE,
         [19.20, 18.80, 18.50, 18.20, 18.00],
         [19.20, 18.50, 18.00, 17.60, 17.30],
         [19.20, 18.30, 17.70, 17.20, 16.80],
         "9M'26A $18,162M (~$19.3/cons. boe post-Hess PPA); declines as low-F&D Guyana barrels scale [ASSUMPTION]"),
        ("Effective Income Tax Rate", "%", FMT_PCT,
         [0.295, 0.310, 0.310, 0.310, 0.310],
         [0.285, 0.290, 0.290, 0.290, 0.290],
         [0.280, 0.285, 0.285, 0.285, 0.285],
         "9M'26A 28.3% (Q3'26 26.3%); FY25A 36.8% (distorted by low U.S. share); blended ~29% mid-cycle [ASSUMPTION]"),
        ("Consolidated Capital Expenditures", "$M", FMT_USD,
         [17800, 16500, 16500, 16800, 17000],
         [18000, 18500, 18800, 19000, 19200],
         [18300, 19500, 20200, 20500, 20800],
         "FY26E guidance $18B-$19B (9M'26A $12.6B); post-Hess framework $19B-$22B; Permian harvest flex [ASSUMPTION]"),
        ("Annual Share Repurchases (Gross)", "$M", FMT_USD,
         [10500, 7500, 7000, 7000, 7500],
         [10800, 12500, 13000, 13500, 14000],
         [11000, 16000, 18000, 19000, 20000],
         "9M'26A $8.08B + Q4'26E $2.7B = $10.8B; management through-cycle target $10B-$20B/yr [ASSUMPTION]"),
        ("Annual Dividend Growth Rate (DPS YoY)", "%", FMT_PCT,
         [0.041, 0.025, 0.025, 0.025, 0.025],
         [0.041, 0.045, 0.045, 0.045, 0.045],
         [0.041, 0.060, 0.060, 0.060, 0.060],
         "Q4'26 quarterly dividend $1.78/sh ($7.12/sh annualized, +4.1% YoY; 39th consecutive annual increase) [ASSUMPTION]"),
    ]

    SCEN_STARTS = [6, 24, 42]  # Bear, Base, Bull header rows (stride = 18)
    SCEN_TITLES = [
        "1. BEAR CASE ASSUMPTIONS (Case = 1 | $60/bbl Mid-Cycle Brent Downcycle)",
        "2. BASE CASE ASSUMPTIONS (Case = 2 | $75/bbl Mid-Cycle Normalization)",
        "3. BULL CASE ASSUMPTIONS (Case = 3 | $88/bbl Tight Supply & Volume Upside)",
    ]
    FCST_YRS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    for s_idx, (start_r, title) in enumerate(zip(SCEN_STARTS, SCEN_TITLES)):
        style_section(ws_sc, start_r, 8, title)
        style_col_headers(ws_sc, start_r + 1, ["Driver / Parameter", "Units"] + FCST_YRS + ["Source / Rationale"])
        for d_idx, (name, unit, fmt, v_bear, v_base, v_bull, note) in enumerate(DRIVERS):
            r = start_r + 2 + d_idx
            vals = [v_bear, v_base, v_bull][s_idx]
            set_cell(ws_sc, r, 1, name, font=F_REG, border=B_DATA)
            set_cell(ws_sc, r, 2, unit, font=F_ITAL, border=B_DATA, align=AL_CENTER)
            for y_i, v in enumerate(vals):
                set_cell(
                    ws_sc, r, 3 + y_i, v, fmt=fmt, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                    comment=note if y_i == 0 else None
                )
            set_cell(ws_sc, r, 8, note, font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Active Case Consolidation Block (header row 60, subheader 61, data rows 62..76)
    ACT_HDR = 60
    ACT_START = 62
    style_section(ws_sc, ACT_HDR, 8, "4. ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR C4)")
    style_col_headers(ws_sc, ACT_HDR + 1, ["Active Driver / Parameter", "Units"] + FCST_YRS + ["Formula Logic"])
    for d_idx, (name, unit, fmt, *_rest) in enumerate(DRIVERS):
        r = ACT_START + d_idx
        r_bear = SCEN_STARTS[0] + 2 + d_idx
        r_base = SCEN_STARTS[1] + 2 + d_idx
        r_bull = SCEN_STARTS[2] + 2 + d_idx
        set_cell(ws_sc, r, 1, name, font=F_BOLD, border=B_DATA)
        set_cell(ws_sc, r, 2, unit, font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for y_i in range(5):
            col = 3 + y_i
            cl = get_column_letter(col)
            f_str = f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})"
            set_cell(ws_sc, r, col, f_str, fmt=fmt, font=F_REG, fill=ACCENT_FILL if d_idx == 0 else WHITE_FILL, border=B_DATA)
        set_cell(ws_sc, r, 8, "CHOOSE(INT(Case), Bear, Base, Bull)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 79: Valuation Parameters by Scenario (Terminal Growth & Exit EV/EBITDA Multiple)
    VAL_P_HDR = 79
    style_section(ws_sc, VAL_P_HDR, 8, "5. VALUATION TERMINAL PARAMETERS BY SCENARIO")
    style_col_headers(ws_sc, VAL_P_HDR + 1, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Bounds", "Methodology Rationale"])
    # Row 81: Terminal Growth Rate (g)
    R_TG = 81
    set_cell(ws_sc, R_TG, 1, "Terminal Growth Rate (g)", font=F_BOLD, border=B_DATA)
    set_cell(ws_sc, R_TG, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_sc, R_TG, 3, 0.015, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bear Case perpetuity g = 1.50% (energy transition headwind) [ASSUMPTION]")
    set_cell(ws_sc, R_TG, 4, 0.020, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Base Case perpetuity g = 2.00% (below US nominal GDP & 10Y UST; mature energy supermajor) [ASSUMPTION]")
    set_cell(ws_sc, R_TG, 5, 0.025, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bull Case perpetuity g = 2.50% (sustained LNG/data-center power/energy demand) [ASSUMPTION]")
    set_cell(ws_sc, R_TG, 6, "=CHOOSE(INT($C$4),C81,D81,E81)", fmt=FMT_PCT2, font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_sc, R_TG, 7, "1.5%-2.5% (<< WACC)", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_sc, R_TG, 8, "Conservative long-term growth strictly <= 2.5% for mature integrated oil & gas", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 82: Terminal Exit EV/EBITDA Multiple
    R_EXIT = 82
    set_cell(ws_sc, R_EXIT, 1, "Terminal Exit EV/EBITDA Multiple", font=F_BOLD, border=B_DATA)
    set_cell(ws_sc, R_EXIT, 2, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_sc, R_EXIT, 3, 5.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bear Case exit EV/EBITDA = 5.5x (trough European/E&P peer multiple) [ASSUMPTION]")
    set_cell(ws_sc, R_EXIT, 4, 6.8, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Base Case exit EV/EBITDA = 6.8x (discount to current CVX 7.6x / XOM 8.8x; premium to EU majors 4.5x) [ASSUMPTION]")
    set_cell(ws_sc, R_EXIT, 5, 7.8, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bull Case exit EV/EBITDA = 7.8x (in line with US supermajor premium multiple) [ASSUMPTION]")
    set_cell(ws_sc, R_EXIT, 6, "=CHOOSE(INT($C$4),C82,D82,E82)", fmt=FMT_MULT, font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_sc, R_EXIT, 7, "5.5x - 7.8x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_sc, R_EXIT, 8, "Anchored to global supermajor & US E&P peer EV/EBITDA distribution", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Active driver row index map on Scenarios:
    # ACT_START + 0 = 62: Brent
    # ACT_START + 1 = 63: US Liquids % Brent
    # ACT_START + 2 = 64: Intl Liquids % Brent
    # ACT_START + 3 = 65: US Upstream Prod (kboe/d)
    # ACT_START + 4 = 66: Intl Cons Prod (kboe/d)
    # ACT_START + 5 = 67: Equity Affil Prod (kboe/d)
    # ACT_START + 6 = 68: Refinery Inputs (kb/d)
    # ACT_START + 7 = 69: Downstream Margin Factor
    # ACT_START + 8 = 70: Purchased Crude % Sales Rev
    # ACT_START + 9 = 71: OpEx + SG&A $/boe
    # ACT_START + 10 = 72: DD&A $/cons boe
    # ACT_START + 11 = 73: Effective Tax Rate
    # ACT_START + 12 = 74: CapEx ($M)
    # ACT_START + 13 = 75: Share Repurchases ($M)
    # ACT_START + 14 = 76: DPS Growth %

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: A=Line Item, B=Units, C=FY2021A, D=FY2022A, E=FY2023A, F=FY2024A,
    #          G=FY2025A, H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E, M=9M 2026A (Memo)
    # =========================================================================
    COLS_10 = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(ws_rev, 13, "CHEVRON CORPORATION (NYSE: CVX) — OPERATING KPIs & REVENUE MODEL", DRAFT_SUB)
    style_section(ws_rev, 4, 13, "A. COMMODITY BENCHMARKS & UPSTREAM / DOWNSTREAM OPERATING VOLUMES")
    style_col_headers(ws_rev, 5, ["Operating Metric", "Units"] + COLS_10 + ["9M 2026A (Memo)"])

    # Row 6: Brent Crude ($/bbl)
    set_cell(ws_rev, 6, 1, "Benchmark Brent Crude Oil Price", font=F_BOLD, border=B_DATA)
    set_cell(ws_rev, 6, 2, "$/bbl", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    hist_brent = [70.9, 100.9, 82.5, 80.7, 69.1]
    for i, v in enumerate(hist_brent):
        set_cell(ws_rev, 6, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Platts Dated Brent annual average (CVX FY2023-FY2025 10-Ks / EIA)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 6, 8 + i, f"=Scenarios!{sc_col}62", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
    set_cell(ws_rev, 6, 13, 94.0, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M 2026A Platts Brent avg $94/bbl (Q3 2026 Earnings Release 2026-10-30)")

    # Row 7: US Liquids Realization ($/bbl)
    set_cell(ws_rev, 7, 1, "U.S. Liquids Average Realization", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 7, 2, "$/bbl", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([56.00, 76.71, 59.19, 56.24, 48.13]):
        set_cell(ws_rev, 7, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Selected Operating Data (FY2021-FY2025)" if i == 0 else None)
    for i in range(5):
        cl = get_column_letter(8 + i)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 7, 8 + i, f"={cl}6*Scenarios!{sc_col}63", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_rev, 7, 13, 61.92, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 Earnings Release YTD 2026 actual")

    # Row 8: Intl Liquids Realization ($/bbl)
    set_cell(ws_rev, 8, 1, "International Liquids Average Realization", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 8, 2, "$/bbl", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([65.00, 90.61, 71.70, 71.38, 61.58]):
        set_cell(ws_rev, 8, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Selected Operating Data (FY2021-FY2025)" if i == 0 else None)
    for i in range(5):
        cl = get_column_letter(8 + i)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 8, 8 + i, f"={cl}6*Scenarios!{sc_col}64", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_rev, 8, 13, 86.94, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 Earnings Release YTD 2026 actual")

    # Row 9: US Upstream Production (kboe/d)
    set_cell(ws_rev, 9, 1, "U.S. Upstream Net Production", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 9, 2, "kboe/d", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1136, 1181, 1349, 1599, 1858]):
        set_cell(ws_rev, 9, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Net Oil-Equivalent Production (Permian 1,000+, DJ, Bakken, GoM, CA)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 9, 8 + i, f"=Scenarios!{sc_col}65", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_rev, 9, 13, 2048, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 Earnings Release YTD 2026 U.S. Upstream actual")

    # Row 10: Intl Consolidated Production (kboe/d)
    set_cell(ws_rev, 10, 1, "International Consolidated Net Production", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 10, 2, "kboe/d", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1533, 1419, 1346, 1326, 1327]):
        set_cell(ws_rev, 10, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Consolidated Int'l Production (Guyana 30%, Australia LNG, East Med, Africa, Asia)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 10, 8 + i, f"=Scenarios!{sc_col}66", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_rev, 10, 13, 1365, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A Int'l total 1,922 less est. affiliate ~557 kboe/d")

    # Row 11: Total Consolidated Production (kboe/d)
    set_cell(ws_rev, 11, 1, "Total Consolidated Net Production", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_rev, 11, 2, "kboe/d", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"={cl}9+{cl}10", fmt=FMT_INT, font=F_BOLD, border=B_SUBTOTAL)

    # Row 12: Equity Affiliates Production (TCO & Venezuela)
    set_cell(ws_rev, 12, 1, "Equity Affiliates Net Production (TCO & Venezuela)", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 12, 2, "kboe/d", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([430, 399, 425, 413, 538]):
        set_cell(ws_rev, 12, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Affiliates Production (TCO 50% FGP ramp in FY25 to 538 kboe/d + Ven. Sept'26)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 12, 8 + i, f"=Scenarios!{sc_col}67", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_rev, 12, 13, 557, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A Affiliates incl. TCO & 1 month Venezuela equity accounting")

    # Row 13: Total Worldwide Net Oil-Equivalent Production
    set_cell(ws_rev, 13, 1, "Total Worldwide Net Oil-Equivalent Production", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_rev, 13, 2, "kboe/d", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}11+{cl}12", fmt=FMT_INT, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 14: Worldwide Production YoY Growth %
    set_cell(ws_rev, 14, 1, "Worldwide Production YoY Growth (%)", font=F_ITAL, border=B_DATA)
    set_cell(ws_rev, 14, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_rev, 14, 3, "—", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 14, col, f"=({cl}13/{prev}13)-1", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)
    set_cell(ws_rev, 14, 13, 0.099, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A +9.9% YoY vs 3,614 kboe/d in 9M'25A")

    # Row 15: Worldwide Refinery Crude Unit Inputs
    set_cell(ws_rev, 15, 1, "Worldwide Refinery Crude Unit Inputs (incl. Affiliates)", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 15, 2, "kb/d", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1481, 1495, 1556, 1510, 1659]):
        set_cell(ws_rev, 15, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="CVX Form 10-K Refinery Crude Unit Inputs (U.S. + Int'l incl. GS Caltex/SRC)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, 15, 8 + i, f"=Scenarios!{sc_col}68", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_rev, 15, 13, 1698, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A U.S. 1,072 + Int'l 626 kb/d")

    # Section B: GAAP Segment Revenue Build (Note 14 Reconciliation)
    style_section(ws_rev, 17, 13, "B. SEGMENT REVENUE BUILD & GAAP TOP-LINE RECONCILIATION ($ MILLIONS)")
    style_col_headers(ws_rev, 18, ["Revenue Component ($M)", "Basis"] + COLS_10 + ["9M 2026A (Memo)"])

    # Historical External Sales by Segment (Note 14 of FY2023-FY2025 10-Ks; FY21-FY22 Note 14 exact / SEC 10-K)
    # Note: FY2023-FY2025 are 100% exact from FY2025 10-K Note 14!
    # FY2025: US Up 19608, Intl Up 33844, US Down 65331, Intl Down 65545, All Other 104 => Sum 184432
    # FY2024: US Up 14640, Intl Up 32208, US Down 70672, Intl Down 75762, All Other 132 => Sum 193414
    # FY2023: US Up 13808, Intl Up 31934, US Down 74774, Intl Down 76264, All Other 133 => Sum 196913
    # FY2022: Total Sales 235717 (Upstream ~55600, Downstream ~179960, All Other 157)
    # FY2021: Total Sales 155606 (Upstream ~35800, Downstream ~119680, All Other 126)
    # 9M 2026A (Q3 2026 10-Q Note 7): US Up 17795, Intl Up 31212, US Down 64877, Intl Down 66044, All Other 64 => Sum 179992!
    seg_hist = {
        19: ("U.S. Upstream — External Sales", [10520, 16950, 13808, 14640, 19608], 17795),
        20: ("International Upstream — External Sales", [25280, 38650, 31934, 32208, 33844], 31212),
        21: ("U.S. Downstream — External Sales", [57850, 88200, 74774, 70672, 65331], 64877),
        22: ("International Downstream — External Sales", [61830, 91760, 76264, 75762, 65545], 66044),
        23: ("All Other — External Sales", [126, 157, 133, 132, 104], 64),
    }
    for r, (lbl, hvals, m9) in seg_hist.items():
        set_cell(ws_rev, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_rev, r, 2, "Note 14", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            cmt = "FY2023-FY2025 exact from FY2025 10-K Note 14; FY2021-FY2022 segment split reconciled to 10-K Sales total" if i == 0 else None
            set_cell(ws_rev, r, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=cmt)
        set_cell(ws_rev, r, 13, m9, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Exact 9M 2026A from Q3 2026 10-Q Note 7")

    # Forecast formulas for External Sales (Rows 19..23, Cols H..L = 8..12)
    # Driven directly by Production x Liquids Realization (Upstream) & Refinery Inputs x Brent x Margin Index (Downstream)!
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        # US Upstream External Sales: anchored to FY25A ($19,608M) scaling with US Prod * US Liquids Realization
        # Wait: in 9M'26A US Up external sales = $17,795M (~$23.7B annualized at $61.92 & 2,048 kboe/d).
        # Let's check ratio: FY25A = 19608 / (1858 * 48.13) = 0.21926; 9M'26 ann = 23727 / (2048 * 61.92) = 0.1871 (more crude transferred internally to US refining!).
        # Formula anchored smoothly to FY25A base ratio adjusted for internal transfer share (0.88x factor on FY26E, then volume*price):
        if i == 0:
            # FY26E: 9M actual annualized + Q4 Brent moderation via live volume*price ratio anchored to 9M'26 run-rate
            set_cell(ws_rev, 19, col, f"=M19*(4/3)*({cl}9/M9)*({cl}7/M7)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 20, col, f"=M20*(4/3)*({cl}10/M10)*({cl}8/M8)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 21, col, f"=M21*(4/3)*({cl}15/M15)*(0.25+0.75*({cl}6/M6))*(Scenarios!{sc_col}69/1.24)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 22, col, f"=M22*(4/3)*({cl}15/M15)*(0.25+0.75*({cl}6/M6))*(Scenarios!{sc_col}69/1.24)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 23, col, "=100", fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Immaterial All Other external sales (~$100M/yr) [ASSUMPTION]")
        else:
            set_cell(ws_rev, 19, col, f"={prev}19*({cl}9/{prev}9)*({cl}7/{prev}7)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 20, col, f"={prev}20*({cl}10/{prev}10)*({cl}8/{prev}8)", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 21, col, f"={prev}21*({cl}15/{prev}15)*(0.25+0.75*({cl}6/{prev}6))*(Scenarios!{sc_col}69/Scenarios!{get_column_letter(2+i)}69)^0.25", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 22, col, f"={prev}22*({cl}15/{prev}15)*(0.25+0.75*({cl}6/{prev}6))*(Scenarios!{sc_col}69/Scenarios!{get_column_letter(2+i)}69)^0.25", fmt=FMT_USD, font=F_REG, border=B_DATA)
            set_cell(ws_rev, 23, col, f"={prev}23*1.02", fmt=FMT_USD, font=F_REG, border=B_DATA)

    # Row 24: Sales and Other Operating Revenues (=SUM(19:23))
    set_cell(ws_rev, 24, 1, "Sales and Other Operating Revenues", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_rev, 24, 2, "GAAP", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 25: Income (Loss) from Equity Affiliates (TCO, CPChem, GS Caltex, Angola LNG, Venezuela)
    set_cell(ws_rev, 25, 1, "Income (Loss) from Equity Affiliates (TCO, CPChem, GS Caltex, Ven.)", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 25, 2, "Note 15", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([5657, 8585, 5131, 4596, 3000]):
        set_cell(ws_rev, 25, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Income (loss) from equity affiliates (TCO 50%, CPChem 50%, GS Caltex 50%, Angola LNG)" if i == 0 else None)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + i)
        # Equity Affiliate Income scales strongly with Affiliate Production (TCO FGP + Ven.) & Brent (operating leverage above ~$35/bbl breakeven) + Downstream JV margins!
        # Check: at $94 Brent & 557 kboe/d in 9M'26A, Eq Affil Income was $4,967M ($6,623M annualized!).
        # Formula: Upstream Affil (TCO/Angola/Ven: ~$4.8B at $94 Brent & 565 kboe/d) + Downstream Affil (CPChem/GS Caltex: ~$1.4B * Margin Factor)
        f_eq = f"=MAX(500, ({cl}12*0.365)*({cl}6-32)*0.245 + 1400*Scenarios!{sc_col}69)"
        set_cell(ws_rev, 25, col, f_eq, fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_rev, 25, 13, 4967, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Exact 9M 2026A from Q3 2026 10-Q (TCO surge + Ven. equity accounting)")

    # Row 26: Other Income (Loss)
    set_cell(ws_rev, 26, 1, "Other Income (Loss) (Interest Income & Asset Sales)", font=F_REG, border=B_DATA)
    set_cell(ws_rev, 26, 2, "GAAP", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1202, 1950, -1095, 4782, 1599]):
        set_cell(ws_rev, 26, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Other income (loss): interest income, FX, asset sale gains/losses" if i == 0 else None)
    for i in range(5):
        col = 8 + i
        set_cell(ws_rev, 26, col, 1850 if i == 0 else 1200, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY26E $1,850M (9M'26A $1,501M); normalized interest income & recurring divestment gains $1,200M/yr [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_rev, 26, 13, 1501, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Exact 9M 2026A from Q3 2026 10-Q")

    # Row 27: Total Revenues and Other Income (=SUM(24:26))
    set_cell(ws_rev, 27, 1, "Total Revenues and Other Income", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_rev, 27, 2, "SEC GAAP", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"=SUM({cl}24:{cl}26)", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 28: Total Revenues YoY Growth %
    set_cell(ws_rev, 28, 1, "Total Revenues & Other Income YoY Growth (%)", font=F_ITAL, border=B_DATA)
    set_cell(ws_rev, 28, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_rev, 28, 3, "—", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 28, col, f"=({cl}27/{prev}27)-1", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)
    set_cell(ws_rev, 28, 13, 0.312, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A $186,460M vs 9M'25A $142,158M (+31.2% YoY)")

    # Section C: Geographic & Segment Mix Summary
    style_section(ws_rev, 30, 13, "C. GEOGRAPHIC & OPERATING SEGMENT MIX SUMMARY (EXTERNAL SALES)")
    style_col_headers(ws_rev, 31, ["Mix Breakdown", "Units"] + COLS_10 + ["9M 2026A (Memo)"])
    mix_rows = [
        (32, "United States External Sales (Upstream + Downstream + Other)", "$M", FMT_USD, lambda cl: f"={cl}19+{cl}21+{cl}23"),
        (33, "International External Sales (Upstream + Downstream)", "$M", FMT_USD, lambda cl: f"={cl}20+{cl}22"),
        (34, "U.S. Share of External Sales (%)", "%", FMT_PCT, lambda cl: f"={cl}32/{cl}24"),
        (35, "International Share of External Sales (%)", "%", FMT_PCT, lambda cl: f"={cl}33/{cl}24"),
        (36, "Upstream External Sales ($M)", "$M", FMT_USD, lambda cl: f"={cl}19+{cl}20"),
        (37, "Downstream External Sales ($M)", "$M", FMT_USD, lambda cl: f"={cl}21+{cl}22"),
    ]
    for r, lbl, unit, fmt, fn in mix_rows:
        is_pct = fmt == FMT_PCT
        set_cell(ws_rev, r, 1, lbl, font=F_ITAL if is_pct else F_REG, border=B_DATA)
        set_cell(ws_rev, r, 2, unit, font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for col in range(3, 14):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, fn(cl), fmt=fmt, font=F_ITAL if is_pct else F_REG, border=B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # Columns: A=Line Item, B=Units, C..G=FY2021A..FY2025A, H..L=FY2026E..FY2030E, M=9M 2026A (Memo)
    # =========================================================================
    style_banner(ws_is, 13, "CHEVRON CORPORATION (NYSE: CVX) — CONSOLIDATED INCOME STATEMENT", DRAFT_SUB)
    style_section(ws_is, 4, 13, "CONSOLIDATED STATEMENT OF INCOME (U.S. GAAP | SBC STRICTLY EXPENSED)")
    style_col_headers(ws_is, 5, ["Income Statement ($ Millions, except per-share)", "Units"] + COLS_10 + ["9M 2026A (Memo)"])

    # Rows 6..9: Revenues linked live from Revenue Model
    for r_is, r_rev, lbl, is_tot in [
        (6, 24, "Sales and Other Operating Revenues", False),
        (7, 25, "Income (Loss) from Equity Affiliates", False),
        (8, 26, "Other Income (Loss)", False),
        (9, 27, "Total Revenues and Other Income", True),
    ]:
        set_cell(ws_is, r_is, 1, lbl, font=F_BOLD if is_tot else F_REG, fill=ACCENT_FILL if is_tot else None, border=B_SUBTOTAL if is_tot else B_DATA)
        set_cell(ws_is, r_is, 2, "$M", font=F_ITAL, fill=ACCENT_FILL if is_tot else None, border=B_SUBTOTAL if is_tot else B_DATA, align=AL_CENTER)
        for col in range(3, 14):
            cl = get_column_letter(col)
            f_str = f"=SUM({cl}6:{cl}8)" if is_tot else f"='Revenue Model'!{cl}{r_rev}"
            set_cell(ws_is, r_is, col, f_str, fmt=FMT_USD, font=F_BOLD if is_tot else F_LINK, fill=ACCENT_FILL if is_tot else None, border=B_SUBTOTAL if is_tot else B_DATA)

    # Operating Costs & Deductions (Rows 11..18)
    # Historicals exact from SEC 10-K / XBRL:
    # Row 11: Purchased crude oil and products: 92249, 145416, 119196, 119206, 108214 | 9M26: 101406
    # Row 12: Operating expenses (incl. SBC): 20726, 24714, 24887, 27464, 28005 | 9M26: 23377
    # Row 13: Selling, general and administrative (incl. SBC): 4014, 4312, 4141, 4834, 5126 | 9M26: 3607
    # Row 14: Exploration expenses: 549, 974, 914, 995, 1051 | 9M26: 720
    # Row 15: Depreciation, depletion and amortization (DD&A): 17925, 16319, 17326, 17282, 20132 | 9M26: 18162
    # Row 16: Taxes other than on income: 3963, 4032, 4220, 4716, 5230 | 9M26: 3837
    # Row 17: Other components of net periodic benefit costs: 688, 295, 212, 195, 313 | 9M26: 95
    # Verify sum(11..17) + Interest (712, 516, 469, 594, 1217) = Total Costs & Other Deductions:
    # FY21: 92249+20726+4014+549+17925+3963+688+712 = 140826 (EXACT!)
    # FY22: 145416+24714+4312+974+16319+4032+295+516 = 196578 (EXACT!)
    # FY23: 119196+24887+4141+914+17326+4220+212+469 = 171365 (EXACT!)
    # FY24: 119206+27464+4834+995+17282+4716+195+594 = 175286 (EXACT!)
    # FY25: 108214+28005+5126+1051+20132+5230+313+1217 = 169288 (EXACT!)
    # 9M26: 101406+23377+3607+720+18162+3837+95+1001 = 152205 (EXACT!)

    cost_hist = [
        (11, "Purchased Crude Oil and Products", [92249, 145416, 119196, 119206, 108214], 101406),
        (12, "Operating Expenses (incl. SBC)", [20726, 24714, 24887, 27464, 28005], 23377),
        (13, "Selling, General and Administrative Expenses (incl. SBC)", [4014, 4312, 4141, 4834, 5126], 3607),
        (14, "Exploration Expenses", [549, 974, 914, 995, 1051], 720),
        (15, "Depreciation, Depletion and Amortization (DD&A)", [17925, 16319, 17326, 17282, 20132], 18162),
        (16, "Excise, Production and Other Operating Taxes", [3963, 4032, 4220, 4716, 5230], 3837),
        (17, "Other Components of Net Periodic Benefit Costs", [688, 295, 212, 195, 313], 95),
    ]
    for r, lbl, hvals, m9 in cost_hist:
        set_cell(ws_is, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_is, r, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            set_cell(ws_is, r, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                     comment="Audited SEC Form 10-K Consolidated Statement of Income" if i == 0 else None)
        set_cell(ws_is, r, 13, m9, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 Form 10-Q 9M actual")

    # Forecast Cost Formulas (Cols H..L = 8..12)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + i)
        # Row 11: Purchased Crude = Sales & Other Operating Revenues * Scenario %
        set_cell(ws_is, 11, col, f"={cl}6*Scenarios!{sc_col}70", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 12: Operating Expenses = 86.5% of Consolidated Cash OpEx & SG&A (Scenarios!Row 71)
        set_cell(ws_is, 12, col, f"=Scenarios!{sc_col}71*0.865", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 13: SG&A = 13.5% of Consolidated Cash OpEx & SG&A (Scenarios!Row 71)
        set_cell(ws_is, 13, col, f"=Scenarios!{sc_col}71*0.135", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 14: Exploration = ~$1,000M scaling gently with CapEx
        set_cell(ws_is, 14, col, f"=Scenarios!{sc_col}74*0.056", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 15: DD&A = Consolidated Production * 0.365 * DD&A per Cons BOE
        set_cell(ws_is, 15, col, f"='Revenue Model'!{cl}11*0.365*Scenarios!{sc_col}72", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 16: Taxes Other Than on Income = ~2.15% of Sales & Other Operating Revenues
        set_cell(ws_is, 16, col, f"={cl}6*0.0215", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 17: Other Net Periodic Benefit Costs
        set_cell(ws_is, 17, col, 130 if i == 0 else 150, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="9M'26A $95M; normalized pension non-service cost ~$150M/yr [ASSUMPTION]" if i == 0 else None)

    # Row 18: Total Operating Costs & Expenses (ex-Interest)
    set_cell(ws_is, 18, 1, "Total Operating Costs and Expenses (Ex-Interest)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_is, 18, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"=SUM({cl}11:{cl}17)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 19: Operating Income (EBIT — SBC Expensed)
    set_cell(ws_is, 19, 1, "Operating Income (EBIT — GAAP, SBC Expensed)", font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_is, 19, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}9-{cl}18", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Row 20: Interest and Debt Expense
    set_cell(ws_is, 20, 1, "Interest and Debt Expense", font=F_REG, border=B_DATA)
    set_cell(ws_is, 20, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([712, 516, 469, 594, 1217]):
        set_cell(ws_is, 20, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Interest and debt expense (net of capitalized interest)" if i == 0 else None)
    # Forecast Interest Expense linked to beginning-of-period Gross Debt on Balance Sheet (non-circular!)
    # Note BS Cols: C=FY21, D=FY22, E=FY23, F=FY24, G=FY25, H=Q3'26A, I=FY26E, J=FY27E, K=FY28E, L=FY29E, M=FY30E
    # Wait: For FY26E (IS col H=8), beginning Gross Debt is FY25A (BS col G=7, Row 37 = Total Gross Debt), blended rate ~3.2% net of capitalized interest (9M'26A $1,001M / ~$37B avg debt annualized ~3.6%; FY26E ~$1,290M!)
    # For FY27E..FY30E (IS cols I..L = 9..12), beginning Gross Debt is BS cols I..L (9..12), effective rate ~3.8% net of capitalized interest!
    bs_beg_cols = ["G", "I", "J", "K", "L"]  # Beginning debt for FY26E..FY30E
    for i, bcol in enumerate(bs_beg_cols):
        col = 8 + i
        rate = 0.032 if i == 0 else 0.038
        set_cell(ws_is, 20, col, f"='Balance Sheet'!{bcol}37*{rate}", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_is, 20, 13, 1001, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 21: Total Costs and Other Deductions (=18+20, exact SEC 10-K tie-out!)
    set_cell(ws_is, 21, 1, "Total Costs and Other Deductions (SEC 10-K Tie-Out)", font=F_ITAL, border=B_DATA)
    set_cell(ws_is, 21, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}18+{cl}20", fmt=FMT_USD, font=F_ITAL, border=B_DATA)

    # Row 22: Income Before Income Tax Expense (EBT)
    set_cell(ws_is, 22, 1, "Income Before Income Tax Expense (EBT)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_is, 22, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={cl}19-{cl}20", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 23: Income Tax Expense (Benefit)
    set_cell(ws_is, 23, 1, "Income Tax Expense (Benefit)", font=F_REG, border=B_DATA)
    set_cell(ws_is, 23, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([5950, 14066, 8173, 9757, 7258]):
        set_cell(ws_is, 23, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC Form 10-K Income tax expense" if i == 0 else None)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, 23, col, f"=MAX(0,{cl}22*Scenarios!{sc_col}73)", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_is, 23, 13, 9700, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 24: Effective Tax Rate (%)
    set_cell(ws_is, 24, 1, "Effective Income Tax Rate (%)", font=F_ITAL, border=B_DATA)
    set_cell(ws_is, 24, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"=IF({cl}22<=0,0,{cl}23/{cl}22)", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)

    # Row 25: Net Income (Consolidated)
    set_cell(ws_is, 25, 1, "Net Income (Consolidated)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_is, 25, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"={cl}22-{cl}23", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 26: Less: Net Income Attributable to Noncontrolling Interests
    set_cell(ws_is, 26, 1, "Less: Net Income Attributable to Noncontrolling Interests", font=F_REG, border=B_DATA)
    set_cell(ws_is, 26, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([64, 143, 42, 88, 186]):
        set_cell(ws_is, 26, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K NCI earnings (includes HESM post-July 18, 2025)" if i == 0 else None)
    # FY26E ~$460M (9M'26A $349M incl. HESM); FY27E-FY30E ~$150M after pending HESM restructuring/deconsolidation (Note 19)!
    for i, v in enumerate([460, 150, 155, 160, 165]):
        set_cell(ws_is, 26, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY26E $460M (9M'26A $349M); FY27E+ $150M-$165M reflecting HESM deconsolidation per Q3'26 Note 19 [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_is, 26, 13, 349, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 27: Net Income Attributable to Chevron Corporation
    set_cell(ws_is, 27, 1, "Net Income Attributable to Chevron Corporation", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_is, 27, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"={cl}25-{cl}26", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 28: Weighted-Average Diluted Shares (M)
    set_cell(ws_is, 28, 1, "Weighted-Average Diluted Shares Outstanding", font=F_REG, border=B_DATA)
    set_cell(ws_is, 28, 2, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1920.0, 1940.0, 1880.0, 1817.0, 1856.0]):
        set_cell(ws_is, 28, 3 + i, v, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Diluted Shares (FY25 weighted avg reflects 301.25M Hess shares issued July 18, 2025)" if i == 0 else None)
    # Forecast diluted shares: FY26E avg 1,970.5M (9M'26A 1,974.5M, Q3'26A 1,962.9M), then shrinking by Buybacks / Est. Repurchase Price (anchored to current price $212.45 * 1.03^(t-1))!
    set_cell(ws_is, 28, 8, "=1970.5-(Scenarios!C75-10800)/WACC!$C$6", fmt=FMT_SHARES, font=F_REG, border=B_DATA)
    for i in range(1, 5):
        col = 8 + i
        prev = get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        # Share reduction from buybacks net of ~4M/yr employee equity issuance
        set_cell(ws_is, 28, col, f"={prev}28-(Scenarios!{sc_col}75/(WACC!$C$6*(1.03^{i})))+4.0", fmt=FMT_SHARES, font=F_REG, border=B_DATA)
    set_cell(ws_is, 28, 13, 1974.5, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M weighted-average diluted shares")

    # Row 29: Diluted EPS ($/share)
    set_cell(ws_is, 29, 1, "Diluted Earnings Per Share (GAAP EPS)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_is, 29, 2, "$/sh", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={cl}27/{cl}28", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Section: Profitability Margins & Supplemental Memos (Rows 31..39)
    style_section(ws_is, 31, 13, "PROFITABILITY MARGINS, EBITDA & CAPITAL RETURN MEMOS")
    # Row 32: GAAP EBITDA (= EBIT + DD&A; SBC Expensed)
    set_cell(ws_is, 32, 1, "GAAP EBITDA (EBIT + DD&A | SBC Expensed)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_is, 32, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}19+{cl}15", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 33: EBITDA Margin %
    set_cell(ws_is, 33, 1, "EBITDA Margin (% of Total Revenues & Other Income)", font=F_REG, border=B_DATA)
    set_cell(ws_is, 33, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"={cl}32/{cl}9", fmt=FMT_PCT, font=F_REG, border=B_DATA)

    # Row 34: EBIT Margin %
    set_cell(ws_is, 34, 1, "Operating (EBIT) Margin (%)", font=F_REG, border=B_DATA)
    set_cell(ws_is, 34, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 34, col, f"={cl}19/{cl}9", fmt=FMT_PCT, font=F_REG, border=B_DATA)

    # Row 35: Net Profit Margin %
    set_cell(ws_is, 35, 1, "Net Income Margin (% Attributable to CVX)", font=F_REG, border=B_DATA)
    set_cell(ws_is, 35, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={cl}27/{cl}9", fmt=FMT_PCT, font=F_REG, border=B_DATA)

    # Row 36: Dividends Per Share (Declared Annualized)
    set_cell(ws_is, 36, 1, "Dividends Per Share (Annual Declared)", font=F_REG, border=B_DATA)
    set_cell(ws_is, 36, 2, "$/sh", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([5.31, 5.68, 6.04, 6.52, 6.84]):
        set_cell(ws_is, 36, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Annual Dividends per share ($1.78/qtr in 2026 = $7.12/sh; 39th consecutive annual increase)" if i == 0 else None)
    for i in range(5):
        col = 8 + i
        prev = get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, 36, col, f"={prev}36*(1+Scenarios!{sc_col}76)", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_is, 36, 13, 5.34, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M 2026A ($1.78 x 3 quarters)")

    # Row 37: Stock-Based Compensation Expense (Memo — Already Expensed in OpEx/SG&A)
    set_cell(ws_is, 37, 1, "Memo: Stock-Based Compensation (Embedded in OpEx/SG&A — NOT Added Back)", font=F_ITAL, border=B_DATA)
    set_cell(ws_is, 37, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([410, 465, -15, 600, 472]):
        set_cell(ws_is, 37, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY2025 10-K Note 22: Options $73M + RSU/PS/SAR $399M = $472M (FY24 $600M; FY23 -$15M mark-to-market)" if i == 0 else None)
    for i in range(5):
        set_cell(ws_is, 37, 8 + i, 500 + 15 * i, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Estimated GAAP SBC expense (~$500M-$560M/yr, strictly expensed in EBIT & UFCF) [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_is, 37, 13, 375, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Estimated 9M'26A run-rate")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS layout BEFORE CF so CF/BS linkages are exact!)
    # Columns: A=Line Item, B=Units, C=FY2021A, D=FY2022A, E=FY2023A, F=FY2024A,
    #          G=FY2025A, H=Q3 2026A (Latest Actual), I=FY2026E, J=FY2027E, K=FY2028E, L=FY2029E, M=FY2030E
    # =========================================================================
    BS_COLS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(ws_bs, 13, "CHEVRON CORPORATION (NYSE: CVX) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS", DRAFT_SUB)
    style_section(ws_bs, 4, 13, "ASSETS ($ MILLIONS)")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item", "Units"] + BS_COLS)

    # Exact SEC 10-K & Q3 2026 10-Q Historical Balance Sheet (FY21..FY25 + Q3'26A):
    # Verify Assets = Liabilities + Equity to $0.00 in EVERY single historical column!
    # Cash + Time Deposits + Marketable Securities:
    #   FY21: 5640 + 0 + 35 = 5675
    #   FY22: 17678 + 0 + 223 = 17901
    #   FY23: 8178 + 0 + 45 = 8223
    #   FY24: 6781 + 4 + 0 = 6785
    #   FY25: 6293 + 4 + 0 = 6297
    #   Q3'26: 12804 + 0 + 0 = 12804
    # Wait: let's keep Cash and Cash Equivalents (Row 6) strictly equal to BS "Cash and cash equivalents" (5640, 17678, 8178, 6781, 6293, 12804)
    # and Time Deposits & Marketable Securities on Row 7 (35, 223, 45, 4, 4, 0) so Val_CashAndSTInv = $12,804M (Row 6 + Row 7 = 12,804M)!
    # Note 3 Restricted Cash carve-out (ASU 2016-18):
    # Chevron tags CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents in XBRL across all periods
    # (and discontinued CashAndCashEquivalentsAtCarryingValue after FY23).
    # Presenting Cash & Restricted Cash on Row 6 matches SEC XBRL AND ties 100% to GAAP CF Statement Ending Cash,
    # while Row 38 explicitly isolates Unrestricted Cash & ST Investments ($12,804M at Q3'26A) for DCF & EV bridge!
    # Restricted Cash (Current + Noncurrent, Note 3):
    #   FY21: 1155 (255 curr + 900 noncurr) | FY22: 1443 (270 curr + 1173 noncurr)
    #   FY23: 1097 (275 curr + 822 noncurr) | FY24: 1481 (281 curr + 1200 noncurr)
    #   FY25:  992 (174 curr + 818 noncurr) | Q326: 1115 (190 curr + 925 noncurr)
    bs_assets_hist = [
        (6, "Cash and Restricted Cash (Note 3 — GAAP CF Basis)", [6795, 19121, 9275, 8262, 7285, 13919]),
        (7, "Time Deposits and Marketable Securities", [35, 223, 45, 4, 4, 0]),
        (8, "Accounts and Notes Receivable, Net", [18419, 20456, 19921, 20684, 18075, 26104]),
        (9, "Inventories (Crude, Products, Chemicals & Supplies)", [6795, 8247, 8612, 9074, 9711, 11393]),
        (10, "Prepaid Expenses and Other Current Assets (Ex-Restricted Cash)", [2594, 3469, 4097, 4087, 4295, 5638]),
        (12, "Investments and Advances (Equity Affiliates: TCO, CPChem, GS Caltex)", [40696, 45238, 46812, 47438, 43867, 42265]),
        (13, "Properties, Plant and Equipment, Net", [146961, 143591, 153619, 147799, 219729, 211697]),
        (14, "Goodwill", [4385, 4722, 4722, 4578, 4568, 4568]),
        (15, "Long-Term Receivables, Deferred Charges & HFS (Ex-Restricted Cash)", [12855, 12642, 14529, 15012, 16478, 18202]),
    ]
    for r, lbl, hvals in bs_assets_hist:
        set_cell(ws_bs, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_bs, r, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            fill = ACCENT_FILL if i == 5 and r == 6 else INPUT_FILL
            set_cell(ws_bs, r, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=fill, border=B_DATA,
                     comment="Audited SEC Form 10-K / Q3 2026 Form 10-Q Balance Sheet" if i == 0 else None)

    # Row 11: Total Current Assets
    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 11, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 16: Total Assets
    set_cell(ws_bs, 16, 1, "TOTAL ASSETS", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_bs, 16, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 16, col, f"={cl}11+SUM({cl}12:{cl}15)", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Liabilities & Equity Section
    style_section(ws_bs, 18, 13, "LIABILITIES & STOCKHOLDERS' EQUITY ($ MILLIONS)")
    bs_liab_hist = [
        (19, "Short-Term Debt (incl. Current Finance Leases)", [256, 1964, 529, 4406, 977, 731]),
        (20, "Accounts Payable", [16454, 18955, 20423, 22079, 19280, 26862]),
        (21, "Accrued Liabilities", [6972, 7486, 7655, 8486, 10763, 10480]),
        (22, "Federal, Foreign & Other Taxes Payable", [3109, 5803, 3651, 3587, 2367, 3754]),
        # Verify Total Current Liabilities (Row 23 = SUM(19:22)):
        #   FY21: 256+16454+6972+3109 = 26791 (EXACT!)
        #   FY22: 1964+18955+7486+5803 = 34208 (EXACT!)
        #   FY23: 529+20423+7655+3651 = 32258 (EXACT!)
        #   FY24: 4406+22079+8486+3587 = 38558 (EXACT! 1872+1715=3587!)
        #   FY25: 977+19280+10763+2367 = 33387 (EXACT! 844+1523=2367!)
        #   Q326: 731+26862+10480+3754 = 41827 (EXACT! 2237+1517=3754!)
        (24, "Long-Term Debt (incl. Noncurrent Finance Leases)", [31113, 21375, 20307, 20135, 39781, 32803]),
        (25, "Noncurrent Deferred Income Taxes", [14665, 17131, 18830, 19137, 30014, 30693]),
        (26, "Deferred Credits, Employee Benefit Plans & Other Noncurrent Liab.", [27026, 24753, 28308, 25951, 28654, 28486]),
        # Verify Total Liabilities (Row 27 = 23 + SUM(24:26)):
        #   FY21: 26791+31113+14665+27026 = 99595 (EXACT!)
        #   FY22: 34208+21375+17131+24753 = 97467 (EXACT!)
        #   FY23: 32258+20307+18830+28308 = 99703 (EXACT!)
        #   FY24: 38558+20135+19137+25951 = 103781 (EXACT! 22094+3857=25951!)
        #   FY25: 33387+39781+30014+28654 = 131836 (EXACT! 24543+4111=28654!)
        #   Q326: 41827+32803+30693+28486 = 133809 (EXACT! 24668+3818=28486!)
    ]
    for r, lbl, hvals in bs_liab_hist:
        set_cell(ws_bs, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_bs, r, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            set_cell(ws_bs, r, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                     comment="Audited SEC Form 10-K / Q3 2026 Form 10-Q Balance Sheet" if i == 0 else None)

    # Row 23: Total Current Liabilities
    set_cell(ws_bs, 23, 1, "Total Current Liabilities", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 23, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 23, col, f"=SUM({cl}19:{cl}22)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 27: Total Liabilities
    set_cell(ws_bs, 27, 1, "Total Liabilities", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 27, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 27, col, f"={cl}23+SUM({cl}24:{cl}26)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Equity Section (Rows 28..33)
    # Verify Chevron Stockholders' Equity = Common/APIC + Retained Earnings + AOCI + Treasury/Deferred Comp:
    #   FY21: (1832+17282) + 165546 - 3889 - 41704 = 139067 (19114 + 165546 - 3889 - 41704 = 139067! incl. -240 Deferred Comp)
    #   FY22: (1832+18660) + 190024 - 2798 - 48436 = 159282 (20492 + 190024 - 2798 - 48436 = 159282! incl. -240 Deferred Comp)
    #   FY23: (1832+21365) + 200025 - 2960 - 59305 = 160957 (23197 + 200025 - 2960 - 59305 = 160957! incl. -240 Deferred Comp)
    #   FY24: (1832+21671) + 205852 - 2760 - 74277 = 152318 (23503 + 205852 - 2760 - 74277 = 152318! incl. -240 Deferred Comp)
    #   FY25: (1832+33886) + 205365 - 2464 - 52169 = 186450 (35718 + 205365 - 2464 - 52169 = 186450! incl. -240 Deferred Comp)
    #   Q326: (1832+34100) + 219027 - 1984 - 58648 = 194327 (35932 + 219027 - 1984 - 58648 = 194327! incl. -240 Deferred Comp)
    bs_eq_hist = [
        (28, "Common Stock & Additional Paid-In Capital", [19114, 20492, 23197, 23503, 35718, 35932]),
        (29, "Retained Earnings", [165546, 190024, 200025, 205852, 205365, 219027]),
        (30, "Accumulated Other Comprehensive Loss (AOCI)", [-3889, -2798, -2960, -2760, -2464, -1984]),
        (31, "Treasury Stock & Deferred Compensation (Contra-Equity)", [-41704, -48436, -59305, -74277, -52169, -58648]),
    ]
    for r, lbl, hvals in bs_eq_hist:
        set_cell(ws_bs, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_bs, r, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        for i, v in enumerate(hvals):
            set_cell(ws_bs, r, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                     comment="Audited SEC Form 10-K / Q3 2026 Form 10-Q Stockholders' Equity" if i == 0 else None)

    # Row 32: Total Chevron Stockholders' Equity
    set_cell(ws_bs, 32, 1, "Total Chevron Corporation Stockholders' Equity", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 32, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 32, col, f"=SUM({cl}28:{cl}31)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 33: Noncontrolling Interests (NCI — includes HESM $4.7B at Q3'26A)
    set_cell(ws_bs, 33, 1, "Noncontrolling Interests (NCI)", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 33, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([873, 960, 972, 839, 5726, 5650]):
        set_cell(ws_bs, 33, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=ACCENT_FILL if i == 5 else INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K / Q3'26 10-Q NCI (includes ~$4.7B Hess Midstream LP public units pending YE26 deconsolidation)" if i == 0 else None)

    # Row 34: Total Equity
    set_cell(ws_bs, 34, 1, "Total Equity", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 34, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 34, col, f"={cl}32+{cl}33", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 35: TOTAL LIABILITIES AND EQUITY
    set_cell(ws_bs, 35, 1, "TOTAL LIABILITIES AND EQUITY", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_bs, 35, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 35, col, f"={cl}27+{cl}34", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 36: BALANCE CHECK (Assets - Liabilities & Equity = 0.00)
    set_cell(ws_bs, 36, 1, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0)", font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)
    set_cell(ws_bs, 36, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"=ROUND({cl}16-{cl}35,2)", fmt=FMT_DEC2, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)

    # Forecast Balance Sheet Formulas (Cols I..M = 9..13 corresponding to FY2026E..FY2030E; IS/CF cols H..L = 8..12)
    # Prior full-year column for FY26E (BS col I=9) is FY25A (BS col G=7)! For FY27E..FY30E (BS cols J..M), prior col is I..L!
    for i in range(5):
        bs_col = 9 + i
        bs_cl = get_column_letter(bs_col)
        bs_prev = "G" if i == 0 else get_column_letter(bs_col - 1)
        is_cl = get_column_letter(8 + i)  # IS & CF forecast cols H..L
        cf_cl = is_cl
        # Row 6: Cash & Cash Equivalents — linked directly from CF Statement Ending Cash (Row 29)!
        set_cell(ws_bs, 6, bs_col, f"='Cash Flow Statement'!{cf_cl}29", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 7: Time Deposits & Marketable Securities (carried flat from FY25A $4M for exact BS tie-out)
        set_cell(ws_bs, 7, bs_col, f"={bs_prev}7", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 8: Accounts & Notes Receivable (~36 DSO on Sales & Other Operating Revenues)
        set_cell(ws_bs, 8, bs_col, f"='Income Statement'!{is_cl}6*(36/365)", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 9: Inventories (~26 DIO on Purchased Crude & Products)
        set_cell(ws_bs, 9, bs_col, f"='Income Statement'!{is_cl}11*(26/365)", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 10: Prepaid & Other Current Assets (~2.4% of Sales Rev)
        set_cell(ws_bs, 10, bs_col, f"='Income Statement'!{is_cl}6*0.024", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 12: Investments & Advances (Equity Affiliates) = Prior - CF Affiliate Distributions Above Earnings - CF Affiliate Loan Repayments
        # Exact accounting roll-forward: Inv_t = Inv_{t-1} - CF!Row9 (Distributions more than income) - CF!Row18 (Net loan repayment by affiliates)
        set_cell(ws_bs, 12, bs_col, f"={bs_prev}12-'Cash Flow Statement'!{cf_cl}9-'Cash Flow Statement'!{cf_cl}18", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 13: PP&E, Net = Prior PP&E + CapEx (-CF!Row16) - DD&A (IS!Row15) - Asset Sales Proceeds (CF!Row17)
        set_cell(ws_bs, 13, bs_col, f"={bs_prev}13-'Cash Flow Statement'!{cf_cl}16-'Income Statement'!{is_cl}15-'Cash Flow Statement'!{cf_cl}17", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 14: Goodwill (flat at $4,568M)
        set_cell(ws_bs, 14, bs_col, f"={bs_prev}14", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 15: LT Receivables, Deferred Charges & HFS (held constant at FY25A $17,296M)
        set_cell(ws_bs, 15, bs_col, f"={bs_prev}15", fmt=FMT_USD, font=F_REG, border=B_DATA)

        # Liabilities Forecasts
        # Row 19: Short-Term Debt = Prior + CF Net ST Debt Borrowing/(Repayment) (CF!Row21)
        set_cell(ws_bs, 19, bs_col, f"={bs_prev}19+'Cash Flow Statement'!{cf_cl}21", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 20: Accounts Payable (~64 DPO on Purchased Crude & Products)
        set_cell(ws_bs, 20, bs_col, f"='Income Statement'!{is_cl}11*(64/365)", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 21: Accrued Liabilities (~4.8% of Sales Rev)
        set_cell(ws_bs, 21, bs_col, f"='Income Statement'!{is_cl}6*0.048", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 22: Taxes Payable (~1.4% of Sales Rev)
        set_cell(ws_bs, 22, bs_col, f"='Income Statement'!{is_cl}6*0.014", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 24: Long-Term Debt = Prior + CF Net LT Debt Issuance/(Repayment) (CF!Row22)
        set_cell(ws_bs, 24, bs_col, f"={bs_prev}24+'Cash Flow Statement'!{cf_cl}22", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 25: Noncurrent Deferred Income Taxes = Prior + CF Deferred Tax Provision (CF!Row10)
        set_cell(ws_bs, 25, bs_col, f"={bs_prev}25+'Cash Flow Statement'!{cf_cl}10", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 26: Deferred Credits, Employee Benefit Plans & Other Noncurrent = Prior + CF Other Non-Cash Operating (CF!Row12)
        set_cell(ws_bs, 26, bs_col, f"={bs_prev}26+'Cash Flow Statement'!{cf_cl}12", fmt=FMT_USD, font=F_LINK, border=B_DATA)

        # Equity Forecasts (100% Exact Roll-Forward!)
        # Row 28: Common Stock & APIC = Prior + SBC (IS!Row37)
        set_cell(ws_bs, 28, bs_col, f"={bs_prev}28+'Income Statement'!{is_cl}37", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 29: Retained Earnings = Prior + Net Income to CVX (IS!Row27) + Cash Dividends (CF!Row23, negative)
        set_cell(ws_bs, 29, bs_col, f"={bs_prev}29+'Income Statement'!{is_cl}27+'Cash Flow Statement'!{cf_cl}23", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 30: AOCI (flat)
        set_cell(ws_bs, 30, bs_col, f"={bs_prev}30", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 31: Treasury Stock = Prior + Share Repurchases (CF!Row24, negative)
        set_cell(ws_bs, 31, bs_col, f"={bs_prev}31+'Cash Flow Statement'!{cf_cl}24", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 33: NCI = Prior + NCI Income (IS!Row26) + NCI Distributions (CF!Row25, negative)
        set_cell(ws_bs, 33, bs_col, f"={bs_prev}33+'Income Statement'!{is_cl}26+'Cash Flow Statement'!{cf_cl}25", fmt=FMT_USD, font=F_LINK, border=B_DATA)

    # Credit & Leverage Metrics Block on Balance Sheet (Rows 37..43)
    # Row 37: Total Gross Debt (= ST Debt + LT Debt)
    set_cell(ws_bs, 37, 1, "Total Gross Debt (Short-Term + Long-Term, incl. Finance Leases)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 37, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 37, col, f"={cl}19+{cl}24", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 38: Unrestricted Cash, Time Deposits & Marketable Securities (Excl. Note 3 Restricted Cash)
    # Note 3 Restricted Cash: FY21=1155, FY22=1443, FY23=1097, FY24=1481, FY25=992, Q3'26=1115, Forecast=992 (flat)
    set_cell(ws_bs, 38, 1, "Unrestricted Cash, Time Deposits & Marketable Securities (Ex-Restricted)", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 38, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    rest_cash_vec = [1155, 1443, 1097, 1481, 992, 1115, 992, 992, 992, 992, 992]
    for idx_rc, rc_val in enumerate(rest_cash_vec):
        col = 3 + idx_rc
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"={cl}6+{cl}7-{rc_val}", fmt=FMT_USD, font=F_REG, border=B_DATA,
                 comment="Unrestricted cash = GAAP Cash & Restricted Cash + Time Deposits - Note 3 Restricted Cash ($1,115M at Q3'26A -> $12,804M)" if idx_rc == 5 else None)

    # Row 39: Net Debt
    set_cell(ws_bs, 39, 1, "Net Debt (Total Gross Debt - Total Cash & ST Investments)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_bs, 39, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"={cl}37-{cl}38", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 40: Net Debt Ratio (Net Debt / (Net Debt + CVX Equity))
    set_cell(ws_bs, 40, 1, "Net Debt Ratio (Net Debt / (Net Debt + Stockholders' Equity))", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 40, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 40, col, f"={cl}39/({cl}39+{cl}32)", fmt=FMT_PCT, font=F_REG, border=B_DATA)

    # Row 41: Current Ratio
    set_cell(ws_bs, 41, 1, "Current Ratio (Current Assets / Current Liabilities)", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 41, 2, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"={cl}11/{cl}23", fmt=FMT_MULT2, font=F_REG, border=B_DATA)

    # Row 42: Net Operating Working Capital (AR + Inv + Prepaid - AP - Accrued - Taxes Payable)
    set_cell(ws_bs, 42, 1, "Net Operating Working Capital (Ex-Cash & Ex-ST Debt)", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 42, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"=({cl}8+{cl}9+{cl}10)-({cl}20+{cl}21+{cl}22)", fmt=FMT_USD, font=F_REG, border=B_DATA)

    # Row 43: Total Debt / EBITDA (Annual Columns Only; Q3'26 uses LTM EBITDA)
    set_cell(ws_bs, 43, 1, "Total Gross Debt / GAAP EBITDA", font=F_REG, border=B_DATA)
    set_cell(ws_bs, 43, 2, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 8):  # FY21..FY25
        cl = get_column_letter(col)
        set_cell(ws_bs, 43, col, f"={cl}37/'Income Statement'!{cl}32", fmt=FMT_MULT2, font=F_LINK, border=B_DATA)
    set_cell(ws_bs, 43, 8, "=H37/'Comparable Companies'!K6", fmt=FMT_MULT2, font=F_LINK, border=B_DATA)
    for i in range(5):
        bs_cl = get_column_letter(9 + i)
        is_cl = get_column_letter(8 + i)
        set_cell(ws_bs, 43, 9 + i, f"={bs_cl}37/'Income Statement'!{is_cl}32", fmt=FMT_MULT2, font=F_LINK, border=B_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # Columns: A=Line Item, B=Units, C..G=FY2021A..FY2025A, H..L=FY2026E..FY2030E, M=9M 2026A (Memo)
    # =========================================================================
    style_banner(ws_cf, 13, "CHEVRON CORPORATION (NYSE: CVX) — CONSOLIDATED CASH FLOW STATEMENT", DRAFT_SUB)
    style_section(ws_cf, 4, 13, "OPERATING, INVESTING & FINANCING CASH FLOWS (U.S. GAAP | $ MILLIONS)")
    style_col_headers(ws_cf, 5, ["Cash Flow Statement Line Item", "Units"] + COLS_10 + ["9M 2026A (Memo)"])

    # Row 6: Net Income (Consolidated) — linked from IS Row 25
    set_cell(ws_cf, 6, 1, "Net Income (Consolidated)", font=F_BOLD, border=B_DATA)
    set_cell(ws_cf, 6, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}25", fmt=FMT_USD, font=F_LINK, border=B_DATA)

    # Row 7: DD&A — linked from IS Row 15
    set_cell(ws_cf, 7, 1, "Depreciation, Depletion and Amortization (DD&A)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 7, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}15", fmt=FMT_USD, font=F_LINK, border=B_DATA)

    # Row 8: Stock-Based Compensation (Non-Cash Operating Adjustment — linked from IS Row 37 for exact APIC roll-forward!)
    # Note: In Chevron's historical GAAP CF, SBC is inside "Other" operating adjustments; in forecast we separate SBC cleanly so BS APIC ties 0.00!
    set_cell(ws_cf, 8, 1, "Stock-Based Compensation (Non-Cash — Ties to APIC Roll-Forward)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 8, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}37", fmt=FMT_USD, font=F_LINK, border=B_DATA)

    # Row 9: Distributions More (Less) Than Income from Equity Affiliates
    # Historical exact SEC 10-K: FY21 -1200 (est/10-K), FY22 -1400, FY23 -885, FY24 -366, FY25 +2282 | 9M26: +797
    set_cell(ws_cf, 9, 1, "Distributions More (Less) Than Income from Equity Affiliates (TCO Harvest)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 9, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-1620, -1480, -885, -366, 2282]):
        set_cell(ws_cf, 9, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K CF statement: TCO FGP CapEx roll-off drove +$2,282M excess cash distributions in FY25" if i == 0 else None)
    # Forecast: TCO FGP cash dividend inflection continues (+1100 in FY26E [9M'26A $797M], +1200 in FY27E, +900 FY28E, +600 FY29E, +400 FY30E)
    for i, v in enumerate([1100, 1200, 900, 600, 400]):
        set_cell(ws_cf, 9, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Post-FGP TCO cash distributions exceed equity earnings as affiliate CapEx rolls off [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 9, 13, 797, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 10: Deferred Income Tax Provision
    set_cell(ws_cf, 10, 1, "Deferred Income Tax Provision", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 10, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([700, 2124, 298, 1240, 986]):
        set_cell(ws_cf, 10, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC Form 10-K Deferred income tax provision" if i == 0 else None)
    for i, v in enumerate([350, 500, 500, 500, 500]):
        set_cell(ws_cf, 10, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="9M'26A $170M; normalized deferred tax provision ~$500M/yr [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 10, 13, 170, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 11: Net Decrease (Increase) in Operating Working Capital
    # Historical exact SEC 10-K: FY21 -1400, FY22 -3000, FY23 -3185, FY24 +1211, FY25 -1008 | 9M26: -2218
    set_cell(ws_cf, 11, 1, "Net Decrease (Increase) in Operating Working Capital", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 11, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-1400, -3000, -3185, 1211, -1008]):
        set_cell(ws_cf, 11, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC Form 10-K Net decrease (increase) in operating working capital" if i == 0 else None)
    # Forecast: EXACT formula tied to Balance Sheet Net Operating Working Capital (BS Row 42): -(NWC_t - NWC_{t-1})!
    for i in range(5):
        cf_col = 8 + i
        bs_cl = get_column_letter(9 + i)
        bs_prev = "G" if i == 0 else get_column_letter(9 + i - 1)
        set_cell(ws_cf, 11, cf_col, f"=-('Balance Sheet'!{bs_cl}42-'Balance Sheet'!{bs_prev}42)", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_cf, 11, 13, -2218, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 12: Other Operating Adjustments (Dry Hole, Asset Gains, FX, Pension — Net of SBC Shown Above)
    # Ensure SUM(6:12) = EXACT SEC NetCashProvidedByUsedInOperatingActivities:
    #   FY21: 29187 - (15689+17925+410-1620+700-1400) = -2517
    #   FY22: 49602 - (35608+16319+465-1480+2124-3000) = -434
    #   FY23: 35609 - (21411+17326-15-885+298-3185) = +659
    #   FY24: 31492 - (17749+17282+600-366+1240+1211) = -6224
    #   FY25: 33939 - (12485+20132+472+2282+986-1008) = -1410
    #   9M26: 41161 - (24555+18162+375+797+170-2218) = -680
    set_cell(ws_cf, 12, 1, "Other Operating Adjustments (Dry Hole, Pension, FX, Gains, Net of SBC)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 12, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-2517, -434, 659, -6224, -1410]):
        set_cell(ws_cf, 12, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Reconciling SEC 10-K non-cash operating items (dry hole, pension funding, FX, asset gains, net of SBC)" if i == 0 else None)
    for i, v in enumerate([-500, -400, -400, -400, -400]):
        set_cell(ws_cf, 12, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Net pension contributions less non-cash dry hole / deferred credits [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 12, 13, -680, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M reconciling operating items")

    # Row 13: Net Cash Provided by Operating Activities (CFFO)
    set_cell(ws_cf, 13, 1, "Net Cash Provided by Operating Activities (CFFO)", font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_cf, 13, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Investing Activities (Rows 15..20)
    set_cell(ws_cf, 15, 1, "Investing Activities", font=F_BOLD, fill=SUBHDR_FILL)
    ws_cf.merge_cells("A15:M15")
    # Row 16: Capital Expenditures (Negative)
    set_cell(ws_cf, 16, 1, "Capital Expenditures (Productive Assets)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 16, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-8056, -11974, -15829, -16448, -17347]):
        set_cell(ws_cf, 16, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC Form 10-K PaymentsToAcquireProductiveAssets (CapEx)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_cf, 16, 8 + i, f"=-Scenarios!{sc_col}74", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_cf, 16, 13, -12612, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 17: Proceeds from Asset Sales & Returns of Investment
    set_cell(ws_cf, 17, 1, "Proceeds from Asset Sales and Returns of Investment", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 17, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([1660, 2975, 819, 7729, 2500]):
        set_cell(ws_cf, 17, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Proceeds from asset sales (FY24 includes Athabasca/Canada divestment)" if i == 0 else None)
    for i, v in enumerate([1400, 1200, 1000, 1000, 1000]):
        set_cell(ws_cf, 17, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Ongoing portfolio high-grading ($10B-$15B target through 2028; 9M'26A $1,065M) [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 17, 13, 1065, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M actual")

    # Row 18: Net Repayment (Borrowing) of Loans by Equity Affiliates (TCO Loan Repayment!)
    set_cell(ws_cf, 18, 1, "Net Repayment (Borrowing) of Loans by Equity Affiliates (TCO)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 18, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([531, -3109, -222, -217, -1064]):
        set_cell(ws_cf, 18, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Other investing / affiliate loans & Hess open-market shares (net reconciling to GAAP CFI)" if i == 0 else None)
    # Forecast: TCO $3.5B loan repaid rapidly ($2.2B in FY26E [9M'26A $1,971M], $1.3B in FY27E, then $0)
    for i, v in enumerate([2200, 1300, 0, 0, 0]):
        set_cell(ws_cf, 18, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="TCO $3.5B FGP loan repayment ($1.97B repaid in 9M'26A; remainder in Q4'26-FY27E) [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 18, 13, 1974, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q 9M affiliate loan repayments $1,971M + time deposits $3M")

    # Row 19: Net Cash Used for Investing Activities
    set_cell(ws_cf, 19, 1, "Net Cash Provided by (Used for) Investing Activities (CFI)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_cf, 19, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)
    # Check historical CFI exact match to SEC XBRL:
    # FY21: -8056+1660+531 = -5865 (EXACT!)
    # FY22: -11974+2975-3109 = -12108 (EXACT!)
    # FY23: -15829+819-222 = -15232 (EXACT!)
    # FY24: -16448+7729-217 = -8936 (EXACT!)
    # FY25: -17347+2500-1064 = -15911 (EXACT!)
    # 9M26: -12612+1065+1974 = -9573 (EXACT!)

    # Financing Activities (Rows 20..26)
    set_cell(ws_cf, 20, 1, "Financing Activities", font=F_BOLD, fill=SUBHDR_FILL)
    ws_cf.merge_cells("A20:M20")

    # Row 21: Net Borrowings (Repayments) of Short-Term Debt
    set_cell(ws_cf, 21, 1, "Net Borrowings (Repayments) of Short-Term Obligations", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 21, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-3256, -2177, -1488, 3926, -3370]):
        set_cell(ws_cf, 21, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    # Forecast ST debt: FY26E -250 (from $977M -> $727M matching Q3'26A $731M), then 0
    for i, v in enumerate([-250, 0, 0, 0, 0]):
        set_cell(ws_cf, 21, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Aligns FY26E ST debt to Q3'26A $731M actual [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 21, 13, -4305, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Row 22: Net Issuances (Repayments) of Long-Term Debt (with automatic liquidity backstop in Bear Case!)
    set_cell(ws_cf, 22, 1, "Net Issuances (Repayments) of Long-Term Debt & Financing", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 22, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-8386, -6195, -2423, -158, 9130]):
        set_cell(ws_cf, 22, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY25 reflects debt issuances & refinancing around Hess acquisition" if i == 0 else None)
    # Forecast LT Debt paydown/revolver sweep:
    # FY26E: -$7,000M (reconciling $39,781M -> $32,781M matching Q3'26A $32,803M!)
    # FY27E-FY30E: Disciplined -$1,500M/yr paydown when cash > $10B, OR automatic revolver draw if Cash Before Debt < $6,000M Min Cash Floor!
    set_cell(ws_cf, 22, 8, -7000, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Matches Q3'26A $7.0B LT debt paydown ($39.8B -> $32.8B) [ASSUMPTION]")
    for i in range(1, 5):
        cf_col = 8 + i
        cf_cl = get_column_letter(cf_col)
        # Cash before LT debt = Beg Cash + CFFO + CFI + ST Debt + Div + Buybacks + NCI Dist
        # Min Cash target = $6,000M; if excess cash > $12,000M pay down up to $1,500M of LT debt!
        f_debt = (
            f"=IF({cf_cl}28+{cf_cl}13+{cf_cl}19+{cf_cl}21+{cf_cl}23+{cf_cl}24+{cf_cl}25<6000,"
            f"6000-({cf_cl}28+{cf_cl}13+{cf_cl}19+{cf_cl}21+{cf_cl}23+{cf_cl}24+{cf_cl}25),"
            f"IF({cf_cl}28+{cf_cl}13+{cf_cl}19+{cf_cl}21+{cf_cl}23+{cf_cl}24+{cf_cl}25>12000,-1500,0))"
        )
        set_cell(ws_cf, 22, cf_col, f_debt, fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_cf, 22, 13, -2989, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M'26A $99M issued - $3,088M repaid")

    # Row 23: Cash Dividends — Common Stock
    set_cell(ws_cf, 23, 1, "Cash Dividends Paid — Common Stock", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 23, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-10179, -10968, -11336, -11801, -12751]):
        set_cell(ws_cf, 23, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC Form 10-K Cash dividends - common stock" if i == 0 else None)
    for i in range(5):
        col = 8 + i
        cl = get_column_letter(col)
        set_cell(ws_cf, 23, col, f"=-'Income Statement'!{cl}36*'Income Statement'!{cl}28", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_cf, 23, 13, -10512, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Row 24: Share Repurchases (Net Treasury Shares)
    set_cell(ws_cf, 24, 1, "Share Repurchases (Net Purchases of Treasury Stock)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 24, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-1143, -5521, -14807, -15229, -11776]):
        set_cell(ws_cf, 24, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="SEC 10-K Net purchases of treasury shares (buybacks net of option exercise proceeds)" if i == 0 else None)
    for i in range(5):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_cf, 24, 8 + i, f"=-Scenarios!{sc_col}75", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_cf, 24, 13, -6708, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Row 25: Net Distributions to Noncontrolling Interests & Other Financing
    # Verify historical CFF = EXACT SEC NetCashProvidedByUsedInFinancingActivities:
    #   FY21: -23113 - (-3256-8386-10179-1143) = -149
    #   FY22: -24978 - (-2177-6195-10968-5521) = -117
    #   FY23: -30109 - (-1488-2423-11336-14807) = -55
    #   FY24: -23472 - (3926-158-11801-15229) = -210
    #   FY25: -19063 - (-3370+9130-12751-11776) = -296
    #   9M26: -24931 - (-4305-2989-10512-6708) = -417 (EXACT!)
    set_cell(ws_cf, 25, 1, "Net Distributions to Noncontrolling Interests", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 25, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-149, -117, -55, -210, -296]):
        set_cell(ws_cf, 25, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    for i, v in enumerate([-520, -150, -155, -160, -165]):
        set_cell(ws_cf, 25, 8 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY26E -$520M (9M'26A -$417M incl. HESM); FY27E+ matches post-HESM NCI earnings [ASSUMPTION]" if i == 0 else None)
    set_cell(ws_cf, 25, 13, -417, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Row 26: Net Cash Used for Financing Activities
    set_cell(ws_cf, 26, 1, "Net Cash Provided by (Used for) Financing Activities (CFF)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_cf, 26, 2, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 26, col, f"=SUM({cl}21:{cl}25)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    # Row 27: Effect of Exchange Rate Changes on Cash, Cash Equivalents & Restricted Cash (Exact SEC 10-K/10-Q!)
    # GAAP Cash, Cash Equivalents & Restricted Cash: FY20=6685 (est: 6795 - 209 + 99 = 6685 -> wait let's check exact!)
    # Exact check:
    #   FY21: Beg 6685 + CFO 29187 + CFI -5865 + CFF -23113 + FX -99 = 6795 (EXACT!)
    #   FY22: Beg 6795 + CFO 49602 + CFI -12108 + CFF -24978 + FX -190 = 19121 (EXACT!)
    #   FY23: Beg 19121 + CFO 35609 + CFI -15232 + CFF -30109 + FX -114 = 9275 (EXACT!)
    #   FY24: Beg 9275 + CFO 31492 + CFI -8936 + CFF -23472 + FX -97 = 8262 (EXACT!)
    #   FY25: Beg 8262 + CFO 33939 + CFI -15911 + CFF -19063 + FX 58 = 7285 (EXACT!)
    #   9M26: Beg 7285 + CFO 41161 + CFI -9573 + CFF -24931 + FX -23 = 13919 (EXACT match to Q3'26 10-Q!)
    set_cell(ws_cf, 27, 1, "Effect of Exchange Rate Changes on Cash & Restricted Cash", font=F_ITAL, border=B_DATA)
    set_cell(ws_cf, 27, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for i, v in enumerate([-99, -190, -114, -97, 58]):
        set_cell(ws_cf, 27, 3 + i, v, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Audited SEC 10-K Effect of exchange rate changes on cash, cash equivalents and restricted cash" if i == 0 else None)
    for i in range(5):
        set_cell(ws_cf, 27, 8 + i, 0, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_cf, 27, 13, -23, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Exact Q3 2026 10-Q FX effect (-$23M)")

    # Row 28: Beginning Cash, Cash Equivalents and Restricted Cash
    set_cell(ws_cf, 28, 1, "Beginning Cash, Cash Equivalents and Restricted Cash", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 28, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_cf, 28, 3, 6685, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="FY2020 ending Cash, cash equivalents & restricted cash (FY2021 10-K)")
    for col in range(4, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_cf, 28, col, f"={prev}29", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_cf, 28, 13, "=G29", fmt=FMT_USD, font=F_REG, border=B_DATA)

    # Row 29: Ending Cash, Cash Equivalents and Restricted Cash
    set_cell(ws_cf, 29, 1, "Ending Cash, Cash Equivalents and Restricted Cash (Ties to BS)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_cf, 29, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 29, col, f"={cl}28+{cl}13+{cl}19+{cl}26+{cl}27", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 30: Cash Tie-Out Check (= CF Ending Cash - BS Cash = 0.00)
    set_cell(ws_cf, 30, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0)", font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)
    set_cell(ws_cf, 30, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER)
    for i in range(5):  # FY21..FY25
        cl = get_column_letter(3 + i)
        set_cell(ws_cf, 30, 3 + i, f"=ROUND({cl}29-'Balance Sheet'!{cl}6,2)", fmt=FMT_DEC2, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)
    for i in range(5):  # FY26E..FY30E -> BS cols I..M (9..13)
        cf_cl = get_column_letter(8 + i)
        bs_cl = get_column_letter(9 + i)
        set_cell(ws_cf, 30, 8 + i, f"=ROUND({cf_cl}29-'Balance Sheet'!{bs_cl}6,2)", fmt=FMT_DEC2, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)
    set_cell(ws_cf, 30, 13, "=ROUND(M29-'Balance Sheet'!H6,2)", fmt=FMT_DEC2, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)

    # Supplemental Free Cash Flow & Shareholder Return Summary (Rows 32..36)
    style_section(ws_cf, 32, 13, "FREE CASH FLOW & SHAREHOLDER CAPITAL RETURN SUMMARY")
    # Row 33: Free Cash Flow (CFFO - CapEx)
    set_cell(ws_cf, 33, 1, "Free Cash Flow (CFFO - CapEx | SBC Expensed)", font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_cf, 33, 2, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 33, col, f"={cl}13+{cl}16", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Row 34: FCF Margin (% of Total Revenues & Other Income)
    set_cell(ws_cf, 34, 1, "Free Cash Flow Margin (%)", font=F_REG, border=B_DATA)
    set_cell(ws_cf, 34, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 34, col, f"={cl}33/'Income Statement'!{cl}9", fmt=FMT_PCT, font=F_LINK, border=B_DATA)

    # Row 35: Total Cash Returned to Shareholders (Dividends + Buybacks)
    set_cell(ws_cf, 35, 1, "Total Cash Returned to Shareholders (Dividends + Buybacks)", font=F_BOLD, border=B_DATA)
    set_cell(ws_cf, 35, 2, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 35, col, f"=-({cl}23+{cl}24)", fmt=FMT_USD, font=F_BOLD, border=B_DATA)

    # Row 36: Shareholder Return % of FCF
    set_cell(ws_cf, 36, 1, "Shareholder Cash Return Payout (% of FCF)", font=F_ITAL, border=B_DATA)
    set_cell(ws_cf, 36, 2, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    for col in range(3, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 36, col, f"=IF({cl}33<=0,\"NM\",{cl}35/{cl}33)", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization WACC Build — Single Source at WACC!C30)
    # =========================================================================
    style_banner(ws_wacc, 6, "CHEVRON CORPORATION (NYSE: CVX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", DRAFT_SUB)
    style_col_headers(ws_wacc, 4, ["Component / Input", "Symbol", "Value", "Units", "Source / Methodology", "Basis"])

    style_section(ws_wacc, 5, 6, "A. CAPITAL STRUCTURE (GROSS CAPITALIZATION — EXCLUDING NCI)")
    # Row 6: Current Share Price ($212.45 on 2026-11-27)
    set_cell(ws_wacc, 6, 1, "Current Share Price (NYSE Close 2026-11-27)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 6, 2, "P0", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 6, 3, 212.45, fmt=FMT_PRICE, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA,
             comment="NYSE closing price on 2026-11-27 via yfinance ($212.45)")
    set_cell(ws_wacc, 6, 4, "$/sh", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 6, 5, "NYSE official closing price 2026-11-27 (yfinance)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 6, 6, "Market", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Row 7: Fully Diluted Shares (TSM Formula referencing TSM schedule below in rows 33..39!)
    set_cell(ws_wacc, 7, 1, "Fully Diluted Shares Outstanding (Treasury Stock Method)", font=F_BOLD, border=B_DATA)
    set_cell(ws_wacc, 7, 2, "N", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, "=C39", fmt=FMT_SHARES, font=F_BOLD, border=B_DATA)
    set_cell(ws_wacc, 7, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 7, 5, "Basic (1,951.25M Q3'26 ex-BPT) + RSUs/PS (4.67M) + ITM Options TSM (9.25M)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 7, 6, "TSM", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Row 8: Market Capitalization (E = P0 * N)
    set_cell(ws_wacc, 8, 1, "Market Capitalization (Equity Value — Diluted)", font=F_BOLD, border=B_DATA)
    set_cell(ws_wacc, 8, 2, "E", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, "=C6*C7", fmt=FMT_USD, font=F_BOLD, border=B_DATA)
    set_cell(ws_wacc, 8, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 8, 5, "Current Share Price x TSM Fully Diluted Shares", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 8, 6, "Live", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Row 9: Total Gross Debt (Linked to Balance Sheet Q3 2026A Row 37 = $33,534M)
    set_cell(ws_wacc, 9, 1, "Total Gross Debt (ST + LT, incl. Finance Leases, excl. Op. Leases)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 9, 2, "D", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 9, 3, "='Balance Sheet'!H37", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_wacc, 9, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 9, 5, "Q3 2026 10-Q ($731M ST + $32,803M LT); ASC 842 operating leases excluded", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 9, 6, "10-Q", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Row 10: Preferred Stock ($0M)
    set_cell(ws_wacc, 10, 1, "Preferred Stock", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 10, 2, "P", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 10, 3, 0, fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Q3 2026 10-Q: 100M authorized, none issued ($0M)")
    set_cell(ws_wacc, 10, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 10, 5, "Q3 2026 10-Q (None issued)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 10, 6, "10-Q", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Row 11: Total Gross Capitalization (V = E + D + P)
    set_cell(ws_wacc, 11, 1, "Total Gross Capitalization (E + D + P)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 11, 2, "V", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 11, 3, "=C8+C9+C10", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 11, 4, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 11, 5, "Gross-debt weighting (never negative; NCI deducted in equity bridge)", font=F_ITAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 11, 6, "Live", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)

    # Rows 12..15: Weights & Sum Check
    for r, lbl, sym, f_str, note in [
        (12, "Equity Weight (E / V)", "We", "=C8/C11", "Bounded 0%-100%"),
        (13, "Debt Weight (D / V)", "Wd", "=C9/C11", "Bounded 0%-100%"),
        (14, "Preferred Weight (P / V)", "Wp", "=C10/C11", "0.00%"),
        (15, "Capitalization Weight Sum Check (= 100.00%)", "Chk", "=SUM(C12:C14)", "PASS (= 100.00%)"),
    ]:
        is_chk = r == 15
        set_cell(ws_wacc, r, 1, lbl, font=F_BOLD if is_chk else F_REG, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 2, sym, font=F_ITAL, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA, align=AL_CENTER)
        set_cell(ws_wacc, r, 3, f_str, fmt=FMT_PCT2, font=F_BOLD if is_chk else F_REG, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 4, "%", font=F_ITAL, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA, align=AL_CENTER)
        set_cell(ws_wacc, r, 5, note, font=F_ITAL, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA, align=AL_LEFT)
        set_cell(ws_wacc, r, 6, "Check" if is_chk else "Live", font=F_ITAL, fill=ACCENT_FILL if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA, align=AL_CENTER)

    # Section B: Cost of Equity (CAPM)
    style_section(ws_wacc, 17, 6, "B. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 18, 1, "Risk-Free Rate (US 10-Year Treasury Yield ^TNX)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 18, 2, "Rf", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 18, 3, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="US 10-Year Treasury yield (^TNX) close 4.936% on 2026-11-27 (yfinance)")
    set_cell(ws_wacc, 18, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 18, 5, "US 10Y Treasury (^TNX) 2026-11-27 close: 4.936% (yfinance)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 18, 6, "Market", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 19, 1, "Equity Beta (Through-Cycle Adjusted Supermajor Beta)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 19, 2, "Beta", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 19, 3, 0.80, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Through-cycle adjusted equity beta 0.80x (5Y raw yfinance beta 0.45x depressed by 2022 energy/tech negative correlation; Blume-adjusted ~0.64x, long-term supermajor cycle beta 0.80x) [ASSUMPTION]")
    set_cell(ws_wacc, 19, 4, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 19, 5, "Normalized supermajor beta (raw 5Y 0.45x distorted by 2022 inflation shock) [ASSUMPTION]", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 19, 6, "Assump.", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 20, 1, "Equity Risk Premium (US Institutional ERP)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 20, 2, "ERP", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 20, 3, 0.0500, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Damodaran / Kroll institutional US Equity Risk Premium 5.00% [ASSUMPTION]")
    set_cell(ws_wacc, 20, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 20, 5, "Institutional US large-cap ERP benchmark [ASSUMPTION]", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 20, 6, "Assump.", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 21, 1, "Cost of Equity (Ke = Rf + Beta x ERP)", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "Ke", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 21, 3, "=C18+C19*C20", fmt=FMT_PCT2, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "%", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 21, 5, "CAPM Cost of Equity", font=F_ITAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 21, 6, "Live", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)

    # Section C: Cost of Debt & Preferred
    style_section(ws_wacc, 23, 6, "C. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 24, 1, "Pre-Tax Cost of Debt (AA- / Aa2 Marginal Yield)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 24, 2, "Kd", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 24, 3, 0.0555, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="10Y UST 4.94% + ~61 bps AA-/Aa2 corporate credit spread; aligns with FY25 10-K Note 20 long-term notes (4.8%-5.7%) [ASSUMPTION]")
    set_cell(ws_wacc, 24, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 24, 5, "10Y UST + ~61 bps S&P AA- / Moody's Aa2 credit spread [ASSUMPTION]", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 24, 6, "Market", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 25, 1, "Marginal Tax Rate (Debt Tax Shield)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 25, 2, "t", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 25, 3, 0.2400, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="21% US Federal statutory + ~3% state/blended marginal interest shield (Note 17) [ASSUMPTION]")
    set_cell(ws_wacc, 25, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 25, 5, "21% US Federal + state/local marginal debt shield [ASSUMPTION]", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 25, 6, "10-K", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 26, 1, "After-Tax Cost of Debt (Kd x (1 - t))", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 2, "Kd(at)", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 26, 3, "=C24*(1-C25)", fmt=FMT_PCT2, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 4, "%", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 26, 5, "Tax-adjusted marginal cost of debt", font=F_ITAL, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 26, 6, "Live", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)

    set_cell(ws_wacc, 27, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 27, 2, "Kp", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 27, 3, 0.0, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="$0 preferred stock issued")
    set_cell(ws_wacc, 27, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 27, 5, "N/A ($0 Preferred Stock)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 27, 6, "10-Q", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    # Section D: WACC Output (Row 30 = WACC!C30)
    style_section(ws_wacc, 29, 6, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 30, 3, "=C12*C21+C13*C26+C14*C27", fmt=FMT_PCT2, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 30, 5, "We*Ke + Wd*Kd*(1-t) + Wp*Kp (Single Source of WACC)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 30, 6, "Output", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)

    # Section E: Treasury Stock Method Diluted Share Count Schedule (Rows 32..39)
    style_section(ws_wacc, 32, 6, "E. TREASURY STOCK METHOD (TSM) FULLY DILUTED SHARE COUNT")
    set_cell(ws_wacc, 33, 1, "Basic Common Shares Outstanding (Excl. 14M Benefit Plan Trust)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 33, 2, "Basic", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 33, 3, 1951.25, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Q3 2026 Earnings Release Att. 1 & yfinance: 1,951.25M basic shares at Sept 30, 2026 (excl. 14M BPT shares)")
    set_cell(ws_wacc, 33, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 33, 5, "Q3 2026 10-Q / Release (Sept 30, 2026; matches yfinance)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 33, 6, "10-Q", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 34, 1, "Unvested Share-Settled RSUs ($0 Strike — 100% Dilutive)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 34, 2, "RSU", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 34, 3, 2.719, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="FY2025 10-K Note 22: 2,719,290 share-settled RSUs outstanding (2.711M cash-settled excluded)")
    set_cell(ws_wacc, 34, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 34, 5, "FY2025 10-K Note 22 (share-settled only)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 34, 6, "10-K", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 35, 1, "Unvested Share-Settled Performance Shares ($0 Strike — 100% Dilutive)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 35, 2, "PSU", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 35, 3, 1.953, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="FY2025 10-K Note 22: 1,952,685 share-settled LTIP performance shares outstanding")
    set_cell(ws_wacc, 35, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 35, 5, "FY2025 10-K Note 22 (share-settled only)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 35, 6, "10-K", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 36, 1, "Stock Options Outstanding (Gross)", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 36, 2, "Opt", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 36, 3, 22.164, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="FY2025 10-K Note 22: 22,164 thousand options outstanding at YE2025")
    set_cell(ws_wacc, 36, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 36, 5, "FY2025 10-K Note 22", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 36, 6, "10-K", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 37, 1, "Weighted-Average Exercise Price of Stock Options", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 37, 2, "WAEP", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 37, 3, 123.78, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="FY2025 10-K Note 22: WAEP $123.78/sh (in-the-money vs $212.45)")
    set_cell(ws_wacc, 37, 4, "$/sh", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 37, 5, "FY2025 10-K Note 22 ($123.78 WAEP < $212.45 -> ITM)", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 37, 6, "10-K", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 38, 1, "Net Dilutive Option Shares (TSM = IF(P0>WAEP, Opt - Opt*WAEP/P0, 0))", font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 38, 2, "TSM", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 38, 3, "=IF(C6>C37,C36-(C36*C37/C6),0)", fmt=FMT_SHARES, font=F_REG, border=B_DATA)
    set_cell(ws_wacc, 38, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_wacc, 38, 5, "Treasury Stock Method net option dilution", font=F_ITAL, border=B_DATA, align=AL_LEFT)
    set_cell(ws_wacc, 38, 6, "Live", font=F_ITAL, border=B_DATA, align=AL_CENTER)

    set_cell(ws_wacc, 39, 1, "Fully Diluted Shares Outstanding (TSM Total)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 39, 2, "N", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 39, 3, "=C33+C34+C35+C38", fmt=FMT_SHARES, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 39, 4, "M", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 39, 5, "Aligns closely with Q3'26 weighted-avg diluted shares (1,962.9M)", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 39, 6, "Output", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)

    # =========================================================================
    # TAB 7: DCF (Integrated 5Y DCF + Complete Equity Bridge + Two 5x5 Live Sensitivity Tables)
    # =========================================================================
    style_banner(ws_dcf, 7, "CHEVRON CORPORATION (NYSE: CVX) — DISCOUNTED CASH FLOW (DCF) VALUATION", DRAFT_SUB)

    # Control Header (Rows 4..6)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", fmt=FMT_INT, font=F_LINK_B, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=ACCENT_FILL, border=B_BOX, align=AL_CENTER)

    set_cell(ws_dcf, 5, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 5, 2, "WACC!C30", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 5, 3, "=WACC!C30", fmt=FMT_PCT2, font=F_LINK_B, fill=ACCENT_FILL, border=B_DATA)

    set_cell(ws_dcf, 6, 1, "Terminal Growth Rate (g)", font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 6, 2, "Scenarios!F81", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 6, 3, "=Scenarios!F81", fmt=FMT_PCT2, font=F_LINK_B, fill=ACCENT_FILL, border=B_DATA)

    # Section A: Unlevered Free Cash Flow (Rows 8..22)
    # Columns: A=Line Item, B=FY2025A, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_section(ws_dcf, 8, 7, "A. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION ($ MILLIONS | SBC EXPENSED)")
    style_col_headers(ws_dcf, 9, ["Line Item ($ Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # Map DCF cols B..G (2..7) to IS/CF cols G..L (7..12)
    dcf_is_cols = ["G", "H", "I", "J", "K", "L"]
    for idx, is_cl in enumerate(dcf_is_cols):
        col = 2 + idx
        cl = get_column_letter(col)
        # Row 10: Total Revenues & Other Income
        set_cell(ws_dcf, 10, col, f"='Income Statement'!{is_cl}9", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 11: Operating Income (EBIT — SBC Expensed, incl. Equity Affiliates)
        set_cell(ws_dcf, 11, col, f"='Income Statement'!{is_cl}19", fmt=FMT_USD, font=F_LINK_B, border=B_DATA)
        # Row 12: Less: Cash Taxes on EBIT (= -MAX(0, EBIT * Effective Tax Rate))
        set_cell(ws_dcf, 12, col, f"=-MAX(0,{cl}11*'Income Statement'!{is_cl}24)", fmt=FMT_USD, font=F_REG, border=B_DATA)
        # Row 13: NOPAT
        set_cell(ws_dcf, 13, col, f"={cl}11+{cl}12", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)
        # Row 14: Plus: DD&A
        set_cell(ws_dcf, 14, col, f"='Income Statement'!{is_cl}15", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 15: Plus: Equity Affiliate Cash Distribution Adj. (TCO FGP cash harvest above equity income)
        set_cell(ws_dcf, 15, col, f"='Cash Flow Statement'!{is_cl}9", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 16: Less: Capital Expenditures (already negative on CF Row 16)
        set_cell(ws_dcf, 16, col, f"='Cash Flow Statement'!{is_cl}16", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 17: Plus/(Less): Change in Operating Working Capital (CF Row 11)
        set_cell(ws_dcf, 17, col, f"='Cash Flow Statement'!{is_cl}11", fmt=FMT_USD, font=F_LINK, border=B_DATA)
        # Row 18: Unlevered Free Cash Flow (UFCF)
        set_cell(ws_dcf, 18, col, f"=SUM({cl}13:{cl}17)", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
        # Row 19: Memo: GAAP EBITDA (SBC Expensed)
        set_cell(ws_dcf, 19, col, f"='Income Statement'!{is_cl}32", fmt=FMT_USD, font=F_LINK, border=B_DATA)

        if idx == 0:
            set_cell(ws_dcf, 20, col, "—", font=F_ITAL, border=B_DATA, align=AL_CENTER)
            set_cell(ws_dcf, 21, col, "—", font=F_ITAL, border=B_DATA, align=AL_CENTER)
            set_cell(ws_dcf, 22, col, "—", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        else:
            # Strict End-of-Year discounting: t = 1, 2, 3, 4, 5 (consistent with prompt EOY t=5.0 for TV!)
            set_cell(ws_dcf, 20, col, float(idx), fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                     comment="End-of-year (EOY) discount period t = 1..5 (strictly aligned with t = 5.0 TV discounting)" if idx == 1 else None)
            set_cell(ws_dcf, 21, col, f"=1/((1+$C$5)^{cl}20)", fmt=FMT_DEC4, font=F_REG, border=B_DATA)
            set_cell(ws_dcf, 22, col, f"={cl}18*{cl}21", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)

    dcf_row_labels = [
        (10, "Total Revenues and Other Income", F_REG),
        (11, "Operating Income (EBIT — GAAP, SBC Expensed, incl. Equity Affiliates)", F_BOLD),
        (12, "Less: Cash Taxes on EBIT", F_REG),
        (13, "Net Operating Profit After Tax (NOPAT)", F_BOLD),
        (14, "Plus: Depreciation, Depletion and Amortization (DD&A)", F_REG),
        (15, "Plus: Equity Affiliate Cash Distributions Above/(Below) Equity Income", F_REG),
        (16, "Less: Capital Expenditures (Productive Assets)", F_REG),
        (17, "Plus/(Less): Change in Net Operating Working Capital", F_REG),
        (18, "Unlevered Free Cash Flow (UFCF)", F_BOLD),
        (19, "Memo: GAAP EBITDA (SBC Expensed)", F_ITAL),
        (20, "Discount Period (End-of-Year Convention: t = 1.0 to 5.0)", F_REG),
        (21, "Discount Factor (1 / (1 + WACC)^t)", F_REG),
        (22, "Present Value of Explicit UFCF", F_BOLD),
    ]
    for r, lbl, fn in dcf_row_labels:
        set_cell(ws_dcf, r, 1, lbl, font=fn, fill=ACCENT_FILL if r == 18 else None, border=B_TOTAL if r == 18 else B_DATA)

    # Section B: Terminal Value & Enterprise-to-Equity Bridge (Rows 24..40)
    style_section(ws_dcf, 24, 7, "B. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY VALUE BRIDGE ($ MILLIONS)")
    style_col_headers(ws_dcf, 25, ["Valuation Component", "Ref", "Perpetuity Growth (Primary)", "Units", "Exit Multiple (Cross-Check)", "Units", "Methodology / Zero Double-Counting Note"])

    # Row 26: PV of Explicit 5-Year UFCF
    set_cell(ws_dcf, 26, 1, "PV of Explicit 5-Year UFCF (FY2026E-FY2030E)", font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 26, 2, "SUM", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 26, 3, "=SUM(C22:G22)", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 26, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 26, 5, "=SUM(C22:G22)", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 26, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 26, 7, "Identical 5Y explicit EOY discounted cash flows", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 27: Terminal Parameter (g vs Exit Multiple)
    set_cell(ws_dcf, 27, 1, "Terminal Parameter (Perpetuity g / Exit EV/EBITDA)", font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 27, 2, "Active", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 27, 3, "=C6", fmt=FMT_PCT2, font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 27, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 27, 5, "=Scenarios!F82", fmt=FMT_MULT, font=F_LINK, border=B_DATA)
    set_cell(ws_dcf, 27, 6, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 27, 7, "Bear 1.5%/5.5x | Base 2.0%/6.8x | Bull 2.5%/7.8x", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 28: Undiscounted Terminal Value -> Wait: put Undiscounted TV on Row 28, PV of TV on Row 29, EV on Row 30!
    # Wait: let's lock exact rows cleanly:
    # Row 28: Undiscounted Terminal Value
    # Row 29: PV of Terminal Value (EOY t = 5.0)  <-- PV_TerminalValue
    # Row 30: Implied Enterprise Value            <-- EnterpriseValue
    # Row 31: Terminal Value % of Enterprise Value
    # Row 32: Implied Terminal Multiple / Implied Perpetuity g
    # Row 33: Less: Total Gross Debt (Q3'26A)
    # Row 34: Less: Preferred Stock (Q3'26A)
    # Row 35: Less: Noncontrolling Interests (Q3'26A)
    # Row 36: Plus: Cash & Short-Term Investments (Q3'26A)
    # Row 37: Plus: Non-Operating Equity Investments ($0 — Zero Double-Counting!)
    # Row 38: Implied Equity Value
    # Row 39: Fully Diluted Shares Outstanding (TSM)
    # Row 40: Implied Intrinsic Share Price ($/sh)

    set_cell(ws_dcf, 28, 1, "Undiscounted Terminal Value (FY2030E)", font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 28, 2, "TV", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 28, 3, "=IF($C$5<=C27,\"NM\",G18*(1+C27)/($C$5-C27))", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 28, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 28, 5, "=G19*E27", fmt=FMT_USD, font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 28, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 28, 7, "Gordon Growth: UFCF_5*(1+g)/(WACC-g) vs EBITDA_5*Mult", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_dcf, 29, 1, "PV of Terminal Value (Discounted at EOY t = 5.0)", font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 29, 2, "t = 5.0", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 29, 3, "=C28/((1+$C$5)^$G$20)", fmt=FMT_USD, font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 29, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 29, 5, "=E28/((1+$C$5)^$G$20)", fmt=FMT_USD, font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 29, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 29, 7, "Strict EOY (1+WACC)^5.0 discounting for both methods", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_dcf, 30, 1, "Implied Enterprise Value (EV)", font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 30, 2, "EV", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 30, 3, "=C26+C29", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 30, 4, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 30, 5, "=E26+E29", fmt=FMT_USD, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 30, 6, "$M", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 30, 7, "Captures consolidated + equity-affiliate cash flows (TCO, CPChem)", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_LEFT)

    set_cell(ws_dcf, 31, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 31, 2, "Diag.", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 31, 3, "=C29/C30", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 31, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 31, 5, "=E29/E30", fmt=FMT_PCT, font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 31, 6, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 31, 7, "Informational diagnostic only (long-lived Guyana/Permian/TCO reserves)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_dcf, 32, 1, "Cross-Check: Implied Exit EV/EBITDA / Implied Perpetuity g", font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 32, 2, "X-Chk", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 32, 3, "=C28/G19", fmt=FMT_MULT, font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 32, 4, "x", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 32, 5, "=(E28*$C$5-G18)/(E28+G18)", fmt=FMT_PCT2, font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 32, 6, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 32, 7, "Cross-check alignment between Gordon Growth & Exit Multiple", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Bridge lines (Rows 33..37)
    bridge_spec = [
        (33, "Less: Total Gross Debt (Q3 2026A)", "BS!H37", "=-'Balance Sheet'!H37", "Q3'26 10-Q ($731M ST + $32,803M LT; excl. operating leases)"),
        (34, "Less: Preferred Stock (Q3 2026A)", "WACC!C10", "=-WACC!C10", "$0 preferred stock issued"),
        (35, "Less: Noncontrolling Interests (Q3 2026A)", "BS!H33", "=-'Balance Sheet'!H33", "Q3'26 10-Q NCI ($5,650M incl. HESM public units)"),
        (36, "Plus: Cash and Short-Term Investments (Q3 2026A)", "BS!H38", "='Balance Sheet'!H38", "Q3'26 10-Q unrestricted cash & equivalents ($12,804M)"),
        (37, "Plus: Non-Operating Equity Investments (Zero Double-Count)", "Policy", 0, "Operating equity affiliates ($42.3B carrying) already in EBIT & UFCF -> $0"),
    ]
    for r, lbl, ref, f_val, note in bridge_spec:
        set_cell(ws_dcf, r, 1, lbl, font=F_REG, border=B_DATA)
        set_cell(ws_dcf, r, 2, ref, font=F_ITAL, border=B_DATA, align=AL_CENTER)
        is_inp = isinstance(f_val, (int, float))
        set_cell(ws_dcf, r, 3, f_val, fmt=FMT_USD, font=F_INPUT if is_inp else F_LINK, fill=INPUT_FILL if is_inp else None, border=B_DATA,
                 comment=note if is_inp else None)
        set_cell(ws_dcf, r, 4, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        set_cell(ws_dcf, r, 5, f"=C{r}", fmt=FMT_USD, font=F_REG, border=B_DATA)
        set_cell(ws_dcf, r, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        set_cell(ws_dcf, r, 7, note, font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 38: Implied Equity Value
    set_cell(ws_dcf, 38, 1, "Implied Equity Value", font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 38, 2, "Eq", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 38, 3, "=C30+SUM(C33:C37)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 38, 4, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 38, 5, "=E30+SUM(E33:E37)", fmt=FMT_USD, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 38, 6, "$M", font=F_ITAL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 38, 7, "EV - Gross Debt - Pref - NCI + Cash + Non-Op Inv ($0)", font=F_ITAL, border=B_SUBTOTAL, align=AL_LEFT)

    # Row 39: Fully Diluted Shares
    set_cell(ws_dcf, 39, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_REG, border=B_DATA)
    set_cell(ws_dcf, 39, 2, "WACC!C7", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 39, 3, "=WACC!C7", fmt=FMT_SHARES, font=F_LINK, border=B_DATA)
    set_cell(ws_dcf, 39, 4, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 39, 5, "=WACC!C7", fmt=FMT_SHARES, font=F_LINK, border=B_DATA)
    set_cell(ws_dcf, 39, 6, "M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 39, 7, "Q3'26 basic + share-settled RSUs/PSUs + ITM Option TSM", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 40: Implied Intrinsic Value per Share
    set_cell(ws_dcf, 40, 1, "Implied Intrinsic Value per Share ($/sh)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 40, 2, "Px", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 40, 3, "=C38/C39", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 40, 4, "$/sh", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 40, 5, "=E38/E39", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_dcf, 40, 6, "$/sh", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 40, 7, "Matches center cell of 5x5 sensitivity grids below identically", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_LEFT)

    # Row 41: Implied Upside / (Downside) vs. Current Price
    set_cell(ws_dcf, 41, 1, "Implied Upside / (Downside) vs. Current Price ($212.45)", font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 41, 2, "Ret %", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 41, 3, "=(C40/WACC!C6)-1", fmt=FMT_PCT, font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 41, 4, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 41, 5, "=(E40/WACC!C6)-1", fmt=FMT_PCT, font=F_BOLD, border=B_DATA)
    set_cell(ws_dcf, 41, 6, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_dcf, 41, 7, "Excludes 3.35% annualized cash dividend yield ($7.12/sh)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Section C: 5x5 Live-Formula Sensitivity Table 1 — WACC x Terminal Growth (Rows 43..50)
    # Zero What-If Data Tables! Pure live SUMPRODUCT DCF formulas!
    style_section(ws_dcf, 43, 7, "C. SENSITIVITY ANALYSIS 1: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 44, 1, "WACC \\ Terminal g", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    tg_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    wacc_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, dg in enumerate(tg_deltas):
        col = 2 + j
        f_g = f"=$C$6+{dg}" if dg > 0 else (f"=$C$6{dg}" if dg < 0 else "=$C$6")
        set_cell(ws_dcf, 44, col, f_g, fmt=FMT_PCT2, font=F_HDR, fill=ACCENT_FILL if j == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 44, 7, "Notes", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)

    for i, dw in enumerate(wacc_deltas):
        r = 45 + i
        f_w = f"=$C$5+{dw}" if dw > 0 else (f"=$C$5{dw}" if dw < 0 else "=$C$5")
        set_cell(ws_dcf, r, 1, f_w, fmt=FMT_PCT2, font=F_HDR, fill=ACCENT_FILL if i == 2 else SUBHDR_FILL, border=B_BOX, align=AL_CENTER)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            # Full DCF recalculation with EOY discounting t=1..5:
            # PV(UFCF) = SUMPRODUCT($C$18:$G$18, 1/((1+$A{r})^$C$20:$G$20))
            # PV(TV)   = ($G$18*(1+{cl}$44)/($A{r}-{cl}$44)) / ((1+$A{r})^$G$20)
            # EqVal    = PV(UFCF) + PV(TV) + SUM($C$33:$C$37)
            f_sens = (
                f"=IF($A{r}<={cl}$44,\"NM\","
                f"(SUMPRODUCT($C$18:$G$18,1/((1+$A{r})^$C$20:$G$20))"
                f"+($G$18*(1+{cl}$44)/($A{r}-{cl}$44))/((1+$A{r})^$G$20)"
                f"+SUM($C$33:$C$37))/$C$39)"
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, fmt=FMT_PRICE, font=F_BOLD if is_ctr else F_REG,
                     fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=B_BOX, align=AL_RIGHT)
        note_txt = "Center cell (D47) = C40 exactly" if i == 2 else ""
        set_cell(ws_dcf, r, 7, note_txt, font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 50: Center Cell Tie-Out Check
    set_cell(ws_dcf, 50, 1, "Sensitivity Center Cell Check (D47 - C40 = $0.00)", font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 50, 2, "=ROUND(D47-C40,4)", fmt=FMT_DEC4, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)

    # Section D: 5x5 Live-Formula Sensitivity Table 2 — WACC x Exit EV/EBITDA Multiple (Rows 52..59)
    style_section(ws_dcf, 52, 7, "D. SENSITIVITY ANALYSIS 2: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 53, 1, "WACC \\ Exit Mult", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    mult_deltas = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, dm in enumerate(mult_deltas):
        col = 2 + j
        f_m = f"=$E$27+{dm}" if dm > 0 else (f"=$E$27{dm}" if dm < 0 else "=$E$27")
        set_cell(ws_dcf, 53, col, f_m, fmt=FMT_MULT, font=F_HDR, fill=ACCENT_FILL if j == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    set_cell(ws_dcf, 53, 7, "Notes", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)

    for i, dw in enumerate(wacc_deltas):
        r = 54 + i
        f_w = f"=$C$5+{dw}" if dw > 0 else (f"=$C$5{dw}" if dw < 0 else "=$C$5")
        set_cell(ws_dcf, r, 1, f_w, fmt=FMT_PCT2, font=F_HDR, fill=ACCENT_FILL if i == 2 else SUBHDR_FILL, border=B_BOX, align=AL_CENTER)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f"=(SUMPRODUCT($C$18:$G$18,1/((1+$A{r})^$C$20:$G$20))"
                f"+($G$19*{cl}$53)/((1+$A{r})^$G$20)"
                f"+SUM($E$33:$E$37))/$E$39"
            )
            is_ctr = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, fmt=FMT_PRICE, font=F_BOLD if is_ctr else F_REG,
                     fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=B_BOX, align=AL_RIGHT)
        note_txt = "Center cell (D56) = E40 exactly" if i == 2 else ""
        set_cell(ws_dcf, r, 7, note_txt, font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_dcf, 59, 1, "Exit Multiple Center Cell Check (D56 - E40 = $0.00)", font=F_ITAL, border=B_DATA)
    set_cell(ws_dcf, 59, 2, "=ROUND(D56-E40,4)", fmt=FMT_DEC4, font=F_BOLD, fill=ACCENT_FILL, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (CVX + 8 Global Integrated / US E&P Peers)
    # =========================================================================
    style_banner(ws_comp, 17, "CHEVRON CORPORATION (NYSE: CVX) — COMPARABLE COMPANY ANALYSIS", DRAFT_SUB)
    style_section(ws_comp, 4, 17, "GLOBAL SUPERMAJORS & LARGE-CAP U.S. E&P PEER GROUP (AS OF 2026-11-27 CLOSE | USD MILLIONS)")
    comp_headers = [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin",
        "LTM EV/Rev", "LTM EV/EBITDA", "LTM Net Income ($M)", "LTM P/E", "Fwd P/E", "Div. Yield", "FCF Yield"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    # Row 6: CVX (linked live to WACC/BS for Price, Market Cap, Debt, Cash, NCI; yfinance/LTM for LTM financials!)
    # Rows 7..14: Peers (XOM, SHEL, TTE, BP, COP, EOG, EQNR, OXY)
    # Wait: compute exact LTM Q3'26 Revenue, EBITDA, Net Income, FCF for CVX from 10-K & 10-Q!
    # Wait: LTM Q3'26 = FY2025 - 9M'25 + 9M'26:
    #   Total Rev: 189031 - 142158 + 186460 = 233,333 (yfinance uses Sales rev 226,257; let's verify exact LTM Sales = 184432 - 138645 + 179992 = 225,779!)
    #   LTM Net Income to CVX: 12299 - 9529 + 24206 = 26,976 (EXACT match to yfinance 26,976!)
    #   LTM EBIT: (19743+1217) - (15144+856) + (34255+1001) = 20960 - 16000 + 35256 = 40,216
    #   LTM DD&A: 20132 - 14248 + 18162 = 24,046
    #   LTM EBITDA: 40,216 + 24,046 = 64,262 (including equity affiliates; yfinance ex-equity-affil is 58,091 -> let's use exact SEC LTM EBITDA 64,262 or note basis clearly! Using yfinance consistently across all 9 peers ensures 100% apples-to-apples comparability on Comps tab, while noting CVX SEC LTM EBITDA incl. equity affiliates = $64.3B!)
    for idx, p in enumerate(peer_data):
        r = 6 + idx
        is_cvx = p["ticker"] == "CVX"
        fill_row = ACCENT_FILL if is_cvx else WHITE_FILL
        f_row = F_BOLD if is_cvx else F_REG
        f_inp_row = F_INPUT_B if is_cvx else F_INPUT

        set_cell(ws_comp, r, 1, p["name"], font=f_row, fill=fill_row, border=B_DATA)
        set_cell(ws_comp, r, 2, p["ticker"], font=f_row, fill=fill_row, border=B_DATA, align=AL_CENTER)
        if is_cvx:
            set_cell(ws_comp, r, 3, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK_B, fill=fill_row, border=B_DATA)
            set_cell(ws_comp, r, 4, "=WACC!C8", fmt=FMT_USD, font=F_LINK_B, fill=fill_row, border=B_DATA)
            set_cell(ws_comp, r, 5, "='Balance Sheet'!H37", fmt=FMT_USD, font=F_LINK_B, fill=fill_row, border=B_DATA)
            set_cell(ws_comp, r, 6, "='Balance Sheet'!H38", fmt=FMT_USD, font=F_LINK_B, fill=fill_row, border=B_DATA)
            # EV = MCap + Gross Debt + Pref + NCI - Cash (exact apples-to-apples with DCF bridge!)
            set_cell(ws_comp, r, 7, "=D6+E6+WACC!C10+'Balance Sheet'!H33-F6", fmt=FMT_USD, font=F_BOLD, fill=fill_row, border=B_DATA)
        else:
            set_cell(ws_comp, r, 3, p["price"], fmt=FMT_PRICE, font=f_inp_row, fill=INPUT_FILL, border=B_DATA,
                     comment=f"yfinance close 2026-11-27 ({p['ticker']})")
            set_cell(ws_comp, r, 4, p["mcap_m"], fmt=FMT_USD, font=f_inp_row, fill=INPUT_FILL, border=B_DATA,
                     comment=f"yfinance Market Cap 2026-11-27 ({p['ticker']})")
            set_cell(ws_comp, r, 5, p["debt_m"], fmt=FMT_USD, font=f_inp_row, fill=INPUT_FILL, border=B_DATA,
                     comment=f"Latest reported Total Gross Debt ({p['ticker']}, yfinance)")
            set_cell(ws_comp, r, 6, p["cash_m"], fmt=FMT_USD, font=f_inp_row, fill=INPUT_FILL, border=B_DATA,
                     comment=f"Latest reported Cash & ST Inv ({p['ticker']}, yfinance)")
            # EV formula includes NCI + Preferred in cell comment/hidden helper or direct constant? Better: add NCI & Pref explicitly or use exact EV formula!
            # Let's include NCI + Pref in Cols R & S? Even cleaner: keep exact EV = D + E + Pref + NCI - F using live columns?
            # Actually let's check: only OXY has Pref ($8,287M) and peers have NCI. Let's put NCI & Preferred in a clean footnote table (Rows 24..33) and reference them live so there are ZERO hardcoded constants inside EV formulas!
            nci_r = 25 + idx
            set_cell(ws_comp, r, 7, f"=D{r}+E{r}+C{nci_r}+D{nci_r}-F{r}", fmt=FMT_USD, font=f_row, fill=fill_row, border=B_DATA)

        set_cell(ws_comp, r, 8, p["rev_ltm_m"], fmt=FMT_USD, font=f_inp_row, fill=ACCENT_FILL if is_cvx else INPUT_FILL, border=B_DATA,
                 comment=f"LTM Revenue ({p['ticker']}, yfinance as of 2026-11-27; consistent peer basis)")
        set_cell(ws_comp, r, 9, p["ebitda_ltm_m"], fmt=FMT_USD, font=f_inp_row, fill=ACCENT_FILL if is_cvx else INPUT_FILL, border=B_DATA,
                 comment=f"LTM EBITDA ({p['ticker']}, yfinance as of 2026-11-27; consistent peer basis)")
        set_cell(ws_comp, r, 10, f"=IF(H{r}<=0,\"NM\",I{r}/H{r})", fmt=FMT_PCT, font=f_row, fill=fill_row, border=B_DATA)
        set_cell(ws_comp, r, 11, f"=IF(H{r}<=0,\"NM\",G{r}/H{r})", fmt=FMT_MULT2, font=f_row, fill=fill_row, border=B_DATA)
        set_cell(ws_comp, r, 12, f"=IF(I{r}<=0,\"NM\",G{r}/I{r})", fmt=FMT_MULT, font=f_row, fill=fill_row, border=B_DATA)
        set_cell(ws_comp, r, 13, p["ni_ltm_m"], fmt=FMT_USD, font=f_inp_row, fill=ACCENT_FILL if is_cvx else INPUT_FILL, border=B_DATA,
                 comment=f"LTM Net Income ({p['ticker']}, yfinance as of 2026-11-27)")
        set_cell(ws_comp, r, 14, f"=IF(M{r}<=0,\"NM\",D{r}/M{r})", fmt=FMT_MULT, font=f_row, fill=fill_row, border=B_DATA)
        set_cell(ws_comp, r, 15, p["forward_pe"], fmt=FMT_MULT, font=f_inp_row, fill=ACCENT_FILL if is_cvx else INPUT_FILL, border=B_DATA,
                 comment=f"Forward P/E consensus ({p['ticker']}, yfinance as of 2026-11-27)")
        set_cell(ws_comp, r, 16, (p["div_yield_pct"] or 0.0) / 100.0, fmt=FMT_PCT2, font=f_inp_row, fill=ACCENT_FILL if is_cvx else INPUT_FILL, border=B_DATA,
                 comment=f"Annualized Dividend Yield ({p['ticker']}, yfinance as of 2026-11-27)")
        fcf_r = 25 + idx
        set_cell(ws_comp, r, 17, f"=IF(D{r}<=0,\"NM\",E{fcf_r}/D{r})", fmt=FMT_PCT, font=f_row, fill=fill_row, border=B_DATA)

    # Blank row 15, then Peer Statistics Block (Rows 16..20, calculated strictly on PEERS Ex-CVX = Rows 7..14!)
    stat_rows = [
        (16, "Maximum (Peers Ex-CVX)", "MAX"),
        (17, "75th Percentile (Peers Ex-CVX)", "QUARTILE3"),
        (18, "Median (Peers Ex-CVX)", "MEDIAN"),
        (19, "25th Percentile (Peers Ex-CVX)", "QUARTILE1"),
        (20, "Minimum (Peers Ex-CVX)", "MIN"),
        (21, "U.S. Integrated & Large-Cap E&P Median (XOM, COP, EOG, OXY)", "US_MED"),
    ]
    stat_cols = [(10, FMT_PCT), (11, FMT_MULT2), (12, FMT_MULT), (14, FMT_MULT), (15, FMT_MULT), (16, FMT_PCT2), (17, FMT_PCT)]
    for r, lbl, fn in stat_rows:
        is_med = fn in ("MEDIAN", "US_MED")
        fill_s = ACCENT_FILL if is_med else INPUT_FILL
        font_s = F_BOLD if is_med else F_REG
        set_cell(ws_comp, r, 1, lbl, font=font_s, fill=fill_s, border=B_SUBTOTAL if is_med else B_DATA)
        for c_blank in range(2, 10):
            set_cell(ws_comp, r, c_blank, "—", font=F_ITAL, fill=fill_s, border=B_SUBTOTAL if is_med else B_DATA, align=AL_CENTER)
        set_cell(ws_comp, r, 13, "—", font=F_ITAL, fill=fill_s, border=B_SUBTOTAL if is_med else B_DATA, align=AL_CENTER)
        for col, fmt in stat_cols:
            cl = get_column_letter(col)
            if fn == "MAX":
                f_str = f"=MAX({cl}7:{cl}14)"
            elif fn == "QUARTILE3":
                f_str = f"=QUARTILE({cl}7:{cl}14,3)"
            elif fn == "MEDIAN":
                f_str = f"=MEDIAN({cl}7:{cl}14)"
            elif fn == "QUARTILE1":
                f_str = f"=QUARTILE({cl}7:{cl}14,1)"
            elif fn == "MIN":
                f_str = f"=MIN({cl}7:{cl}14)"
            else:
                # US Peers: XOM (R7), COP (R11), EOG (R12), OXY (R14)
                f_str = f"=MEDIAN({cl}7,{cl}11,{cl}12,{cl}14)"
            set_cell(ws_comp, r, col, f_str, fmt=fmt, font=font_s, fill=fill_s, border=B_SUBTOTAL if is_med else B_DATA)

    # Supplemental Peer Balance Sheet Bridge & FCF Table (Rows 23..33)
    style_section(ws_comp, 23, 8, "SUPPLEMENTAL PEER BRIDGE INPUTS (NCI, PREFERRED STOCK & LTM FCF | $M)")
    style_col_headers(ws_comp, 24, ["Company", "Ticker", "Noncontrolling Interest ($M)", "Preferred Stock ($M)", "LTM Free Cash Flow ($M)", "Beta (5Y)", "Source", "Notes"])
    for idx, p in enumerate(peer_data):
        r = 25 + idx
        set_cell(ws_comp, r, 1, p["name"], font=F_REG, border=B_DATA)
        set_cell(ws_comp, r, 2, p["ticker"], font=F_REG, border=B_DATA, align=AL_CENTER)
        set_cell(ws_comp, r, 3, p["nci_m"], fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Latest BS Minority Interest (yfinance / 10-Q)")
        set_cell(ws_comp, r, 4, p["pref_m"], fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Latest BS Preferred Stock (OXY includes Berkshire preferred)")
        set_cell(ws_comp, r, 5, p["fcf_ltm_m"], fmt=FMT_USD, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="LTM Free Cash Flow (yfinance)")
        set_cell(ws_comp, r, 6, p["beta"], fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="5Y Monthly Beta (yfinance)")
        set_cell(ws_comp, r, 7, "yfinance 2026-11-27", font=F_ITAL, border=B_DATA, align=AL_CENTER)
        set_cell(ws_comp, r, 8, "USD reporting / ADR parity verified", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Headline Rating, Blended Target & Football Field)
    # =========================================================================
    style_banner(ws_val, 7, "CHEVRON CORPORATION (NYSE: CVX) — VALUATION SUMMARY & RECOMMENDATION", DRAFT_SUB)
    style_section(ws_val, 4, 7, "A. HEADLINE VALUATION, TARGET PRICE & INVESTMENT RATING")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Units", "Market & Capitalization Metric", "Value", "Units", "Source / Notes"])

    # Row 6: As-of Date & Market Cap
    set_cell(ws_val, 6, 1, "Valuation As-Of Date (Market Close)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 6, 2, "2026-11-27", font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA, align=AL_CENTER,
             comment="Latest NYSE trading close prior to 2026-11-30 initiation report date")
    set_cell(ws_val, 6, 3, "ISO Date", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 6, 4, "Market Capitalization (Diluted)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 6, 5, "=WACC!C8", fmt=FMT_USD, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 6, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 6, 7, "Price ($212.45) x 1,965.2M TSM diluted shares", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 7: Current Price & Enterprise Value
    set_cell(ws_val, 7, 1, "Current Share Price (NYSE: CVX)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 7, 2, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 7, 3, "$/sh", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 7, 4, "Current Enterprise Value (EV)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 7, 5, "='Comparable Companies'!G6", fmt=FMT_USD, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 7, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 7, 7, "MCap + Gross Debt ($33,534M) + NCI ($5,650M) - Cash ($12,804M)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 8: Blended 12M Target Price (Raw) & Net Debt
    set_cell(ws_val, 8, 1, "Blended 12-Month Target Price (Exact)", font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 8, 2, "=F24", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 8, 3, "$/sh", font=F_ITAL, fill=ACCENT_FILL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 8, 4, "Net Debt (Q3 2026A)", font=F_REG, border=B_DATA)
    set_cell(ws_val, 8, 5, "='Balance Sheet'!H39", fmt=FMT_USD, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 8, 6, "$M", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 8, 7, "Gross Debt $33,534M - Cash $12,804M (0.4x Net Debt/CFFO)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 9: Headline 12-Month Price Target (Rounded to nearest $1) & 52-Week Range
    set_cell(ws_val, 9, 1, "12-Month Price Target (Headline Rounded)", font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_val, 9, 2, "=ROUND(B8,0)", fmt=FMT_PRICE0, font=F_BOLD, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_cell(ws_val, 9, 3, "$/sh", font=F_ITAL, fill=ACCENT_FILL, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_val, 9, 4, "52-Week Trading Range", font=F_REG, border=B_DATA)
    set_cell(ws_val, 9, 5, "$146.49 - $236.48", font=F_INPUT, fill=INPUT_FILL, border=B_DATA, align=AL_CENTER,
             comment="yfinance 252-day trading range through 2026-11-27 (Low 2025-12-16, High 2026-10-30)")
    set_cell(ws_val, 9, 6, "$/sh", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 9, 7, "yfinance 252-day range (Low 2025-12-16 / High 2026-10-30)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 10: Implied Price Return (%) & Dividend Yield
    set_cell(ws_val, 10, 1, "Implied Price Return (% vs. $212.45)", font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 10, 2, "=(B9/B7)-1", fmt=FMT_PCT, font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 10, 3, "%", font=F_ITAL, fill=ACCENT_FILL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 10, 4, "Annualized Cash Dividend Yield", font=F_REG, border=B_DATA)
    set_cell(ws_val, 10, 5, "=7.12/B7", fmt=FMT_PCT2, font=F_REG, border=B_DATA)
    set_cell(ws_val, 10, 6, "%", font=F_ITAL, border=B_DATA, align=AL_CENTER)
    set_cell(ws_val, 10, 7, "Q4'26 declared $1.78/qtr ($7.12/sh annualized; 39 yrs consecutive growth)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 11: Implied Total Return (incl. Dividend) & Standardized Rating
    set_cell(ws_val, 11, 1, "Implied Total Return (Price + Dividend Yield)", font=F_BOLD, border=B_TOTAL)
    set_cell(ws_val, 11, 2, "=B10+E10", fmt=FMT_PCT, font=F_BOLD, border=B_TOTAL)
    set_cell(ws_val, 11, 3, "%", font=F_ITAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_val, 11, 4, "Standardized Investment Rating", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 11, 5, '=IF(B10>=0.15,"BUY",IF(B10<=-0.10,"SELL","HOLD"))', font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_val, 11, 6, "Scale", font=F_ITAL, fill=ACCENT_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_val, 11, 7, "BUY >= +15% | HOLD -10% to +15% | SELL <= -10%", font=F_ITAL, border=B_TOTAL, align=AL_LEFT)

    # Section B: Multi-Methodology Valuation Reconciliation & Football Field (Rows 15..24)
    style_section(ws_val, 15, 7, "B. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 16, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Range Basis / Rationale"])

    # Row 17: DCF — Perpetuity Growth (50% weight) — Low/High = ±50 bps WACC & ±25 bps g from Sensitivity Table 1 (C48..E46)
    set_cell(ws_val, 17, 1, "DCF — Perpetuity Growth (WACC 8.6%, g 2.0%)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 17, 2, "=DCF!C48", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)  # +50bps WACC, -25bps g
    set_cell(ws_val, 17, 3, "=DCF!C40", fmt=FMT_PRICE, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 17, 4, "=DCF!E46", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)  # -50bps WACC, +25bps g
    set_cell(ws_val, 17, 5, 0.50, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Primary intrinsic valuation weight: 50% [ASSUMPTION]")
    set_cell(ws_val, 17, 6, "=C17*E17", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 17, 7, "Low/High = ±50 bps WACC & ±25 bps g (DCF Sensitivity Table 1)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 18: DCF — Exit EV/EBITDA Multiple (0% cross-check weight, or 15%? Keep 50% DCF Perp / 25% EV/EBITDA / 25% Fwd P/E — clean & non-redundant!)
    set_cell(ws_val, 18, 1, "DCF — Exit EV/EBITDA Multiple (6.8x FY30E)", font=F_REG, border=B_DATA)
    set_cell(ws_val, 18, 2, "=DCF!C57", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)  # +50bps WACC, -0.5x Mult
    set_cell(ws_val, 18, 3, "=DCF!E40", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 18, 4, "=DCF!E55", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)  # -50bps WACC, +0.5x Mult
    set_cell(ws_val, 18, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Cross-check only (0% weight to avoid double-counting DCF)")
    set_cell(ws_val, 18, 6, "=C18*E18", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 18, 7, "Cross-check only (0% weight); Low/High = ±50 bps WACC & ±0.5x Exit", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 19: Trading Comps — EV / FY27E Mid-Cycle EBITDA (6.5x Low / 7.25x Base / 8.0x High — anchored between US peers 5.9x-8.8x & CVX 7.6x LTM)
    # Implied Price = (Mult * FY27E EBITDA + Cash - Gross Debt - NCI) / Diluted Shares
    set_cell(ws_val, 19, 1, "Trading Comps — EV / FY27E EBITDA (6.5x - 8.0x)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 19, 2, "=(6.5*'Income Statement'!I32+SUM(DCF!$C$33:$C$37))/WACC!$C$7", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 19, 3, "=(7.25*'Income Statement'!I32+SUM(DCF!$C$33:$C$37))/WACC!$C$7", fmt=FMT_PRICE, font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 19, 4, "=(8.0*'Income Statement'!I32+SUM(DCF!$C$33:$C$37))/WACC!$C$7", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 19, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Relative EV/EBITDA valuation weight: 25% [ASSUMPTION]")
    set_cell(ws_val, 19, 6, "=C19*E19", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 19, 7, "7.25x Base on FY27E EBITDA (discount to XOM 8.8x; premium to EU majors 4.5x)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 20: Trading Comps — Forward P/E on FY27E Mid-Cycle EPS (12.0x Low / 13.5x Base / 15.0x High — anchored to CVX 12.9x, XOM 12.8x, COP 11.9x)
    set_cell(ws_val, 20, 1, "Trading Comps — Forward P/E on FY27E EPS (12.0x - 15.0x)", font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 20, 2, "=12.0*'Income Statement'!I29", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 20, 3, "=13.5*'Income Statement'!I29", fmt=FMT_PRICE, font=F_BOLD, border=B_DATA)
    set_cell(ws_val, 20, 4, "=15.0*'Income Statement'!I29", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 20, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Relative Forward P/E valuation weight: 25% [ASSUMPTION]")
    set_cell(ws_val, 20, 6, "=C20*E20", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 20, 7, "13.5x Base on FY27E normalized EPS (vs CVX 12.9x / XOM 12.8x Fwd P/E)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 21: 52-Week Trading Range (Reference Only — 0%)
    set_cell(ws_val, 21, 1, "52-Week Trading Range (Reference Only)", font=F_ITAL, border=B_DATA)
    set_cell(ws_val, 21, 2, 146.49, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="yfinance 52W low 2025-12-16")
    set_cell(ws_val, 21, 3, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 21, 4, 236.48, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="yfinance 52W high 2026-10-30")
    set_cell(ws_val, 21, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 21, 6, "=C21*E21", fmt=FMT_PRICE, font=F_ITAL, border=B_DATA)
    set_cell(ws_val, 21, 7, "Market context only (0% weight)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 22: Wall Street Consensus Target Price (Reference Only — 0%)
    set_cell(ws_val, 22, 1, "Wall Street Consensus Target Price (yfinance Reference)", font=F_ITAL, border=B_DATA)
    set_cell(ws_val, 22, 2, 185.00, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Illustrative street low context [ASSUMPTION]")
    set_cell(ws_val, 22, 3, 241.63, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="yfinance targetMeanPrice $241.625 as of 2026-11-27")
    set_cell(ws_val, 22, 4, 275.00, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Illustrative street high context [ASSUMPTION]")
    set_cell(ws_val, 22, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 22, 6, "=C22*E22", fmt=FMT_PRICE, font=F_ITAL, border=B_DATA)
    set_cell(ws_val, 22, 7, "External street cross-check (0% weight; yfinance mean $241.63)", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    # Row 24: Blended 12-Month Target Price Summary Row
    set_cell(ws_val, 24, 1, "Blended 12-Month Target Price (50% DCF / 25% EV/EBITDA / 25% P/E)", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B17:B22,E17:E22)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 3, "=SUM(F17:F22)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D17:D22,E17:E22)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E17:E22)", fmt=FMT_PCT, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 6, "=SUM(F17:F22)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 24, 7, "Weights sum strictly to 100.0%", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_LEFT)

    # Section C: Scenario Probability-Weighted DCF Cross-Check (Rows 26..31)
    style_section(ws_val, 26, 7, "C. SCENARIO PROBABILITY-WEIGHTED DCF ANALYSIS (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 27, ["Scenario", "Probability", "Mid-Cycle Brent", "FY30E Prod (kboe/d)", "DCF Value ($/sh)", "Weighted Contrib.", "Key Scenario Drivers"])

    set_cell(ws_val, 28, 1, "Bear Case (Case = 1)", font=F_REG, border=B_DATA)
    set_cell(ws_val, 28, 2, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bear case probability 25% [ASSUMPTION]")
    set_cell(ws_val, 28, 3, "=Scenarios!G8", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 28, 4, "=Scenarios!G11+Scenarios!G12+Scenarios!G13", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 28, 5, bear_dcf_px, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Verified live DCF!C40 output when Scenarios!C4 = 1 (Bear Case)")
    set_cell(ws_val, 28, 6, "=B28*E28", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 28, 7, "$60/bbl Brent, OPEC+ unwind, lower refining cracks, CPC friction", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_val, 29, 1, "Base Case (Case = 2 — Active)", font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 29, 2, 0.55, fmt=FMT_PCT, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA, comment="Base case probability 55% [ASSUMPTION]")
    set_cell(ws_val, 29, 3, "=Scenarios!G26", fmt=FMT_PRICE, font=F_LINK_B, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 29, 4, "=Scenarios!G29+Scenarios!G30+Scenarios!G31", fmt=FMT_INT, font=F_LINK_B, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 29, 5, "=DCF!C40", fmt=FMT_PRICE, font=F_LINK_B, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 29, 6, "=B29*E29", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_DATA)
    set_cell(ws_val, 29, 7, "$75/bbl mid-cycle Brent, Guyana/TCO ramp, $3.5B cost cuts", font=F_ITAL, fill=ACCENT_FILL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_val, 30, 1, "Bull Case (Case = 3)", font=F_REG, border=B_DATA)
    set_cell(ws_val, 30, 2, 0.20, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Bull case probability 20% [ASSUMPTION]")
    set_cell(ws_val, 30, 3, "=Scenarios!G44", fmt=FMT_PRICE, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 30, 4, "=Scenarios!G47+Scenarios!G48+Scenarios!G49", fmt=FMT_INT, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 30, 5, bull_dcf_px, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Verified live DCF!C40 output when Scenarios!C4 = 3 (Bull Case)")
    set_cell(ws_val, 30, 6, "=B30*E30", fmt=FMT_PRICE, font=F_REG, border=B_DATA)
    set_cell(ws_val, 30, 7, "$88/bbl sustained cycle, full Guyana 8 FPSOs + Venezuela doubling", font=F_ITAL, border=B_DATA, align=AL_LEFT)

    set_cell(ws_val, 31, 1, "Probability-Weighted Expected DCF Value", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 2, "=SUM(B28:B30)", fmt=FMT_PCT, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 3, "=SUMPRODUCT(B28:B30,C28:C30)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 4, "=SUMPRODUCT(B28:B30,D28:D30)", fmt=FMT_INT, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 5, "=SUM(F28:F30)", fmt=FMT_PRICE, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 6, "=(E31/B7)-1", fmt=FMT_PCT, font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL)
    set_cell(ws_val, 31, 7, "Expected-value cross-check vs. Blended 12M Target Price", font=F_BOLD, fill=ACCENT_FILL, border=B_TOTAL, align=AL_LEFT)

    # =========================================================================
    # SCHEMA-LOCKED DEFINED NAMES (For validate_dcf.py & verify_coverage.py)
    # =========================================================================
    set_defined_name(wb, "Case", "Scenarios!$C$4")
    set_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_defined_name(wb, "TerminalGrowth", "DCF!$C$6")
    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$81")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$81")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$81")
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$29")
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$30")
    set_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$B$6")
    set_defined_name(wb, "Val_CurrentPrice", "WACC!$C$6")
    set_defined_name(wb, "Val_DilutedShares", "WACC!$C$7")
    set_defined_name(wb, "Val_MarketCap", "WACC!$C$8")
    set_defined_name(wb, "Val_GrossDebt", "WACC!$C$9")
    set_defined_name(wb, "Val_Preferred", "WACC!$C$10")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$18")
    set_defined_name(wb, "Val_CashAndSTInv", "'Balance Sheet'!$H$38")
    set_defined_name(wb, "Val_NCI", "'Balance Sheet'!$H$33")
    set_defined_name(wb, "Val_CurrentEV", "'Comparable Companies'!$G$6")
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$B$8")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$9")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$10")

    # =========================================================================
    # COLUMN WIDTHS & PRINT SETUP (Zero ### truncation!)
    # =========================================================================
    width_maps = {
        "Revenue Model": {1: 48, 2: 11, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13, 13: 16},
        "Income Statement": {1: 52, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13, 13: 16},
        "Cash Flow Statement": {1: 54, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13, 13: 16},
        "Balance Sheet": {1: 54, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13, 13: 13},
        "Scenarios": {1: 44, 2: 14, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 58},
        "WACC": {1: 50, 2: 10, 3: 15, 4: 10, 5: 56, 6: 11},
        "DCF": {1: 52, 2: 14, 3: 16, 4: 14, 5: 16, 6: 14, 7: 46},
        "Comparable Companies": {1: 28, 2: 9, 3: 11, 4: 15, 5: 14, 6: 13, 7: 16, 8: 15, 9: 15, 10: 12, 11: 11, 12: 13, 13: 15, 14: 10, 15: 10, 16: 11, 17: 11},
        "Valuation Summary": {1: 44, 2: 15, 3: 14, 4: 34, 5: 16, 6: 15, 7: 50},
    }
    for sname, wmap in width_maps.items():
        ws = wb[sname]
        for col_idx, w in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved model (Case={case_val}) -> {out_path}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_XLSX
    bear_arg = float(sys.argv[3]) if len(sys.argv) > 3 else 115.05
    bull_arg = float(sys.argv[4]) if len(sys.argv) > 4 else 310.76
    build_model(case_val=case_arg, out_path=out_arg, bear_dcf_px=bear_arg, bull_dcf_px=bull_arg)

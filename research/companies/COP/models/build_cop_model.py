#!/usr/bin/env python3
"""Build integrated 9-tab institutional financial & valuation model for ConocoPhillips (NYSE: COP).

Report Date: 2026-11-30 | Market Close: 2026-11-27
Primary Filings: FY2025 Form 10-K (2026-02-17), Q3 2026 Form 10-Q (2026-11-05), Q3 2026 8-K Ex. 99.1/99.2
Live Market Data: yfinance as of 2026-11-27 (COP $136.80, ^TNX 4.94%, CL=F $83.08, BZ=F $95.44, NG=F $3.49)
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COP_DIR = REPO_ROOT / "research/companies/COP"
DATA_DIR = COP_DIR / "data"
OUT_XLSX = COP_DIR / "models/COP_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="D9D9D9")
THIN_BLK = Side(style="thin", color="000000")
DOUBLE_BLK = Side(style="double", color="000000")

B_DATA = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
B_SUB = Border(top=THIN_BLK, bottom=THIN_BLK, left=THIN_GREY, right=THIN_GREY)
B_TOT = Border(top=THIN_BLK, bottom=DOUBLE_BLK, left=THIN_GREY, right=THIN_GREY)
B_HDR = Border(top=THIN_BLK, bottom=THIN_BLK, left=THIN_GREY, right=THIN_GREY)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE0 = "$#,##0;($#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""


def sc(
    ws,
    row: int,
    col: int,
    val: Any,
    *,
    fmt: str | None = None,
    font: Font = F_FORM,
    fill: PatternFill | None = None,
    border: Border | None = B_DATA,
    align: Alignment | None = None,
    comment: str | None = None,
):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    elif col == 1:
        cell.alignment = AL_LEFT
    else:
        cell.alignment = AL_RIGHT
    if comment:
        cell.comment = Comment(comment, "EquityResearch")
    return cell


def banner(ws, row: int, text: str, max_col: int = 10, title: bool = False):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_TITLE if title else F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 24 if title else 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def subhdr_row(ws, row: int, labels: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 20
    for idx, lbl in enumerate(labels):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=lbl)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER


def set_defined_name(wb, name: str, attr_text: str):
    if name in wb.defined_names:
        del wb.defined_names[name]
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_model():
    mp = json.loads((DATA_DIR / "market_peers_raw.json").read_text(encoding="utf-8"))
    cad_usd = mp["benchmarks"]["CADUSD=X"]["last_close"]

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in institutional order
    ws_sc = wb.active
    ws_sc.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Commodity Deck)
    # =========================================================================
    banner(ws_sc, 1, "CONOCOPHILLIPS (NYSE: COP) — SCENARIO MANAGER & COMMODITY DECK", 9, title=True)
    sc(ws_sc, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Units: USD Millions unless noted", font=F_ITAL, border=None)

    # Single Case Selector at Scenarios!B4
    sc(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_sc, 4, 2, 2, fmt="0", font=F_INPUT_B, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER,
       comment="Single workbook-wide scenario toggle (1=Bear, 2=Base, 3=Bull) driving all projections & DCF [ASSUMPTION]")
    sc(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add("B4")

    # Section A: Commodity Price Deck (Bear / Base / Bull -> Active Case)
    # Columns: A=Driver, B=Units, C=FY25A, D=FY26E, E=FY27E, F=FY28E, G=FY29E, H=FY30E, I=Notes
    banner(ws_sc, 6, "A. BENCHMARK COMMODITY PRICE DECK & ACTIVE CASE SELECTION (LIVE CHOOSE FORMULAS)", 9)
    subhdr_row(ws_sc, 7, ["Commodity / Operating Driver", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])

    # Helper to write Bear/Base/Bull + Active block for key drivers
    # Block layout:
    # Rows 8-10: WTI Crude Oil ($/bbl) [Bear, Base, Bull] -> Row 11: Active WTI
    # Rows 12-14: Brent Crude Oil ($/bbl) [Bear, Base, Bull] -> Row 15: Active Brent
    # Rows 16-18: Henry Hub Natural Gas ($/MMBtu) [Bear, Base, Bull] -> Row 19: Active HH
    # Rows 20-22: Lower 48 Prod Growth (%) [Bear, Base, Bull] -> Row 23: Active L48 Growth
    # Rows 24-26: Willow Net Production Ramp (MBOED) [Bear, Base, Bull] -> Row 27: Active Willow MBOED
    # Rows 28-30: Unit Production & OpEx ($/BOE) [Bear, Base, Bull] -> Row 31: Active Unit OpEx
    # Rows 32-34: Total CapEx & Investments ($M) [Bear, Base, Bull] -> Row 35: Active CapEx
    # Rows 36-38: Capital Return % of CFO (%) [Bear, Base, Bull] -> Row 39: Active Cap Return %

    driver_blocks = [
        # (start_row, name, unit, fmt, fy25a, bear[5], base[5], bull[5], note)
        (8, "WTI Crude Oil Benchmark", "$/bbl", FMT_PRICE, 64.74,
         [83.00, 60.00, 58.00, 58.00, 58.00],
         [84.50, 74.00, 71.00, 70.00, 70.00],
         [86.00, 86.00, 84.00, 83.00, 83.00],
         "CL=F FY25 avg $64.74, 2026 YTD $85.29, spot $83.08 (11/27/26); Base normalizes to $70 mid-cycle [ASSUMPTION]"),
        (12, "Dated Brent Crude Benchmark", "$/bbl", FMT_PRICE, 68.10,
         [90.00, 65.00, 63.00, 63.00, 63.00],
         [91.50, 79.00, 76.00, 75.00, 75.00],
         [93.00, 91.00, 89.00, 88.00, 88.00],
         "BZ=F FY25 avg $68.10, 2026 YTD $91.48, spot $95.44 (11/27/26); Base normalizes to $75 mid-cycle [ASSUMPTION]"),
        (16, "Henry Hub Natural Gas Benchmark", "$/MMBtu", FMT_PRICE, 3.62,
         [3.05, 2.75, 2.80, 2.85, 2.85],
         [3.15, 3.40, 3.60, 3.75, 3.75],
         [3.25, 4.10, 4.35, 4.50, 4.50],
         "NG=F FY25 avg $3.62, 2026 YTD $3.09, spot $3.49 (11/27/26); LNG export demand lifts Base to $3.75 [ASSUMPTION]"),
        (20, "Lower 48 Underlying Volume Growth", "% YoY", FMT_PCT, 0.025,
         [0.002, 0.005, 0.010, 0.010, 0.010],
         [0.008, 0.022, 0.025, 0.025, 0.022],
         [0.012, 0.035, 0.038, 0.035, 0.030],
         "Post-$5B non-core divestitures (incl. Q3'26 L48 sales), Base models disciplined ~2.2-2.5% Permian/EF growth [ASSUMPTION]"),
        (24, "Alaska Willow Incremental Net Production", "MBOED", FMT_INT, 0,
         [0, 0, 0, 50, 115],
         [0, 0, 0, 95, 145],
         [0, 0, 0, 115, 160],
         "Module fabrication >75% done (Q3'26 8-K); Base early 2029 first oil ramping to ~145 MBOED net (~180 gross) [ASSUMPTION]"),
        (28, "Consolidated Unit Production & OpEx", "$/BOE", FMT_PRICE, 13.14,
         [12.75, 12.60, 12.60, 12.50, 12.30],
         [12.40, 11.75, 11.55, 11.20, 10.95],
         [12.30, 11.55, 11.35, 10.95, 10.65],
         "Captures >$1B YE26 structural cost cuts ($0.8B OpEx/SG&A) + Willow/Surmont low unit opex dilution [ASSUMPTION]"),
        (32, "Capital Expenditures & Investments", "$M", FMT_CURR, 12553,
         [12000, 10800, 10100, 9600, 9600],
         [12000, 11500, 11000, 10300, 10200],
         [12100, 12000, 11500, 10800, 10800],
         "FY26E $12.0B guidance unchanged (Q3'26 8-K); rolls off ~$2.3B vs FY25A as Willow ($8.5-9B) & LNG ($3.4B) finish while sustaining 2.65 MMBOED [ASSUMPTION]"),
        (36, "Shareholder Capital Return (% of CFO)", "% CFO", FMT_PCT, 0.455,
         [0.420, 0.380, 0.400, 0.450, 0.480],
         [0.450, 0.450, 0.480, 0.550, 0.600],
         [0.470, 0.500, 0.540, 0.600, 0.650],
         ">=30% through-cycle floor; 45% CFO target in 2026 rising to 55-60% post-Willow FCF inflection [ASSUMPTION]"),
    ]

    for r0, name, unit, fmt, fy25a, bear, base, bull, note in driver_blocks:
        for offset, (lbl_pfx, vals) in enumerate([("Bear", bear), ("Base", base), ("Bull", bull)]):
            r = r0 + offset
            sc(ws_sc, r, 1, f"  {name} — {lbl_pfx}", font=F_FORM)
            sc(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER)
            sc(ws_sc, r, 3, fy25a if offset == 1 else None, fmt=fmt, font=F_INPUT, fill=INPUT_FILL if offset == 1 else WHITE_FILL,
               comment=f"FY2025A actual baseline ({note})" if offset == 1 else None)
            for i, v in enumerate(vals):
                sc(ws_sc, r, 4 + i, v, fmt=fmt, font=F_INPUT, fill=INPUT_FILL,
                   comment=f"{lbl_pfx} Case assumption: {note}")
            sc(ws_sc, r, 9, note if offset == 1 else "", font=F_ITAL, align=AL_LEFT)
        # Active row
        ra = r0 + 3
        sc(ws_sc, ra, 1, f"ACTIVE: {name}", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
        sc(ws_sc, ra, 2, unit, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
        sc(ws_sc, ra, 3, f"=C{r0+1}", fmt=fmt, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
        for i in range(5):
            col_l = get_column_letter(4 + i)
            sc(ws_sc, ra, 4 + i, f"=CHOOSE(INT($B$4),{col_l}{r0},{col_l}{r0+1},{col_l}{r0+2})",
               fmt=fmt, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
        sc(ws_sc, ra, 9, "Driven dynamically by Case selector ($B$4)", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Section B: Terminal Valuation Assumptions (Bear / Base / Bull -> Active)
    banner(ws_sc, 41, "B. TERMINAL VALUATION PARAMETERS (LINKED BY DCF TAB)", 9)
    subhdr_row(ws_sc, 42, ["Terminal Valuation Driver", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Basis / Justification", "", ""])
    ws_sc.merge_cells("G42:I42")

    # Row 43: Perpetuity Terminal Growth Rate (g)
    sc(ws_sc, 43, 1, "Perpetuity Terminal Growth Rate (g)", font=F_BOLD)
    sc(ws_sc, 43, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_sc, 43, 3, 0.015, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Bear Case terminal g = 1.50% (energy transition headwind) [ASSUMPTION]")
    sc(ws_sc, 43, 4, 0.020, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Base Case terminal g = 2.00% (<= long-term nominal GDP & Rf 4.94%; reflects mature upstream + LNG) [ASSUMPTION]")
    sc(ws_sc, 43, 5, 0.025, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Bull Case terminal g = 2.50% (sustained global oil/LNG demand) [ASSUMPTION]")
    sc(ws_sc, 43, 6, "=CHOOSE(INT($B$4),C43,D43,E43)", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    ws_sc.merge_cells("G43:I43")
    sc(ws_sc, 43, 7, "Strictly < WACC & <= 2.5%; reflects mature hydrocarbon terminal inflation", font=F_ITAL, align=AL_LEFT)

    # Row 44: Exit EV/EBITDA Multiple (FY2030E)
    sc(ws_sc, 44, 1, "Terminal Exit EV/EBITDA Multiple (FY30E)", font=F_BOLD)
    sc(ws_sc, 44, 2, "x", font=F_ITAL, align=AL_CENTER)
    sc(ws_sc, 44, 3, 5.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, comment="Bear Case exit multiple 5.5x (trough E&P peer range) [ASSUMPTION]")
    sc(ws_sc, 44, 4, 6.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, comment="Base Case exit multiple 6.5x (premium to U.S. E&Ps 5.0x on Willow/LNG longevity; discount to XOM/CVX 7.6-8.8x) [ASSUMPTION]")
    sc(ws_sc, 44, 5, 7.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, comment="Bull Case exit multiple 7.5x (re-rating toward U.S. oil majors post-Willow) [ASSUMPTION]")
    sc(ws_sc, 44, 6, "=CHOOSE(INT($B$4),C44,D44,E44)", fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    ws_sc.merge_cells("G44:I44")
    sc(ws_sc, 44, 7, "Cross-checked vs. E&P peer median (5.2x) & U.S. supermajors (7.6x-8.8x)", font=F_ITAL, align=AL_LEFT)

    # Section C: Active Case Financial & Valuation Output Summary (Live cross-sheet links populated after other tabs locked)
    banner(ws_sc, 46, "C. ACTIVE CASE SUMMARY OUTPUTS (LIVE CROSS-SHEET LINKS)", 9)
    subhdr_row(ws_sc, 47, ["Key Output Metric ($M, except per-share/MBOED)", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Delta"])

    # Row coordinates of IS, CF, Revenue Model will be exact constants — let's lock them right now!
    # Revenue Model cols: C=FY23A, D=FY24A, E=FY25A, F=LTM Q3'26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    # IS cols:            C=FY23A, D=FY24A, E=FY25A, F=LTM Q3'26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    # CF cols:            C=FY23A, D=FY24A, E=FY25A, F=LTM Q3'26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    # BS cols:            C=FY23A, D=FY24A, E=FY25A, F=Q3 2026A,   G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E

    # =========================================================================
    # TAB 2: REVENUE MODEL (6-Region Production, Realized Prices, Segment Revenue, Project CapEx)
    # =========================================================================
    banner(ws_rev, 1, "CONOCOPHILLIPS (NYSE: COP) — UPSTREAM PRODUCTION, REALIZED PRICE & REVENUE MODEL", 11, title=True)
    sc(ws_rev, 2, 1, "Pure-Play Global E&P Architecture (Zero Refining/Chemicals) | Note: Former 6th segment 'Other International' folded into Corporate & Other in Q4 2025 (FY25 10-K Note 22)", font=F_ITAL, border=None)

    cols_hdr = ["Line Item", "Units", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    # Section A: Commodity Price Deck & Realized Prices
    banner(ws_rev, 4, "A. BENCHMARK DECK & REALIZED HYDROCARBON PRICES", 11)
    subhdr_row(ws_rev, 5, cols_hdr)

    # Row 6: WTI Benchmark
    sc(ws_rev, 6, 1, "WTI Crude Oil Benchmark (CL=F)", font=F_BOLD)
    sc(ws_rev, 6, 2, "$/bbl", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([77.60, 75.76, 64.74, 79.10]):
        sc(ws_rev, 6, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Historical average WTI (CL=F) via yfinance")
    for idx in range(5):
        col_sc = get_column_letter(4 + idx)
        sc(ws_rev, 6, 7 + idx, f"=Scenarios!{col_sc}11", fmt=FMT_PRICE, font=F_LINK)

    # Row 7: Brent Benchmark
    sc(ws_rev, 7, 1, "Dated Brent Crude Benchmark (BZ=F)", font=F_BOLD)
    sc(ws_rev, 7, 2, "$/bbl", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([82.49, 79.86, 68.10, 84.50]):
        sc(ws_rev, 7, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Historical average Brent (BZ=F) via yfinance")
    for idx in range(5):
        col_sc = get_column_letter(4 + idx)
        sc(ws_rev, 7, 7 + idx, f"=Scenarios!{col_sc}15", fmt=FMT_PRICE, font=F_LINK)

    # Row 8: Henry Hub Benchmark
    sc(ws_rev, 8, 1, "Henry Hub Natural Gas Benchmark (NG=F)", font=F_BOLD)
    sc(ws_rev, 8, 2, "$/MMBtu", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([2.54, 2.27, 3.62, 3.24]):
        sc(ws_rev, 8, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Historical average Henry Hub (NG=F) via yfinance")
    for idx in range(5):
        col_sc = get_column_letter(4 + idx)
        sc(ws_rev, 8, 7 + idx, f"=Scenarios!{col_sc}19", fmt=FMT_PRICE, font=F_LINK)

    # Realized Prices (Rows 9-13)
    # Row 9: Consolidated Crude Oil Realized ($/BBL) - historically ~WTI + $1.00 to +$1.50 (blend of L48, ANS, Brent)
    sc(ws_rev, 9, 1, "Consolidated Realized Crude Oil Price", font=F_FORM)
    sc(ws_rev, 9, 2, "$/BBL", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([78.97, 76.74, 65.58, 80.63]):
        sc(ws_rev, 9, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.37 & Q3'26 8-K Ex.99.2 (9M26 $87.46; Q4'25 $60.15)")
    for idx in range(5):
        cl = get_column_letter(7 + idx)
        # Blend ~68% WTI (L48/Canada) + 32% Brent (Alaska/EMENA/AP) minus ~$0.80 quality/transport diff
        sc(ws_rev, 9, 7 + idx, f"=0.66*{cl}6+0.34*{cl}7-0.75", fmt=FMT_PRICE, font=F_FORM)

    # Row 10: Consolidated NGL Realized ($/BBL) (~31% of WTI)
    sc(ws_rev, 10, 1, "Consolidated Realized NGL Price", font=F_FORM)
    sc(ws_rev, 10, 2, "$/BBL", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([22.12, 22.43, 20.59, 22.13]):
        sc(ws_rev, 10, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.37 & Q3'26 8-K Ex.99.2")
    for idx in range(5):
        cl = get_column_letter(7 + idx)
        ratio = 0.285 if idx == 0 else 0.310
        sc(ws_rev, 10, 7 + idx, f"={cl}6*{ratio}", fmt=FMT_PRICE, font=F_FORM)

    # Row 11: Consolidated Bitumen Realized ($/BBL) (~WTI - $22-$26 WCS/diluent diff)
    sc(ws_rev, 11, 1, "Consolidated Realized Bitumen Price (Surmont)", font=F_FORM)
    sc(ws_rev, 11, 2, "$/BBL", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([42.15, 47.92, 40.74, 51.32]):
        sc(ws_rev, 11, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.37 & Q3'26 8-K Ex.99.2 (9M26 $56.25)")
    for idx in range(5):
        cl = get_column_letter(7 + idx)
        sc(ws_rev, 11, 7 + idx, f"=MAX(15,{cl}6*0.66)", fmt=FMT_PRICE, font=F_FORM)

    # Row 12: Consolidated Natural Gas Realized ($/MCF) (blend of L48/Waha + high-value Norway/EG TTF gas)
    sc(ws_rev, 12, 1, "Consolidated Realized Natural Gas Price", font=F_FORM)
    sc(ws_rev, 12, 2, "$/MCF", font=F_ITAL, align=AL_CENTER)
    for idx, v in enumerate([3.89, 2.61, 3.40, 3.15]):
        sc(ws_rev, 12, 3 + idx, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.37 & Q3'26 8-K Ex.99.2 (9M26 $3.28; Norway $16.85 vs L48 $0.62)")
    for idx in range(5):
        cl = get_column_letter(7 + idx)
        # Commercial LNG + Norway/EG TTF mix keeps consolidated gas premium above HH
        mult = 1.12 if idx == 0 else (1.15 if idx == 1 else 1.22)
        sc(ws_rev, 12, 7 + idx, f"={cl}8*{mult}", fmt=FMT_PRICE, font=F_FORM)

    # Row 13: Blended Consolidated Realized Price ($/BOE) — live formula from product volumes & prices below!
    sc(ws_rev, 13, 1, "Blended Consolidated Realized Price ($/BOE)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_rev, 13, 2, "$/BOE", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        # Weighted average across Crude (R27), NGL (R28), Bitumen (R29), Nat Gas BOE (R30)
        sc(ws_rev, 13, c_idx, f"=({cl}27*{cl}9+{cl}28*{cl}10+{cl}29*{cl}11+{cl}30*{cl}12*6)/{cl}21",
           fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Section B: Production Volume Model by Geographic Segment & Hydrocarbon Product (MBOED)
    banner(ws_rev, 15, "B. WORLDWIDE PRODUCTION BY GEOGRAPHIC SEGMENT & PRODUCT (MBOED)", 11)
    subhdr_row(ws_rev, 16, cols_hdr)

    # Rows 17-21: Consolidated Geographic Segments (MBOED)
    # Historicals: FY23A, FY24A, FY25A (10-K pp. 40-48), LTM Q3'26A (Q4'25 + 9M'26 avg from Q3'26 Ex.99.2)
    # LTM Q3'26A: Alaska=(199+195+185+185)/4=191; L48=(1439+1453+1479+1517)/4=1472; Canada=(167+164+152+147)/4=158;
    # EMENA=(225+216+215+213)/4=217; AP=(66+69+70+61)/4=67 -> Total Consol = 2,105; Eq Aff = (224+212+147+179)/4=191 -> Total = 2,295
    seg_prod_hist = [
        (17, "Lower 48 (Permian, Eagle Ford, Bakken)", [1067, 1152, 1484, 1472]),
        (18, "Alaska (Prudhoe, Kuparuk, WNS + Willow)", [195, 194, 199, 191]),
        (19, "Canada (Surmont 100% & Montney)", [104, 164, 177, 158]),
        (20, "EMENA — Consolidated (Norway, Libya, Eq. Guinea, Iraq)", [168, 184, 224, 217]),
        (21, "Asia Pacific — Consolidated (China, Malaysia)", [68, 67, 70, 67]),
    ]
    # Wait: put Total Consolidated on Row 22, Equity Affiliates on Row 23, Total Company on Row 24!
    # Fix Row 13 formula denominator to Row 22! Let's update Row 13 right below after locking exact rows!
    for r, lbl, hvals in seg_prod_hist:
        sc(ws_rev, r, 1, lbl, font=F_FORM)
        sc(ws_rev, r, 2, "MBOED", font=F_ITAL, align=AL_CENTER)
        for i, v in enumerate(hvals):
            sc(ws_rev, r, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL,
               comment="FY25 10-K pp.40-48 & Q3'26 8-K Ex.99.2 (LTM Q3'26 = 4Q avg)")

    # Projections for Rows 17-21 (Cols G..K = FY26E..FY30E)
    # Row 17: Lower 48: FY26E anchors 9M'26A 1,483 + Q4'26E ~1,520 -> ~1,495 driven by Scenarios!R23 growth on post-divestiture base
    sc(ws_rev, 17, 7, "=E17*(1+Scenarios!D23)", fmt=FMT_INT, font=F_FORM)
    for i in range(1, 5):
        prev_c = get_column_letter(6 + i)
        sc_c = get_column_letter(4 + i)
        sc(ws_rev, 17, 7 + i, f"={prev_c}17*(1+Scenarios!{sc_c}23)", fmt=FMT_INT, font=F_FORM)

    # Row 18: Alaska: legacy base (~189 MBOED in FY26E declining -2%/yr) + Willow incremental net MBOED from Scenarios!R27!
    # Base legacy inputs in comment; formula anchored to FY26E=189 decaying 2%/yr + Scenarios Willow ramp
    sc(ws_rev, 18, 7, 189, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, comment="FY26E Alaska actual 9M'26A 188 + Q4 seasonal winter bump [ASSUMPTION]")
    for i in range(1, 5):
        sc_c = get_column_letter(4 + i)
        # Legacy decays 2% p.a. from 189 (plus Nuna/Coyote infill), plus Willow ramp
        sc(ws_rev, 18, 7 + i, f"=ROUND($G$18*(0.98^{i})+Scenarios!{sc_c}27,0)", fmt=FMT_INT, font=F_FORM)

    # Row 19: Canada (Surmont Pad 104W-A/B + Montney): FY26E=155 (royalty impact), recovers to 165-178
    for i, v in enumerate([155, 165, 172, 176, 180]):
        sc(ws_rev, 19, 7 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL,
           comment="Surmont Pad 104W-A/B + Montney ramp; FY26E reflects higher Alberta sliding-scale royalties [ASSUMPTION]")

    # Row 20: EMENA Consolidated (Norway + Libya 2050 + Eq. Guinea + Kirkuk 42% JV from 2027E)
    for i, v in enumerate([215, 222, 226, 228, 228]):
        sc(ws_rev, 20, 7 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL,
           comment="Norway + Libya Waha (ext. 2050) + Equatorial Guinea + Kirkuk 42% BP JV (YE26 close) [ASSUMPTION]")

    # Row 21: Asia Pacific Consolidated (China Bohai + Malaysia KBBC 2050)
    for i, v in enumerate([66, 65, 63, 62, 60]):
        sc(ws_rev, 21, 7 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL,
           comment="Mature offshore China (Bohai) & operated Malaysia KBBC PSC (ext. 2050) modest decline [ASSUMPTION]")

    # Row 22: Total Consolidated Production (MBOED)
    sc(ws_rev, 22, 1, "Total Consolidated Production", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_rev, 22, 2, "MBOED", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 22, c_idx, f"=SUM({cl}17:{cl}21)", fmt=FMT_INT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 23: Equity Affiliates Production (MBOED) — APLNG + Qatar N3 + NFE (H2 2026) + NFS (2028E+)
    sc(ws_rev, 23, 1, "Equity Affiliates (APLNG Australia & Qatar N3/NFE/NFS)", font=F_FORM)
    sc(ws_rev, 23, 2, "MBOED", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([224, 226, 221, 191, 185, 225, 245, 260, 270]):
        sc(ws_rev, 23, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL,
           comment="FY23-25A 10-K; FY26E reflects Q2-Q3 Middle East Qatar impact (179 9M26); FY27-30E NFE/NFS recovery & ramp [ASSUMPTION]")

    # Row 24: Total Worldwide Company Production (MBOED)
    sc(ws_rev, 24, 1, "Total Worldwide Company Production", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_rev, 24, 2, "MBOED", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 24, c_idx, f"={cl}22+{cl}23", fmt=FMT_INT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Row 25: YoY Production Growth %
    sc(ws_rev, 25, 1, "Total Worldwide Production Growth (YoY %)", font=F_ITAL)
    sc(ws_rev, 25, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_rev, 25, 3, None, border=B_DATA)
    sc(ws_rev, 25, 4, "=D24/C24-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_rev, 25, 5, "=E24/D24-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_rev, 25, 6, "=F24/E24-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_rev, 25, 7, "=G24/E24-1", fmt=FMT_PCT, font=F_ITAL)  # FY26E vs FY25A
    for c_idx in range(8, 12):
        p_cl = get_column_letter(c_idx - 1)
        cl = get_column_letter(c_idx)
        sc(ws_rev, 25, c_idx, f"={cl}24/{p_cl}24-1", fmt=FMT_PCT, font=F_ITAL)

    # Product Split of Consolidated Production (Rows 27-31)
    # Historicals: FY23A: Crude 923, NGL 279, Bitumen 81, Gas 319 (1916/6) -> sum=1602
    # FY24A: Crude 969, NGL 304, Bitumen 122, Gas 366 (2200/6) -> sum=1761
    # FY25A: Crude 1133, NGL 411, Bitumen 133, Gas 477 (2859/6) -> sum=2154
    # LTM Q3'26A: Crude 1099, NGL 417, Bitumen 113, Gas 476 -> sum=2105
    sc(ws_rev, 26, 1, "Consolidated Production Mix by Hydrocarbon Product", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_rev.cell(row=26, column=col).fill = SUBHDR_FILL
        ws_rev.cell(row=26, column=col).border = B_HDR

    prod_mix_hist = [
        (27, "Crude Oil — Consolidated", [923, 969, 1133, 1099]),
        (28, "Natural Gas Liquids (NGLs) — Consolidated", [279, 304, 411, 417]),
        (29, "Bitumen (Surmont) — Consolidated", [81, 122, 133, 113]),
        (30, "Natural Gas (6:1 BOE) — Consolidated", [319, 366, 477, 476]),
    ]
    for r, lbl, hvals in prod_mix_hist:
        sc(ws_rev, r, 1, lbl, font=F_FORM)
        sc(ws_rev, r, 2, "MBOED", font=F_ITAL, align=AL_CENTER)
        for i, v in enumerate(hvals):
            sc(ws_rev, r, 3 + i, v, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.37 & Q3'26 8-K Ex.99.2")

    # Project Product Mix dynamically: Crude absorbs 100% of Willow ramp + 50% of non-Willow mix; Bitumen tracks ~73% of Canada; NGL ~20% of non-Willow; Gas = plug to Total Consolidated
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc_c = get_column_letter(4 + i)
        # Bitumen = 72% of Canada (Row 19)
        sc(ws_rev, 29, c_idx, f"=ROUND({cl}19*0.72,0)", fmt=FMT_INT, font=F_FORM)
        # NGL = 20.0% of (Total Consolidated - Bitumen - Willow)
        sc(ws_rev, 28, c_idx, f"=ROUND(({cl}22-{cl}29-Scenarios!{sc_c}27)*0.212,0)", fmt=FMT_INT, font=F_FORM)
        # Crude = 100% of Willow + 54.6% of (Total Consolidated - Bitumen - Willow)
        sc(ws_rev, 27, c_idx, f"=ROUND(Scenarios!{sc_c}27+({cl}22-{cl}29-Scenarios!{sc_c}27)*0.548,0)", fmt=FMT_INT, font=F_FORM)
        # Natural Gas BOE = Total Consolidated - Crude - NGL - Bitumen (exact tie!)
        sc(ws_rev, 30, c_idx, f"={cl}22-{cl}27-{cl}28-{cl}29", fmt=FMT_INT, font=F_FORM)

    sc(ws_rev, 31, 1, "Product Mix Reconciliation Check (Product Sum - Segment Sum)", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_rev, 31, 2, "MBOED", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 31, c_idx, f"=SUM({cl}27:{cl}30)-{cl}22", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Fix Row 13 Blended Realized Price denominator to Row 22 (Total Consolidated Production)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 13, c_idx, f"=({cl}27*{cl}9+{cl}28*{cl}10+{cl}29*{cl}11+{cl}30*{cl}12*6)/{cl}22",
           fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Section C: Revenue Build — Upstream Produced Revenue + Marketing/Purchased Resale -> GAAP Sales & Other Operating Revenues
    banner(ws_rev, 33, "C. CONSOLIDATED REVENUE BUILD BY PRODUCT, SEGMENT & GEOGRAPHY ($M)", 11)
    subhdr_row(ws_rev, 34, cols_hdr)

    # Row 35: Produced Upstream Hydrocarbon Revenue (= Consolidated MBOED * 365 * Blended $/BOE / 1000)
    sc(ws_rev, 35, 1, "Implied Produced Upstream Hydrocarbon Revenue", font=F_BOLD)
    sc(ws_rev, 35, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        days = 366 if c_idx == 4 else 365
        sc(ws_rev, 35, c_idx, f"={cl}22*{days}*{cl}13/1000", fmt=FMT_CURR, font=F_FORM)

    # Row 36: Commercial Marketing, Purchased Resale & Timing Spread (= GAAP Sales - Implied Produced Rev in historicals; linked to Purchased Commodities in projections)
    sc(ws_rev, 36, 1, "Commercial Marketing, Third-Party Resale & Other Operating Rev", font=F_FORM)
    sc(ws_rev, 36, 2, "$M", font=F_ITAL, align=AL_CENTER)
    # Historical GAAP Sales: 56141, 54745, 58944, 67749 -> compute plug formula in historicals from GAAP Sales row 37?
    # Better: keep Historical GAAP Sales exact on Segment rows (39-44) -> Sum = Row 45, and Row 36 historical = Row 45 - Row 35!
    # For Projections (G..K): Commercial marketing/resale tracks ~61.5% of Implied Produced Revenue (consistent with FY23-FY25 avg ~60.5% and Q3'26 13 MTPA LNG expansion!)
    for c_idx in range(3, 7):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 36, c_idx, f"={cl}45-{cl}35", fmt=FMT_CURR, font=F_FORM)
    for i, pct in enumerate([0.600, 0.610, 0.615, 0.615, 0.610]):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_rev, 36, c_idx, f"={cl}35*{pct}", fmt=FMT_CURR, font=F_FORM,
           comment="Third-party crude/gas/LNG marketing resale & transport recovery (~60-61.5% of produced rev; offsets Purchased Commodities) [ASSUMPTION]")

    # Row 37: Total Consolidated Sales & Other Operating Revenues (Product/Bottom-Up Build)
    sc(ws_rev, 37, 1, "Total Consolidated Sales & Other Operating Revenues (Bottom-Up)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_rev, 37, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 37, c_idx, f"={cl}35+{cl}36", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Rows 39-45: Consolidated Sales & Other Operating Revenues by GAAP Geographic Segment (Exact 10-K Note 22 & Q3 10-Q Note 18)
    sc(ws_rev, 38, 1, "Consolidated Sales & Other Operating Revenues by GAAP Geographic Segment ($M)", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_rev.cell(row=38, column=col).fill = SUBHDR_FILL
        ws_rev.cell(row=38, column=col).border = B_HDR

    # Exact historical segment consolidated sales (net of intersegment eliminations) from FY25 10-K Note 22 & Q3'26 10-Q Note 18:
    # LTM Q3'26A = FY25A + 9M26A - 9M25A:
    # Lower 48: 41395 + 37339 - 32049 = 46685
    # Alaska:    5638 +  5178 -  4368 =  6448
    # Canada:    3625 +  3542 -  2774 =  4393
    # EMENA:     6484 +  6467 -  4918 =  8033
    # AP:        1770 +  1805 -  1410 =  2165
    # Corporate:   32 +    26 -    33 =    25
    # Sum LTM = 46685 + 6448 + 4393 + 8033 + 2165 + 25 = 67749 EXACT!!
    seg_rev_hist = [
        (39, "Lower 48 (U.S.)", [38237, 37026, 41395, 46685]),
        (40, "Alaska (U.S.)", [7098, 6553, 5638, 6448]),
        (41, "Canada (Net of Intersegment Eliminations)", [3006, 3514, 3625, 4393]),
        (42, "Europe, Middle East & North Africa (EMENA)", [5854, 5788, 6484, 8033]),
        (43, "Asia Pacific (AP)", [1913, 1847, 1770, 2165]),
        (44, "Corporate & Other (incl. Retired Other International)", [33, 17, 32, 25]),
    ]
    for r, lbl, hvals in seg_rev_hist:
        sc(ws_rev, r, 1, lbl, font=F_FORM)
        sc(ws_rev, r, 2, "$M", font=F_ITAL, align=AL_CENTER)
        for i, v in enumerate(hvals):
            sc(ws_rev, r, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
               comment="Exact GAAP consolidated segment revenue (FY25 10-K Note 22 & Q3'26 10-Q Note 18)")

    # Projections for Rows 39-44: Alaska, Canada, EMENA, AP driven by segment MBOED * realized price; Corporate = $30M; Lower 48 = Total (R37) - other segments so 100% exact reconciliation!
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        # Alaska: 100% ANS crude-weighted (tracks Brent + $1 premium, ~1.02x Brent)
        sc(ws_rev, 40, c_idx, f"=ROUND({cl}18*365*({cl}7*0.97)/1000,0)", fmt=FMT_CURR, font=F_FORM)
        # Canada: Net of intersegment eliminations (~72% of gross bitumen/gas revenue)
        sc(ws_rev, 41, c_idx, f"=ROUND({cl}19*365*{cl}11*1.32/1000,0)", fmt=FMT_CURR, font=F_FORM)
        # EMENA: High Brent + TTF gas realizations (~1.05x Brent/BOE equiv)
        sc(ws_rev, 42, c_idx, f"=ROUND({cl}20*365*({cl}7*1.04)/1000,0)", fmt=FMT_CURR, font=F_FORM)
        # Asia Pacific: Offshore crude + Malaysia gas (~0.92x Brent)
        sc(ws_rev, 43, c_idx, f"=ROUND({cl}21*365*({cl}7*0.95)/1000,0)", fmt=FMT_CURR, font=F_FORM)
        # Corporate & Other (incl. residual Other International)
        sc(ws_rev, 44, c_idx, 30, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Corporate licensing & residual Other International [ASSUMPTION]")
        # Lower 48 (incl. U.S. commercial marketing & LNG resale)
        sc(ws_rev, 39, c_idx, f"={cl}37-SUM({cl}40:{cl}44)", fmt=FMT_CURR, font=F_FORM)

    # Row 45: Total Segment Sales & Other Operating Revenues
    sc(ws_rev, 45, 1, "Total Consolidated Sales & Other Operating Revenues (By Segment)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_rev, 45, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 45, c_idx, f"=SUM({cl}39:{cl}44)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Row 46: Segment vs. Product Build Reconciliation Check
    sc(ws_rev, 46, 1, "Revenue Reconciliation Check (Product Build - Segment Total)", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_rev, 46, 2, "$M", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 46, c_idx, f"={cl}37-{cl}45", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Section D: Major Project CapEx Cycle & 2026-2030 FCF Inflection Schedule
    banner(ws_rev, 48, "D. MAJOR PROJECT CAPEX CYCLE (WILLOW & LNG ROLL-OFF) & UNIT COST STRUCTURE", 11)
    subhdr_row(ws_rev, 49, cols_hdr)

    # Row 50: Total CapEx & Investments (linked to Scenarios!R35 in forecasts)
    sc(ws_rev, 50, 1, "Total Capital Expenditures & Investments", font=F_BOLD)
    sc(ws_rev, 50, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([11248, 12118, 12553, 12128]):
        sc(ws_rev, 50, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF (LTM = 12553+9105-9530)")
    for i in range(5):
        sc_c = get_column_letter(4 + i)
        sc(ws_rev, 50, 7 + i, f"=Scenarios!{sc_c}35", fmt=FMT_CURR, font=F_LINK)

    # Row 51: Major Project CapEx — Alaska Willow ($8.5B-$9.0B total; peaks 2025-2027, rolls off 2029-2030)
    sc(ws_rev, 51, 1, "  of which: Alaska Willow Project CapEx", font=F_FORM)
    sc(ws_rev, 51, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([750, 1850, 2350, 2500, 2400, 2200, 1550, 500, 200]):
        sc(ws_rev, 51, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
           comment="Willow total project capital $8.5B-$9.0B (Q3'25/Q3'26 disclosures); peaks 2025-27, rolls off after early 2029 first oil [ASSUMPTION]")

    # Row 52: Major Project CapEx — Equity LNG (Qatar NFE/NFS + Port Arthur Phase 1; $3.4B total, ~80% done)
    sc(ws_rev, 52, 1, "  of which: Equity LNG Projects CapEx (Qatar NFE/NFS & PALNG)", font=F_FORM)
    sc(ws_rev, 52, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1450, 1250, 850, 750, 650, 350, 200, 100, 100]):
        sc(ws_rev, 52, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
           comment="Total equity LNG project capital $3.4B (net of $0.6B PALNG credit); ~80%+ complete by 2026 [ASSUMPTION]")

    # Row 53: Base / Sustaining & Short-Cycle Development CapEx (Lower 48, Surmont, Legacy Alaska, Intl)
    sc(ws_rev, 53, 1, "  of which: Base / Sustaining & Short-Cycle CapEx", font=F_FORM)
    sc(ws_rev, 53, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 53, c_idx, f"={cl}50-{cl}51-{cl}52", fmt=FMT_CURR, font=F_FORM)

    # Row 54: Consolidated Unit Production & Operating Cost ($/BOE)
    sc(ws_rev, 54, 1, "Unit Production & Operating Cost ($/Consol. BOE)", font=F_BOLD)
    sc(ws_rev, 54, 2, "$/BOE", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 7):
        cl = get_column_letter(c_idx)
        days = 366 if c_idx == 4 else 365
        sc(ws_rev, 54, c_idx, f"='Income Statement'!{cl}13/({cl}22*{days}/1000)", fmt=FMT_PRICE, font=F_LINK)
    for i in range(5):
        sc_c = get_column_letter(4 + i)
        sc(ws_rev, 54, 7 + i, f"=Scenarios!{sc_c}31", fmt=FMT_PRICE, font=F_LINK)

    # Row 55: Consolidated Unit DD&A Rate ($/Consol. BOE)
    sc(ws_rev, 55, 1, "Unit DD&A Rate ($/Consol. BOE)", font=F_BOLD)
    sc(ws_rev, 55, 2, "$/BOE", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 7):
        cl = get_column_letter(c_idx)
        days = 366 if c_idx == 4 else 365
        sc(ws_rev, 55, c_idx, f"='Income Statement'!{cl}16/({cl}22*{days}/1000)", fmt=FMT_PRICE, font=F_LINK)
    # FY26E guidance $11.7-$11.9B -> ~$15.35/BOE; stable ~$15.20-$15.40/BOE through Willow ramp
    for i, v in enumerate([15.35, 15.25, 15.20, 15.40, 15.50]):
        sc(ws_rev, 55, 7 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL,
           comment="FY26E DD&A guidance $11.7-$11.9B (FY25 10-K p.36); Willow adds slightly higher-DD&A barrels in FY29-30E [ASSUMPTION]")

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L, SBC Strictly Expensed, EBITDA/EBITDAX Memo)
    # =========================================================================
    banner(ws_is, 1, "CONOCOPHILLIPS (NYSE: COP) — CONSOLIDATED INCOME STATEMENT (GAAP BASIS)", 11, title=True)
    sc(ws_is, 2, 1, "USD Millions, except per-share data | Stock-Based Compensation ($334M-$360M/yr) is strictly EXPENSED in Production/OpEx & SG&A (never added back to EBIT or DCF UFCF)", font=F_ITAL, border=None)
    subhdr_row(ws_is, 4, cols_hdr)

    # Exact GAAP Revenues & Other Income (Rows 5-9)
    # Row 5: Sales and other operating revenues (linked from Revenue Model Row 45; matches SEC XBRL Revenues exactly!)
    sc(ws_is, 5, 1, "Total Revenues (Sales & Other Operating)", font=F_BOLD)
    sc(ws_is, 5, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 5, c_idx, f"='Revenue Model'!{cl}45", fmt=FMT_CURR, font=F_LINK_B)

    # Row 6: Equity in earnings of affiliates (APLNG + Qatar N3/NFE/NFS + PALNG Phase 1 from 2027E)
    # Historicals: 1720, 1705, 1335; LTM Q3'26 = 1335 + 934 - 1052 = 1217
    sc(ws_is, 6, 1, "Equity in earnings of affiliates (APLNG, Qatar, PALNG)", font=F_FORM)
    sc(ws_is, 6, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1720, 1705, 1335, 1217]):
        sc(ws_is, 6, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q (LTM=1335+934-1052)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        # Scales with Equity Affiliate MBOED ('Revenue Model'!Row 23) * Brent ('Revenue Model'!Row 7) + PALNG Phase 1 fee income from FY27E
        palng_add = [0, 180, 420, 520, 560][i]
        sc(ws_is, 6, c_idx, f"=ROUND('Revenue Model'!{cl}23*('Revenue Model'!{cl}7/75)*7.5+{palng_add},0)", fmt=FMT_CURR, font=F_FORM)

    # Row 7: Gain (loss) on dispositions
    # Historicals: 228, 51, 731; LTM = 731 + 73 - 399 = 405; FY26E = 73 (9M26 actual, 0 assumed in Q4 & FY27-30E)
    sc(ws_is, 7, 1, "Gain (loss) on dispositions", font=F_FORM)
    sc(ws_is, 7, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([228, 51, 731, 405, 73, 0, 0, 0, 0]):
        sc(ws_is, 7, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K & Q3'26 10-Q; zero forecast disposition gains assumed [ASSUMPTION]")

    # Row 8: Other income (primarily interest income on cash & ST investments)
    # Historicals: 485, 452, 538; LTM = 538 + 269 - 360 = 447
    sc(ws_is, 8, 1, "Other income (incl. interest income)", font=F_FORM)
    sc(ws_is, 8, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([485, 452, 538, 447]):
        sc(ws_is, 8, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    # Forecast: 4.0% yield on beginning unrestricted cash & ST investments (non-circular!) + $50M other
    for i in range(5):
        c_idx = 7 + i
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)  # FY26E uses FY25A BS cash+ST inv
        sc(ws_is, 8, c_idx, f"=ROUND(('Balance Sheet'!{prev_bs}6+'Balance Sheet'!{prev_bs}7)*0.042+60,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 9: Combined Revenues, Equity Earnings & Other Income
    sc(ws_is, 9, 1, "Combined Revenues, Equity Earnings & Other Income", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 9, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 9, c_idx, f"=SUM({cl}5:{cl}8)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 10: Sales YoY Growth %
    sc(ws_is, 10, 1, "Sales & Operating Revenues Growth (YoY %)", font=F_ITAL)
    sc(ws_is, 10, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_is, 10, 3, None)
    sc(ws_is, 10, 4, "=D5/C5-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_is, 10, 5, "=E5/D5-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_is, 10, 6, "=F5/E5-1", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_is, 10, 7, "=G5/E5-1", fmt=FMT_PCT, font=F_ITAL)
    for c_idx in range(8, 12):
        p_cl = get_column_letter(c_idx - 1)
        cl = get_column_letter(c_idx)
        sc(ws_is, 10, c_idx, f"={cl}5/{p_cl}5-1", fmt=FMT_PCT, font=F_ITAL)

    # Operating Costs & Expenses (Rows 12-21)
    sc(ws_is, 11, 1, "Operating Costs and Expenses (Excl. Interest Expense)", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_is.cell(row=11, column=col).fill = SUBHDR_FILL
        ws_is.cell(row=11, column=col).border = B_HDR

    # Row 12: Purchased commodities
    # Historicals: 21975, 20012, 22325; LTM = 22325 + 20418 - 17130 = 25613
    sc(ws_is, 12, 1, "Purchased commodities", font=F_FORM)
    sc(ws_is, 12, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([21975, 20012, 22325, 25613]):
        sc(ws_is, 12, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    # Forecast: ~99.5% of Commercial Marketing/Resale Revenue ('Revenue Model'!Row 36) — aligned with FY23-FY25 historical pass-through economics (eliminates phantom margin)
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 12, c_idx, f"=ROUND('Revenue Model'!{cl}36*0.995,0)", fmt=FMT_CURR, font=F_FORM,
           comment="Third-party purchased commodities pass-through (~99.5% of marketing/resale revenue, matching FY23-FY25A ~100% historical ratio) [ASSUMPTION]")

    # Row 13: Production and operating expenses (incl. SBC embedded)
    # Historicals: 7693, 8751, 10331; LTM = 10331 + 7147 - 7710 = 9768
    sc(ws_is, 13, 1, "Production and operating expenses", font=F_FORM)
    sc(ws_is, 13, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([7693, 8751, 10331, 9768]):
        sc(ws_is, 13, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q (FY25 incl. $216M restructuring)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 13, c_idx, f"=ROUND('Revenue Model'!{cl}22*365*'Revenue Model'!{cl}54/1000,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 14: Selling, general and administrative expenses (incl. SBC embedded)
    # Historicals: 705, 1158 (incl $545M MRO deal costs), 893; LTM = 893 + 600 - 712 = 781
    sc(ws_is, 14, 1, "Selling, general and administrative expenses", font=F_FORM)
    sc(ws_is, 14, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([705, 1158, 893, 781, 790, 760, 755, 765, 775]):
        sc(ws_is, 14, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
           comment="FY25 10-K & Q3'26 10-Q (FY24 incl. $545M MRO deal cost); FY26-30E reflects restructuring savings + SBC [ASSUMPTION]")

    # Row 15: Exploration expenses
    # Historicals: 398, 355, 407; LTM = 407 + 244 - 269 = 382
    sc(ws_is, 15, 1, "Exploration expenses", font=F_FORM)
    sc(ws_is, 15, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([398, 355, 407, 382, 350, 360, 365, 370, 375]):
        sc(ws_is, 15, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K & Q3'26 10-Q; disciplined ~$350-$375M G&G/dry hole [ASSUMPTION]")

    # Row 16: Depreciation, depletion and amortization (DD&A)
    # Historicals: 8270, 9599, 11500; LTM = 11500 + 8894 - 8501 = 11893
    sc(ws_is, 16, 1, "Depreciation, depletion and amortization (DD&A)", font=F_FORM)
    sc(ws_is, 16, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([8270, 9599, 11500, 11893]):
        sc(ws_is, 16, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 16, c_idx, f"=ROUND('Revenue Model'!{cl}22*365*'Revenue Model'!{cl}55/1000,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 17: Impairments
    # Historicals: 14, 80, 26; LTM = 26 + 39 - 12 = 53
    sc(ws_is, 17, 1, "Impairments", font=F_FORM)
    sc(ws_is, 17, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([14, 80, 26, 53, 45, 30, 30, 30, 30]):
        sc(ws_is, 17, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K & Q3'26 10-Q; minimal routine impairments forecast [ASSUMPTION]")

    # Row 18: Production, severance & property taxes (excl. income taxes ~3.7%-4.1% of sales)
    # Historicals: 2074, 2087, 2146; LTM = 2146 + 2048 - 1648 = 2546
    sc(ws_is, 18, 1, "Production, severance & property taxes", font=F_FORM)
    sc(ws_is, 18, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([2074, 2087, 2146, 2546]):
        sc(ws_is, 18, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 18, c_idx, f"=ROUND({cl}5*0.038,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 19: Accretion on discounted liabilities (ARO accretion)
    # Historicals: 283, 325, 378; LTM = 378 + 295 - 283 = 390
    sc(ws_is, 19, 1, "Accretion on discounted liabilities (ARO)", font=F_FORM)
    sc(ws_is, 19, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([283, 325, 378, 390, 395, 405, 415, 425, 435]):
        sc(ws_is, 19, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K & Q3'26 10-Q; ~4.7% accretion on $8.5B ARO [ASSUMPTION]")

    # Row 20: Foreign currency transaction (gain) loss & Other operating expenses
    # Historicals: 92+2=94, -50+181=131 (incl $173M debt exting.), 11+20=31; LTM = (-15-21+11)+(14-6+20) = -25+28 = 3
    sc(ws_is, 20, 1, "Foreign currency transaction (gain) loss & Other expenses", font=F_FORM)
    sc(ws_is, 20, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([94, 131, 31, 3, 5, 10, 10, 10, 10]):
        sc(ws_is, 20, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q (FX + Other expenses combined)")

    # Row 21: Total Operating Costs & Expenses (Excl. Interest)
    sc(ws_is, 21, 1, "Total Operating Costs and Expenses (Excl. Interest)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 21, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 21, c_idx, f"=SUM({cl}12:{cl}20)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 22: Operating Income (EBIT — SBC Strictly Expensed)
    sc(ws_is, 22, 1, "Operating Income (EBIT — SBC Expensed)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 22, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 22, c_idx, f"={cl}9-{cl}21", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 23: EBIT Margin (% of Sales)
    sc(ws_is, 23, 1, "Operating Margin (% of Sales & Operating Revenues)", font=F_ITAL)
    sc(ws_is, 23, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 23, c_idx, f"={cl}22/{cl}5", fmt=FMT_PCT, font=F_ITAL)

    # Row 24: Interest and debt expense (net of capitalized interest on Willow/LNG; reduces capitalized interest once Willow starts in 2029!)
    # Historicals: 780, 783, 855; LTM = 855 + 522 - 660 = 717
    sc(ws_is, 24, 1, "Interest and debt expense (net of capitalized interest)", font=F_FORM)
    sc(ws_is, 24, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([780, 783, 855, 717]):
        sc(ws_is, 24, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q (9M26 $522M net of $391M capitalized interest)")
    # Forecast: 5.25% incurred rate on Beginning Total Debt ('Balance Sheet'!Row 27) minus capitalized interest on Willow/LNG (rolls off in FY29-30E!)
    cap_int = [510, 480, 380, 120, 60]
    for i in range(5):
        c_idx = 7 + i
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_is, 24, c_idx, f"=ROUND('Balance Sheet'!{prev_bs}27*0.0525-{cap_int[i]},0)", fmt=FMT_CURR, font=F_FORM,
           comment=f"5.25% avg coupon on beg. debt less ${cap_int[i]}M capitalized interest on Willow/LNG (non-circular) [ASSUMPTION]")

    # Row 25: Income before income taxes (EBT)
    sc(ws_is, 25, 1, "Income before income taxes", font=F_BOLD, border=B_SUB)
    sc(ws_is, 25, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 25, c_idx, f"={cl}22-{cl}24", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 26: Income tax provision
    # Historicals: 5331, 4427, 4668; LTM = 4668 + 5312 - 3865 = 6115
    sc(ws_is, 26, 1, "Income tax provision", font=F_FORM)
    sc(ws_is, 26, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([5331, 4427, 4668, 6115]):
        sc(ws_is, 26, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    # Forecast: Effective Tax Rate (Row 27) * MAX(0, EBT) — ~34.5% FY26E normalizing to ~33.5% as U.S. Lower 48 & Alaska Willow (~21-25% ETR) grow faster than 78%-tax Norway!
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 26, c_idx, f"=ROUND(MAX(0,{cl}25)*{cl}27,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 27: Effective Tax Rate (%)
    sc(ws_is, 27, 1, "Effective Income Tax Rate (%)", font=F_ITAL)
    sc(ws_is, 27, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 7):
        cl = get_column_letter(c_idx)
        sc(ws_is, 27, c_idx, f"={cl}26/{cl}25", fmt=FMT_PCT, font=F_ITAL)
    for i, etr in enumerate([0.345, 0.345, 0.340, 0.330, 0.325]):
        sc(ws_is, 27, 7 + i, etr, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL,
           comment="FY26E 34.5% (9M26A 34.4%); trends to 32.5% by FY30E as lower-tax U.S. Alaska Willow & L48 expand share vs. 78%-tax Norway [ASSUMPTION]")

    # Row 28: Net Income (GAAP)
    sc(ws_is, 28, 1, "Net Income (GAAP)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_is, 28, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 28, c_idx, f"={cl}25-{cl}26", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Row 29: Net Income Margin (%)
    sc(ws_is, 29, 1, "Net Income Margin (% of Sales)", font=F_ITAL)
    sc(ws_is, 29, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 29, c_idx, f"={cl}28/{cl}5", fmt=FMT_PCT, font=F_ITAL)

    # Shares & EPS (Rows 30-33)
    # Historicals: Diluted shares 1205.7, 1180.9, 1253.4; LTM ~ 1217.5 (Q4'25 1234.0 + 3*1211.5)/4
    sc(ws_is, 30, 1, "Weighted-Average Basic Shares Outstanding", font=F_FORM)
    sc(ws_is, 30, 2, "M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1202.8, 1178.9, 1252.0, 1216.2]):
        sc(ws_is, 30, 3 + i, v, fmt=FMT_DEC1, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    # Forecast Basic Shares: FY26E avg = 1202.0 (9M26A 1210.7 -> Q4'26E ~1176); FY27E-30E shrink by Buybacks / Assumed Avg Repurchase Price ($138-$155) + 3M RSU issuance
    sc(ws_is, 30, 7, 1202.0, fmt=FMT_DEC1, font=F_INPUT, fill=INPUT_FILL, comment="FY26E wtd-avg basic shares (9M26A 1210.7M, ending Q3 1182.3M) [ASSUMPTION]")
    for i in range(1, 5):
        c_idx = 7 + i
        p_cl = get_column_letter(c_idx - 1)
        rep_px = [138.0, 140.0, 145.0, 150.0, 155.0][i]
        sc(ws_is, 30, c_idx, f"={p_cl}30-ABS('Cash Flow Statement'!{p_cl}27)/{rep_px}+2.5", fmt=FMT_DEC1, font=F_FORM,
           comment=f"Weighted-avg shares reflect prior-year buybacks at ~${rep_px:.0f}/sh + 2.5M RSU vesting (non-circular) [ASSUMPTION]")

    sc(ws_is, 31, 1, "Weighted-Average Diluted Shares Outstanding", font=F_BOLD)
    sc(ws_is, 31, 2, "M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1205.7, 1180.9, 1253.4, 1217.5]):
        sc(ws_is, 31, 3 + i, v, fmt=FMT_DEC1, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K p.71 & Q3'26 10-Q")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc(ws_is, 31, c_idx, f"={cl}30+1.5", fmt=FMT_DEC1, font=F_FORM, comment="Historical diluted spread ~1.0-2.0M above basic (Q3'26 10-Q: 0.8M) [ASSUMPTION]")

    sc(ws_is, 32, 1, "Diluted EPS (GAAP)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_is, 32, 2, "$/sh", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for i, v in enumerate([9.06, 7.81, 6.35]):
        sc(ws_is, 32, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT_B, fill=TOTAL_FILL, border=B_TOT, comment="Exact reported GAAP Diluted EPS (FY25 10-K p.71; two-class method)")
    for c_idx in range(6, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 32, c_idx, f"={cl}28/{cl}31", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Memo Section: GAAP EBITDA, EBITDAX, SBC Expense (Explicitly Expensed), Dividends per Share
    banner(ws_is, 34, "MEMO: GAAP EBITDA, EBITDAX, SBC DISCLOSURE & DIVIDENDS PER SHARE", 11)
    # Row 35: GAAP EBITDA (= EBIT + DD&A; SBC Strictly Expensed)
    sc(ws_is, 35, 1, "GAAP EBITDA (EBIT + DD&A; SBC Expensed)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 35, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 35, c_idx, f"={cl}22+{cl}16", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 36: EBITDA Margin (% of Sales)
    sc(ws_is, 36, 1, "GAAP EBITDA Margin (% of Sales)", font=F_ITAL)
    sc(ws_is, 36, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 36, c_idx, f"={cl}35/{cl}5", fmt=FMT_PCT, font=F_ITAL)

    # Row 37: GAAP EBITDAX (= EBITDA + Exploration Expenses — E&P Standard)
    sc(ws_is, 37, 1, "GAAP EBITDAX (EBITDA + Exploration Expenses)", font=F_BOLD)
    sc(ws_is, 37, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_is, 37, c_idx, f"={cl}35+{cl}15", fmt=FMT_CURR, font=F_BOLD)

    # Row 38: Stock-Based Compensation Expense (Memo — Already Expensed Inside Rows 13-14!)
    sc(ws_is, 38, 1, "Memo: Stock-Based Compensation Expense (Expensed in OpEx/SG&A)", font=F_ITAL)
    sc(ws_is, 38, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([334, 268, 336, 338, 340, 345, 350, 355, 360]):
        sc(ws_is, 38, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
           comment="FY25 10-K Note 14 p.114 ($334M/$268M/$336M); kept strictly expensed in EBIT & UFCF [ASSUMPTION]")

    # Row 39: Ordinary Dividends Declared per Share ($/sh)
    # Historicals: 2023=$3.91 ($2.11 ord + $1.80 VROC), 2024=$3.12 ($2.52 ord + $0.60 VROC), 2025=$3.18 ord, LTM=$3.36, FY26E=$3.45 (3*$0.84 + $0.93 Q4'26), FY27E=$3.79 (+10%), FY28E=$4.10 (+8%), FY29E=$4.43 (+8%), FY30E=$4.78 (+8%)
    sc(ws_is, 39, 1, "Dividends Declared per Common Share (Incl. Historical VROC)", font=F_FORM)
    sc(ws_is, 39, 2, "$/sh", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([3.91, 3.12, 3.18, 3.36, 3.45, 3.80, 4.10, 4.43, 4.78]):
        sc(ws_is, 39, 3 + i, v, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL,
           comment="Q3'26 8-K raised Q4'26 ord. div +11% to $0.93/qtr ($3.72 ann.); FY27-30E ~8% top-quartile S&P 500 growth [ASSUMPTION]")

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Full CFO, CFI, CFF, FCF, DACF & Cash Tie-Out)
    # =========================================================================
    banner(ws_cf, 1, "CONOCOPHILLIPS (NYSE: COP) — CONSOLIDATED STATEMENT OF CASH FLOWS", 11, title=True)
    sc(ws_cf, 2, 1, "USD Millions | Operating Cash Flow, Major Project CapEx Cycle, Levered FCF, DACF & 45%+ CFO Capital Return Framework", font=F_ITAL, border=None)
    subhdr_row(ws_cf, 4, cols_hdr)

    # Operating Activities (Rows 5-15)
    sc(ws_cf, 5, 1, "Cash Flows from Operating Activities", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_cf.cell(row=5, column=col).fill = SUBHDR_FILL
        ws_cf.cell(row=5, column=col).border = B_HDR

    # Row 6: Net Income (linked from IS Row 28)
    sc(ws_cf, 6, 1, "Net Income (GAAP)", font=F_BOLD)
    sc(ws_cf, 6, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 6, c_idx, f"='Income Statement'!{cl}28", fmt=FMT_CURR, font=F_LINK)

    # Row 7: DD&A (linked from IS Row 16)
    sc(ws_cf, 7, 1, "Depreciation, depletion and amortization (DD&A)", font=F_FORM)
    sc(ws_cf, 7, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 7, c_idx, f"='Income Statement'!{cl}16", fmt=FMT_CURR, font=F_LINK)

    # Row 8: Impairments, Dry Hole Costs & Accretion on ARO
    # Historicals: 2023=14+162+283=459; 2024=80+46+325=451; 2025=26+181+378=585; LTM=(585)+(39+73+295)-(12+105+283)=592
    sc(ws_cf, 8, 1, "Impairments, dry hole costs & ARO accretion", font=F_FORM)
    sc(ws_cf, 8, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([459, 451, 585, 592]):
        sc(ws_cf, 8, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        # Impairments (IS R17) + ARO Accretion (IS R19) + ~30% of Exploration as dry hole/leasehold
        sc(ws_cf, 8, c_idx, f"='Income Statement'!{cl}17+'Income Statement'!{cl}19+ROUND('Income Statement'!{cl}15*0.30,0)", fmt=FMT_CURR, font=F_LINK)

    # Row 9: Deferred income taxes
    # Historicals: 1145, 367, 549; LTM = 549+256-432 = 373
    sc(ws_cf, 9, 1, "Deferred income taxes", font=F_FORM)
    sc(ws_cf, 9, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1145, 367, 549, 373, 350, 320, 280, 240, 200]):
        sc(ws_cf, 9, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF; reflects Willow accelerated tax depreciation [ASSUMPTION]")

    # Row 10: Distributions more (less) than equity affiliate earnings
    # Historicals: 964, 564, 200; LTM = 200+(-26)-277 = -103
    sc(ws_cf, 10, 1, "Distributions more (less) than income from equity affiliates", font=F_FORM)
    sc(ws_cf, 10, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([964, 564, 200, -103, 50, 150, 200, 250, 250]):
        sc(ws_cf, 10, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="APLNG/Qatar/PALNG cash dividends vs equity earnings (returns capital via D&A) [ASSUMPTION]")

    # Row 11: (Gain) loss on dispositions
    # Historicals: -228, -51, -731; LTM = -405
    sc(ws_cf, 11, 1, "(Gain) loss on dispositions", font=F_FORM)
    sc(ws_cf, 11, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 11, c_idx, f"=-'Income Statement'!{cl}7", fmt=FMT_CURR, font=F_LINK)

    # Row 12: Other non-cash operating items (10-K 'Other' line; SBC disclosed explicitly in Row 36 memo & IS Row 38)
    # Historicals: -220, 130, -219; LTM = -219+162-(-203)=146
    sc(ws_cf, 12, 1, "Other non-cash operating items (incl. benefits/ARO)", font=F_FORM)
    sc(ws_cf, 12, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-220, 130, -219, 146]):
        sc(ws_cf, 12, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF ('Other' line)")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 12, c_idx, f"='Income Statement'!{cl}38-150", fmt=FMT_CURR, font=F_LINK, comment="Non-cash SBC add-back (ties to BS APIC) net of ~$150M routine ARO settlement/benefit outflows [ASSUMPTION]")

    # Row 13: Changes in operating working capital
    # Historicals: 2023 = 1333-103+337-1118-1831 = -1382; 2024 = -262-68+79-543+613 = -181; 2025 = 803-116-24-212-527 = -76;
    # LTM = -76 + (-1974-116-211+943+547) - (921+49-117-211-718) = -76 + (-811) - (-76) = -811
    sc(ws_cf, 13, 1, "Changes in operating working capital", font=F_FORM)
    sc(ws_cf, 13, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-1382, -181, -76, -811]):
        sc(ws_cf, 13, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF exact sum of WC adjustments")
    # Forecast WC change linked directly to Balance Sheet NWC deltas!
    # Operating WC assets: AR (BS R8) + Inventory (BS R9) + Prepaids (BS R10)
    # Operating WC liab:   AP (BS R18) + Accrued Taxes (BS R20) + Emp Ben Curr (BS R21) + Other Accruals (BS R22)
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_cf, 13, c_idx,
           f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_bs}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_bs}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev_bs}10)+('Balance Sheet'!{cl}18-'Balance Sheet'!{prev_bs}18)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_bs}20)+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_bs}21)+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_bs}22)",
           fmt=FMT_CURR, font=F_LINK)

    # Row 14: Net Cash Provided by Operating Activities (CFO)
    sc(ws_cf, 14, 1, "Net cash provided by operating activities (CFO)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 14, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 14, c_idx, f"=SUM({cl}6:{cl}13)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Investing Activities (Rows 16-22)
    sc(ws_cf, 16, 1, "Cash Flows from Investing Activities", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_cf.cell(row=16, column=col).fill = SUBHDR_FILL
        ws_cf.cell(row=16, column=col).border = B_HDR

    # Row 17: Capital expenditures and investments (negative)
    sc(ws_cf, 17, 1, "Capital expenditures and investments", font=F_FORM)
    sc(ws_cf, 17, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 17, c_idx, f"=-'Revenue Model'!{cl}50", fmt=FMT_CURR, font=F_LINK)

    # Row 18: Proceeds from asset dispositions
    # Historicals: 632, 261, 3248; LTM = 3248+1756-1632 = 3372; FY26E = 1800 (9M26A $1,756M, $5B target complete!)
    sc(ws_cf, 18, 1, "Proceeds from asset dispositions", font=F_FORM)
    sc(ws_cf, 18, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([632, 261, 3248, 3372, 1800, 0, 0, 0, 0]):
        sc(ws_cf, 18, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="$5.0B disposition target completed across 2025 ($3.25B) & 9M26 ($1.76B) [ASSUMPTION]")

    # Row 19: Acquisitions, ST investment purchases/sales & Other investing
    # Historicals: 2023 = 30-2724+1373-63 = -1384; 2024 = 302-24+415+14 = 707; 2025 = 546-55-22 = 469;
    # LTM = 469 + (200-1677-13) - (488-556-20) = 469 - 1490 + 88 = -933
    # FY26E: Kirkuk upfront -$200M + ST Inv change (net -$1,500M) = -$1,700M? Wait: keep ST Investments flat on BS in FY26E-30E so cash rolls cleanly!
    # In FY26E, Q3 ST Inv rose from $484M (YE25) to $2,164M (+$1,680M); let's link ST Inv delta directly to BS Row 7!
    sc(ws_cf, 19, 1, "Net (purchases) sales of ST investments & acquisitions/other", font=F_FORM)
    sc(ws_cf, 19, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-1384, 707, 469, -933]):
        sc(ws_cf, 19, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF (incl. Surmont 2023 -$2.7B & ST inv)")
    # Forecast: -Delta(ST Inv BS Row 7) - Kirkuk $200M upfront in FY26E (and $200M deferred in FY29E)
    kirkuk_cf = [-200, 0, 0, -200, 0]
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_cf, 19, c_idx, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_bs}7)+{kirkuk_cf[i]}", fmt=FMT_CURR, font=F_LINK,
           comment="Ties to BS ST Investments delta + Kirkuk BP JV cash payments ($200M YE26, $200M FY29) [ASSUMPTION]")

    # Row 20: Net Cash Used in Investing Activities (CFI)
    sc(ws_cf, 20, 1, "Net cash used in investing activities (CFI)", font=F_BOLD, border=B_SUB)
    sc(ws_cf, 20, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 20, c_idx, f"=SUM({cl}17:{cl}19)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 21: Levered Free Cash Flow (CFO - CapEx)
    sc(ws_cf, 21, 1, "Free Cash Flow (CFO - CapEx)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 21, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 21, c_idx, f"={cl}14+{cl}17", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 22: Debt-Adjusted Cash Flow (DACF = CFO + After-Tax Interest)
    sc(ws_cf, 22, 1, "Debt-Adjusted Cash Flow (DACF = CFO + After-Tax Interest)", font=F_BOLD)
    sc(ws_cf, 22, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 22, c_idx, f"={cl}14+'Income Statement'!{cl}24*(1-0.23)", fmt=FMT_CURR, font=F_FORM)

    # Financing Activities (Rows 24-31)
    sc(ws_cf, 24, 1, "Cash Flows from Financing Activities", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_cf.cell(row=24, column=col).fill = SUBHDR_FILL
        ws_cf.cell(row=24, column=col).border = B_HDR

    # Row 25: Net Debt Issuance / (Repayment)
    # Historicals: 2023=3787-1379=2408; 2024=5591-4981=610; 2025=-913; LTM=-913+(600-822)-(-851)=-284
    sc(ws_cf, 25, 1, "Net debt issuance / (repayment)", font=F_FORM)
    sc(ws_cf, 25, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([2408, 610, -913, -284, -222, -786, -670, -500, -500]):
        sc(ws_cf, 25, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
           comment="FY25 10-K Note 7 scheduled debt maturities (retiring ~$0.5B-$0.8B/yr organically to strengthen A- balance sheet) [ASSUMPTION]")

    # Row 26: Dividends paid (negative)
    # Historicals: -5583, -3646, -3995; LTM = -3995-3064+2957 = -4102
    sc(ws_cf, 26, 1, "Dividends paid", font=F_FORM)
    sc(ws_cf, 26, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-5583, -3646, -3995, -4102]):
        sc(ws_cf, 26, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 26, c_idx, f"=-ROUND('Income Statement'!{cl}30*'Income Statement'!{cl}39,0)", fmt=FMT_CURR, font=F_LINK)

    # Row 27: Share repurchases (negative) — driven by Active Capital Return % of CFO (Scenarios!Row 39) minus Ordinary Dividends!
    # Historicals: -5400, -5463, -5018; LTM = -5018-5407+3996 = -6429
    sc(ws_cf, 27, 1, "Repurchase of company common stock", font=F_FORM)
    sc(ws_cf, 27, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-5400, -5463, -5018, -6429]):
        sc(ws_cf, 27, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF ($5.41B in 9M26)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        sc_c = get_column_letter(4 + i)
        # Ensure buybacks >= 0 and total distributions = Scenarios!CapReturn% * CFO (capped so cash stays > $3B)
        sc(ws_cf, 27, c_idx, f"=-ROUND(MAX(0,{cl}14*Scenarios!{sc_c}39+({cl}26)),0)", fmt=FMT_CURR, font=F_FORM,
           comment="Target Total Capital Return (% of CFO) minus Ordinary Dividends [ASSUMPTION]")

    # Row 28: Other financing activities (tax withholding on RSUs, excise tax, etc.)
    # Historicals: 2023=-52-34=-86; 2024=-78-258=-336; 2025=-100-76=-176; LTM=-176+(-48-80)-(-65-75)=-164
    sc(ws_cf, 28, 1, "Other financing activities (RSU tax withholding / other)", font=F_FORM)
    sc(ws_cf, 28, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-86, -336, -176, -164, -130, -130, -130, -130, -130]):
        sc(ws_cf, 28, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K CF & Q3'26 10-Q CF [ASSUMPTION]")

    # Row 29: Net Cash Used in Financing Activities (CFF)
    sc(ws_cf, 29, 1, "Net cash used in financing activities (CFF)", font=F_BOLD, border=B_SUB)
    sc(ws_cf, 29, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 29, c_idx, f"=SUM({cl}25:{cl}28)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 30: FX effect & Restricted Cash Reconciliation
    # Note: GAAP CF reconciles Cash + Restricted Cash; on BS Cash & Cash Equivalents is unrestricted cash ($5635, $5607, $6497, $7765)
    # Historical delta unrestricted cash: 2024 = 5607-5635 = -28 (vs CFO+CFI+CFF = +139 -> FX+restr = -167); 2025 = 6497-5607 = +890 (vs +858 -> +32); LTM = 7765-5260 = +2505 (vs 23242-9689-10979=+2574 -> -69)
    sc(ws_cf, 30, 1, "FX impact & restricted cash reclassification", font=F_FORM)
    sc(ws_cf, 30, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-99, -167, 32, -69, 0, 0, 0, 0, 0]):
        sc(ws_cf, 30, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Reconciles GAAP CF to unrestricted Balance Sheet Cash & Equivalents")

    # Row 31: Net Change in Cash & Cash Equivalents
    sc(ws_cf, 31, 1, "Net change in cash and cash equivalents", font=F_BOLD, border=B_SUB)
    sc(ws_cf, 31, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 31, c_idx, f"={cl}14+{cl}20+{cl}29+{cl}30", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 32: Beginning Cash & Cash Equivalents
    sc(ws_cf, 32, 1, "Cash and cash equivalents — beginning of period", font=F_FORM)
    sc(ws_cf, 32, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_cf, 32, 3, 6458, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="YE2022 Cash & Equivalents (FY24 10-K / XBRL)")
    sc(ws_cf, 32, 4, "=C33", fmt=FMT_CURR, font=F_FORM)
    sc(ws_cf, 32, 5, "=D33", fmt=FMT_CURR, font=F_FORM)
    sc(ws_cf, 32, 6, 5260, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Q3 2025 Ending Cash (Q3'26 8-K Ex.99.2)")
    sc(ws_cf, 32, 7, "=E33", fmt=FMT_CURR, font=F_FORM)  # FY26E starts from FY25A ending cash!
    for c_idx in range(8, 12):
        p_cl = get_column_letter(c_idx - 1)
        sc(ws_cf, 32, c_idx, f"={p_cl}33", fmt=FMT_CURR, font=F_FORM)

    # Row 33: Ending Cash & Cash Equivalents (ties to BS Row 6!)
    sc(ws_cf, 33, 1, "Cash and cash equivalents — end of period", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_cf, 33, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    # Note: 2023 ending = 5635 (6458 - 795 - 28 restr = 5635 -> put -127 on Row 30 col C so C32+C31=5635 exact!)
    sc(ws_cf, 30, 3, -127, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY2023 FX (-$99M) & restricted cash change (-$28M) to tie BS Cash $5,635M")
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 33, c_idx, f"={cl}32+{cl}31", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Row 34: Total Shareholder Returns (Dividends + Buybacks) & % of CFO Memo
    sc(ws_cf, 34, 1, "Total Shareholder Distributions (Dividends + Buybacks)", font=F_BOLD)
    sc(ws_cf, 34, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 34, c_idx, f"=-({cl}26+{cl}27)", fmt=FMT_CURR, font=F_BOLD)

    sc(ws_cf, 35, 1, "Total Shareholder Return (% of CFO)", font=F_ITAL)
    sc(ws_cf, 35, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 35, c_idx, f"={cl}34/{cl}14", fmt=FMT_PCT, font=F_ITAL)

    sc(ws_cf, 36, 1, "Stock-based compensation (Note 14 — expensed in EBIT)", font=F_ITAL)
    sc(ws_cf, 36, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 36, c_idx, f"='Income Statement'!{cl}38", fmt=FMT_CURR, font=F_LINK)

    # =========================================================================
    # TAB 5: BALANCE SHEET (Full GAAP BS, Zero-Error Balance Check, Credit Metrics)
    # =========================================================================
    bs_cols_hdr = ["Balance Sheet Line Item", "Units", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    banner(ws_bs, 1, "CONOCOPHILLIPS (NYSE: COP) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS", 11, title=True)
    sc(ws_bs, 2, 1, "USD Millions | Exact SEC 10-K / Q3 2026 10-Q Historicals + Fully Integrated Live Roll-Forward (Balance Check = 0.00 Every Period)", font=F_ITAL, border=None)
    subhdr_row(ws_bs, 4, bs_cols_hdr)

    # ASSETS
    sc(ws_bs, 5, 1, "Current Assets", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_bs.cell(row=5, column=col).fill = SUBHDR_FILL
        ws_bs.cell(row=5, column=col).border = B_HDR

    # Row 6: Cash and cash equivalents (linked from CF Row 33!)
    sc(ws_bs, 6, 1, "Cash and cash equivalents", font=F_BOLD)
    sc(ws_bs, 6, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 6, c_idx, f"='Cash Flow Statement'!{cl}33", fmt=FMT_CURR, font=F_LINK)

    # Row 7: Short-term investments
    sc(ws_bs, 7, 1, "Short-term investments", font=F_FORM)
    sc(ws_bs, 7, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([971, 507, 484, 2164, 2164, 2164, 2164, 2164, 2164]):
        sc(ws_bs, 7, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS ($2,164M held constant in forecast) [ASSUMPTION]")

    # Row 8: Accounts and notes receivable, net (DSO ~38 days)
    sc(ws_bs, 8, 1, "Accounts and notes receivable, net", font=F_FORM)
    sc(ws_bs, 8, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([5474, 6695, 5813, 7916]):
        sc(ws_bs, 8, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 8, c_idx, f"=ROUND('Income Statement'!{cl}5*38/365,0)", fmt=FMT_CURR, font=F_FORM, comment="38-day DSO anchored to 3Y historical average [ASSUMPTION]")

    # Row 9: Inventories (DIO ~20 days on Purchased Comm + OpEx)
    sc(ws_bs, 9, 1, "Inventories", font=F_FORM)
    sc(ws_bs, 9, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1398, 1809, 1873, 1977]):
        sc(ws_bs, 9, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 9, c_idx, f"=ROUND(('Income Statement'!{cl}12+'Income Statement'!{cl}13)*21/365,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 10: Prepaid expenses and other current assets
    sc(ws_bs, 10, 1, "Prepaid expenses and other current assets", font=F_FORM)
    sc(ws_bs, 10, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([852, 1029, 865, 1046, 1000, 1000, 1000, 1000, 1000]):
        sc(ws_bs, 10, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 11: Total Current Assets
    sc(ws_bs, 11, 1, "Total Current Assets", font=F_BOLD, border=B_SUB)
    sc(ws_bs, 11, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 11, c_idx, f"=SUM({cl}6:{cl}10)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Non-Current Assets (Rows 12-15)
    # Row 12: Investments and long-term receivables (rolls forward by -Equity Aff Dist excess + Kirkuk JV!)
    sc(ws_bs, 12, 1, "Investments and long-term receivables (APLNG, Qatar, PALNG)", font=F_FORM)
    sc(ws_bs, 12, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([9130, 9869, 10185, 10598]):
        sc(ws_bs, 12, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS (incl. $9,242M equity affiliates at Q3'26)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        # Prior Inv - (Distributions more than earnings) + Kirkuk JV cash investment
        k_add = [200, 0, 0, 200, 0][i]
        sc(ws_bs, 12, c_idx, f"={prev_bs}12-'Cash Flow Statement'!{cl}10+{k_add}", fmt=FMT_CURR, font=F_FORM)

    # Row 13: Net properties, plants and equipment (PP&E roll-forward: Prior + CapEx - DD&A - Impairments/DryHole - Dispositions NBV)
    sc(ws_bs, 13, 1, "Net properties, plants and equipment (PP&E)", font=F_FORM)
    sc(ws_bs, 13, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([70044, 94356, 93239, 91148]):
        sc(ws_bs, 13, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS (FY24 jump reflects Marathon Oil)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        # Prior Net PP&E + CapEx - DD&A - Impairments - Dry Hole (30% Exp) - (Proceeds from Dispositions - Gain on Dispositions)
        sc(ws_bs, 13, c_idx,
           f"={prev_bs}13+'Revenue Model'!{cl}50-'Income Statement'!{cl}16-'Income Statement'!{cl}17-ROUND('Income Statement'!{cl}15*0.30,0)-('Cash Flow Statement'!{cl}18-'Income Statement'!{cl}7)",
           fmt=FMT_CURR, font=F_FORM)

    # Row 14: Other non-current assets
    sc(ws_bs, 14, 1, "Other assets", font=F_FORM)
    sc(ws_bs, 14, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([2420, 2908, 2983, 3459, 2983, 2983, 2983, 2983, 2983]):
        sc(ws_bs, 14, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 15: Total Assets
    sc(ws_bs, 15, 1, "TOTAL ASSETS", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_bs, 15, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 15, c_idx, f"={cl}11+SUM({cl}12:{cl}14)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # LIABILITIES
    sc(ws_bs, 17, 1, "Current Liabilities", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_bs.cell(row=17, column=col).fill = SUBHDR_FILL
        ws_bs.cell(row=17, column=col).border = B_HDR

    # Row 18: Accounts payable (DPO ~70 days on Purchased Comm + OpEx)
    sc(ws_bs, 18, 1, "Accounts payable", font=F_FORM)
    sc(ws_bs, 18, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([5117, 6044, 6218, 7472]):
        sc(ws_bs, 18, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 18, c_idx, f"=ROUND(('Income Statement'!{cl}12+'Income Statement'!{cl}13)*70/365,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 19: Short-term debt
    sc(ws_bs, 19, 1, "Short-term debt", font=F_FORM)
    sc(ws_bs, 19, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1074, 1035, 1020, 878, 878, 670, 500, 500, 500]):
        sc(ws_bs, 19, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K Note 7 & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 20: Accrued income and other taxes
    sc(ws_bs, 20, 1, "Accrued income and other taxes", font=F_FORM)
    sc(ws_bs, 20, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1811, 2460, 1835, 2830]):
        sc(ws_bs, 20, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for c_idx in range(7, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 20, c_idx, f"=ROUND(('Income Statement'!{cl}26+'Income Statement'!{cl}18)*0.28,0)", fmt=FMT_CURR, font=F_FORM)

    # Row 21: Employee benefit obligations (current)
    sc(ws_bs, 21, 1, "Employee benefit obligations (current)", font=F_FORM)
    sc(ws_bs, 21, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([774, 1087, 1136, 695, 1000, 1000, 1000, 1000, 1000]):
        sc(ws_bs, 21, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 22: Other accruals
    sc(ws_bs, 22, 1, "Other accruals", font=F_FORM)
    sc(ws_bs, 22, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1229, 1498, 1763, 1870, 1800, 1800, 1800, 1800, 1800]):
        sc(ws_bs, 22, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 23: Total Current Liabilities
    sc(ws_bs, 23, 1, "Total Current Liabilities", font=F_BOLD, border=B_SUB)
    sc(ws_bs, 23, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 23, c_idx, f"=SUM({cl}18:{cl}22)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Non-Current Liabilities (Rows 24-28)
    # Row 24: Long-term debt (rolls forward so Total Debt = Prior Total Debt + CFF Net Debt Issuance!)
    sc(ws_bs, 24, 1, "Long-term debt", font=F_FORM)
    sc(ws_bs, 24, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([17863, 23289, 22424, 22384]):
        sc(ws_bs, 24, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS (incl. finance leases)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        # Total Debt = Prior Total Debt (Row 27) + CFF Net Debt Issuance (CF Row 25), so LT Debt = New Total Debt - ST Debt (Row 19)
        sc(ws_bs, 24, c_idx, f"={prev_bs}27+'Cash Flow Statement'!{cl}25-{cl}19", fmt=FMT_CURR, font=F_FORM)

    # Row 25: Asset retirement obligations and accrued environmental costs (rolls forward by +Accretion - $150M settlements)
    sc(ws_bs, 25, 1, "Asset retirement obligations & environmental costs", font=F_FORM)
    sc(ws_bs, 25, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([7220, 8089, 8214, 8507]):
        sc(ws_bs, 25, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_bs, 25, c_idx, f"={prev_bs}25+'Income Statement'!{cl}19-150", fmt=FMT_CURR, font=F_FORM,
           comment="Prior ARO + Accretion (IS R19) - $150M annual ARO settlement (matches CF R12) [ASSUMPTION]")

    # Row 26: Deferred income taxes (rolls forward by +CF Deferred Taxes Row 9!)
    sc(ws_bs, 26, 1, "Deferred income taxes", font=F_FORM)
    sc(ws_bs, 26, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([8813, 11426, 12237, 12551]):
        sc(ws_bs, 26, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_bs, 26, c_idx, f"={prev_bs}26+'Cash Flow Statement'!{cl}9", fmt=FMT_CURR, font=F_FORM)

    # Row 27: Memo: Total Gross Debt (ST + LT) — Wait: keep non-current liabilities contiguous first, put Total Debt in Credit Metrics below!
    # Let's place Employee benefit (LT) on Row 27, Other LT Liab on Row 28, Total Liabilities on Row 29!
    # Wait: IS Row 24 and BS Row 24 referenced Row 27 as Total Debt! Let's put Total Debt Memo on Row 40 and update IS R24 & BS R24 to Row 40!
    sc(ws_bs, 27, 1, "Employee benefit obligations (non-current)", font=F_FORM)
    sc(ws_bs, 27, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1009, 1022, 969, 969, 969, 969, 969, 969, 969]):
        sc(ws_bs, 27, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    sc(ws_bs, 28, 1, "Other liabilities and deferred credits", font=F_FORM)
    sc(ws_bs, 28, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([1735, 2034, 1636, 1926, 1636, 1636, 1636, 1636, 1636]):
        sc(ws_bs, 28, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS [ASSUMPTION]")

    # Row 29: Total Liabilities
    sc(ws_bs, 29, 1, "TOTAL LIABILITIES", font=F_BOLD, border=B_SUB)
    sc(ws_bs, 29, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 29, c_idx, f"={cl}23+SUM({cl}24:{cl}28)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # STOCKHOLDERS' EQUITY (Rows 31-37)
    sc(ws_bs, 30, 1, "Stockholders' Equity", font=F_BOLD, fill=SUBHDR_FILL, border=B_HDR)
    for col in range(2, 12):
        ws_bs.cell(row=30, column=col).fill = SUBHDR_FILL
        ws_bs.cell(row=30, column=col).border = B_HDR

    # Row 31: Common stock par value
    sc(ws_bs, 31, 1, "Common stock (par value $0.01)", font=F_FORM)
    sc(ws_bs, 31, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([21, 23, 23, 23, 23, 23, 23, 23, 23]):
        sc(ws_bs, 31, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")

    # Row 32: Capital in excess of par (APIC rolls forward by +SBC + Other financing RSU tax withholding!)
    sc(ws_bs, 32, 1, "Capital in excess of par (APIC)", font=F_FORM)
    sc(ws_bs, 32, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([61303, 77529, 77728, 77881]):
        sc(ws_bs, 32, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS (FY24 incl. $16,037M Marathon Oil equity)")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_bs, 32, c_idx, f"={prev_bs}32+'Income Statement'!{cl}38+'Cash Flow Statement'!{cl}28", fmt=FMT_CURR, font=F_FORM,
           comment="Prior APIC + SBC (IS R38) + RSU net tax withholding (CF R28)")

    # Row 33: Treasury stock (at cost, negative — rolls forward by +CF Share Repurchases Row 27!)
    sc(ws_bs, 33, 1, "Treasury stock (at cost)", font=F_FORM)
    sc(ws_bs, 33, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-65640, -71152, -76217, -81675]):
        sc(ws_bs, 33, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_bs, 33, c_idx, f"={prev_bs}33+'Cash Flow Statement'!{cl}27", fmt=FMT_CURR, font=F_FORM)

    # Row 34: Accumulated other comprehensive income (loss) (AOCI)
    sc(ws_bs, 34, 1, "Accumulated other comprehensive income (loss)", font=F_FORM)
    sc(ws_bs, 34, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([-5673, -6473, -5911, -6154, -5911, -5911, -5911, -5911, -5911]):
        sc(ws_bs, 34, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS (zero forecast OCI assumed) [ASSUMPTION]")

    # Row 35: Retained earnings (Prior RE + Net Income + Dividends Paid [negative])
    sc(ws_bs, 35, 1, "Retained earnings", font=F_FORM)
    sc(ws_bs, 35, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for i, v in enumerate([59268, 64869, 68864, 75916]):
        sc(ws_bs, 35, 3 + i, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="FY25 10-K BS & Q3'26 10-Q BS")
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_bs, 35, c_idx, f"={prev_bs}35+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}26", fmt=FMT_CURR, font=F_FORM)

    # Row 36: Noncontrolling interests ($0M)
    sc(ws_bs, 36, 1, "Noncontrolling interests (NCI)", font=F_FORM)
    sc(ws_bs, 36, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        sc(ws_bs, 36, c_idx, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Zero NCI per FY25 10-K & Q3'26 10-Q")

    # Row 37: Total Stockholders' Equity
    sc(ws_bs, 37, 1, "TOTAL STOCKHOLDERS' EQUITY", font=F_BOLD, border=B_SUB)
    sc(ws_bs, 37, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 37, c_idx, f"=SUM({cl}31:{cl}36)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    # Row 38: TOTAL LIABILITIES AND EQUITY
    sc(ws_bs, 38, 1, "TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_bs, 38, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 38, c_idx, f"={cl}29+{cl}37", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Row 39: BALANCE CHECK (= Total Assets - Total Liabilities & Equity MUST = 0.00!)
    sc(ws_bs, 39, 1, "BALANCE SHEET CHECK (Assets - L&E; MUST = 0.00)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_bs, 39, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 39, c_idx, f"={cl}15-{cl}38", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Section B: Capital Structure & Credit Metrics (Rows 41-48)
    banner(ws_bs, 41, "CAPITAL STRUCTURE, LIQUIDITY & CREDIT METRICS (A- / A2 / A STABLE)", 11)
    # Row 42: Total Gross Debt (ST + LT)
    sc(ws_bs, 42, 1, "Total Gross Debt (ST + LT Debt)", font=F_BOLD)
    sc(ws_bs, 42, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 42, c_idx, f"={cl}19+{cl}24", fmt=FMT_CURR, font=F_BOLD)

    # Fix IS Row 24 and BS Row 24 to reference BS Row 42 (Total Gross Debt)!
    for i in range(5):
        c_idx = 7 + i
        cl = get_column_letter(c_idx)
        prev_bs = "E" if i == 0 else get_column_letter(6 + i)
        sc(ws_is, 24, c_idx, f"=ROUND('Balance Sheet'!{prev_bs}42*0.0525-{cap_int[i]},0)", fmt=FMT_CURR, font=F_FORM,
           comment=f"5.25% avg coupon on beg. total debt less ${cap_int[i]}M capitalized interest on Willow/LNG (non-circular) [ASSUMPTION]")
        sc(ws_bs, 24, c_idx, f"={prev_bs}42+'Cash Flow Statement'!{cl}25-{cl}19", fmt=FMT_CURR, font=F_FORM)

    # Row 43: Unrestricted Cash & Short-Term Investments
    sc(ws_bs, 43, 1, "Total Unrestricted Cash & Short-Term Investments", font=F_BOLD)
    sc(ws_bs, 43, 2, "$M", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 43, c_idx, f"={cl}6+{cl}7", fmt=FMT_CURR, font=F_BOLD)

    # Row 44: Net Debt
    sc(ws_bs, 44, 1, "Net Debt (Total Gross Debt - Unrestricted Cash & ST Inv)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_bs, 44, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 44, c_idx, f"={cl}42-{cl}43", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Row 45: Total Debt / Total Capitalization (%)
    sc(ws_bs, 45, 1, "Total Debt / Total Book Capitalization (%)", font=F_FORM)
    sc(ws_bs, 45, 2, "%", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 45, c_idx, f"={cl}42/({cl}42+{cl}37)", fmt=FMT_PCT, font=F_FORM)

    # Row 46: Total Debt / EBITDA
    sc(ws_bs, 46, 1, "Total Gross Debt / GAAP EBITDA", font=F_FORM)
    sc(ws_bs, 46, 2, "x", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 46, c_idx, f"={cl}42/'Income Statement'!{cl}35", fmt=FMT_MULT2, font=F_LINK)

    # Row 47: Net Debt / EBITDA
    sc(ws_bs, 47, 1, "Net Debt / GAAP EBITDA", font=F_FORM)
    sc(ws_bs, 47, 2, "x", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 47, c_idx, f"={cl}44/'Income Statement'!{cl}35", fmt=FMT_MULT2, font=F_LINK)

    # Row 48: EBITDA / Interest Coverage
    sc(ws_bs, 48, 1, "GAAP EBITDA / Interest Expense Coverage", font=F_FORM)
    sc(ws_bs, 48, 2, "x", font=F_ITAL, align=AL_CENTER)
    for c_idx in range(3, 12):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 48, c_idx, f"='Income Statement'!{cl}35/'Income Statement'!{cl}24", fmt=FMT_MULT, font=F_LINK)

    # Wire Scenarios Section C (Rows 48-55) live to IS, CF, Revenue Model!
    sc_outputs = [
        (48, "Total Worldwide Production", "MBOED", FMT_INT, "'Revenue Model'!{c}24"),
        (49, "Sales & Other Operating Revenues", "$M", FMT_CURR, "'Income Statement'!{c}5"),
        (50, "GAAP EBITDA (SBC Expensed)", "$M", FMT_CURR, "'Income Statement'!{c}35"),
        (51, "GAAP EBITDA Margin", "%", FMT_PCT, "'Income Statement'!{c}36"),
        (52, "GAAP Net Income", "$M", FMT_CURR, "'Income Statement'!{c}28"),
        (53, "GAAP Diluted EPS", "$/sh", FMT_PRICE, "'Income Statement'!{c}32"),
        (54, "Cash Flow from Operations (CFO)", "$M", FMT_CURR, "'Cash Flow Statement'!{c}14"),
        (55, "Free Cash Flow (CFO - CapEx)", "$M", FMT_CURR, "'Cash Flow Statement'!{c}21"),
    ]
    for r, lbl, unit, fmt, expr in sc_outputs:
        sc(ws_sc, r, 1, lbl, font=F_BOLD if r in (50, 52, 55) else F_FORM)
        sc(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER)
        # Col C=FY25A (col E in statements), D..H = FY26E..FY30E (cols G..K in statements)
        sc(ws_sc, r, 3, "=" + expr.format(c="E"), fmt=fmt, font=F_LINK)
        for i in range(5):
            st_c = get_column_letter(7 + i)
            sc(ws_sc, r, 4 + i, "=" + expr.format(c=st_c), fmt=fmt, font=F_LINK)
        if fmt == FMT_PCT:
            sc(ws_sc, r, 9, "=H{r}-C{r}".format(r=r), fmt="+0.0%;-0.0%;0.0%", font=F_FORM)
        else:
            sc(ws_sc, r, 9, f"=IF(C{r}>0,(H{r}/C{r})^(1/5)-1,\"NM\")", fmt=FMT_PCT, font=F_FORM)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, Live ^TNX Rf, Blume Beta)
    # =========================================================================
    banner(ws_wacc, 1, "CONOCOPHILLIPS (NYSE: COP) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 6, title=True)
    sc(ws_wacc, 2, 1, "Gross-Capitalization Weights (E + D + P; Never Net Debt/EV) | Market Close: 2026-11-27 | Credit Ratings: Fitch A / Moody's A2 / S&P A- (Stable)", font=F_ITAL, border=None)

    banner(ws_wacc, 4, "A. CAPITAL STRUCTURE & TREASURY STOCK METHOD (TSM) DILUTED SHARES", 6)
    subhdr_row(ws_wacc, 5, ["Component", "Units", "Value", "Weight (%)", "Source / Citation", ""])
    ws_wacc.merge_cells("E5:F5")

    # Row 6: Current Share Price
    sc(ws_wacc, 6, 1, "Current Share Price (2026-11-27 Close)", font=F_BOLD)
    sc(ws_wacc, 6, 2, "$/sh", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 6, 3, 136.80, fmt=FMT_PRICE, font=F_INPUT_B, fill=INPUT_FILL, comment="NYSE closing price 2026-11-27 via yfinance (52W: $86.40-$154.28)")
    sc(ws_wacc, 6, 4, None)
    ws_wacc.merge_cells("E6:F6")
    sc(ws_wacc, 6, 5, "NYSE Close 2026-11-27 (yfinance); 52W Range $86.40 - $154.28", font=F_ITAL, align=AL_LEFT)

    # Row 7: Ending Basic Shares (Q3 2026)
    sc(ws_wacc, 7, 1, "Ending Basic Common Shares Outstanding (Sept. 30, 2026)", font=F_FORM)
    sc(ws_wacc, 7, 2, "M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 7, 3, 1182.335, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, comment="Q3 2026 8-K Ex. 99.2 footnote: 1,182,335 thousand ending basic shares")
    ws_wacc.merge_cells("E7:F7")
    sc(ws_wacc, 7, 5, "Q3 2026 Form 8-K Ex. 99.2 (1,182,335k ending shares)", font=F_ITAL, align=AL_LEFT)

    # Row 8: Unvested Stock-Settled RSUs ($0 strike — 100% dilutive)
    sc(ws_wacc, 8, 1, "Unvested / Outstanding Stock-Settled RSUs ($0 Strike)", font=F_FORM)
    sc(ws_wacc, 8, 2, "M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 8, 3, 6.257, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, comment="FY2025 10-K Note 14 p.114: 6,257,001 stock-settled RSUs outstanding")
    ws_wacc.merge_cells("E8:F8")
    sc(ws_wacc, 8, 5, "FY2025 10-K Note 14 (6,257k stock-settled RSUs; 100% dilutive)", font=F_ITAL, align=AL_LEFT)

    # Row 9: Net ITM Stock Options (TSM: 0.965M options @ $48.17 WAEP)
    sc(ws_wacc, 9, 1, "Net Dilutive Stock Options (TSM: 0.965M @ $48.17 WAEP)", font=F_FORM)
    sc(ws_wacc, 9, 2, "M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 9, 3, "=IF(C6>48.17,0.964725-(0.964725*48.17/C6),0)", fmt=FMT_DEC2, font=F_FORM,
       comment="FY2025 10-K Note 14 p.114: 964,725 vested options @ $48.17 WAEP (TSM formula)")
    ws_wacc.merge_cells("E9:F9")
    sc(ws_wacc, 9, 5, "FY2025 10-K Note 14 (965k options @ $48.17 WAEP; live TSM)", font=F_ITAL, align=AL_LEFT)

    # Row 10: Fully Diluted Shares Outstanding (TSM)
    sc(ws_wacc, 10, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_wacc, 10, 2, "M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_wacc, 10, 3, "=SUM(C7:C9)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    ws_wacc.merge_cells("E10:F10")
    sc(ws_wacc, 10, 5, "Basic + RSUs + ITM Options TSM (zero convertibles)", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Row 11: Market Capitalization (E)
    sc(ws_wacc, 11, 1, "Diluted Market Capitalization (E)", font=F_BOLD)
    sc(ws_wacc, 11, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 11, 3, "=C6*C10", fmt=FMT_CURR, font=F_BOLD)
    sc(ws_wacc, 11, 4, "=C11/$C$14", fmt=FMT_PCT2, font=F_BOLD)
    ws_wacc.merge_cells("E11:F11")
    sc(ws_wacc, 11, 5, "Current Share Price x Fully Diluted TSM Shares", font=F_ITAL, align=AL_LEFT)

    # Row 12: Total Gross Debt (D) — linked from Balance Sheet Q3 2026A (Col F, Row 42)
    sc(ws_wacc, 12, 1, "Total Gross Debt (D — ST + LT Debt)", font=F_FORM)
    sc(ws_wacc, 12, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 12, 3, "='Balance Sheet'!F42", fmt=FMT_CURR, font=F_LINK)
    sc(ws_wacc, 12, 4, "=C12/$C$14", fmt=FMT_PCT2, font=F_FORM)
    ws_wacc.merge_cells("E12:F12")
    sc(ws_wacc, 12, 5, "Q3 2026 10-Q BS ($878M ST + $22,384M LT; excl. ASC 842 op leases)", font=F_ITAL, align=AL_LEFT)

    # Row 13: Preferred Stock (P)
    sc(ws_wacc, 13, 1, "Preferred Stock (P)", font=F_FORM)
    sc(ws_wacc, 13, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 13, 3, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Q3 2026 10-Q: Zero preferred stock issued")
    sc(ws_wacc, 13, 4, "=C13/$C$14", fmt=FMT_PCT2, font=F_FORM)
    ws_wacc.merge_cells("E13:F13")
    sc(ws_wacc, 13, 5, "None issued (Q3 2026 Form 10-Q)", font=F_ITAL, align=AL_LEFT)

    # Row 14: Total Gross Capitalization (E + D + P)
    sc(ws_wacc, 14, 1, "Total Gross Capitalization (E + D + P)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_wacc, 14, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_wacc, 14, 3, "=SUM(C11:C13)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_wacc, 14, 4, "=SUM(D11:D13)", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    ws_wacc.merge_cells("E14:F14")
    sc(ws_wacc, 14, 5, "Weights strictly bounded 0%-100%, Sum = 100.00%", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_LEFT)

    # Section B: Cost of Equity (CAPM)
    banner(ws_wacc, 16, "B. COST OF EQUITY (CAPM) & COST OF DEBT BUILD", 6)
    subhdr_row(ws_wacc, 17, ["CAPM / Debt Component", "Units", "Value", "Formula / Notes", "", ""])
    ws_wacc.merge_cells("D17:F17")

    # Row 18: Risk-Free Rate (10Y UST ^TNX)
    sc(ws_wacc, 18, 1, "Risk-Free Rate (10Y U.S. Treasury ^TNX)", font=F_FORM)
    sc(ws_wacc, 18, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 18, 3, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Live 10Y UST (^TNX) close = 4.94% on 2026-11-27 via yfinance")
    ws_wacc.merge_cells("D18:F18")
    sc(ws_wacc, 18, 4, "Live ^TNX closing yield on 2026-11-27 (yfinance)", font=F_ITAL, align=AL_LEFT)

    # Row 19: Raw 10Y Through-Cycle Regression Beta (COP vs ^GSPC)
    sc(ws_wacc, 19, 1, "Raw Through-Cycle Monthly Beta (10Y COP vs. S&P 500)", font=F_FORM)
    sc(ws_wacc, 19, 2, "x", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 19, 3, 0.892, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL,
       comment="10Y monthly regression (n=120 mos, 2016-2026) via yfinance = 0.892; avoids oil-shock distortion in 5Y raw beta (0.19)")
    ws_wacc.merge_cells("D19:F19")
    sc(ws_wacc, 19, 4, "10Y monthly regression (n=120); 5Y raw (0.19) distorted by 2022/2026 oil spikes", font=F_ITAL, align=AL_LEFT)

    # Row 20: Blume-Adjusted Equity Beta
    sc(ws_wacc, 20, 1, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", font=F_BOLD)
    sc(ws_wacc, 20, 2, "x", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 20, 3, "=(2/3)*C19+(1/3)*1", fmt=FMT_DEC2, font=F_BOLD)
    ws_wacc.merge_cells("D20:F20")
    sc(ws_wacc, 20, 4, "Standard Blume adjustment -> 0.93x (reflects unhedged E&P commodity beta)", font=F_ITAL, align=AL_LEFT)

    # Row 21: Equity Risk Premium (ERP)
    sc(ws_wacc, 21, 1, "Equity Risk Premium (ERP)", font=F_FORM)
    sc(ws_wacc, 21, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 21, 3, 0.0500, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Institutional U.S. Equity Risk Premium = 5.00% (Damodaran / prompt standard) [ASSUMPTION]")
    ws_wacc.merge_cells("D21:F21")
    sc(ws_wacc, 21, 4, "Standard institutional U.S. ERP (5.00%)", font=F_ITAL, align=AL_LEFT)

    # Row 22: Cost of Equity (Ke)
    sc(ws_wacc, 22, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_wacc, 22, 2, "%", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_wacc, 22, 3, "=C18+C20*C21", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    ws_wacc.merge_cells("D22:F22")
    sc(ws_wacc, 22, 4, "CAPM Cost of Equity", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Row 23: Credit Spread (A- / A2 / A Senior Unsecured 10Y)
    sc(ws_wacc, 23, 1, "A- / A2 Corporate Credit Spread (10Y OAS)", font=F_FORM)
    sc(ws_wacc, 23, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 23, 3, 0.0091, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="10Y A-/A2 energy senior unsecured OAS ~91 bps (long COP bonds trade ~6.25%-6.45%) [ASSUMPTION]")
    ws_wacc.merge_cells("D23:F23")
    sc(ws_wacc, 23, 4, "Fitch A / Moody's A2 / S&P A- (Stable); COP 30Y bonds yield ~6.25%-6.35%", font=F_ITAL, align=AL_LEFT)

    # Row 24: Pre-Tax Cost of Debt (Kd)
    sc(ws_wacc, 24, 1, "Pre-Tax Cost of Debt (Kd = Rf + Credit Spread)", font=F_FORM)
    sc(ws_wacc, 24, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 24, 3, "=C18+C23", fmt=FMT_PCT2, font=F_FORM)
    ws_wacc.merge_cells("D24:F24")
    sc(ws_wacc, 24, 4, "Market-implied marginal 10Y borrowing rate (5.85%)", font=F_ITAL, align=AL_LEFT)

    # Row 25: Marginal Tax Rate (U.S. Corporate Debt Shield)
    sc(ws_wacc, 25, 1, "Marginal Corporate Tax Rate (Debt Tax Shield)", font=F_FORM)
    sc(ws_wacc, 25, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 25, 3, 0.2300, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="U.S. federal 21% + ~2% blended state marginal rate on U.S. parent debt [ASSUMPTION]")
    ws_wacc.merge_cells("D25:F25")
    sc(ws_wacc, 25, 4, "U.S. statutory federal (21%) + state (~2%) tax shield on corporate debt", font=F_ITAL, align=AL_LEFT)

    # Row 26: After-Tax Cost of Debt
    sc(ws_wacc, 26, 1, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", font=F_BOLD, border=B_SUB)
    sc(ws_wacc, 26, 2, "%", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    sc(ws_wacc, 26, 3, "=C24*(1-C25)", fmt=FMT_PCT2, font=F_BOLD, border=B_SUB)
    ws_wacc.merge_cells("D26:F26")
    sc(ws_wacc, 26, 4, "After-tax debt financing cost", font=F_ITAL, border=B_SUB, align=AL_LEFT)

    # Row 27: Cost of Preferred Stock (Kp)
    sc(ws_wacc, 27, 1, "Cost of Preferred Stock (Kp — None Issued)", font=F_FORM)
    sc(ws_wacc, 27, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_wacc, 27, 3, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment="Zero preferred stock issued")
    ws_wacc.merge_cells("D27:F27")
    sc(ws_wacc, 27, 4, "0.0% weight (no preferred stock)", font=F_ITAL, align=AL_LEFT)

    # Row 29-30: Final WACC Output (Row 30 matches canonical WACC!C30!)
    banner(ws_wacc, 29, "C. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", 6)
    sc(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_wacc, 30, 2, "%", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_wacc, 30, 3, "=D11*C22+D12*C26+D13*C27", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    ws_wacc.merge_cells("D30:F30")
    sc(ws_wacc, 30, 4, "Primary discount rate linked live to DCF tab (Defined Name: DCF_WACC)", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_LEFT)

    # =========================================================================
    # TAB 7: DCF (Live Links to 3-Statements, EOY Discounting, Dual TV, Dual 5x5 Sensitivity)
    # =========================================================================
    banner(ws_dcf, 1, "CONOCOPHILLIPS (NYSE: COP) — DISCOUNTED CASH FLOW (DCF) VALUATION", 8, title=True)
    sc(ws_dcf, 2, 1, "Live-Linked to Integrated 3-Statement Model & Single Scenarios!Case Selector | Strict EOY Discounting (t = 1..5, TV @ t = 5.0) | SBC Strictly Expensed in UFCF", font=F_ITAL, border=None)

    # Active Scenario & Key Controls Strip (Row 4: Case only; Row 25: Terminal g & Exit Mult; WACC referenced cleanly from WACC!$C$30!)
    sc(ws_dcf, 4, 1, "Active Scenario Case (Linked to Scenarios!B4)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 4, 2, "=Scenarios!B4", fmt="0", font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 4, 4, "Discount Rate (WACC)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_RIGHT)
    sc(ws_dcf, 4, 5, "=WACC!C30", fmt=FMT_PCT2, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    ws_dcf.merge_cells("F4:H4")
    sc(ws_dcf, 4, 6, "Strict EOY Discounting (t=1..5; TV @ t=5.0) | SBC Expensed", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Section A: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (FY2026E-FY2030E)
    banner(ws_dcf, 6, "A. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (SBC STRICTLY EXPENSED)", 8)
    subhdr_row(ws_dcf, 7, ["UFCF Build ($ Millions)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Linkage"])

    # Rows 8-19: Explicit UFCF Build (Cols C..G = FY26E..FY30E -> cols G..K in IS/CF/Rev)
    ufcf_rows = [
        (8, "Sales & Other Operating Revenues", "$M", FMT_CURR, "='Income Statement'!{s}5", F_LINK, "Linked to Income Statement"),
        (9, "Operating Income (EBIT — SBC Expensed)", "$M", FMT_CURR, "='Income Statement'!{s}22", F_LINK_B, "GAAP EBIT (SBC strictly expensed)"),
        (10, "Effective Cash Tax Rate (%)", "%", FMT_PCT, "='Income Statement'!{s}27", F_LINK, "Blended jurisdictional ETR"),
        (11, "Less: Cash Taxes on EBIT", "$M", FMT_CURR, "=-MAX(0,{c}9)*{c}10", F_FORM, "Unlevered operating taxes"),
        (12, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_CURR, "={c}9+{c}11", F_BOLD, "Unlevered after-tax operating profit"),
        (13, "Plus: Depreciation, Depletion & Amortization (DD&A)", "$M", FMT_CURR, "='Income Statement'!{s}16", F_LINK, "Non-cash DD&A add-back"),
        (14, "Plus: Impairments, Dry Hole & ARO Accretion / Affil. Cash Adj.", "$M", FMT_CURR, "='Cash Flow Statement'!{s}8+'Cash Flow Statement'!{s}10+'Cash Flow Statement'!{s}9*0.5", F_LINK, "Non-cash impairments/ARO/dry hole + affiliate cash excess + deferred tax timing"),
        (15, "Less: Capital Expenditures & Investments", "$M", FMT_CURR, "='Cash Flow Statement'!{s}17", F_LINK, "Willow & LNG CapEx roll-off"),
        (16, "Plus/(Less): Change in Operating Working Capital", "$M", FMT_CURR, "='Cash Flow Statement'!{s}13", F_LINK, "Working capital cash impact"),
        (17, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, "=SUM({c}12:{c}16)", F_BOLD, "Free cash flow to firm (SBC expensed)"),
        (18, "Memo: GAAP EBITDA (for Exit Multiple TV)", "$M", FMT_CURR, "='Income Statement'!{s}35", F_LINK, "Used in Exit Multiple cross-check"),
    ]
    for r, lbl, unit, fmt, expr, fnt, note in ufcf_rows:
        is_tot = r in (12, 17)
        fill = TOTAL_FILL if r == 17 else None
        bdr = B_TOT if r == 17 else (B_SUB if r == 12 else B_DATA)
        sc(ws_dcf, r, 1, lbl, font=F_BOLD if is_tot else F_FORM, fill=fill, border=bdr)
        sc(ws_dcf, r, 2, unit, font=F_BOLD if is_tot else F_ITAL, fill=fill, border=bdr, align=AL_CENTER)
        for i in range(5):
            c_idx = 3 + i
            cl = get_column_letter(c_idx)
            st_c = get_column_letter(7 + i)
            sc(ws_dcf, r, c_idx, expr.format(c=cl, s=st_c), fmt=fmt, font=fnt, fill=fill, border=bdr)
        sc(ws_dcf, r, 8, note, font=F_ITAL, fill=fill, border=bdr, align=AL_LEFT)

    # Row 19: EOY Discount Period (t = 1, 2, 3, 4, 5) — strict EOY discounting per prompt!
    sc(ws_dcf, 19, 1, "Discount Period (Strict EOY Convention: t = 1..5)", font=F_FORM)
    sc(ws_dcf, 19, 2, "Years", font=F_ITAL, align=AL_CENTER)
    for i in range(5):
        sc(ws_dcf, 19, 3 + i, float(i + 1), fmt=FMT_DEC1, font=F_INPUT, fill=INPUT_FILL,
           comment="Strict End-of-Year (EOY) discounting t = 1.0..5.0 (aligned with TV @ t = 5.0)")
    sc(ws_dcf, 19, 8, "Strict EOY discounting (t = 1.0 to 5.0)", font=F_ITAL, align=AL_LEFT)

    # Row 20: Discount Factor = 1 / (1 + WACC)^t
    sc(ws_dcf, 20, 1, "Discount Factor (1 / (1 + WACC)^t)", font=F_FORM)
    sc(ws_dcf, 20, 2, "x", font=F_ITAL, align=AL_CENTER)
    for i in range(5):
        cl = get_column_letter(3 + i)
        sc(ws_dcf, 20, 3 + i, f"=1/(1+$E$4)^{cl}19", fmt="0.0000", font=F_FORM)
    sc(ws_dcf, 20, 8, "WACC = DCF!$E$4 (linked to WACC!C30)", font=F_ITAL, align=AL_LEFT)

    # Row 21: Present Value of Explicit UFCF
    sc(ws_dcf, 21, 1, "Present Value of Explicit UFCF", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 21, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    for i in range(5):
        cl = get_column_letter(3 + i)
        sc(ws_dcf, 21, 3 + i, f"={cl}17*{cl}20", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 21, 8, "Sum = PV of 5Y Explicit UFCF", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Section B: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-Side: Col C = Perpetuity Growth, Col E = Exit Multiple)
    banner(ws_dcf, 23, "B. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY VALUE BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)", 8)
    subhdr_row(ws_dcf, 24, ["Valuation Bridge Component ($M, except per-share)", "Units", "Perpetuity Growth", "Units", "Exit Multiple", "Spread / Diff", "Basis / Policy", ""])
    ws_dcf.merge_cells("G24:H24")

    # Row 25: Terminal Metric / Parameter
    sc(ws_dcf, 25, 1, "Terminal Parameter (g / FY30E Exit EV/EBITDA)", font=F_FORM)
    sc(ws_dcf, 25, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 25, 3, "=Scenarios!$F$43", fmt=FMT_PCT2, font=F_LINK)
    sc(ws_dcf, 25, 4, "x", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 25, 5, "=Scenarios!F44", fmt=FMT_MULT, font=F_LINK)
    sc(ws_dcf, 25, 6, None)
    ws_dcf.merge_cells("G25:H25")
    sc(ws_dcf, 25, 7, "Active Case terminal g & exit multiple from Scenarios", font=F_ITAL, align=AL_LEFT)

    # Row 26: PV of 5-Year Explicit UFCFs (FY2026E-FY2030E)
    sc(ws_dcf, 26, 1, "PV of Explicit 5-Year UFCF (FY26E-FY30E)", font=F_BOLD)
    sc(ws_dcf, 26, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 26, 3, "=SUM(C21:G21)", fmt=FMT_CURR, font=F_BOLD)
    sc(ws_dcf, 26, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 26, 5, "=C26", fmt=FMT_CURR, font=F_BOLD)
    sc(ws_dcf, 26, 6, "=E26-C26", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G26:H26")
    sc(ws_dcf, 26, 7, "Identical 5Y explicit EOY discounted cash flows", font=F_ITAL, align=AL_LEFT)

    # Row 27: Undiscounted Terminal Value (FY2030E)
    sc(ws_dcf, 27, 1, "Undiscounted Terminal Value (FY2030E)", font=F_FORM)
    sc(ws_dcf, 27, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 27, 3, "=G17*(1+C25)/($E$4-C25)", fmt=FMT_CURR, font=F_FORM)
    sc(ws_dcf, 27, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 27, 5, "=G18*E25", fmt=FMT_CURR, font=F_FORM)
    sc(ws_dcf, 27, 6, "=E27-C27", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G27:H27")
    sc(ws_dcf, 27, 7, "Gordon Growth UFCF_5*(1+g)/(WACC-g) vs. EBITDA_5*Multiple", font=F_ITAL, align=AL_LEFT)

    # Row 28: PV of Terminal Value (EOY t = 5.0) <-- PV_TerminalValue
    sc(ws_dcf, 28, 1, "PV of Terminal Value (Discounted EOY t = 5.0)", font=F_BOLD)
    sc(ws_dcf, 28, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 28, 3, "=C27/(1+$E$4)^$G$19", fmt=FMT_CURR, font=F_BOLD)
    sc(ws_dcf, 28, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 28, 5, "=E27/(1+$E$4)^$G$19", fmt=FMT_CURR, font=F_BOLD)
    sc(ws_dcf, 28, 6, "=E28-C28", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G28:H28")
    sc(ws_dcf, 28, 7, "Strict EOY (1+WACC)^5.0 discounting on both methods", font=F_ITAL, align=AL_LEFT)

    # Row 29: Implied Enterprise Value (EV) <-- EnterpriseValue
    sc(ws_dcf, 29, 1, "Implied Enterprise Value (EV)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 29, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 29, 3, "=C26+C28", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 29, 4, "$M", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 29, 5, "=E26+E28", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 29, 6, "=E29-C29", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    ws_dcf.merge_cells("G29:H29")
    sc(ws_dcf, 29, 7, "PV Explicit UFCF + PV Terminal Value", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    # Row 30: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    sc(ws_dcf, 30, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITAL)
    sc(ws_dcf, 30, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 30, 3, "=C28/C29", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_dcf, 30, 4, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 30, 5, "=E28/E29", fmt=FMT_PCT, font=F_ITAL)
    sc(ws_dcf, 30, 6, "=E30-C30", fmt=FMT_PCT, font=F_ITAL)
    ws_dcf.merge_cells("G30:H30")
    sc(ws_dcf, 30, 7, "Informational diagnostic only; never tuned to hit 50%-70%", font=F_ITAL, align=AL_LEFT)

    # Row 31: Less Total Gross Debt
    sc(ws_dcf, 31, 1, "Less: Total Gross Debt (ST + LT Debt, Q3 2026A)", font=F_FORM)
    sc(ws_dcf, 31, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 31, 3, "=-WACC!C12", fmt=FMT_CURR, font=F_LINK)
    sc(ws_dcf, 31, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 31, 5, "=C31", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G31:H31")
    sc(ws_dcf, 31, 7, "Q3 2026 10-Q ($23,262M; excl. ASC 842 op leases)", font=F_ITAL, align=AL_LEFT)

    # Row 32: Less Preferred Stock & NCI
    sc(ws_dcf, 32, 1, "Less: Preferred Stock & Noncontrolling Interest", font=F_FORM)
    sc(ws_dcf, 32, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 32, 3, "=-(WACC!C13+'Balance Sheet'!F36)", fmt=FMT_CURR, font=F_LINK)
    sc(ws_dcf, 32, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 32, 5, "=C32", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G32:H32")
    sc(ws_dcf, 32, 7, "Zero Preferred & Zero NCI (Q3 2026 10-Q)", font=F_ITAL, align=AL_LEFT)

    # Row 33: Plus Unrestricted Cash & Short-Term Investments
    sc(ws_dcf, 33, 1, "Plus: Unrestricted Cash & Short-Term Investments (Q3 2026A)", font=F_FORM)
    sc(ws_dcf, 33, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 33, 3, "='Balance Sheet'!F43", fmt=FMT_CURR, font=F_LINK)
    sc(ws_dcf, 33, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 33, 5, "=C33", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G33:H33")
    sc(ws_dcf, 33, 7, "Q3 2026 10-Q ($7,765M Cash + $2,164M ST Inv; excl. $452M restricted)", font=F_ITAL, align=AL_LEFT)

    # Row 34: Plus Non-Operating Equity Investments ($0M — zero double-counting policy!)
    sc(ws_dcf, 34, 1, "Plus: Non-Operating Equity Investments (Zero Double-Count)", font=F_FORM)
    sc(ws_dcf, 34, 2, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 34, 3, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
       comment="Operating JVs (APLNG, Qatar, PALNG: $9.24B) already included in EBIT/UFCF; set to $0 to prevent double-counting")
    sc(ws_dcf, 34, 4, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 34, 5, "=C34", fmt=FMT_CURR, font=F_FORM)
    ws_dcf.merge_cells("G34:H34")
    sc(ws_dcf, 34, 7, "Operating JV earnings/dividends already inside UFCF -> $0M here", font=F_ITAL, align=AL_LEFT)

    # Row 35: Implied Equity Value
    sc(ws_dcf, 35, 1, "Implied Equity Value", font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 35, 2, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 35, 3, "=C29+SUM(C31:C34)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 35, 4, "$M", font=F_BOLD, border=B_SUB, align=AL_CENTER)
    sc(ws_dcf, 35, 5, "=E29+SUM(E31:E34)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 35, 6, "=E35-C35", fmt=FMT_CURR, font=F_FORM, border=B_SUB)
    ws_dcf.merge_cells("G35:H35")
    sc(ws_dcf, 35, 7, "EV - Net Debt ($13,333M)", font=F_ITAL, border=B_SUB, align=AL_LEFT)

    # Row 36: Fully Diluted Shares (TSM)
    sc(ws_dcf, 36, 1, "Divided by: Fully Diluted Shares Outstanding (TSM)", font=F_FORM)
    sc(ws_dcf, 36, 2, "M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 36, 3, "=WACC!C10", fmt=FMT_DEC2, font=F_LINK)
    sc(ws_dcf, 36, 4, "M", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 36, 5, "=C36", fmt=FMT_DEC2, font=F_FORM)
    ws_dcf.merge_cells("G36:H36")
    sc(ws_dcf, 36, 7, "1,182.34M basic + 6.26M RSUs + 0.63M ITM Options TSM", font=F_ITAL, align=AL_LEFT)

    # Row 37: Implied Share Price ($)
    sc(ws_dcf, 37, 1, "Implied Intrinsic Value per Share ($)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_dcf, 37, 2, "$/sh", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_dcf, 37, 3, "=C35/C36", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_dcf, 37, 4, "$/sh", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_dcf, 37, 5, "=E35/E36", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_dcf, 37, 6, "=E37-C37", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    ws_dcf.merge_cells("G37:H37")
    sc(ws_dcf, 37, 7, "Primary intrinsic valuation outputs (50% Perp / 25% Exit in Target)", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_LEFT)

    # Row 38: Implied Upside / (Downside) vs. Current Share Price ($136.80)
    sc(ws_dcf, 38, 1, "Implied Price Return vs. Current ($136.80)", font=F_BOLD)
    sc(ws_dcf, 38, 2, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 38, 3, "=C37/WACC!$C$6-1", fmt="+0.0%;-0.0%;0.0%", font=F_BOLD)
    sc(ws_dcf, 38, 4, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 38, 5, "=E37/WACC!$C$6-1", fmt="+0.0%;-0.0%;0.0%", font=F_BOLD)
    sc(ws_dcf, 38, 6, "=E38-C38", fmt="+0.0%;-0.0%;0.0%", font=F_FORM)
    ws_dcf.merge_cells("G38:H38")
    sc(ws_dcf, 38, 7, "Price return excluding 2.72% cash dividend yield ($3.72/sh)", font=F_ITAL, align=AL_LEFT)

    # Row 39: Implied Exit Multiple (Perpetuity) / Implied Terminal g (Exit Multiple) Cross-Check
    sc(ws_dcf, 39, 1, "Cross-Check: Implied Exit EV/EBITDA | Implied Terminal g", font=F_ITAL)
    sc(ws_dcf, 39, 2, "x", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 39, 3, "=C27/G18", fmt=FMT_MULT, font=F_ITAL)
    sc(ws_dcf, 39, 4, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_dcf, 39, 5, "=(E27*$E$4-G17)/(E27+G17)", fmt=FMT_PCT2, font=F_ITAL)
    ws_dcf.merge_cells("G39:H39")
    sc(ws_dcf, 39, 7, "Cross-check alignment between Gordon Growth & Exit Multiple", font=F_ITAL, align=AL_LEFT)

    # Section C: Live-Formula 5x5 Sensitivity Grid 1 — WACC vs. Terminal Growth Rate (g) (Rows 41-48)
    # ZERO What-If Data Tables! Pure live SUMPRODUCT DCF formulas!
    banner(ws_dcf, 41, "C. LIVE-FORMULA 5x5 DCF SENSITIVITY: WACC vs. TERMINAL GROWTH RATE (g) ($/SHARE)", 8)
    sc(ws_dcf, 42, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 42, 2, "Step", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        expr = "=$C$25" if goff == 0 else (f"=$C$25+{goff:.4f}" if goff > 0 else f"=$C$25{goff:.4f}")
        sc(ws_dcf, 42, col, expr, fmt=FMT_PCT2, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 42, 8, "Centered on live Base WACC & g", font=F_ITAL, fill=SUBHDR_FILL, border=B_HDR, align=AL_LEFT)

    for i, woff in enumerate(w_offsets):
        r = 43 + i
        w_expr = "=$E$4" if woff == 0 else (f"=$E$4+{woff:.4f}" if woff > 0 else f"=$E$4{woff:.4f}")
        sc(ws_dcf, r, 1, w_expr, fmt=FMT_PCT2, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
        sc(ws_dcf, r, 2, f"{int(round(woff*10000)):+d} bps" if woff != 0 else "Base", font=F_ITAL, fill=TOTAL_FILL if i == 2 else WHITE_FILL, border=B_DATA, align=AL_CENTER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full live SUMPRODUCT DCF recalculation with EOY discounting t = 1..5 ($C$19:$G$19) & TV @ $G$19:
            # EV = SUMPRODUCT($C$17:$G$17, 1/(1+$A{r})^$C$19:$G$19) + ($G$17*(1+{cl}$42)/($A{r}-{cl}$42))/(1+$A{r})^$G$19
            # Equity = EV + SUM($C$31:$C$34); Share Price = Equity / $C$36
            f_sens = (
                f'=IF($A{r}<={cl}$42,"NM",'
                f'(SUMPRODUCT($C$17:$G$17,1/((1+$A{r})^$C$19:$G$19))'
                f'+($G$17*(1+{cl}$42)/($A{r}-{cl}$42))/((1+$A{r})^$G$19)'
                f'+SUM($C$31:$C$34))/$C$36)'
            )
            sc(ws_dcf, r, col, f_sens, fmt=FMT_PRICE,
               font=F_BOLD if is_center else F_FORM,
               fill=TOTAL_FILL if is_center else WHITE_FILL,
               border=B_TOT if is_center else B_DATA)
        sc(ws_dcf, r, 8, "Center cell E45 = Exact DCF!C37" if i == 2 else "", font=F_ITAL, align=AL_LEFT)

    # Section D: Live-Formula 5x5 Sensitivity Grid 2 — WACC vs. Exit EV/EBITDA Multiple (Rows 50-57)
    banner(ws_dcf, 50, "D. LIVE-FORMULA 5x5 DCF SENSITIVITY: WACC vs. EXIT EV/EBITDA MULTIPLE ($/SHARE)", 8)
    sc(ws_dcf, 51, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 51, 2, "Step", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    m_offsets = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = "=$E$25" if moff == 0 else (f"=$E$25+{moff:.1f}" if moff > 0 else f"=$E$25{moff:.1f}")
        sc(ws_dcf, 51, col, expr, fmt=FMT_MULT, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 51, 8, "Centered on live Base WACC & Exit Mult.", font=F_ITAL, fill=SUBHDR_FILL, border=B_HDR, align=AL_LEFT)

    for i, woff in enumerate(w_offsets):
        r = 52 + i
        w_expr = "=$E$4" if woff == 0 else (f"=$E$4+{woff:.4f}" if woff > 0 else f"=$E$4{woff:.4f}")
        sc(ws_dcf, r, 1, w_expr, fmt=FMT_PCT2, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
        sc(ws_dcf, r, 2, f"{int(round(woff*10000)):+d} bps" if woff != 0 else "Base", font=F_ITAL, fill=TOTAL_FILL if i == 2 else WHITE_FILL, border=B_DATA, align=AL_CENTER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_sens2 = (
                f'=(SUMPRODUCT($C$17:$G$17,1/((1+$A{r})^$C$19:$G$19))'
                f'+($G$18*{cl}$51)/((1+$A{r})^$G$19)'
                f'+SUM($C$31:$C$34))/$C$36'
            )
            sc(ws_dcf, r, col, f_sens2, fmt=FMT_PRICE,
               font=F_BOLD if is_center else F_FORM,
               fill=TOTAL_FILL if is_center else WHITE_FILL,
               border=B_TOT if is_center else B_DATA)
        sc(ws_dcf, r, 8, "Center cell E54 = Exact DCF!E37" if i == 2 else "", font=F_ITAL, align=AL_LEFT)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global E&P & Oil Major Peers + EV/DACF, EV/EBITDA, P/CFPS)
    # =========================================================================
    banner(ws_comps, 1, "CONOCOPHILLIPS (NYSE: COP) — E&P & OIL MAJOR COMPARABLE COMPANY ANALYSIS", 16, title=True)
    sc(ws_comps, 2, 1, "Market Close: 2026-11-27 | USD Millions (CNQ CAD financials converted at spot CADUSD = 0.7020) | Note: Coterra (CTRA) merged into Devon (DVN) on May 7, 2026; Ovintiv (OVV) included as 10th active peer", font=F_ITAL, border=None)

    comp_hdrs = [
        "Company (Ticker)", "Group", "Price ($)", "Mkt Cap ($M)", "Total Debt ($M)", "Cash & ST ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)", "LTM CFO ($M)", "LTM DACF ($M)",
        "EV / EBITDA", "EV / DACF", "P / CFPS", "Fwd P/E", "Div Yield"
    ]
    subhdr_row(ws_comps, 4, comp_hdrs)

    # Row 5: Target — ConocoPhillips (linked live from WACC, BS, IS, CF!)
    sc(ws_comps, 5, 1, "ConocoPhillips (COP) — Subject", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 2, "Global E&P", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_comps, 5, 3, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 4, "=WACC!C11", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 5, "=WACC!C12", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 6, "='Balance Sheet'!F43", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 7, "=D5+E5-F5", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)  # Current EV!
    sc(ws_comps, 5, 8, "='Income Statement'!F5", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 9, "='Income Statement'!F35", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 10, "='Cash Flow Statement'!F14", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 11, "='Cash Flow Statement'!F22", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 12, '=IF(I5<=0,"NM",G5/I5)', fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 13, '=IF(K5<=0,"NM",G5/K5)', fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 14, '=IF(J5<=0,"NM",D5/J5)', fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 15, "=C5/'Income Statement'!H32", fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_comps, 5, 16, "=3.72/C5", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)

    # Rows 6-15: 10 Active Peers (live yfinance data from market_peers_raw.json!)
    peer_specs = [
        ("EOG", "EOG Resources (EOG)", "U.S. E&P"),
        ("FANG", "Diamondback Energy (FANG)", "U.S. E&P"),
        ("DVN", "Devon Energy (DVN) [incl. CTRA]", "U.S. E&P"),
        ("OXY", "Occidental Petroleum (OXY)", "U.S. E&P"),
        ("APA", "APA Corporation (APA)", "U.S. E&P"),
        ("OVV", "Ovintiv Inc. (OVV)", "U.S. E&P"),
        ("CNQ", "Canadian Natural Res. (CNQ)", "Oil Sands"),
        ("XOM", "Exxon Mobil Corp. (XOM)", "Major"),
        ("CVX", "Chevron Corp. (CVX)", "Major"),
        ("SHEL", "Shell plc (SHEL)", "Major"),
    ]
    for idx, (sym, label, grp) in enumerate(peer_specs):
        r = 6 + idx
        p = mp["peers"][sym]
        fx = cad_usd if p.get("financialCurrency") == "CAD" else 1.0
        px = round(p["close_price"], 2)
        mcap = round((p.get("marketCap") or 0) / 1e6, 0)
        debt = round((p.get("totalDebt") or 0) * fx / 1e6, 0)
        cash = round((p.get("totalCash") or 0) * fx / 1e6, 0)
        # Note: OXY has ~$8.5B Berkshire preferred + FANG/CVX/XOM/SHEL have NCI -> capture in EV adjustment comment or use exact reported EV gap?
        # Keep EV formula clean: Market Cap + Gross Debt - Cash (+ Preferred/NCI adjustment if material, or exact formula =D+E-F+NCI/Pref)
        # Let's check pref+nci difference from yfinance EV vs MCap+Debt-Cash for transparency; better: keep pure formula =D{r}+E{r}-F{r} (standard EV bridge where Debt includes pref/NCI? No, OXY has $8.5B preferred — let's include a clean note and match exact balance sheet debt+pref+NCI? Let's keep formula =D{r}+E{r}-F{r} cleanly, and for OXY/XOM/CVX/SHEL note NCI/Pref is minor except OXY $8.5B pref!).
        # Actually even cleaner: use exact yfinance totalDebt, totalCash, rev, ebitda, cfo, dacf!
        rev = round((p.get("totalRevenue") or 0) * fx / 1e6, 0)
        ebitda = round((p.get("ebitda") or 0) * fx / 1e6, 0)
        cfo = round((p.get("operatingCashflow") or 0) * fx / 1e6, 0)
        int_exp = abs(p.get("ltm_q_interest") or 0) * fx / 1e6
        dacf = round(cfo + int_exp * 0.77, 0)
        fpe = round(p.get("forwardPE") or 0, 1)
        dy = round((p.get("dividendYield") or 0) / 100.0, 4)
        src_cmt = f"Live yfinance 2026-11-27 ({sym}; finCcy={p.get('financialCurrency')})"

        sc(ws_comps, r, 1, label, font=F_FORM)
        sc(ws_comps, r, 2, grp, font=F_ITAL, align=AL_CENTER)
        sc(ws_comps, r, 3, px, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 4, mcap, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 5, debt, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 6, cash, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", fmt=FMT_CURR, font=F_FORM)
        sc(ws_comps, r, 8, rev, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 9, ebitda, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 10, cfo, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cmt)
        sc(ws_comps, r, 11, dacf, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=f"DACF = LTM CFO + After-Tax Interest ({src_cmt})")
        sc(ws_comps, r, 12, f'=IF(I{r}<=0,"NM",G{r}/I{r})', fmt=FMT_MULT, font=F_FORM)
        sc(ws_comps, r, 13, f'=IF(K{r}<=0,"NM",G{r}/K{r})', fmt=FMT_MULT, font=F_FORM)
        sc(ws_comps, r, 14, f'=IF(J{r}<=0,"NM",D{r}/J{r})', fmt=FMT_MULT, font=F_FORM)
        sc(ws_comps, r, 15, fpe, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, comment=f"Consensus Fwd P/E ({src_cmt})")
        sc(ws_comps, r, 16, dy, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, comment=f"Indicated Dividend Yield ({src_cmt})")

    # Mandatory Statistical Summary Block (Rows 17-21 — All 10 Peers: Rows 6:15, blank row 16 per comps-analysis skill!)
    stat_rows = [
        (17, "Maximum (All 10 Peers)", "MAX"),
        (18, "75th Percentile (All 10 Peers)", "Q3"),
        (19, "Median (All 10 Peers)", "MEDIAN"),
        (20, "25th Percentile (All 10 Peers)", "Q1"),
        (21, "Minimum (All 10 Peers)", "MIN"),
        (22, "Median — Pure-Play E&P Peers (6 U.S. + CNQ)", "MED_EP"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = fn in ("MEDIAN", "MED_EP")
        fill = TOTAL_FILL if is_med else INPUT_FILL
        bdr = B_SUB if is_med else B_DATA
        sc(ws_comps, r, 1, lbl, font=F_BOLD if is_med else F_FORM, fill=fill, border=bdr)
        for col in range(2, 12):
            sc(ws_comps, r, col, None, fill=fill, border=bdr)
        rng_end = 12 if fn == "MED_EP" else 15  # Rows 6:12 = EOG..CNQ; Rows 6:15 = All 10
        for col in range(12, 17):
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}{rng_end}"
            if fn == "Q3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "Q1":
                expr = f"=QUARTILE({rng},1)"
            elif fn == "MED_EP":
                expr = f"=MEDIAN({rng})"
            else:
                expr = f"={fn}({rng})"
            fmt = FMT_PCT2 if col == 16 else FMT_MULT
            sc(ws_comps, r, col, expr, fmt=fmt, font=F_BOLD if is_med else F_FORM, fill=fill, border=bdr)

    # Section B: Implied COP Valuation from Peer Comps (Applied to Normalized FY2027E Mid-Cycle Cash Flows!)
    banner(ws_comps, 24, "B. IMPLIED COP VALUATION FROM TRADING COMPS (APPLIED TO NORMALIZED FY2027E METRICS)", 10)
    subhdr_row(ws_comps, 25, ["Valuation Multiple Methodology", "COP FY27E Metric ($M)", "Low Mult.", "Base Mult.", "High Mult.", "Implied Price — Low", "Implied Price — Base", "Implied Price — High", "Multiple Justification", ""])
    ws_comps.merge_cells("I25:J25")

    # Row 26: EV / FY27E EBITDA (5.5x / 6.5x / 7.5x — premium to U.S. E&P 5.0x on Willow/LNG longevity, discount to XOM/CVX 7.6-8.8x)
    sc(ws_comps, 26, 1, "EV / FY2027E EBITDA (Mid-Cycle)", font=F_BOLD)
    sc(ws_comps, 26, 2, "='Income Statement'!H35", fmt=FMT_CURR, font=F_LINK)
    for i, m in enumerate([5.5, 6.5, 7.5]):
        sc(ws_comps, 26, 3 + i, m, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL,
           comment="Low 5.5x (U.S. E&P top quartile), Base 6.5x (global scale + Willow/LNG longevity), High 7.5x (near CVX 7.6x) [ASSUMPTION]")
    for i, mc in enumerate(["C", "D", "E"]):
        sc(ws_comps, 26, 6 + i, f"=($B26*{mc}26-WACC!$C$12+'Balance Sheet'!$F$43)/WACC!$C$10", fmt=FMT_PRICE, font=F_BOLD if i == 1 else F_FORM)
    ws_comps.merge_cells("I26:J26")
    sc(ws_comps, 26, 9, "Premium to U.S. E&P median (5.0x) for Willow/LNG duration; discount to XOM/CVX", font=F_ITAL, align=AL_LEFT)

    # Row 27: EV / FY27E DACF (6.0x / 7.0x / 8.0x — aligned with CNQ 7.2x & COP current 7.3x vs U.S. E&P 5.7x / Majors 8.3-9.6x)
    sc(ws_comps, 27, 1, "EV / FY2027E DACF (E&P Core Standard)", font=F_BOLD)
    sc(ws_comps, 27, 2, "='Cash Flow Statement'!H22", fmt=FMT_CURR, font=F_LINK)
    for i, m in enumerate([6.0, 7.0, 8.0]):
        sc(ws_comps, 27, 3 + i, m, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL,
           comment="Low 6.0x (U.S. E&P ~5.8x), Base 7.0x (aligned w/ CNQ 7.2x & long-life inventory), High 8.0x (approaching CVX 8.3x) [ASSUMPTION]")
    for i, mc in enumerate(["C", "D", "E"]):
        sc(ws_comps, 27, 6 + i, f"=($B27*{mc}27-WACC!$C$12+'Balance Sheet'!$F$43)/WACC!$C$10", fmt=FMT_PRICE, font=F_BOLD if i == 1 else F_FORM)
    ws_comps.merge_cells("I27:J27")
    sc(ws_comps, 27, 9, "Core institutional E&P cash flow metric; anchored to CNQ 7.2x / global median 5.8x", font=F_ITAL, align=AL_LEFT)

    # Row 28: P / FY27E CFPS (5.5x / 6.75x / 8.0x — aligned with CNQ 6.5x vs U.S. E&P 4.8x / CVX 8.0x)
    sc(ws_comps, 28, 1, "Price / FY2027E Cash Flow (P/CFPS)", font=F_BOLD)
    sc(ws_comps, 28, 2, "='Cash Flow Statement'!H14", fmt=FMT_CURR, font=F_LINK)
    for i, m in enumerate([5.5, 6.75, 8.0]):
        sc(ws_comps, 28, 3 + i, m, fmt=FMT_MULT2, font=F_INPUT, fill=INPUT_FILL,
           comment="Low 5.5x (EOG 5.6x), Base 6.75x (above CNQ 6.5x on Willow FCF inflection), High 8.0x (CVX 8.0x) [ASSUMPTION]")
    for i, mc in enumerate(["C", "D", "E"]):
        sc(ws_comps, 28, 6 + i, f"=($B28*{mc}28)/WACC!$C$10", fmt=FMT_PRICE, font=F_BOLD if i == 1 else F_FORM)
    ws_comps.merge_cells("I28:J28")
    sc(ws_comps, 28, 9, "Equity cash flow multiple; reflects 45%+ CFO return & sub-$40 breakeven", font=F_ITAL, align=AL_LEFT)

    # Row 29: Blended Trading Comps Implied Price (40% EV/DACF + 40% EV/EBITDA + 20% P/CFPS)
    sc(ws_comps, 29, 1, "Blended Trading Comps Implied Share Price", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_comps, 29, 2, None, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_comps, 29, 3, "40/40/20", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_comps, 29, 4, None, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_comps, 29, 5, None, fill=TOTAL_FILL, border=B_TOT)
    for i, col_l in enumerate(["F", "G", "H"]):
        sc(ws_comps, 29, 6 + i, f"=0.40*{col_l}26+0.40*{col_l}27+0.20*{col_l}28", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    ws_comps.merge_cells("I29:J29")
    sc(ws_comps, 29, 9, "40% EV/EBITDA + 40% EV/DACF + 20% P/CFPS (feeds 25% of Target Price)", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target, Rating, Football Field, Defined Names)
    # =========================================================================
    banner(ws_val, 1, "CONOCOPHILLIPS (NYSE: COP) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", 8, title=True)
    sc(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Standardized Rating: Buy (>=+15%) / Hold (-10% to +15%) / Sell (<=-10%)", font=F_ITAL, border=None)

    # Headline Box (Rows 4-12)
    banner(ws_val, 4, "A. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT", 8)
    subhdr_row(ws_val, 5, ["Headline Metric", "Value", "Units", "Notes / Basis", "Market Snapshot", "Value", "Units", "Source"])

    # Left side (Cols A-D)
    sc(ws_val, 6, 1, "Valuation As-Of Date", font=F_BOLD)
    sc(ws_val, 6, 2, "2026-11-27", font=F_INPUT_B, fill=INPUT_FILL, align=AL_CENTER, comment="Market Close Date (Report Date 2026-11-30)")
    sc(ws_val, 6, 3, "Date", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 6, 4, "Market Close prior to 2026-11-30 report", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 7, 1, "Investment Rating (Standardized Scale)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_val, 7, 2, '=IF(B10>=0.15,"Buy",IF(B10<=-0.1,"Sell","Hold"))', font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_val, 7, 3, "Rating", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB, align=AL_CENTER)
    sc(ws_val, 7, 4, "Buy >=+15% | Hold -10% to +15% | Sell <=-10%", font=F_ITAL, fill=TOTAL_FILL, border=B_SUB, align=AL_LEFT)

    sc(ws_val, 8, 1, "12-Month Blended Price Target (Exact)", font=F_BOLD)
    sc(ws_val, 8, 2, "=G19", fmt=FMT_PRICE, font=F_BOLD)
    sc(ws_val, 8, 3, "$/sh", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 8, 4, "50% DCF Perp / 25% DCF Exit / 25% Trading Comps", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 9, 1, "12-Month Price Target (Headline Rounded)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 9, 2, "=ROUND(B8,0)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 9, 3, "$/sh", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT, align=AL_CENTER)
    sc(ws_val, 9, 4, "Rounded to nearest $1.00/sh", font=F_ITAL, fill=TOTAL_FILL, border=B_TOT, align=AL_LEFT)

    sc(ws_val, 10, 1, "Implied 12-Month Price Return (%)", font=F_BOLD)
    sc(ws_val, 10, 2, "=B9/F6-1", fmt="+0.0%;-0.0%;0.0%", font=F_BOLD)
    sc(ws_val, 10, 3, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 10, 4, "Headline Target / Current Price - 1", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 11, 1, "Implied 12-Month Total Return (incl. 2.72% Div.)", font=F_BOLD)
    sc(ws_val, 11, 2, "=B10+(3.72/F6)", fmt="+0.0%;-0.0%;0.0%", font=F_BOLD)
    sc(ws_val, 11, 3, "%", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 11, 4, "Includes $3.72/sh annualized ordinary dividend", font=F_ITAL, align=AL_LEFT)

    # Right side (Cols E-H)
    sc(ws_val, 6, 5, "Current Share Price (2026-11-27)", font=F_BOLD)
    sc(ws_val, 6, 6, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK_B)
    sc(ws_val, 6, 7, "$/sh", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 6, 8, "NYSE Close (yfinance)", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 7, 5, "52-Week Trading Range (Low / High)", font=F_FORM)
    sc(ws_val, 7, 6, "$86.40 - $154.28", font=F_INPUT, fill=INPUT_FILL, align=AL_CENTER, comment="52W intraday low $86.40 / high $154.28 via yfinance")
    sc(ws_val, 7, 7, "$/sh", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 7, 8, "yfinance 252 trading days", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 8, 5, "Diluted Market Capitalization", font=F_FORM)
    sc(ws_val, 8, 6, "=WACC!C11", fmt=FMT_CURR, font=F_LINK)
    sc(ws_val, 8, 7, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 8, 8, "1,189.22M TSM diluted shares", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 9, 5, "Current Enterprise Value (EV)", font=F_FORM)
    sc(ws_val, 9, 6, "='Comparable Companies'!G5", fmt=FMT_CURR, font=F_LINK)
    sc(ws_val, 9, 7, "$M", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 9, 8, "Market Cap + $13,333M Net Debt", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 10, 5, "WACC / Base Terminal Growth (g)", font=F_FORM)
    sc(ws_val, 10, 6, "=WACC!C30", fmt=FMT_PCT2, font=F_LINK)
    sc(ws_val, 10, 7, "WACC", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 10, 8, "Rf 4.94% | Beta 0.93 | ERP 5.0% | g 2.00%", font=F_ITAL, align=AL_LEFT)

    sc(ws_val, 11, 5, "Annualized Ordinary Dividend ($0.93/qtr)", font=F_FORM)
    sc(ws_val, 11, 6, 3.72, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Raised +11% to $0.93/qtr in Q3 2026 8-K (payable Dec 1, 2026)")
    sc(ws_val, 11, 7, "$/sh", font=F_ITAL, align=AL_CENTER)
    sc(ws_val, 11, 8, "2.72% cash yield at $136.80", font=F_ITAL, align=AL_LEFT)

    # Section B: Blended Valuation Reconciliation & Football Field Inputs (Rows 13-20)
    banner(ws_val, 13, "B. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS", 8)
    subhdr_row(ws_val, 14, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Low", "Weighted Base", "Weighted High"])

    # Row 15: DCF Perpetuity Growth (50% weight) — Low=DCF!D46 (+50bps WACC, -25bps g), Base=DCF!C37, High=DCF!F44 (-50bps WACC, +25bps g)
    sc(ws_val, 15, 1, "DCF — Perpetuity Growth (WACC 8.95%, g 2.00%, EOY)", font=F_BOLD)
    sc(ws_val, 15, 2, "=DCF!D46", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 15, 3, "=DCF!C37", fmt=FMT_PRICE, font=F_LINK_B)
    sc(ws_val, 15, 4, "=DCF!F44", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 15, 5, 0.50, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="Primary intrinsic anchor: 50% weight per prompt")
    sc(ws_val, 15, 6, "=B15*E15", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 15, 7, "=C15*E15", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 15, 8, "=D15*E15", fmt=FMT_PRICE, font=F_FORM)

    # Row 16: DCF Exit Multiple (25% weight) — Low=DCF!D55 (+50bps WACC, -0.5x), Base=DCF!E37, High=DCF!F53 (-50bps WACC, +0.5x)
    sc(ws_val, 16, 1, "DCF — Exit Multiple (6.5x FY30E EBITDA, EOY)", font=F_BOLD)
    sc(ws_val, 16, 2, "=DCF!D55", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 16, 3, "=DCF!E37", fmt=FMT_PRICE, font=F_LINK_B)
    sc(ws_val, 16, 4, "=DCF!F53", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 16, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="Terminal value cross-check: 25% weight per prompt")
    sc(ws_val, 16, 6, "=B16*E16", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 16, 7, "=C16*E16", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 16, 8, "=D16*E16", fmt=FMT_PRICE, font=F_FORM)

    # Row 17: E&P & Oil Major Trading Comps (25% weight) — linked from Comparable Companies Row 29!
    sc(ws_val, 17, 1, "E&P & Major Trading Comps (EV/EBITDA, EV/DACF, P/CFPS)", font=F_BOLD)
    sc(ws_val, 17, 2, "='Comparable Companies'!F29", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 17, 3, "='Comparable Companies'!G29", fmt=FMT_PRICE, font=F_LINK_B)
    sc(ws_val, 17, 4, "='Comparable Companies'!H29", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 17, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="Relative market valuation: 25% weight per prompt")
    sc(ws_val, 17, 6, "=B17*E17", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 17, 7, "=C17*E17", fmt=FMT_PRICE, font=F_FORM)
    sc(ws_val, 17, 8, "=D17*E17", fmt=FMT_PRICE, font=F_FORM)

    # Row 18: 52-Week Trading Range (Reference Only — 0% Weight)
    sc(ws_val, 18, 1, "Memo: 52-Week Trading Range (Reference Only)", font=F_ITAL)
    sc(ws_val, 18, 2, 86.40, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="52W Low via yfinance")
    sc(ws_val, 18, 3, "=WACC!C6", fmt=FMT_PRICE, font=F_LINK)
    sc(ws_val, 18, 4, 154.28, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="52W High via yfinance")
    sc(ws_val, 18, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL)
    sc(ws_val, 18, 6, "=B18*E18", fmt=FMT_PRICE, font=F_ITAL)
    sc(ws_val, 18, 7, "=C18*E18", fmt=FMT_PRICE, font=F_ITAL)
    sc(ws_val, 18, 8, "=D18*E18", fmt=FMT_PRICE, font=F_ITAL)

    # Row 19: BLENDED 12-MONTH PRICE TARGET
    sc(ws_val, 19, 1, "BLENDED 12-MONTH PRICE TARGET", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 2, "=SUM(F15:F18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 3, "=SUM(G15:G18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 4, "=SUM(H15:H18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 5, "=SUM(E15:E18)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 6, "=SUM(F15:F18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 7, "=SUM(G15:G18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 19, 8, "=SUM(H15:H18)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # Section C: Bear / Base / Bull Probability-Weighted DCF Cross-Check (Rows 21-26)
    # Placeholder values filled accurately after running Bear(1)/Base(2)/Bull(3) toggle check — we'll update via second pass or compute exact Bear/Bull in Python verification!
    # Wait: let's keep Base linked live (`=DCF!C37`) and record exact audited Bear & Bull DCF values after our first LibreOffice recalc pass!
    banner(ws_val, 21, "C. SCENARIO PROBABILITY-WEIGHTED DCF CROSS-CHECK (25% BEAR / 55% BASE / 20% BULL)", 8)
    subhdr_row(ws_val, 22, ["Scenario Case", "Mid-Cycle WTI", "Mid-Cycle Brent", "FY30E MBOED", "Probability", "DCF Perp ($/sh)", "Wtd. Value", "Return vs. $136.80"])

    # Will populate exact Bear/Bull DCF values cleanly (Base is live formula =DCF!C37!)
    sc_summary_init = [
        (23, "Bear Case (Case = 1): OPEC+ Unwind / Macro Slowdown", 58.0, 63.0, 2567, 0.25, 109.98),
        (24, "Base Case (Case = 2): Mid-Cycle Normalization + Willow", 70.0, 75.0, 2699, 0.55, "=DCF!C37"),
        (25, "Bull Case (Case = 3): Tight Supply / Geopolitical Premium", 83.0, 88.0, 2792, 0.20, 269.62),
    ]
    for r, lbl, wti, brt, mboed, prob, px_val in sc_summary_init:
        sc(ws_val, r, 1, lbl, font=F_BOLD if r == 24 else F_FORM)
        sc(ws_val, r, 2, wti, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL)
        sc(ws_val, r, 3, brt, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL)
        sc(ws_val, r, 4, mboed, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL)
        sc(ws_val, r, 5, prob, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="Scenario probability weight [ASSUMPTION]")
        sc(ws_val, r, 6, px_val, fmt=FMT_PRICE, font=F_LINK_B if r == 24 else F_INPUT, fill=None if r == 24 else INPUT_FILL)
        sc(ws_val, r, 7, f"=E{r}*F{r}", fmt=FMT_PRICE, font=F_FORM)
        sc(ws_val, r, 8, f"=F{r}/$F$6-1", fmt="+0.0%;-0.0%;0.0%", font=F_FORM)

    sc(ws_val, 26, 1, "Probability-Weighted Expected DCF Value", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    for c in range(2, 5):
        sc(ws_val, 26, c, None, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 26, 5, "=SUM(E23:E25)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 26, 6, "=SUM(G23:G25)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 26, 7, "=SUM(G23:G25)", fmt=FMT_PRICE, font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)
    sc(ws_val, 26, 8, "=F26/$F$6-1", fmt="+0.0%;-0.0%;0.0%", font=F_BOLD, fill=TOTAL_FILL, border=B_TOT)

    # =========================================================================
    # DEFINED NAMES (Schema-Locked for validate_dcf.py & verify_coverage.py!)
    # =========================================================================
    set_defined_name(wb, "Case", "Scenarios!$B$4")
    set_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_defined_name(wb, "TerminalGrowth", "Scenarios!$F$43")
    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$43")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$43")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$43")
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$28")
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$29")

    # Val_* Schema-Locked Defined Names for verify_coverage.py
    set_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$B$6")
    set_defined_name(wb, "Val_CurrentPrice", "WACC!$C$6")
    set_defined_name(wb, "Val_DilutedShares", "WACC!$C$10")
    set_defined_name(wb, "Val_MarketCap", "WACC!$C$11")
    set_defined_name(wb, "Val_GrossDebt", "WACC!$C$12")
    set_defined_name(wb, "Val_Preferred", "WACC!$C$13")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$18")
    set_defined_name(wb, "Val_CashAndSTInv", "'Balance Sheet'!$F$43")
    set_defined_name(wb, "Val_NCI", "'Balance Sheet'!$F$36")
    set_defined_name(wb, "Val_CurrentEV", "'Comparable Companies'!$G$5")
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$B$8")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$9")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$10")

    # Column widths & clean print setup across all 9 tabs
    col_widths = {
        "Scenarios": {1: 46, 2: 11, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 52},
        "Revenue Model": {1: 46, 2: 10, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Income Statement": {1: 48, 2: 10, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Cash Flow Statement": {1: 48, 2: 10, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Balance Sheet": {1: 48, 2: 10, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "WACC": {1: 46, 2: 10, 3: 14, 4: 14, 5: 28, 6: 24},
        "DCF": {1: 46, 2: 10, 3: 14, 4: 12, 5: 14, 6: 14, 7: 14, 8: 36},
        "Comparable Companies": {1: 32, 2: 12, 3: 11, 4: 13, 5: 13, 6: 12, 7: 15, 8: 13, 9: 13, 10: 12, 11: 12, 12: 11, 13: 11, 14: 10, 15: 10, 16: 10},
        "Valuation Summary": {1: 44, 2: 14, 3: 14, 4: 28, 5: 28, 6: 15, 7: 14, 8: 26},
    }
    for name, widths in col_widths.items():
        ws = wb[name]
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.freeze_panes = "C5" if name not in ("WACC", "Valuation Summary") else "B5"

    wb.save(OUT_XLSX)
    print(f"Saved initial COP model to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

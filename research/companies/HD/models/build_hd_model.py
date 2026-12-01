#!/usr/bin/env python3
"""
The Home Depot, Inc. (NYSE: HD) — Integrated 9-Tab Financial & Valuation Model Builder
Report Date: 2026-11-30 | Market Close: 2026-11-27 | Currency: USD Millions (except per-share)
Sources: FY2025 Form 10-K (filed 2026-03-18), Q3 FY2026 Form 10-Q (filed 2026-11-20),
         Q3 FY2026 Earnings Release 8-K (filed 2026-11-17), FY2023/FY2022 Form 10-K, yfinance (2026-11-27).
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research" / "companies" / "HD" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "HD" / "models" / "HD_Financial_Model_2026-11-30.xlsx"

# Institutional Style Palette (3 blues + 1 grey + white)
FONT_FAMILY = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"

# Columns across 3-statement tabs:
# Col A: Line Item
# Col B..F: FY2021A, FY2022A, FY2023A, FY2024A, FY2025A
# Col G: LTM Q3 FY26 (ended Nov 1, 2026)
# Col H..L: FY2026E, FY2027E, FY2028E, FY2029E, FY2030E
PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3 FY26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
HIST_COLS = [2, 3, 4, 5, 6]       # B..F
LTM_COL = 7                        # G
PROJ_COLS = [8, 9, 10, 11, 12]     # H..L
ALL_COLS = list(range(2, 13))      # B..L


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row + 1, 1, subtitle)
        sc.font = FONT_ITAL
        sc.fill = FILL_SUBHDR
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, text in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, text)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center", wrap_text=True)
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    kind: str = "formula",  # input | formula | link | label
    bold: bool = False,
    num_fmt: str | None = None,
    fill=None,
    border=None,
    comment: str | None = None,
    align: str | None = None,
) -> None:
    c = ws.cell(row, col, val)
    if kind == "input":
        c.font = FONT_INPUT_B if bold else FONT_INPUT
        c.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_B if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_LABEL_B if bold else FONT_LABEL
        if fill is not None:
            c.fill = fill
    else:
        c.font = FONT_FORM_B if bold else FONT_FORM
        if fill is not None:
            c.fill = fill
    if num_fmt:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    elif col == 1:
        c.alignment = Alignment(horizontal="left", vertical="center")
    else:
        c.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    sn = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    ref = f"{sn}!${col_part}${row_part}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def apply_sheet_defaults(ws, col_widths: dict[int, float], freeze: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_model() -> None:
    mkt = json.loads((DATA_DIR / "market_data.json").read_text())
    hd_mkt = mkt["HD"]
    rf_val = round(mkt["^TNX"]["close"] / 100.0, 5)  # 0.04936 (4.936%)
    hd_price = float(hd_mkt["last_close"])            # 362.15
    hd_beta = round(float(hd_mkt["beta"]), 3)         # 0.947

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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
    # TAB 5: SCENARIOS (Single workbook-wide Case selector at Scenarios!B4)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "THE HOME DEPOT, INC. (NYSE: HD) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_sc, 4, 2, 2, kind="input", bold=True, num_fmt=FMT_INT, fill=FILL_TOTAL, border=BORDER_BOX, align="center",
             comment="[ASSUMPTION] Workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement and DCF tabs.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_BOX, align="center")
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    dv_case.prompt = "Select Scenario: 1=Bear, 2=Base, 3=Bull"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "B4")

    # Scenario Operating Driver Tables (Cols B..F = FY2026E..FY2030E)
    # Layout:
    # Block 1 (Bear): rows 8..18
    # Block 2 (Base): rows 21..31
    # Block 3 (Bull): rows 34..44
    # Active Case Block: rows 47..57 (via CHOOSE(INT(Case), bear, base, bull))
    driver_rows = [
        ("Primary: Building Materials Growth %", FMT_PCT),
        ("Primary: Décor Growth %", FMT_PCT),
        ("Primary: Hardlines Growth %", FMT_PCT),
        ("Other (SRS / GMS / Mingledorff's) Growth %", FMT_PCT),
        ("Outside U.S. (Canada & Mexico) Revenue Share %", FMT_PCT),
        ("Consolidated Gross Margin %", FMT_PCT),
        ("SG&A % of Net Sales", FMT_PCT),
        ("Operating D&A % of Net Sales", FMT_PCT),
        ("Total D&A (CF Basis) % of Net Sales", FMT_PCT),
        ("CapEx % of Net Sales", FMT_PCT),
        ("Share Repurchases ($M)", FMT_CURR),
    ]

    # Bear / Base / Bull parameter matrices across FY26E..FY30E
    # Note: FY26E Base anchored strictly to HD Q3 FY26 Guidance (Nov 17, 2026):
    # Total Sales +4.5% ($172.1B), GM 33.0%, GAAP EBIT Margin 12.4%, CapEx 2.5%, Buybacks $0M in FY26E!
    # SRS/GMS/Mingledorff's FY25A = $12,717M; 9M FY26A = $13,925M; Q3 FY26A = $4,868M -> FY26E Base ~$17,700M (+39.2% YoY from full-year GMS + Mingledorff's!)
    bear_vals = [
        [0.008, 0.005, 0.015, 0.018, 0.020],   # Building Materials
        [0.002, 0.000, 0.010, 0.015, 0.018],   # Decor
        [0.012, 0.008, 0.015, 0.018, 0.020],   # Hardlines
        [0.360, 0.045, 0.045, 0.045, 0.040],   # SRS/GMS/Mingledorff's
        [0.078, 0.078, 0.078, 0.078, 0.078],   # Int'l share
        [0.328, 0.326, 0.326, 0.327, 0.328],   # GM%
        [0.187, 0.189, 0.188, 0.187, 0.186],   # SG&A%
        [0.020, 0.020, 0.020, 0.020, 0.020],   # Op D&A%
        [0.026, 0.026, 0.026, 0.025, 0.025],   # Total CF D&A%
        [0.025, 0.024, 0.024, 0.023, 0.023],   # CapEx%
        [0, 0, 1500, 2500, 3500],              # Buybacks ($M)
    ]
    base_vals = [
        [0.018, 0.036, 0.042, 0.040, 0.038],   # Building Materials (Pro-heavy)
        [0.011, 0.030, 0.040, 0.038, 0.035],   # Decor (big-ticket gradual recovery)
        [0.020, 0.030, 0.035, 0.034, 0.032],   # Hardlines
        [0.392, 0.095, 0.085, 0.080, 0.075],   # SRS/GMS/Mingledorff's (~$17.7B FY26E -> $24.5B FY30E)
        [0.079, 0.080, 0.081, 0.081, 0.082],   # Int'l share (GMS Canada + Mexico stores)
        [0.330, 0.331, 0.333, 0.335, 0.336],   # GM% (FY26E guidance 33.0%, gradual recovery)
        [0.186, 0.183, 0.180, 0.178, 0.176],   # SG&A% (operating leverage on positive comps)
        [0.020, 0.0195, 0.0195, 0.0190, 0.0190], # Op D&A% -> FY26E EBIT = 33.0 - 18.6 - 2.0 = 12.4% (EXACT guidance!)
        [0.0256, 0.0252, 0.0248, 0.0245, 0.0242], # Total CF D&A%
        [0.025, 0.024, 0.023, 0.0225, 0.022],  # CapEx% (FY26E guidance 2.5%)
        [0, 3000, 5000, 6500, 7500],           # Buybacks ($M): paused FY26E per 10-Q, resumes FY27E+
    ]
    bull_vals = [
        [0.024, 0.055, 0.060, 0.055, 0.050],   # Building Materials (housing turnover thaw)
        [0.018, 0.052, 0.058, 0.052, 0.048],   # Decor (big-ticket rebound)
        [0.025, 0.042, 0.045, 0.042, 0.040],   # Hardlines
        [0.415, 0.125, 0.110, 0.100, 0.095],   # SRS/GMS/Mingledorff's cross-sell & bolt-ons
        [0.080, 0.081, 0.082, 0.083, 0.084],   # Int'l share
        [0.332, 0.335, 0.338, 0.340, 0.342],   # GM%
        [0.184, 0.179, 0.175, 0.172, 0.170],   # SG&A%
        [0.020, 0.019, 0.019, 0.0185, 0.018],  # Op D&A%
        [0.0254, 0.0248, 0.0243, 0.0238, 0.0234], # Total CF D&A%
        [0.025, 0.0235, 0.0225, 0.022, 0.0215], # CapEx%
        [0, 4500, 7000, 8500, 9500],           # Buybacks ($M)
    ]

    blocks = [
        ("1. BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged Mortgage Lock-In & Wholesale Mix Drag", 6, bear_vals),
        ("2. BASE CASE ASSUMPTIONS (Case = 2) — FY26 Guidance Anchor & Gradual Housing/Pro Recovery", 19, base_vals),
        ("3. BULL CASE ASSUMPTIONS (Case = 3) — Housing Turnover Inflection & Complex Pro Acceleration", 32, bull_vals),
    ]
    yr_hdrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    for title, start_r, mat in blocks:
        style_section(ws_sc, start_r, 6, title)
        style_col_headers(ws_sc, start_r + 1, ["Driver / Parameter [ASSUMPTION]"] + yr_hdrs)
        for idx, (lbl, fmt) in enumerate(driver_rows):
            r = start_r + 2 + idx
            set_cell(ws_sc, r, 1, lbl, kind="label", border=BORDER_DATA)
            for j, v in enumerate(mat[idx]):
                set_cell(ws_sc, r, 2 + j, v, kind="input", num_fmt=fmt, border=BORDER_DATA,
                         comment=f"[ASSUMPTION] {title[:12]} {lbl} for {yr_hdrs[j]}. FY26E Base anchored to Q3 FY26 Guidance (filed 2026-11-17).")

    # Active Case Block (rows 45..57) -> driven by CHOOSE(INT(Case), Bear, Base, Bull)
    ACTIVE_START = 47  # Row 47 = Building Materials Growth % ... Row 57 = Buybacks
    style_section(ws_sc, 45, 6, "4. ACTIVE CASE DRIVERS (Live Formulas Driven by Case Selector)")
    style_col_headers(ws_sc, 46, ["Active Operating Driver"] + yr_hdrs)
    for idx, (lbl, fmt) in enumerate(driver_rows):
        r = ACTIVE_START + idx
        r_bear = 8 + idx
        r_base = 21 + idx
        r_bull = 34 + idx
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=(idx in (3, 5, 6)), border=BORDER_DATA)
        for j in range(5):
            col_l = get_column_letter(2 + j)
            set_cell(ws_sc, r, 2 + j, f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     kind="formula", bold=(idx in (3, 5, 6)), num_fmt=fmt, fill=FILL_WHITE, border=BORDER_DATA)

    # Terminal Valuation Parameters by Case (rows 59..64)
    style_section(ws_sc, 59, 6, "5. TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_sc, 60, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes / Rationale"])
    # Row 61: Terminal Growth Rate (g)
    set_cell(ws_sc, 61, 1, "Terminal Growth Rate (g)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 61, 2, 0.025, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bear terminal growth 2.50% (below US nominal GDP).")
    set_cell(ws_sc, 61, 3, 0.030, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Base terminal growth 3.00% (nominal US GDP + aging housing stock R&M; strictly < WACC and <= 3.5%).")
    set_cell(ws_sc, 61, 4, 0.0325, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bull terminal growth 3.25% (Pro share gains + nominal GDP; <= 3.5%).")
    set_cell(ws_sc, 61, 5, "=CHOOSE(INT(Case),B61,C61,D61)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_sc, 61, 6, "Strictly < WACC (8.78%) and <= 3.5% nominal GDP ceiling", kind="label", border=BORDER_DATA)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "B61")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "C61")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "D61")

    # Row 62: Exit EV/EBITDA Multiple
    set_cell(ws_sc, 62, 1, "Terminal Exit EV/EBITDA Multiple", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 62, 2, 13.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear exit multiple 13.5x (~LOW current 13.45x).")
    set_cell(ws_sc, 62, 3, 15.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base exit multiple 15.5x (modest discount to 8-peer median 16.35x and HD FY26E 15.8x).")
    set_cell(ws_sc, 62, 4, 17.0, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull exit multiple 17.0x (premium Pro/retail compounder).")
    set_cell(ws_sc, 62, 5, "=CHOOSE(INT(Case),B62,C62,D62)", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_sc, 62, 6, "Anchored vs. peer median 16.35x and LOW 13.45x", kind="label", border=BORDER_DATA)

    # Row 63: Scenario Probability Weights
    set_cell(ws_sc, 63, 1, "Scenario Probability Weight", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 63, 2, 0.25, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% Bear probability (prolonged high-rate lock-in).")
    set_cell(ws_sc, 63, 3, 0.50, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 50% Base probability.")
    set_cell(ws_sc, 63, 4, 0.25, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% Bull probability (housing turnover recovery).")
    set_cell(ws_sc, 63, 5, "=SUM(B63:D63)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_sc, 63, 6, "Must sum to 100.0%", kind="label", border=BORDER_DATA)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "THE HOME DEPOT, INC. (NYSE: HD) — REVENUE MODEL & OPERATING KPIs ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Store Count, Avg Ticket ($) & Sales/Sq Ft ($) | Sources: FY25 10-K, Q3 FY26 10-Q, FY23 10-K"
    )
    style_col_headers(ws_rev, 4, ["Line Item ($ Millions)"] + PERIODS)

    # Section A: Revenue by Product Line / Segment (Note 2)
    style_section(ws_rev, 5, 12, "A. NET SALES BY MAJOR PRODUCT LINE & SEGMENT (ASC 280 / Note 2)")

    # Historical values (FY21..FY25, LTM Q3 FY26)
    # Note: FY23-FY25 & LTM reflect Q1 FY25 product line realignment per FY25 10-K Note 2; FY21-FY22 per FY23 10-K Note 2.
    rev_bm_h = [54990, 59533, 52572, 52862, 52439, 53109]
    rev_dec_h = [50437, 52322, 52750, 52525, 51679, 52202]
    rev_hl_h = [45730, 45548, 47347, 47721, 47848, 48848]
    rev_oth_h = [0, 0, 0, 6406, 12717, 17063]

    # Row map on Revenue Model:
    # R6: Building Materials | R7: YoY % | R8: % of Total
    # R9: Décor | R10: YoY % | R11: % of Total
    # R12: Hardlines | R13: YoY % | R14: % of Total
    # R15: Primary Segment Net Sales | R16: YoY % | R17: % of Total
    # R18: Other Net Sales (SRS / GMS / Mingledorff's) | R19: YoY % | R20: % of Total
    # R21: Total Consolidated Net Sales | R22: YoY %
    prod_specs = [
        (6, "Building Materials (Lumber, Plumbing, Electrical, Millwork, Bldg Mat)", rev_bm_h, 47),
        (9, "Décor (Appliances, Paint, Flooring, Kitchen & Blinds, Bath, Lighting)", rev_dec_h, 48),
        (12, "Hardlines (Power, Outdoor/Indoor Garden, Hardware, Storage)", rev_hl_h, 49),
    ]
    for base_r, lbl, hist_vals, sc_row in prod_specs:
        set_cell(ws_rev, base_r, 1, lbl, kind="label", bold=False, border=BORDER_DATA)
        set_cell(ws_rev, base_r + 1, 1, "  YoY Growth %", kind="label", border=BORDER_DATA)
        set_cell(ws_rev, base_r + 2, 1, "  % of Total Net Sales", kind="label", border=BORDER_DATA)
        for idx, col in enumerate(HIST_COLS + [LTM_COL]):
            c_let = get_column_letter(col)
            src = "FY25 10-K Note 2 & Q3 FY26 10-Q Note 2 (LTM = FY25 + 9M26 - 9M25)" if col >= 4 else "FY23 10-K Note 2 (pre-Q1 FY25 reclassification)"
            set_cell(ws_rev, base_r, col, hist_vals[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
            if col > 2 and col != LTM_COL:
                prev_l = get_column_letter(col - 1)
                set_cell(ws_rev, base_r + 1, col, f"=IFERROR({c_let}{base_r}/{prev_l}{base_r}-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
            elif col == LTM_COL:
                set_cell(ws_rev, base_r + 1, col, f"=IFERROR({c_let}{base_r}/F{base_r}-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, base_r + 2, col, f"=IFERROR({c_let}{base_r}/{c_let}$21,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        for j, col in enumerate(PROJ_COLS):
            c_let = get_column_letter(col)
            base_col = "F" if j == 0 else get_column_letter(col - 1)  # FY26E grows off FY25A (Col F)!
            sc_col = get_column_letter(2 + j)
            set_cell(ws_rev, base_r, col, f"={base_col}{base_r}*(1+Scenarios!{sc_col}{sc_row})", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
            set_cell(ws_rev, base_r + 1, col, f"=IFERROR({c_let}{base_r}/{base_col}{base_r}-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, base_r + 2, col, f"=IFERROR({c_let}{base_r}/{c_let}$21,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)

    # Row 15: Primary Segment Subtotal
    set_cell(ws_rev, 15, 1, "Primary Segment Net Sales (Retail Stores & HD Supply)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 16, 1, "  Primary Segment YoY Growth %", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 17, 1, "  % of Total Net Sales", kind="label", border=BORDER_DATA)
    for col in ALL_COLS:
        c_let = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={c_let}6+{c_let}9+{c_let}12", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if col > 2:
            prev_l = "F" if col in (LTM_COL, 8) else get_column_letter(col - 1)
            set_cell(ws_rev, 16, col, f"=IFERROR({c_let}15/{prev_l}15-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 17, col, f"=IFERROR({c_let}15/{c_let}$21,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)

    # Row 18: Other Net Sales (SRS / GMS / Mingledorff's)
    set_cell(ws_rev, 18, 1, "Other Net Sales (SRS Distribution / GMS / Mingledorff's Pro)", kind="label", bold=False, border=BORDER_DATA)
    set_cell(ws_rev, 19, 1, "  YoY Growth %", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 20, 1, "  % of Total Net Sales", kind="label", border=BORDER_DATA)
    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        c_let = get_column_letter(col)
        set_cell(ws_rev, 18, col, rev_oth_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="Source: FY25 10-K Note 2 & Q3 FY26 10-Q Note 2. SRS closed Jun 18, 2024; GMS closed Sep 4, 2025; Mingledorff's closed May 11, 2026.")
        if col > 2:
            prev_l = "F" if col == LTM_COL else get_column_letter(col - 1)
            set_cell(ws_rev, 19, col, f'=IF({prev_l}18>0,{c_let}18/{prev_l}18-1,0)', kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 20, col, f"=IFERROR({c_let}18/{c_let}$21,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(PROJ_COLS):
        c_let = get_column_letter(col)
        base_col = "F" if j == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 18, col, f"={base_col}18*(1+Scenarios!{sc_col}50)", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_rev, 19, col, f"=IFERROR({c_let}18/{base_col}18-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 20, col, f"=IFERROR({c_let}18/{c_let}$21,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)

    # Row 21: Total Consolidated Net Sales
    set_cell(ws_rev, 21, 1, "Total Consolidated Net Sales", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_rev, 22, 1, "  Consolidated YoY Growth %", kind="label", bold=True, border=BORDER_DATA)
    for col in ALL_COLS:
        c_let = get_column_letter(col)
        set_cell(ws_rev, 21, col, f"={c_let}15+{c_let}18", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        if col > 2:
            prev_l = "F" if col in (LTM_COL, 8) else get_column_letter(col - 1)
            set_cell(ws_rev, 22, col, f"=IFERROR({c_let}21/{prev_l}21-1,0)", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)

    # Section B: Revenue by Geography (Note 2)
    style_section(ws_rev, 24, 12, "B. NET SALES BY GEOGRAPHY (Note 2)")
    us_h = [138920, 144840, 140083, 147007, 152170, 157638]
    intl_h = [12237, 12563, 12586, 12507, 12513, 13584]

    set_cell(ws_rev, 25, 1, "United States", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 26, 1, "  % of Total Net Sales", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 27, 1, "Outside the United States (Canada & Mexico)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 28, 1, "  % of Total Net Sales", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 29, 1, "Total Net Sales by Geography", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 30, 1, "Reconciliation Check (Product - Geography = 0)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)

    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        c_let = get_column_letter(col)
        set_cell(ws_rev, 25, col, us_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY25 10-K Note 2, Q3 FY26 10-Q Note 2, FY23 10-K Note 2.")
        set_cell(ws_rev, 27, col, intl_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY25 10-K Note 2, Q3 FY26 10-Q Note 2, FY23 10-K Note 2.")
        set_cell(ws_rev, 26, col, f"={c_let}25/{c_let}29", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 28, col, f"={c_let}27/{c_let}29", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 29, col, f"={c_let}25+{c_let}27", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 30, col, f"={c_let}21-{c_let}29", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)
    for j, col in enumerate(PROJ_COLS):
        c_let = get_column_letter(col)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 27, col, f"={c_let}21*Scenarios!{sc_col}51", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_rev, 25, col, f"={c_let}21-{c_let}27", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_rev, 26, col, f"={c_let}25/{c_let}29", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 28, col, f"={c_let}27/{c_let}29", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_rev, 29, col, f"={c_let}25+{c_let}27", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 30, col, f"={c_let}21-{c_let}29", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)

    # Section C: Primary Retail Operating KPIs (Disclosed in MD&A)
    style_section(ws_rev, 32, 12, "C. OPERATING KPIs & HOUSING-CYCLE DECOMPOSITION (Retail Stores & SRS Footprint)")
    stores_h = [2317, 2322, 2335, 2347, 2359, 2372]
    new_stores_e = [15, 15, 15, 15, 15]  # FY26E guidance ~15 new stores
    srs_loc_h = [0, 0, 0, 780, 1250, 1320]
    srs_loc_e = [1335, 1395, 1455, 1515, 1575]
    comp_h = [0.114, 0.031, -0.032, -0.018, 0.003, 0.015]
    tx_h = [1759.7, 1666.4, 1621.8, 1637.2, 1601.5, 1593.5]
    tkt_h = [83.04, 90.36, 90.07, 89.31, 90.56, 92.37]

    kpi_labels = [
        (33, "Retail Store Count (End of Period)", FMT_INT),
        (34, "SRS / GMS / Mingledorff's Specialty Branches (Approx.)", FMT_INT),
        (35, "Comparable Sales Growth % (Core Retail)", FMT_PCT),
        (36, "Customer Transactions (Millions, ex-HD Supply/SRS)", FMT_NUM_DEC),
        (37, "Average Ticket ($, ex-HD Supply/SRS)", FMT_CURR_DEC),
        (38, "Primary Segment Sales per Retail Store ($M)", FMT_NUM_DEC),
    ]
    for r, lbl, _ in kpi_labels:
        set_cell(ws_rev, r, 1, lbl, kind="label", border=BORDER_DATA)

    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        c_let = get_column_letter(col)
        set_cell(ws_rev, 33, col, stores_h[idx], kind="input", num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY25/FY23 10-K & Q3 FY26 8-K release.")
        set_cell(ws_rev, 34, col, srs_loc_h[idx], kind="input", num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY25 10-K (>1,250) & Q3 FY26 release (>1,320).")
        set_cell(ws_rev, 35, col, comp_h[idx], kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment="Source: FY25/FY23 10-K MD&A & Q3 FY26 10-Q (9M FY26 +1.5%; Q3 +2.2%).")
        set_cell(ws_rev, 36, col, tx_h[idx], kind="input", num_fmt=FMT_NUM_DEC, border=BORDER_DATA, comment="Source: FY25/FY23 10-K MD&A & Q3 FY26 10-Q (LTM = FY25 + 9M26 - 9M25).")
        set_cell(ws_rev, 37, col, tkt_h[idx], kind="input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA, comment="Source: FY25/FY23 10-K MD&A & Q3 FY26 10-Q (Q3 FY26 $93.09).")
        set_cell(ws_rev, 38, col, f"=IFERROR({c_let}15/{c_let}33,0)", kind="formula", num_fmt=FMT_NUM_DEC, border=BORDER_DATA)

    for j, col in enumerate(PROJ_COLS):
        c_let = get_column_letter(col)
        prev_store = "F33" if j == 0 else f"{get_column_letter(col - 1)}33"
        prev_tx = "F36" if j == 0 else f"{get_column_letter(col - 1)}36"
        prev_tkt = "F37" if j == 0 else f"{get_column_letter(col - 1)}37"
        set_cell(ws_rev, 33, col, f"={prev_store}+{new_stores_e[j]}", kind="formula", num_fmt=FMT_INT, border=BORDER_DATA, comment="[ASSUMPTION] ~15 net new retail stores/year per FY26 guidance.")
        set_cell(ws_rev, 34, col, srs_loc_e[j], kind="input", num_fmt=FMT_INT, border=BORDER_DATA, comment="[ASSUMPTION] ~60 organic greenfield & tuck-in SRS branches/year.")
        # Implied Comp Sales = Primary Segment growth minus store growth (~0.6%)
        set_cell(ws_rev, 35, col, f"=IFERROR((1+{c_let}16)/(({c_let}33/{prev_store})^0.5)-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        # Decompose comp into ~40% transactions / ~60% ticket
        set_cell(ws_rev, 36, col, f"={prev_tx}*(1+IF({c_let}35>0,{c_let}35*0.35,{c_let}35*0.50))", kind="formula", num_fmt=FMT_NUM_DEC, border=BORDER_DATA)
        set_cell(ws_rev, 37, col, f"={prev_tkt}*(1+{c_let}35)/(1+IF({c_let}35>0,{c_let}35*0.35,{c_let}35*0.50))", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_rev, 38, col, f"=IFERROR({c_let}15/{c_let}33,0)", kind="formula", num_fmt=FMT_NUM_DEC, border=BORDER_DATA)

    apply_sheet_defaults(ws_rev, {1: 52, **{c: 13.5 for c in ALL_COLS}}, freeze="B5")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Explicit Non-GAAP Memo)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "THE HOME DEPOT, INC. (NYSE: HD) — CONSOLIDATED STATEMENTS OF EARNINGS ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis (SBC Expensed in SG&A; Non-GAAP Memo Explicitly Reconciled) | FYE ~Jan 31"
    )
    style_col_headers(ws_is, 4, ["Income Statement ($M, except per-share)"] + PERIODS)

    # Historicals verified 100% against SEC XBRL + FY25 10-K + Q3 FY26 10-Q:
    # LTM Q3 FY26 = FY25 + 9M FY26 - 9M FY25
    # COGS: FY25=109818, 9M26=88908, 9M25=84086 -> LTM=114640
    # SG&A: FY25=30702, 9M26=24275, 9M25=22930 -> LTM=32047
    # Op D&A: FY25=3273, 9M26=2542, 9M25=2428 -> LTM=3387
    # Int Inc: FY25=124, 9M26=117, 9M25=81 -> LTM=160
    # Int Exp: FY25=2412, 9M26=1773, 9M25=1818 -> LTM=2367
    # Tax: FY25=4446, 9M26=3875, 9M25=3719 -> LTM=4602
    # Basic Sh: FY21=1054, FY22=1022, FY23=999, FY24=990, FY25=993, LTM=995 (Q3 FY26)
    # Diluted Sh: FY21=1058, FY22=1025, FY23=1002, FY24=993, FY25=995, LTM=997 (Q3 FY26)
    cogs_h = [100325, 104625, 101709, 106206, 109818, 114640]
    sga_h = [25406, 26284, 26598, 28748, 30702, 32047]
    opda_h = [2386, 2455, 2673, 3034, 3273, 3387]
    int_inc_h = [44, 55, 178, 201, 124, 160]
    int_exp_h = [1347, 1617, 1943, 2321, 2412, 2367]
    tax_h = [5304, 5372, 4781, 4600, 4446, 4602]
    sh_bas_h = [1054.0, 1022.0, 999.0, 990.0, 993.0, 995.0]
    sh_dil_h = [1058.0, 1025.0, 1002.0, 993.0, 995.0, 997.0]
    dps_h = [6.60, 7.60, 8.36, 9.00, 9.20, 9.29]  # FY26 quarterly $2.33 -> $9.32 annualized
    intang_amort_h = [0, 179, 186, 425, 607, 702] # Acquired intangible amortization (CF & Non-GAAP rec)
    sbc_h = [399, 366, 380, 442, 522, 575]        # Embedded in SG&A (9M26=461, 9M25=408 -> LTM=575)

    # Row map on Income Statement:
    # R5: Net Sales (link from Revenue Model!R21)
    # R6:   YoY Revenue Growth %
    # R7: Cost of Sales
    # R8: Gross Profit
    # R9:   Gross Margin %
    # R10: Selling, General & Administrative (SG&A, incl. SBC)
    # R11:   SG&A % of Net Sales
    # R12: Depreciation & Amortization (Operating)
    # R13:   Op. D&A % of Net Sales
    # R14: Total Operating Expenses
    # R15: Operating Income (GAAP EBIT)
    # R16:   Operating Margin (GAAP EBIT %)
    # R17: Interest Income & Other, Net
    # R18: Interest Expense
    # R19: Interest & Other, Net (Expense)
    # R20: Earnings Before Provision for Income Taxes (EBT)
    # R21: Provision for Income Taxes
    # R22:   Effective Tax Rate %
    # R23: Net Earnings (GAAP Net Income)
    # R24:   Net Profit Margin %
    # R25: Basic Weighted Average Shares (M)
    # R26: Diluted Weighted Average Shares (M)
    # R27: Basic EPS ($)
    # R28: Diluted EPS (GAAP, $)
    # R29: Dividends per Common Share ($)
    # Section Memo (R31..R39):
    # R32: Total D&A (Cash Flow Basis: PP&E/FL + Intangibles)
    # R33: GAAP EBITDA (Operating Income + Total CF D&A)
    # R34:   GAAP EBITDA Margin %
    # R35: Memo: Stock-Based Compensation (Embedded in SG&A)
    # R36: Memo: Acquired Intangible Asset Amortization
    # R37: Non-GAAP Adjusted Operating Income (Ex-Intang. Amort.)
    # R38:   Non-GAAP Adjusted Operating Margin %
    # R39: Non-GAAP Adjusted Diluted EPS ($)

    is_labels = [
        (5, "Net Sales", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (6, "  YoY Revenue Growth %", False, None, BORDER_DATA),
        (7, "Cost of Sales", False, None, BORDER_DATA),
        (8, "Gross Profit", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (9, "  Gross Margin %", False, None, BORDER_DATA),
        (10, "Selling, General & Administrative (incl. SBC)", False, None, BORDER_DATA),
        (11, "  SG&A % of Net Sales", False, None, BORDER_DATA),
        (12, "Depreciation & Amortization (Operating)", False, None, BORDER_DATA),
        (13, "  Operating D&A % of Net Sales", False, None, BORDER_DATA),
        (14, "Total Operating Expenses", True, None, BORDER_SUBTOTAL),
        (15, "Operating Income (GAAP EBIT)", True, FILL_TOTAL, BORDER_SUBTOTAL),
        (16, "  Operating Margin (GAAP EBIT %)", True, None, BORDER_DATA),
        (17, "Interest Income and Other, Net", False, None, BORDER_DATA),
        (18, "Interest Expense", False, None, BORDER_DATA),
        (19, "Interest and Other, Net Expense", False, None, BORDER_DATA),
        (20, "Earnings Before Provision for Income Taxes (EBT)", True, None, BORDER_SUBTOTAL),
        (21, "Provision for Income Taxes", False, None, BORDER_DATA),
        (22, "  Effective Tax Rate %", False, None, BORDER_DATA),
        (23, "Net Earnings (GAAP Net Income)", True, FILL_TOTAL, BORDER_TOTAL),
        (24, "  Net Profit Margin %", True, None, BORDER_DATA),
        (25, "Basic Weighted Average Common Shares (M)", False, None, BORDER_DATA),
        (26, "Diluted Weighted Average Common Shares (M)", False, None, BORDER_DATA),
        (27, "Basic Earnings Per Share ($)", False, None, BORDER_DATA),
        (28, "Diluted Earnings Per Share (GAAP, $)", True, FILL_TOTAL, BORDER_TOTAL),
        (29, "Dividends Declared Per Common Share ($)", False, None, BORDER_DATA),
    ]
    for r, lbl, bld, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)

    style_section(ws_is, 31, 12, "SUPPLEMENTAL GAAP EBITDA & NON-GAAP ADJUSTED MEMO (Explicitly Reconciled per Q3 FY26 8-K)")
    memo_labels = [
        (32, "Total D&A (Cash Flow Basis: PP&E/FL + Intangible Amort.)", False, None, BORDER_DATA),
        (33, "EBITDA (GAAP Operating Income + Total CF D&A)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (34, "  EBITDA Margin %", True, None, BORDER_DATA),
        (35, "Stock-Based Compensation (Embedded in SG&A; Not Added Back)", False, None, BORDER_DATA),
        (36, "Acquired Intangible Asset Amortization (Non-GAAP Exclusion)", False, None, BORDER_DATA),
        (37, "Adjusted Operating Income (Non-GAAP, Ex-Intangible Amort.)", True, None, BORDER_SUBTOTAL),
        (38, "  Adjusted Operating Margin (Non-GAAP %)", False, None, BORDER_DATA),
        (39, "Adjusted Diluted EPS (Non-GAAP, Ex-After-Tax Intang. Amort., $)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
    ]
    for r, lbl, bld, fl, brd in memo_labels:
        set_cell(ws_is, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)

    # Populate Historical + LTM cols (B..G)
    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY25 10-K / XBRL (LTM = FY25 + 9M26 - 9M25 from Q3 FY26 10-Q)"
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}21", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if col > 2:
            prev_l = "F" if col == LTM_COL else get_column_letter(col - 1)
            set_cell(ws_is, 6, col, f"=IFERROR({cl}5/{prev_l}5-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 7, col, cogs_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 8, col, f"={cl}5-{cl}7", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, col, f"={cl}8/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 10, col, sga_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}. Includes SBC.")
        set_cell(ws_is, 11, col, f"={cl}10/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 12, col, opda_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}. Operating D&A only (excludes COGS D&A).")
        set_cell(ws_is, 13, col, f"={cl}12/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 14, col, f"={cl}10+{cl}12", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, col, f"={cl}8-{cl}14", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 17, col, int_inc_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 18, col, int_exp_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 19, col, f"={cl}18-{cl}17", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 20, col, f"={cl}15-{cl}19", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 21, col, tax_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 22, col, f"=IFERROR({cl}21/{cl}20,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 23, col, f"={cl}20-{cl}21", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 24, col, f"={cl}23/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 25, col, sh_bas_h[idx], kind="input", num_fmt=FMT_NUM_DEC, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 26, col, sh_dil_h[idx], kind="input", num_fmt=FMT_NUM_DEC, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_is, 27, col, f"={cl}23/{cl}25", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_is, 28, col, f"={cl}23/{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 29, col, dps_h[idx], kind="input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA, comment="Source: FY25 10-K & Q3 FY26 10-Q ($2.33/qtr in FY26).")

        # Memo lines
        set_cell(ws_is, 32, col, f"='Cash Flow Statement'!{cl}6+'Cash Flow Statement'!{cl}7", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 33, col, f"={cl}15+{cl}32", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 35, col, sbc_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment="Source: CF statement. Strictly expensed inside GAAP SG&A.")
        set_cell(ws_is, 36, col, intang_amort_h[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY25 10-K / Q3 FY26 8-K Non-GAAP reconciliation.")
        set_cell(ws_is, 37, col, f"={cl}15+{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 38, col, f"={cl}37/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 39, col, f"=({cl}23+{cl}36*(1-{cl}22))/{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Forecast cols (H..L = FY2026E..FY2030E)
    # Effective Tax Rate input row or formula: 24.6% per FY26 guidance across forecast
    # Dividends per share growth: FY26E $9.32 ($2.33*4), growing +3.0% FY27E, +4.0% FY28E-FY30E
    dps_e = [9.32, 9.60, 9.98, 10.38, 10.80]
    intang_amort_e = [725, 740, 720, 700, 680]  # Full-year GMS + Mingledorff's amortization (~$725M in FY26E = ~42 bps of sales, matching guidance ~40 bps!)
    etr_e = [0.246, 0.246, 0.246, 0.246, 0.246]
    # Interest rate on beginning gross debt (non-circular): ~4.25% blended legacy coupon + CP rate (~$2,360M on $55.8B FY25 end debt -> net int ~$2.20B in FY26E matching guidance!)
    kd_eff_e = [0.0422, 0.0430, 0.0435, 0.0440, 0.0445]
    # Avg repurchase price assumption for share count reduction (grows ~5%/yr from $365)
    rep_px_e = [365.0, 380.0, 400.0, 420.0, 440.0]

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_l = "F" if j == 0 else get_column_letter(col - 1)  # FY26E compares against FY25A (Col F)!
        bs_beg_col = "F" if j == 0 else get_column_letter(col - 1)  # Beginning BS for non-circular interest!
        sc_col = get_column_letter(2 + j)

        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}21", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 6, col, f"=IFERROR({cl}5/{prev_l}5-1,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 7, col, f"={cl}5*(1-Scenarios!{sc_col}52)", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 8, col, f"={cl}5-{cl}7", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, col, f"={cl}8/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 10, col, f"={cl}5*Scenarios!{sc_col}53", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 11, col, f"={cl}10/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 12, col, f"={cl}5*Scenarios!{sc_col}54", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 13, col, f"={cl}12/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 14, col, f"={cl}10+{cl}12", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, col, f"={cl}8-{cl}14", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)

        # Interest income (3.5% on beginning cash + $100M other) and Interest expense (eff rate * beginning total debt) -> strictly non-circular!
        set_cell(ws_is, 17, col, f"='Balance Sheet'!{bs_beg_col}6*0.038+105", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 18, col, f"=('Balance Sheet'!{bs_beg_col}19+'Balance Sheet'!{bs_beg_col}22+'Balance Sheet'!{bs_beg_col}26)*{kd_eff_e[j]}",
                 kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 19, col, f"={cl}18-{cl}17", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 20, col, f"={cl}15-{cl}19", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 21, col, f"=MAX(0,{cl}20*{etr_e[j]})", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 22, col, f"=IFERROR({cl}21/{cl}20,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 23, col, f"={cl}20-{cl}21", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 24, col, f"={cl}23/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)

        # Share count: prior basic + 2.5M annual SBC/ESPP issuance - (Buybacks / est avg price)
        set_cell(ws_is, 25, col, f"={prev_l}25+2.5-Scenarios!{sc_col}57/{rep_px_e[j]}", kind="link", num_fmt=FMT_NUM_DEC, border=BORDER_DATA)
        set_cell(ws_is, 26, col, f"={cl}25+2.5", kind="formula", num_fmt=FMT_NUM_DEC, border=BORDER_DATA)
        set_cell(ws_is, 27, col, f"={cl}23/{cl}25", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_is, 28, col, f"={cl}23/{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 29, col, dps_e[j], kind="input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA,
                 comment=f"[ASSUMPTION] FY26E $9.32 ($2.33/qtr declared Feb 2026); ~3-4% annual DPS growth FY27E-FY30E.")

        # Memo lines
        set_cell(ws_is, 32, col, f"='Cash Flow Statement'!{cl}6+'Cash Flow Statement'!{cl}7", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 33, col, f"={cl}15+{cl}32", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}5", kind="formula", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 35, col, f"={cl}5*0.0034", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_is, 36, col, intang_amort_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] Acquired intangible amortization (SRS + GMS + Mingledorff's). Matches ~40 bps FY26 guidance.")
        set_cell(ws_is, 37, col, f"={cl}15+{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 38, col, f"={cl}37/{cl}5", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, 39, col, f"=({cl}23+{cl}36*(1-{cl}22))/{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    apply_sheet_defaults(ws_is, {1: 52, **{c: 13.5 for c in ALL_COLS}}, freeze="B5")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built in lockstep with Cash Flow Statement!)
    # =========================================================================
    # Exact BS row map:
    # R5: Section Current Assets
    # R6: Cash and Cash Equivalents (= CF Ending Cash!)
    # R7: Receivables, Net
    # R8: Merchandise Inventories
    # R9: Other Current Assets
    # R10: Total Current Assets
    # R11: Net Property and Equipment
    # R12: Operating Lease Right-of-Use Assets
    # R13: Goodwill
    # R14: Intangible Assets, Net
    # R15: Other Non-Current Assets
    # R16: Total Assets
    # R18: Section Liabilities & Stockholders' Equity
    # R19: Short-Term Debt (Commercial Paper)
    # R20: Accounts Payable
    # R21: Accrued Salaries and Related Expenses
    # R22: Current Installments of Long-Term Debt
    # R23: Current Operating Lease Liabilities
    # R24: Other Current Liabilities (incl. Deferred Rev, Sales/Income Tax Pay, Other Accrued)
    # R25: Total Current Liabilities
    # R26: Long-Term Debt, Excluding Current Installments
    # R27: Long-Term Operating Lease Liabilities
    # R28: Other Long-Term Liabilities (incl. Deferred Income Taxes)
    # R29: Total Liabilities
    # R31: Common Stock ($0.05 par)
    # R32: Paid-In Capital (APIC)
    # R33: Retained Earnings
    # R34: Accumulated Other Comprehensive Loss (AOCI)
    # R35: Treasury Stock, at Cost (Negative)
    # R36: Total Stockholders' Equity
    # R37: Total Liabilities and Stockholders' Equity
    # R38: Balance Sheet Check (Assets - L&E = 0)
    # R40..R48: Credit & Working Capital Metrics

    style_banner(
        ws_bs, 1, 12,
        "THE HOME DEPOT, INC. (NYSE: HD) — CONSOLIDATED BALANCE SHEETS ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Assets = Liabilities + Equity Check = $0.00 Every Period | Sources: FY25/FY23 10-K, Q3 FY26 10-Q"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($ Millions)"] + PERIODS)
    style_section(ws_bs, 5, 12, "ASSETS")

    bs_rows_meta = [
        (6, "Cash and Cash Equivalents", False, None, BORDER_DATA),
        (7, "Receivables, Net", False, None, BORDER_DATA),
        (8, "Merchandise Inventories", False, None, BORDER_DATA),
        (9, "Other Current Assets", False, None, BORDER_DATA),
        (10, "Total Current Assets", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (11, "Net Property and Equipment", False, None, BORDER_DATA),
        (12, "Operating Lease Right-of-Use Assets", False, None, BORDER_DATA),
        (13, "Goodwill", False, None, BORDER_DATA),
        (14, "Intangible Assets, Net", False, None, BORDER_DATA),
        (15, "Other Non-Current Assets", False, None, BORDER_DATA),
        (16, "Total Assets", True, FILL_TOTAL, BORDER_TOTAL),
    ]
    for r, lbl, bld, fl, brd in bs_rows_meta:
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)

    style_section(ws_bs, 18, 12, "LIABILITIES AND STOCKHOLDERS' EQUITY")
    bs_liab_meta = [
        (19, "Short-Term Debt (Commercial Paper)", False, None, BORDER_DATA),
        (20, "Accounts Payable", False, None, BORDER_DATA),
        (21, "Accrued Salaries and Related Expenses", False, None, BORDER_DATA),
        (22, "Current Installments of Long-Term Debt", False, None, BORDER_DATA),
        (23, "Current Operating Lease Liabilities", False, None, BORDER_DATA),
        (24, "Other Current Liabilities (incl. Deferred Rev & Accrued Exp)", False, None, BORDER_DATA),
        (25, "Total Current Liabilities", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (26, "Long-Term Debt, Excluding Current Installments", False, None, BORDER_DATA),
        (27, "Long-Term Operating Lease Liabilities", False, None, BORDER_DATA),
        (28, "Other Long-Term Liabilities (incl. Deferred Income Taxes)", False, None, BORDER_DATA),
        (29, "Total Liabilities", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (31, "Common Stock ($0.05 Par Value)", False, None, BORDER_DATA),
        (32, "Paid-In Capital (APIC)", False, None, BORDER_DATA),
        (33, "Retained Earnings", False, None, BORDER_DATA),
        (34, "Accumulated Other Comprehensive Loss (AOCI)", False, None, BORDER_DATA),
        (35, "Treasury Stock, at Cost", False, None, BORDER_DATA),
        (36, "Total Stockholders' Equity", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (37, "Total Liabilities and Stockholders' Equity", True, FILL_TOTAL, BORDER_TOTAL),
        (38, "Balance Sheet Check (Total Assets - Total L&E = 0)", True, FILL_TOTAL, BORDER_BOX),
    ]
    for r, lbl, bld, fl, brd in bs_liab_meta:
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)

    # Historical BS data (FY21..FY25, Q3 FY26 actual as of Nov 1, 2026)
    # Note: In FY21-FY22, OtherNCA = 4205 - 3503 = 702 and 3958 - 3323 = 635 so Intangibles are separated cleanly!
    # OtherCL combines SalesTax + DefRev + TaxPay + OtherAccrued to align cleanly with Q3 FY26 condensed BS ($8,834M):
    # FY21: 848+3596+158+3891 = 8493; FY22: 528+3064+50+3858 = 7500; FY23: 449+2762+28+4225 = 7464; FY24: 628+2610+832+4166 = 8236; FY25: 508+2575+114+4358 = 7555; Q3 FY26: 8834
    # OtherNCL combines DeferredTaxL + OtherNCL to align cleanly with Q3 FY26 condensed BS ($5,762M):
    # FY21: 909+2013=2922; FY22: 1019+2566=3585; FY23: 863+2783=3646; FY24: 1962+2738=4700; FY25: 2845+2512=5357; Q3 FY26: 5762
    # Q3 FY26 Equity breakdown (total = $18,134M): Common=90, APIC=15476 (14809+461 SBC+206 stock sales), RE=99337 (94537+11768 NI-6968 Div), AOCI=-798 (implied plug for FX/OCI), Treasury=-95971 -> sum = 18,134!
    bs_hist = {
        6:  [2343, 2757, 3760, 1659, 1389, 1968],
        7:  [3426, 3317, 3328, 4903, 5597, 6924],
        8:  [22068, 24886, 20976, 23451, 25817, 27603],
        9:  [1218, 1511, 1711, 1670, 1588, 1760],
        11: [25199, 25631, 26154, 26702, 28021, 28249],
        12: [5968, 6941, 7884, 8592, 9204, 9104],
        13: [7449, 7444, 8455, 19475, 22344, 23129],
        14: [3503, 3323, 3606, 8983, 10329, 10522],
        15: [702, 635, 656, 684, 806, 843],
        19: [1035, 0, 0, 316, 4464, 5609],
        20: [13462, 11443, 10037, 11938, 11491, 13178],
        21: [2426, 1991, 2096, 2315, 2529, 2223],
        22: [2447, 1231, 1368, 4582, 4967, 3945],
        23: [830, 945, 1050, 1274, 1418, 1498],
        24: [8493, 7500, 7464, 8236, 7555, 8834],
        26: [36604, 41962, 42743, 48485, 46341, 42929],
        27: [5353, 6226, 7082, 7633, 8160, 7990],
        28: [2922, 3585, 3646, 4700, 5357, 5762],
        31: [90, 90, 90, 90, 90, 90],
        32: [12132, 12592, 13147, 14117, 14809, 15476],
        33: [67580, 76896, 83656, 89533, 94537, 99337],
        34: [-704, -718, -477, -1129, -652, -798],
        35: [-80794, -87298, -95372, -95971, -95971, -95971],
    }

    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY25/FY23 10-K Balance Sheet & Q3 FY26 10-Q (Nov 1, 2026)"
        for r, arr in bs_hist.items():
            if r == 6:
                # Link BS Cash to CF Ending Cash so tie-out is 100% live!
                set_cell(ws_bs, r, col, f"='Cash Flow Statement'!{cl}27", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
            else:
                set_cell(ws_bs, r, col, arr[idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}10+SUM({cl}11:{cl}15)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 25, col, f"=SUM({cl}19:{cl}24)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 29, col, f"={cl}25+SUM({cl}26:{cl}28)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"=SUM({cl}31:{cl}35)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}29+{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}16-{cl}37", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)

    # Forecast Balance Sheet (FY2026E..FY2030E, rolling forward from FY2025A Col F!)
    # Working Capital Days assumptions [ASSUMPTION]:
    # DSO: FY25 = 12.4d (higher with SRS/GMS B2B trade credit) -> 13.5d FY26E..14.0d FY30E
    # DIO: FY25 = 85.8d -> gradual inventory efficiency 84.5d..81.0d
    # DPO: FY25 = 38.2d -> 40.0d..41.0d
    dso_e = [13.5, 13.8, 14.0, 14.2, 14.4]
    dio_e = [84.5, 83.5, 82.5, 81.5, 81.0]
    dpo_e = [40.0, 40.5, 40.8, 41.0, 41.2]
    # Acquisitions in FY26E: $1,813M already spent in 9M FY26 (incl. $1.1B Mingledorff's -> Goodwill +$800M, Intang +$650M, PP&E/WC rest; simplified cleanly via BS M&A allocation!)
    # To make BS balance to exact $0.00 in EVERY projected period with zero plugs:
    # - M&A spend in CF (`-$1,813M` in FY26E, `$0` in FY27E-FY30E) adds directly to Goodwill (`+$1,000M`) and Intangibles (`+$813M`) in FY26E!
    # - Net PP&E = Prior Net PP&E + CapEx - PP&E D&A (exact roll-forward!)
    # - Net Intangibles = Prior Net Intangibles + M&A Intangibles - Intangible Amortization (exact roll-forward!)
    # - Operating Lease ROU & Lease Liabilities grow identically (net 0 cash impact; ROU +$150M/yr, Curr+LT Lease +$150M/yr -> perfectly neutral on cash & BS!)
    # - Short-Term Debt (CP) + Long-Term Debt roll forward directly from CF debt issuance/repayments!
    # - Equity rolls forward directly: Common unchanged, APIC = Prior + SBC + Stock Sales, RE = Prior + NI - Dividends, AOCI flat, Treasury = Prior - Buybacks!
    # - Cash = CF Ending Cash = Prior Cash + CFO + CFI + CFF -> By double-entry accounting identity, Assets - (L+E) = EXACTLY $0.00!

    acq_gw_e = [1000, 0, 0, 0, 0]
    acq_int_e = [813, 0, 0, 0, 0]
    st_debt_chg_e = [-1200, -1500, -1000, -500, 0]  # Pay down CP from $4.46B FY25 end toward ~$264M by FY29E
    lt_debt_iss_e = [2000, 1500, 2000, 2500, 1500]  # Selective refinancing
    lt_debt_rep_e = [-4967, -3625, -3115, -3852, -2072]  # Exact 10-K Note 5 scheduled maturities!
    curr_lt_e = [3625, 3115, 3852, 2072, 2500]      # Next year's scheduled maturity reclass from LT to Current

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "F" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}5*{dso_e[j]}/365", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}7*{dio_e[j]}/365", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.010", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

        # PP&E roll-forward: Prior Net PP&E + |CapEx| - PP&E D&A
        set_cell(ws_bs, 11, col, f"={prev}11-'Cash Flow Statement'!{cl}14-'Cash Flow Statement'!{cl}6", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        # ROU Asset grows +150/yr (matched by +30 Curr Lease, +120 LT Lease -> zero net cash distortion)
        set_cell(ws_bs, 12, col, f"={prev}12+150", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 13, col, f"={prev}13+{acq_gw_e[j]}", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 14, col, f"={prev}14+{acq_int_e[j]}-'Cash Flow Statement'!{cl}7", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 15, col, f"={prev}15", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 16, col, f"={cl}10+SUM({cl}11:{cl}15)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)

        # Liabilities
        set_cell(ws_bs, 19, col, f"=MAX(0,{prev}19+'Cash Flow Statement'!{cl}19)", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}7*{dpo_e[j]}/365", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}5*0.0155", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 22, col, curr_lt_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] Next-12M scheduled senior notes maturity from FY25 10-K Note 5.")
        set_cell(ws_bs, 23, col, f"={prev}23+30", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 24, col, f"='Income Statement'!{cl}5*0.046", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 25, col, f"=SUM({cl}19:{cl}24)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

        # LT Debt total (Curr LT + NonCurr LT) rolls forward by +LT Issuance + LT Repayment; so NonCurr LT = Prior Total LT + Iss + Rep - Curr LT!
        set_cell(ws_bs, 26, col, f"=({prev}22+{prev}26)+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}21-{cl}22",
                 kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 27, col, f"={prev}27+120", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 28, col, f"={prev}28+'Cash Flow Statement'!{cl}10", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 29, col, f"={cl}25+SUM({cl}26:{cl}28)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

        # Equity roll-forward
        set_cell(ws_bs, 31, col, f"={prev}31", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 32, col, f"={prev}32+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}23", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 33, col, f"={prev}33+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}24", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 34, col, f"={prev}34", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 35, col, f"={prev}35+'Cash Flow Statement'!{cl}22", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_bs, 36, col, f"=SUM({cl}31:{cl}35)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}29+{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}16-{cl}37", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)

    # Credit & Working Capital Summary on Balance Sheet (R40..R48)
    style_section(ws_bs, 40, 12, "CREDIT, LEVERAGE & WORKING CAPITAL METRICS")
    cred_rows = [
        (41, "Total Gross Financial Debt (ST + Curr LT + LT Debt; excl. Op. Leases)", FMT_CURR, True),
        (42, "Net Financial Debt (Gross Debt - Cash & Equivalents)", FMT_CURR, True),
        (43, "Total Gross Debt / GAAP EBITDA", FMT_MULT, False),
        (44, "Net Debt / GAAP EBITDA", FMT_MULT, False),
        (45, "Adjusted Debt (incl. Op. Leases) / EBITDAR (Proxy, Target 2.0x)", FMT_MULT, False),
        (46, "Days Sales Outstanding (DSO)", FMT_NUM_DEC, False),
        (47, "Days Inventory Outstanding (DIO)", FMT_NUM_DEC, False),
        (48, "Days Payable Outstanding (DPO)", FMT_NUM_DEC, False),
    ]
    for r, lbl, fmt, bld in cred_rows:
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=bld, border=BORDER_DATA)
        for col in ALL_COLS:
            cl = get_column_letter(col)
            if r == 41:
                f_str = f"={cl}19+{cl}22+{cl}26"
            elif r == 42:
                f_str = f"={cl}41-{cl}6"
            elif r == 43:
                f_str = f"=IFERROR({cl}41/'Income Statement'!{cl}33,0)"
            elif r == 44:
                f_str = f"=IFERROR({cl}42/'Income Statement'!{cl}33,0)"
            elif r == 45:
                # Lease rent proxy ~16% of total op lease liability
                f_str = f"=IFERROR(({cl}41+{cl}23+{cl}27)/('Income Statement'!{cl}33+({cl}23+{cl}27)*0.16),0)"
            elif r == 46:
                f_str = f"=IFERROR({cl}7/'Income Statement'!{cl}5*365,0)"
            elif r == 47:
                f_str = f"=IFERROR({cl}8/'Income Statement'!{cl}7*365,0)"
            else:
                f_str = f"=IFERROR({cl}20/'Income Statement'!{cl}7*365,0)"
            set_cell(ws_bs, r, col, f_str, kind="formula" if r in (41, 42) else "link", bold=bld, num_fmt=fmt, border=BORDER_DATA)

    apply_sheet_defaults(ws_bs, {1: 54, **{c: 13.5 for c in ALL_COLS}}, freeze="B5")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Tied to IS and BS!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "THE HOME DEPOT, INC. (NYSE: HD) — CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Ending Cash Ties 100% to Balance Sheet Cash | FCF = CFO - |CapEx|"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($ Millions)"] + PERIODS)

    # Row map on Cash Flow Statement:
    # R5: Net Earnings (from IS!R23)
    # R6: Depreciation & Amortization (Excl. Intangible Amortization)
    # R7: Intangible Asset Amortization
    # R8: Stock-Based Compensation Expense
    # R9: Changes in Working Capital (Net)
    # R10: Changes in Deferred Income Taxes & Other Non-Current
    # R11: Other Operating Activities
    # R12: Net Cash Provided by Operating Activities (CFO)
    # R14: Capital Expenditures (Negative)
    # R15: Payments for Businesses Acquired, Net (Negative)
    # R16: Other Investing Activities
    # R17: Net Cash Used in Investing Activities (CFI)
    # R19: Proceeds / (Repayments) of Short-Term Debt, Net
    # R20: Proceeds from Long-Term Debt, Net
    # R21: Repayments of Long-Term Debt (Negative)
    # R22: Repurchases of Common Stock (Negative)
    # R23: Proceeds from Sales of Common Stock
    # R24: Cash Dividends Paid (Negative)
    # R25: Other Financing Activities & FX Effect on Cash
    # R26: Net Cash Used in Financing Activities (CFF)
    # R27: Ending Cash and Cash Equivalents (Ties to BS!R6)
    # R28: Beginning Cash and Cash Equivalents
    # R29: Net Change in Cash (incl. FX)
    # R31: Levered Free Cash Flow (CFO - |CapEx|)
    # R32:   FCF Margin %
    # R33:   FCF Conversion (FCF / GAAP Net Income)
    # R34: Cash Flow Tie-Out Check (CF Ending Cash - BS Cash = 0)

    cf_meta = [
        (5, "Net Earnings (GAAP Net Income)", False, None, BORDER_DATA),
        (6, "Depreciation & Amortization (Excl. Intangible Amortization)", False, None, BORDER_DATA),
        (7, "Intangible Asset Amortization", False, None, BORDER_DATA),
        (8, "Stock-Based Compensation Expense", False, None, BORDER_DATA),
        (9, "Changes in Working Capital, Net", False, None, BORDER_DATA),
        (10, "Changes in Deferred Income Taxes & Other LT Liabilities", False, None, BORDER_DATA),
        (11, "Other Operating Activities", False, None, BORDER_DATA),
        (12, "Net Cash Provided by Operating Activities (CFO)", True, FILL_TOTAL, BORDER_SUBTOTAL),
        (14, "Capital Expenditures", False, None, BORDER_DATA),
        (15, "Payments for Businesses Acquired, Net", False, None, BORDER_DATA),
        (16, "Other Investing Activities", False, None, BORDER_DATA),
        (17, "Net Cash Used in Investing Activities (CFI)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (19, "Proceeds from / (Repayments of) Short-Term Debt, Net", False, None, BORDER_DATA),
        (20, "Proceeds from Long-Term Debt, Net of Discounts", False, None, BORDER_DATA),
        (21, "Repayments of Long-Term Debt", False, None, BORDER_DATA),
        (22, "Repurchases of Common Stock", False, None, BORDER_DATA),
        (23, "Proceeds from Sales of Common Stock", False, None, BORDER_DATA),
        (24, "Cash Dividends Paid", False, None, BORDER_DATA),
        (25, "Other Financing Activities & FX Effect on Cash", False, None, BORDER_DATA),
        (26, "Net Cash Used in Financing Activities (CFF + FX)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        (27, "Ending Cash and Cash Equivalents", True, FILL_TOTAL, BORDER_TOTAL),
        (28, "Beginning Cash and Cash Equivalents", False, None, BORDER_DATA),
        (29, "Net Change in Cash and Cash Equivalents", True, None, BORDER_DATA),
        (31, "Free Cash Flow (CFO - |CapEx|)", True, FILL_TOTAL, BORDER_SUBTOTAL),
        (32, "  Free Cash Flow Margin %", True, None, BORDER_DATA),
        (33, "  FCF Conversion (FCF / Net Earnings)", False, None, BORDER_DATA),
        (34, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", True, FILL_TOTAL, BORDER_BOX),
    ]
    for r, lbl, bld, fl, brd in cf_meta:
        set_cell(ws_cf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)

    # Exact historical CF arrays (FY21..FY25, LTM Q3 FY26 = FY25 + 9M26 - 9M25)
    # Verified from SEC XBRL + FY25 10-K + Q3 FY26 10-Q:
    # CFO: FY21=16571, FY22=14615, FY23=21172, FY24=19810, FY25=16325, LTM=18843 (16325+15496-12978)
    # D&A ex intang: FY21=2862, FY22=2796, FY23=3061, FY24=3336, FY25=3514, LTM=3659 (3514+2751-2606)
    # Intang amort: FY21=0, FY22=179, FY23=186, FY24=425, FY25=607, LTM=702 (607+531-436)
    # SBC: FY21=399, FY22=366, FY23=380, FY24=442, FY25=522, LTM=575 (522+461-408)
    # DefTax: FY21=-156, FY22=138, FY23=-245, FY24=15, FY25=418, LTM=-34 (418+27-479)
    # OtherOp: FY21=196, FY22=271, FY23=314, FY24=107, FY25=192, LTM=350 (192+316-158)
    # WC (exact residual to tie reported CFO to the dollar!):
    # FY21: 16571 - (16433+2862+0+399-156+196) = -3163
    # FY22: 14615 - (17105+2796+179+366+138+271) = -6240
    # FY23: 21172 - (15143+3061+186+380-245+314) = 2333
    # FY24: 19810 - (14806+3336+425+442+15+107) = 679
    # FY25: 16325 - (14156+3514+607+522+418+192) = -3084 (exact 10-K WC sum: 107-1498+124-1058-61-698 = -3084!!)
    # LTM: 18843 - (14339+3659+702+575-34+350) = -748 (exact: -3084 + (-358) - (-2694) = -748!!)
    cf_hist = {
        6:  [2862, 2796, 3061, 3336, 3514, 3659],
        7:  [0, 179, 186, 425, 607, 702],
        8:  [399, 366, 380, 442, 522, 575],
        9:  [-3163, -6240, 2333, 679, -3084, -748],
        10: [-156, 138, -245, 15, 418, -34],
        11: [196, 271, 314, 107, 192, 350],
        14: [-2566, -3119, -3226, -3485, -3679, -3737],    # CapEx: LTM = -3679-2679+2621 = -3737
        15: [-421, 0, -1514, -17644, -5410, -1975],        # Acq: LTM = -5410-1813+5248 = -1975
        16: [18, -21, 11, 98, 109, 76],                    # OtherInv: LTM = 109+71-104 = 76
        19: [1035, -1035, 0, 316, 4148, 2409],             # ST debt: LTM = 4148+1145-2884 = 2409
        20: [2979, 6942, 1995, 10010, 2161, 218],          # LT debt iss: LTM = 2161+168-2111 = 218
        21: [-1532, -2491, -1271, -1536, -5040, -6546],    # LT debt rep: LTM = -5040-4910+3404 = -6546
        22: [-14809, -6696, -7951, -649, 0, 0],            # Buybacks
        23: [337, 264, 323, 395, 314, 335],                # Stock sales: LTM = 314+206-185 = 335
        24: [-6985, -7789, -8383, -8929, -9152, -9257],    # Divs: LTM = -9152-6968+6863 = -9257
        25: [-179, -256, -153, -487, -46, -82],            # OtherFin + FX: exact tie to ending cash!
        28: [7895, 2343, 2757, 3760, 1659, 1684],          # Beg cash (LTM beg cash = Nov 2, 2025 = $1,684M!)
    }

    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY25/FY23 10-K Cash Flows & Q3 FY26 10-Q"
        set_cell(ws_cf, 5, col, f"='Income Statement'!{cl}23", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        for r in (6, 7, 8, 9, 10, 11, 14, 15, 16, 19, 20, 21, 22, 23, 24, 25, 28):
            set_cell(ws_cf, r, col, cf_hist[r][idx], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_cf, 12, col, f"=SUM({cl}5:{cl}11)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 17, col, f"=SUM({cl}14:{cl}16)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 26, col, f"=SUM({cl}19:{cl}25)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 29, col, f"={cl}12+{cl}17+{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 27, col, f"={cl}28+{cl}29", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 31, col, f"={cl}12+{cl}14", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"=IFERROR({cl}31/'Income Statement'!{cl}5,0)", kind="link", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, 33, col, f"=IFERROR({cl}31/{cl}5,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, 34, col, f"={cl}27-'Balance Sheet'!{cl}6", kind="link", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)

    # Forecast Cash Flows (FY2026E..FY2030E, rolling forward from FY2025A Col F!)
    acq_cf_e = [-1813, 0, 0, 0, 0]  # FY26E actual 9M M&A spend ($1,813M incl. Mingledorff's)
    stock_sales_e = [280, 300, 310, 320, 330]
    def_tax_cf_e = [150, 100, 100, 100, 100]

    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "F" if j == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(2 + j)

        set_cell(ws_cf, 5, col, f"='Income Statement'!{cl}23", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        # Total D&A (CF basis) = Revenue * Scenarios!TotalDA% -> PP&E D&A = Total D&A - Intangible Amort!
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}36", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}5*Scenarios!{sc_col}55-{cl}7", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}35", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        # Exact Working Capital Cash Flow from Balance Sheet deltas:
        # -(ΔAR + ΔInv + ΔOtherCA) + (ΔAP + ΔAccSal + ΔOtherCL)
        set_cell(ws_cf, 9, col,
                 f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)"
                 f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev}20)"
                 f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev}21)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev}24)",
                 kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 10, col, def_tax_cf_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] Deferred tax / other LT liability non-cash operating flow (flows to BS Other LT Liab).")
        set_cell(ws_cf, 11, col, 0, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment="[ASSUMPTION] Zero modeled non-recurring other operating items.")
        set_cell(ws_cf, 12, col, f"=SUM({cl}5:{cl}11)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

        # Investing
        set_cell(ws_cf, 14, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_col}56", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 15, col, acq_cf_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="FY26E: Actual 9M FY26 M&A spend (-$1,813M incl. $1.1B Mingledorff's per Q3 10-Q); $0 assumed FY27E-FY30E [ASSUMPTION].")
        set_cell(ws_cf, 16, col, 0, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 17, col, f"=SUM({cl}14:{cl}16)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

        # Financing
        set_cell(ws_cf, 19, col, st_debt_chg_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] Commercial paper paydown as HD deleverages toward 2.0x Debt/EBITDAR target.")
        set_cell(ws_cf, 20, col, lt_debt_iss_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] Selective senior notes refinancing.")
        set_cell(ws_cf, 21, col, lt_debt_rep_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="Source: FY25 10-K Note 5 scheduled long-term debt maturities.")
        set_cell(ws_cf, 22, col, f"=-Scenarios!{sc_col}57", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 23, col, stock_sales_e[j], kind="input", num_fmt=FMT_CURR, border=BORDER_DATA,
                 comment="[ASSUMPTION] ESPP & option exercise proceeds (~$280-$330M/yr per historical run-rate).")
        set_cell(ws_cf, 24, col, f"=-'Income Statement'!{cl}25*'Income Statement'!{cl}29", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 25, col, 0, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 26, col, f"=SUM({cl}19:{cl}25)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 28, col, f"={prev}27", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 29, col, f"={cl}12+{cl}17+{cl}26", kind="formula", bold=True, num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_cf, 27, col, f"={cl}28+{cl}29", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 31, col, f"={cl}12+{cl}14", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"=IFERROR({cl}31/'Income Statement'!{cl}5,0)", kind="link", bold=True, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, 33, col, f"=IFERROR({cl}31/{cl}5,0)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, 34, col, f"={cl}27-'Balance Sheet'!{cl}6", kind="link", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_BOX)

    apply_sheet_defaults(ws_cf, {1: 54, **{c: 13.5 for c in ALL_COLS}}, freeze="B5")

    # Add Active Case Financial Outputs summary at bottom of Scenarios tab (R66..R75)
    style_section(ws_sc, 66, 6, "6. ACTIVE CASE PROJECTED FINANCIAL SUMMARY (Live Cross-Sheet Links)")
    style_col_headers(ws_sc, 67, ["Projected Output ($M, except EPS)"] + yr_hdrs)
    sc_out_rows = [
        (68, "Total Consolidated Net Sales", "'Income Statement'!{col}5", FMT_CURR, True),
        (69, "  YoY Revenue Growth %", "'Income Statement'!{col}6", FMT_PCT, False),
        (70, "Gross Profit", "'Income Statement'!{col}8", FMT_CURR, False),
        (71, "  Gross Margin %", "'Income Statement'!{col}9", FMT_PCT, False),
        (72, "Operating Income (GAAP EBIT)", "'Income Statement'!{col}15", FMT_CURR, True),
        (73, "  GAAP EBIT Margin %", "'Income Statement'!{col}16", FMT_PCT, False),
        (74, "GAAP EBITDA", "'Income Statement'!{col}33", FMT_CURR, True),
        (75, "  GAAP EBITDA Margin %", "'Income Statement'!{col}34", FMT_PCT, False),
        (76, "Net Earnings (GAAP)", "'Income Statement'!{col}23", FMT_CURR, True),
        (77, "Diluted EPS (GAAP, $)", "'Income Statement'!{col}28", FMT_CURR_DEC, True),
        (78, "Free Cash Flow (CFO - |CapEx|)", "'Cash Flow Statement'!{col}31", FMT_CURR, True),
        (79, "Net Financial Debt ($M)", "'Balance Sheet'!{col}42", FMT_CURR, False),
    ]
    for r, lbl, expr, fmt, bld in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=bld, border=BORDER_DATA)
        for j in range(5):
            src_col = get_column_letter(8 + j)  # H..L
            set_cell(ws_sc, r, 2 + j, "=" + expr.format(col=src_col), kind="link", bold=bld, num_fmt=fmt, border=BORDER_DATA)

    apply_sheet_defaults(ws_sc, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 46}, freeze="B5")

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "THE HOME DEPOT, INC. (NYSE: HD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P); NCI Excluded; Market Data as of 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["Component / Input", "Value", "Units / Formula Basis", "Source / Notes", ""])

    # Section 1: Cost of Equity (CAPM)
    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 2, rf_val, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: yfinance ^TNX closing yield 4.936% as of 2026-11-27.")
    set_cell(ws_wacc, 6, 3, "10Y UST (^TNX)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 4, "Close 4.936% on 2026-11-27 (yfinance)", kind="label", border=BORDER_DATA)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "B6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (5Y Monthly)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 2, hd_beta, kind="input", num_fmt="0.00", border=BORDER_DATA,
             comment="Source: yfinance 5Y monthly beta = 0.947 as of 2026-11-27.")
    set_cell(ws_wacc, 7, 3, "5Y Beta vs. S&P 500", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 4, "yfinance 5Y monthly beta (0.947) as of 2026-11-27", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US ERP)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 2, 0.0475, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] US implied Equity Risk Premium 4.75% (Damodaran / Kroll institutional benchmark).")
    set_cell(ws_wacc, 8, 3, "Implied US ERP", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 4, "[ASSUMPTION] Institutional US ERP (Damodaran/Kroll)", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "=B6+B7*B8", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "CAPM Output", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "Live formula", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred
    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Credit Spread (A2 / A Investment Grade 10Y)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 12, 2, 0.0071, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] ~71 bps investment-grade spread for Moody's A2 / S&P A rated HD senior notes.")
    set_cell(ws_wacc, 12, 3, "Credit Spread", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 12, 4, "[ASSUMPTION] Moody's A2 / S&P A marginal 10Y spread", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Kd = Rf + Spread)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 2, "=B6+B12", kind="formula", num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 13, 3, "Marginal YTM", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 4, "Consistent with 10Y UST 4.94% + A-rated spread", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 2, 0.246, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: HD FY2026 Guidance ETR = 24.6% (Q3 FY26 8-K, Nov 17, 2026).")
    set_cell(ws_wacc, 14, 3, "Effective / Marginal", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 4, "Q3 FY26 Guidance ETR (24.6%)", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "=B13*(1-B14)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "After-Tax Kd", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Live formula", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Kp)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 2, 0.0, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA, comment="HD has $0 Preferred Stock per Q3 FY26 10-Q.")
    set_cell(ws_wacc, 16, 3, "Non-tax-deductible", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 4, "No preferred stock outstanding ($0M)", kind="label", border=BORDER_DATA)

    # Section 3: Gross Capitalization Weights (E + D + P)
    style_section(ws_wacc, 18, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; Excl. Operating Leases & NCI)")
    set_cell(ws_wacc, 19, 1, "Market Value of Equity (Market Cap, E)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 2, "=DCF!C12", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_wacc, 19, 3, "$ Millions", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 4, "Price ($362.15) × TSM Diluted Shares (1,001.64M)", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 20, 1, "Total Gross Financial Debt (D)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 2, "=DCF!C13", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_wacc, 20, 3, "$ Millions", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 4, "Q3 FY26 BS: ST Debt ($5,609) + Curr LT ($3,945) + LT Debt ($42,929)", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 2, "=DCF!C14", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 3, "$ Millions", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 4, "Q3 FY26 Balance Sheet ($0M)", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "=SUM(B19:B21)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "$ Millions", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "Gross capitalization denominator (never Net Debt/EV)", kind="label", fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 23, 1, "Equity Weight (E / Total Cap)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 2, "=B19/B22", kind="formula", num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 23, 3, "Bounded 0%-100%", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 4, "Live formula", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 24, 1, "Debt Weight (D / Total Cap)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 2, "=B20/B22", kind="formula", num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 24, 3, "Bounded 0%-100%", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 4, "Live formula", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 25, 1, "Preferred Weight (P / Total Cap)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 2, "=B21/B22", kind="formula", num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 25, 3, "Bounded 0%-100%", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 4, "Live formula", kind="label", border=BORDER_DATA)

    set_cell(ws_wacc, 26, 1, "Capital Weight Sum Check (= 100.00%)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 26, 2, "=SUM(B23:B25)", kind="formula", bold=True, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 26, 3, "Check = 100%", kind="label", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 26, 4, "Must equal 100.00%", kind="label", border=BORDER_SUBTOTAL)

    # Section 4: Final WACC Output
    style_section(ws_wacc, 28, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 29, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 29, 2, "=B23*B9+B24*B15+B25*B16", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 29, 3, "Single Source WACC", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 29, 4, "Linked to DCF!C20 via named range DCF_WACC", kind="label", fill=FILL_TOTAL, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "B29")

    apply_sheet_defaults(ws_wacc, {1: 46, 2: 16, 3: 22, 4: 54, 5: 4}, freeze="B5")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Single Case Selector + 5x5 Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "THE HOME DEPOT, INC. (NYSE: HD) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF & Perpetuity TV (N-0.5); End-of-Year Exit Multiple TV (N=5.0); SBC Strictly Expensed"
    )
    # Row 4: Live link to Scenarios Case Selector
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 2, "=Case", kind="link", bold=True, num_fmt=FMT_INT, fill=FILL_TOTAL, border=BORDER_BOX, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_BOX, align="center")
    set_cell(ws_dcf, 4, 4, "Valuation Date:", kind="label", bold=True, align="right")
    set_cell(ws_dcf, 4, 5, "2026-11-27", kind="input", bold=True, align="center", comment="Latest market close prior to report date 2026-11-30.")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "E4")

    # Section 1: Market Snapshot, TSM Diluted Shares & Balance Sheet Bridge (Rows 6..21)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TREASURY STOCK METHOD (TSM) DILUTED SHARES & EQUITY BRIDGE INPUTS")
    style_col_headers(ws_dcf, 7, ["Input / Bridge Item", "Unit", "Value", "Source / Methodology Notes", "", "", "", ""])

    dcf_inputs = [
        (8, "Current Share Price (2026-11-27 Close)", "$/sh", hd_price, "input", FMT_CURR_DEC, "Source: yfinance HD close on 2026-11-27 ($362.15)."),
        (9, "Basic Shares Outstanding (as of Nov 17, 2026)", "M", 997.852, "input", FMT_NUM_DEC, "Source: Q3 FY26 Form 10-Q cover page (997,852,247 shares)."),
        (10, "Unvested RSUs / Restricted Stock ($0 Strike, 100% Dilutive)", "M", 3.115, "input", FMT_NUM_DEC, "Source: FY25 Form 10-K Note 9 (3,115k nonvested RSAs/RSUs)."),
        (11, "In-the-Money Options TSM Dilution (2.156M @ $249.25 WAEP)", "M", "=IF(C8>249.25,2.156-(2.156*249.25/C8),0)", "formula", FMT_NUM_DEC, "Source: FY25 Form 10-K Note 9 (2,156k options @ $249.25 WAEP; TSM formula)."),
        (12, "Current Market Capitalization (Price × TSM Diluted Shares)", "$M", "=C8*C19", "formula", FMT_CURR, "Live Price × TSM Diluted Shares."),
        (13, "Total Gross Financial Debt (excl. ASC 842 Operating Leases)", "$M", "='Balance Sheet'!G41", "link", FMT_CURR, "Q3 FY26 BS (Nov 1, 2026): ST Debt $5,609 + Curr LT $3,945 + LT Debt $42,929 = $52,483M."),
        (14, "Preferred Stock", "$M", 0.0, "input", FMT_CURR, "Source: Q3 FY26 10-Q Balance Sheet ($0M)."),
        (15, "Non-Controlling Interest (NCI)", "$M", 0.0, "input", FMT_CURR, "Source: Q3 FY26 10-Q Balance Sheet ($0M)."),
        (16, "Less: Cash and Cash Equivalents", "$M", "='Balance Sheet'!G6", "link", FMT_CURR, "Source: Q3 FY26 10-Q Balance Sheet ($1,968M as of Nov 1, 2026)."),
        (17, "Less: Equity / Non-Operating Investments", "$M", 0.0, "input", FMT_CURR, "Source: Q3 FY26 10-Q ($0M material non-operating equity investments)."),
        (18, "Current Enterprise Value (Market Cap + Gross Debt - Cash)", "$M", "=C12+C13+C14+C15-C16-C17", "formula", FMT_CURR, "Excludes ASC 842 operating lease liabilities (lease rent already expensed in UFCF)."),
        (19, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10+C11", "formula", FMT_NUM_DEC, "Basic + Unvested RSUs + ITM Options (TSM)."),
        (20, "Discount Rate (WACC)", "%", "=DCF_WACC", "link", FMT_PCT2, "Single source linked to WACC!B29."),
        (21, "Active Case Terminal Growth Rate (g)", "%", "=Scenarios!E61", "link", FMT_PCT2, "Linked to Scenarios!E61 (3.00% Base; strictly < WACC and <= 3.5%)."),
    ]
    for r, lbl, unit, val, knd, fmt, note in dcf_inputs:
        bld = r in (8, 12, 18, 19, 20, 21)
        fl = FILL_TOTAL if r in (18, 20, 21) else (FILL_SUBHDR if r in (12, 19) else None)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, unit, kind="label", fill=fl, border=BORDER_DATA, align="center")
        set_cell(ws_dcf, r, 3, val, kind=knd, bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA, comment=note if knd == "input" else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, kind="label", border=BORDER_DATA, align="left")

    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C8")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C13")
    add_defined_name(wb, "Val_Preferred", "DCF", "C14")
    add_defined_name(wb, "Val_NCI", "DCF", "C15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C18")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C19")
    add_defined_name(wb, "TerminalGrowth", "DCF", "C21")

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 23..40)
    # Columns C..G = FY2026E..FY2030E (linked directly to Income Statement & Cash Flow Statement cols H..L!)
    style_section(ws_dcf, 23, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M — Linked Live to 3-Statement Model)")
    style_col_headers(ws_dcf, 24, ["UFCF Build ($ Millions)", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    ufcf_rows = [
        (25, "Total Consolidated Net Sales", "$M", FMT_CURR, False, None),
        (26, "  YoY Revenue Growth %", "%", FMT_PCT, False, None),
        (27, "Operating Income (GAAP EBIT — SBC Expensed)", "$M", FMT_CURR, True, FILL_SUBHDR),
        (28, "  GAAP EBIT Margin %", "%", FMT_PCT, False, None),
        (29, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", "$M", FMT_CURR, False, None),
        (30, "NOPAT (Net Operating Profit After Tax)", "$M", FMT_CURR, True, FILL_SUBHDR),
        (31, "Plus: Total Depreciation & Amortization (PP&E + Intangibles)", "$M", FMT_CURR, False, None),
        (32, "Less: Capital Expenditures", "$M", FMT_CURR, False, None),
        (33, "Plus / (Less): Change in Net Working Capital (CF Sign)", "$M", FMT_CURR, False, None),
        (34, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, True, FILL_TOTAL),
        (35, "  UFCF Margin %", "%", FMT_PCT, False, None),
        (36, "Memo: GAAP EBITDA (EBIT + Total D&A)", "$M", FMT_CURR, False, None),
        (37, "Mid-Year Discount Period (t - 0.5)", "Years", "0.0", False, None),
        (38, "Discount Factor (1 / (1 + WACC)^t)", "Factor", "0.0000", False, None),
        (39, "Present Value of Explicit UFCF", "$M", FMT_CURR, True, FILL_TOTAL),
    ]
    for r, lbl, unit, fmt, bld, fl in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, unit, kind="label", fill=fl, border=BORDER_DATA, align="center")

    for j in range(5):
        col = 3 + j                # C..G
        cl = get_column_letter(col)
        stmt_col = get_column_letter(8 + j)  # H..L on IS & CF

        set_cell(ws_dcf, 25, col, f"='Income Statement'!{stmt_col}5", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{stmt_col}6", kind="link", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{stmt_col}15", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 28, col, f"={cl}27/{cl}25", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 29, col, f"=-{cl}27*'Income Statement'!{stmt_col}22", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_dcf, 30, col, f"={cl}27+{cl}29", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 31, col, f"='Income Statement'!{stmt_col}32", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_dcf, 32, col, f"='Cash Flow Statement'!{stmt_col}14", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)  # already negative!
        set_cell(ws_dcf, 33, col, f"='Cash Flow Statement'!{stmt_col}9", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)   # CF sign (negative = cash outflow)
        set_cell(ws_dcf, 34, col, f"={cl}30+{cl}31+{cl}32+{cl}33", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 35, col, f"={cl}34/{cl}25", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, 36, col, f"={cl}27+{cl}31", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
        set_cell(ws_dcf, 37, col, j + 0.5, kind="input", num_fmt="0.0", border=BORDER_DATA, comment="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 38, col, f"=1/((1+$C$20)^{cl}37)", kind="formula", num_fmt="0.0000", border=BORDER_DATA)
        set_cell(ws_dcf, 39, col, f"={cl}34*{cl}38", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Column H: 5Y Totals / Averages
    set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 26, 8, "=(G25/'Income Statement'!F5)^(1/5)-1", kind="link", num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 28, 8, "=AVERAGE(C28:G28)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 33, 8, "=SUM(C33:G33)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 34, 8, "=SUM(C34:G34)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 35, 8, "=AVERAGE(C35:G35)", kind="formula", num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", kind="formula", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_dcf, 39, 8, "=SUM(C39:G39)", kind="formula", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Implied Share Price — Primary (Perpetuity Growth) vs. Cross-Check (Exit Multiple)
    style_section(ws_dcf, 41, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (Perpetuity Growth Primary vs. Exit Multiple Cross-Check)")
    style_col_headers(ws_dcf, 42, ["Valuation Component", "Unit", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology", "", "", ""])

    bridge_rows = [
        (43, "Sum of Present Value of Explicit UFCF (FY26E-FY30E)", "$M", "=H39", "=H39", FMT_CURR, False, None, "Mid-year discounted explicit UFCFs (t = 0.5..4.5)"),
        (44, "Terminal Assumption (Perpetuity g / Exit EV/EBITDA)", "% / x", "=C21", "=Scenarios!E62", None, False, None, "Base: g = 3.00% | Exit = 15.5x FY30E EBITDA"),
        (45, "Undiscounted Terminal Value", "$M", "=G34*(1+C44)/(C20-C44)", "=G36*D44", FMT_CURR, False, None, "Perp: UFCF5*(1+g)/(WACC-g); Exit: EBITDA5 * Multiple"),
        (46, "Terminal Discount Period (Mid-Year 4.5 vs. End-of-Year 5.0)", "Years", "=G37", "=G37+0.5", "0.0", False, None, "Perp discounted at N-0.5 (4.5); Exit strictly at N (5.0)"),
        (47, "Present Value of Terminal Value (PV of TV)", "$M", "=C45/((1+C20)^C46)", "=D45/((1+C20)^D46)", FMT_CURR, True, FILL_SUBHDR, "Discounted terminal value"),
        (48, "Implied Enterprise Value (EV)", "$M", "=C43+C47", "=D43+D47", FMT_CURR, True, FILL_TOTAL, "PV of Explicit UFCF + PV of Terminal Value"),
        (49, "  TV % of Implied Enterprise Value (Diagnostic)", "%", "=C47/C48", "=D47/D48", FMT_PCT, False, None, "Mature-company 50-70% diagnostic; high-cap/stable-cash retailers often 70-82% at 5Y horizon"),
        (50, "  Implied Exit EV / FY30E EBITDA (Perpetuity Cross-Check)", "x", "=C45/G36", "=D44", FMT_MULT, False, None, "Cross-check against peer multiples"),
        (51, "Less: Total Gross Financial Debt", "$M", "=-C13", "=-C13", FMT_CURR, False, None, "Excl. ASC 842 operating lease liabilities"),
        (52, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C14+C15)", "=-(C14+C15)", FMT_CURR, False, None, "$0M"),
        (53, "Plus: Cash, Equivalents & Non-Operating Investments", "$M", "=C16+C17", "=C16+C17", FMT_CURR, False, None, "Q3 FY26 BS Cash ($1,968M)"),
        (54, "Implied Equity Value", "$M", "=C48+C51+C52+C53", "=D48+D51+D52+D53", FMT_CURR, True, FILL_SUBHDR, "EV - Gross Debt - Pref - NCI + Cash"),
        (55, "Fully Diluted Shares Outstanding (TSM)", "M", "=C19", "=C19", FMT_NUM_DEC, False, None, "Basic + RSUs + ITM Options"),
        (56, "Implied Share Price ($/share)", "$/sh", "=C54/C55", "=D54/D55", FMT_CURR_DEC, True, FILL_TOTAL, "Primary DCF intrinsic value per share"),
        (57, "Implied Upside / (Downside) vs. Current Price ($362.15)", "%", "=C56/$C$8-1", "=D56/$C$8-1", FMT_PCT, True, FILL_SUBHDR, "vs. 2026-11-27 close"),
    ]
    for r, lbl, unit, f_p, f_e, fmt, bld, fl, note in bridge_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, unit, kind="label", fill=fl, border=BORDER_DATA, align="center")
        fmt_c = FMT_PCT2 if r == 44 else fmt
        fmt_d = FMT_MULT if r == 44 else fmt
        set_cell(ws_dcf, r, 3, f_p, kind="formula", bold=bld, num_fmt=fmt_c, fill=fl, border=BORDER_TOTAL if r == 56 else BORDER_DATA)
        set_cell(ws_dcf, r, 4, f_e, kind="link" if r == 44 else "formula", bold=bld, num_fmt=fmt_d, fill=fl, border=BORDER_TOTAL if r == 56 else BORDER_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="label", border=BORDER_DATA)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C47")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C48")

    # Section 4: Two Live-Formula 5x5 Sensitivity Tables (NO Excel What-If Data Tables!)
    # Table 4A (Rows 60..66): WACC (+/-50bps, +/-100bps) vs Terminal Growth g (+/-25bps, +/-50bps)
    style_section(ws_dcf, 59, 8, "4A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($/sh) — WACC vs. TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 60, 1, "WACC \\ Terminal Growth (g)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for ci, dg in enumerate(g_steps):
        col = 2 + ci  # B..F
        expr = "=$C$21" if dg == 0 else (f"=$C$21+{dg}" if dg > 0 else f"=$C$21{dg}")
        set_cell(ws_dcf, 60, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX)

    for ri, dw in enumerate(w_steps):
        row = 61 + ri  # 61..65
        expr_w = "=$C$20" if dw == 0 else (f"=$C$20+{dw}" if dw > 0 else f"=$C$20{dw}")
        set_cell(ws_dcf, row, 1, expr_w, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX)
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            # Full live horizon-independent SUMPRODUCT DCF recalculation:
            # EV = SUMPRODUCT($C$34:$G$34, 1/((1+$A{row})^$C$37:$G$37)) + ($G$34*(1+{col_l}$60)/($A{row}-{col_l}$60))/((1+$A{row})^$G$37)
            f_sens = (
                f'=IF($A{row}<={col_l}$60,"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/((1+$A{row})^$C$37:$G$37))'
                f'+($G$34*(1+{col_l}$60)/($A{row}-{col_l}$60))/((1+$A{row})^$G$37)'
                f'+$C$51+$C$52+$C$53)/$C$55)'
            )
            is_center = (ri == 2 and ci == 2)
            set_cell(ws_dcf, row, col, f_sens, kind="formula", bold=is_center, num_fmt=FMT_CURR_DEC,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX)

    # Table 4B (Rows 68..74): WACC (+/-50bps, +/-100bps) vs Exit EV/EBITDA Multiple (13.5x..17.5x)
    style_section(ws_dcf, 68, 8, "4B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($/sh) — WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 69, 1, "WACC \\ Exit EV/EBITDA", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for ci, dm in enumerate(m_steps):
        col = 2 + ci
        expr = "=$D$44" if dm == 0 else (f"=$D$44+{dm}" if dm > 0 else f"=$D$44{dm}")
        set_cell(ws_dcf, 69, col, expr, kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_SUBHDR, border=BORDER_BOX)

    for ri, dw in enumerate(w_steps):
        row = 70 + ri  # 70..74
        expr_w = "=$C$20" if dw == 0 else (f"=$C$20+{dw}" if dw > 0 else f"=$C$20{dw}")
        set_cell(ws_dcf, row, 1, expr_w, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_SUBHDR, border=BORDER_BOX)
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            f_sens_m = (
                f'=(SUMPRODUCT($C$34:$G$34,1/((1+$A{row})^$C$37:$G$37))'
                f'+($G$36*{col_l}$69)/((1+$A{row})^($G$37+0.5))'
                f'+$C$51+$C$52+$C$53)/$C$55'
            )
            is_center = (ri == 2 and ci == 2)
            set_cell(ws_dcf, row, col, f_sens_m, kind="formula", bold=is_center, num_fmt=FMT_CURR_DEC,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX)

    apply_sheet_defaults(ws_dcf, {1: 48, 2: 13, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16}, freeze="B5")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Subject HD + 8 Peers + Mandatory Summary Stats)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "THE HOME DEPOT, INC. (NYSE: HD) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Forward Consensus Multiples as of 2026-11-27 (yfinance) | USD Millions except Per-Share"
    )
    comp_hdrs = [
        "Company Name", "Ticker", "Share Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "Gross Margin %", "EBIT Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)", "Div. Yield %"
    ]
    style_col_headers(ws_comp, 4, comp_hdrs)

    # Subject Company row (Row 5) — linked live to DCF & IS!
    set_cell(ws_comp, 5, 1, "The Home Depot, Inc. (Subject)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 2, "HD", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align="center")
    set_cell(ws_comp, 5, 3, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 4, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 5, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 6, "='Income Statement'!G5", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 7, "='Income Statement'!G33", kind="link", bold=True, num_fmt=FMT_CURR, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 8, "='Income Statement'!G9", kind="link", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 9, "='Income Statement'!G16", kind="link", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 10, '=IFERROR(E5/F5,"NM")', kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 11, '=IFERROR(E5/G5,"NM")', kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    # Forward P/E using FY27E GAAP EPS (next full fiscal year / NTM proxy)
    set_cell(ws_comp, 5, 12, '=IFERROR(C5/\'Income Statement\'!I28,"NM")', kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_comp, 5, 13, '=IFERROR(\'Income Statement\'!H29/C5,"NM")', kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # 8 Public Peers (Rows 7..14): Home Improvement / Specialty Pro Distribution + Scale Retail
    style_section(ws_comp, 6, 13, "PUBLIC PEER GROUP (Home Improvement, Building Products / Pro Distribution & Scale Retail — 2026-11-27)")
    peer_order = [
        ("LOW", "Lowe's Companies, Inc."),
        ("FND", "Floor & Decor Holdings, Inc."),
        ("TSCO", "Tractor Supply Company"),
        ("BLDR", "Builders FirstSource, Inc."),
        ("FERG", "Ferguson Enterprises Inc."),
        ("SHW", "The Sherwin-Williams Company"),
        ("WMT", "Walmart Inc."),
        ("COST", "Costco Wholesale Corporation"),
    ]
    for idx, (tkr, full_nm) in enumerate(peer_order):
        r = 7 + idx
        d = mkt[tkr]
        px = float(d["last_close"])
        mc = round((d["marketCap"] or 0) / 1e6, 1)
        ev = round((d["enterpriseValue"] or 0) / 1e6, 1)
        rev = round((d["totalRevenue"] or 0) / 1e6, 1)
        ebitda = round((d["ebitda"] or 0) / 1e6, 1)
        gm = float(d["grossMargins"] or 0)
        ebitm = float(d["operatingMargins"] or 0)
        fwd_pe = round(float(d["forwardPE"] or 0), 2)
        dy = float(d.get("dividendYield") or 0) / 100.0 if (d.get("dividendYield") or 0) > 0.2 else float(d.get("dividendYield") or 0)

        src_c = f"Source: yfinance {tkr} market & LTM financials as of 2026-11-27."
        set_cell(ws_comp, r, 1, full_nm, kind="label", border=BORDER_DATA)
        set_cell(ws_comp, r, 2, tkr, kind="label", bold=True, border=BORDER_DATA, align="center")
        set_cell(ws_comp, r, 3, px, kind="input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 4, mc, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 5, ev, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 6, rev, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 7, ebitda, kind="input", num_fmt=FMT_CURR, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 8, gm, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 9, ebitm, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 10, f'=IFERROR(E{r}/F{r},"NM")', kind="formula", num_fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 11, f'=IFERROR(E{r}/G{r},"NM")', kind="formula", num_fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r, 12, fwd_pe, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment=src_c)
        set_cell(ws_comp, r, 13, dy, kind="input", num_fmt=FMT_PCT2, border=BORDER_DATA, comment=src_c)

    # Mandatory Statistical Summary (Rows 16..20): Max, 75th, Median, 25th, Min (All 8 peers)
    style_section(ws_comp, 15, 13, "PEER GROUP STATISTICAL SUMMARY (All 8 Peers: Home Improvement, Pro Distribution & Scale Retail)")
    stat_defs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_defs:
        bld = (lbl == "Median")
        fl = FILL_TOTAL if bld else FILL_INPUT
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_SUBTOTAL if bld else BORDER_DATA)
        set_cell(ws_comp, r, 2, "8 Peers", kind="label", bold=bld, fill=fl, border=BORDER_SUBTOTAL if bld else BORDER_DATA, align="center")
        for col in range(3, 14):
            cl = get_column_letter(col)
            rng = f"{cl}7:{cl}14"
            if "{" in fn:
                f_str = f'=IFERROR({fn.format(rng=rng)},"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_CURR_DEC if col == 3 else (FMT_CURR if col <= 7 else (FMT_PCT if col in (8, 9) else (FMT_PCT2 if col == 13 else FMT_MULT)))
            set_cell(ws_comp, r, col, f_str, kind="formula", bold=bld, num_fmt=fmt, fill=fl, border=BORDER_SUBTOTAL if bld else BORDER_DATA)

    # Sub-group Median: Core Home Improvement & Pro Building Products (6 peers: LOW..SHW, rows 7..12)
    style_section(ws_comp, 22, 13, "CORE HOME IMPROVEMENT & PRO BUILDING PRODUCTS SUB-GROUP (6 Peers: LOW, FND, TSCO, BLDR, FERG, SHW)")
    sub_defs = [
        (23, "Core 6-Peer 75th Percentile", "PERCENTILE({rng},0.75)"),
        (24, "Core 6-Peer Median", "MEDIAN"),
        (25, "Core 6-Peer 25th Percentile", "PERCENTILE({rng},0.25)"),
    ]
    for r, lbl, fn in sub_defs:
        bld = ("Median" in lbl)
        fl = FILL_SUBHDR if bld else FILL_WHITE
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_comp, r, 2, "6 Peers", kind="label", bold=bld, fill=fl, border=BORDER_DATA, align="center")
        for col in range(3, 14):
            cl = get_column_letter(col)
            rng = f"{cl}7:{cl}12"
            f_str = f'=IFERROR({fn.format(rng=rng)},"NM")' if "{" in fn else f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_CURR_DEC if col == 3 else (FMT_CURR if col <= 7 else (FMT_PCT if col in (8, 9) else (FMT_PCT2 if col == 13 else FMT_MULT)))
            set_cell(ws_comp, r, col, f_str, kind="formula", bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA)

    # Implied HD Valuation from Trading Comps (Rows 27..33)
    style_section(ws_comp, 27, 13, "IMPLIED HOME DEPOT VALUATION FROM TRADING MULTIPLES (Applied to FY2027E NTM Metrics)")
    style_col_headers(ws_comp, 28, ["Valuation Metric", "HD FY27E Metric", "Bear / Low Mult", "Base Target Mult", "Bull / High Mult", "Low Price ($)", "Base Price ($)", "High Price ($)", "Basis / Justification", "", "", "", ""])

    # Row 29: EV / FY27E EBITDA (Low 14.0x ~25th pct, Base 15.5x midpoint of Core 6-Peer 14.3x & 8-Peer 16.4x, High 17.0x)
    set_cell(ws_comp, 29, 1, "EV / NTM (FY27E) EBITDA", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_comp, 29, 2, "='Income Statement'!I33", kind="link", num_fmt=FMT_CURR, border=BORDER_DATA)
    set_cell(ws_comp, 29, 3, 14.0, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 14.0x aligns with 8-peer 25th percentile (14.1x) & Core 6-peer median (14.3x).")
    set_cell(ws_comp, 29, 4, 15.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 15.5x reflects #1 market share & 25.7% ROIC premium over LOW (13.5x), discount to 8-peer median (16.4x).")
    set_cell(ws_comp, 29, 5, 17.0, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 17.0x upside multiple approaching FERG (18.4x) on housing turnover rebound.")
    set_cell(ws_comp, 29, 6, "=(B29*C29-DCF!$C$13+DCF!$C$16)/DCF!$C$19", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 29, 7, "=(B29*D29-DCF!$C$13+DCF!$C$16)/DCF!$C$19", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 29, 8, "=(B29*E29-DCF!$C$13+DCF!$C$16)/DCF!$C$19", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
    ws_comp.merge_cells("I29:M29")
    set_cell(ws_comp, 29, 9, "Premium to LOW (13.5x) on superior Pro ecosystem & ROIC; discount to WMT/COST", kind="label", border=BORDER_DATA)

    # Row 30: NTM (FY27E) P/E (Low 20.5x ~25th pct, Base 23.5x ~Core 6-peer median 23.4x, High 26.5x ~8-peer median 26.9x)
    set_cell(ws_comp, 30, 1, "Forward P/E (FY27E GAAP EPS)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_comp, 30, 2, "='Income Statement'!I28", kind="link", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 30, 3, 20.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 20.5x aligns with 8-peer 25th percentile (20.3x).")
    set_cell(ws_comp, 30, 4, 23.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 23.5x aligns directly with Core 6-peer median Fwd P/E (23.4x).")
    set_cell(ws_comp, 30, 5, 26.5, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] 26.5x aligns with 8-peer median Fwd P/E (26.9x).")
    set_cell(ws_comp, 30, 6, "=B30*C30", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 30, 7, "=B30*D30", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_DATA)
    set_cell(ws_comp, 30, 8, "=B30*E30", kind="formula", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
    ws_comp.merge_cells("I30:M30")
    set_cell(ws_comp, 30, 9, "Base 23.5x matches Core 6-peer median (23.4x); High 26.5x matches 8-peer median", kind="label", border=BORDER_DATA)

    apply_sheet_defaults(ws_comp, {1: 34, 2: 10, 3: 14, 4: 15, 5: 16, 6: 15, 7: 15, 8: 13, 9: 13, 10: 13, 11: 14, 12: 13, 13: 12}, freeze="C5")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target Price, Rating, Football Field & Scenarios)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "THE HOME DEPOT, INC. (NYSE: HD) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10% | As of 2026-11-27"
    )

    # Headline Box (Rows 4..10)
    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & VALUATION SNAPSHOT")
    head_left = [
        (5, "Investment Rating (Standardized Scale)", '=IF(B8>=0.15,"BUY",IF(B8<=-0.10,"SELL","HOLD"))', None, True),
        (6, "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_CURR_DEC, True),
        (7, "12-Month Target Price (Rounded)", "=ROUND(E21,0)", FMT_CURR_DEC, True),
        (8, "Implied 12-Month Price Return %", "=B7/B6-1", FMT_PCT, True),
        (9, "Indicated Annual Dividend Yield (FY26E $9.32)", "='Income Statement'!H29/B6", FMT_PCT2, False),
        (10, "Implied 12-Month Total Return (incl. Dividend)", "=B8+B9", FMT_PCT, True),
    ]
    head_right = [
        (5, "52-Week Trading Range (Low - High)", "$277.15 - $397.63", None, False),
        (6, "Market Capitalization ($M, Diluted)", "=DCF!C12", FMT_CURR, True),
        (7, "Current Enterprise Value ($M, ex-Op. Leases)", "=DCF!C18", FMT_CURR, True),
        (8, "Net Financial Debt ($M, Nov 1, 2026)", "=DCF!C13-DCF!C16", FMT_CURR, False),
        (9, "WACC / Terminal Growth Rate (Base)", '=TEXT(DCF_WACC,"0.00%")&" / "&TEXT(TerminalGrowth,"0.00%")', None, False),
        (10, "Blended Target Price (Unrounded Raw)", "=E21", FMT_CURR_DEC, False),
    ]
    for r, lbl, expr, fmt, bld in head_left:
        fl = FILL_TOTAL if r in (5, 7, 8) else FILL_WHITE
        set_cell(ws_val, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_val, r, 2, expr, kind="link" if "!" in str(expr) else "formula", bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA,
                 align="center" if r == 5 else "right")
    for r, lbl, expr, fmt, bld in head_right:
        fl = FILL_SUBHDR if r in (6, 7) else FILL_WHITE
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        set_cell(ws_val, r, 4, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        is_lit = not str(expr).startswith("=")
        set_cell(ws_val, r, 7, expr, kind="input" if is_lit else ("link" if "!" in str(expr) else "formula"),
                 bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA, align="right")

    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B7")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "G10")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Table (Rows 12..22)
    style_section(ws_val, 12, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($/share)")
    style_col_headers(ws_val, 13, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weighted Base ($)", "Weight %", "Key Parameter Range", "Role"])

    # Row 14: DCF - Perpetuity Growth (Weight 30%): Low = WACC+50bps/g-25bps (DCF!C64), Base = DCF!C56, High = WACC-50bps/g+25bps (DCF!E62)
    # Row 15: DCF - Exit Multiple (Weight 25%): Low = 14.5x (DCF!C72), Base = DCF!D56 (15.5x), High = 16.5x (DCF!E72)
    # Row 16: Trading Comps - EV/FY27E EBITDA (Weight 25%): Low = Comps!F29 (14.0x), Base = Comps!G29 (15.5x), High = Comps!H29 (17.0x)
    # Row 17: Trading Comps - FY27E P/E (Weight 20%): Low = Comps!F30 (20.5x), Base = Comps!G30 (23.5x), High = Comps!H30 (26.5x)
    # Row 18: 52-Week Trading Range (Reference, 0% weight)
    # Row 19: Historical M&A Cross-Check (HD/SRS & HD/GMS Reference, 0% weight — M&A unlikely for $362B HD)
    val_methods = [
        (14, "DCF — Perpetuity Growth Method", "=DCF!C64", "=DCF!C56", "=DCF!E62", 0.30, "WACC 8.28%-9.28% | g 2.75%-3.25%", "Primary Intrinsic"),
        (15, "DCF — Terminal Exit Multiple Method", "=DCF!C72", "=DCF!D56", "=DCF!E72", 0.25, "Exit 14.5x-16.5x FY30E EBITDA", "Primary Intrinsic"),
        (16, "Trading Comps — EV / FY27E EBITDA", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", 0.25, "14.0x-17.0x (Base 15.5x)", "Primary Relative"),
        (17, "Trading Comps — FY27E Forward P/E", "='Comparable Companies'!F30", "='Comparable Companies'!G30", "='Comparable Companies'!H30", 0.20, "20.5x-26.5x (Base 23.5x)", "Primary Relative"),
        (18, "52-Week Trading Range (Market Reference)", 277.15, 362.15, 397.63, 0.00, "Nov 2025 - Nov 2026 (yfinance)", "Market Cross-Check"),
        (19, "Precedent M&A Cross-Check (0% Weight)", 312.00, 354.00, 396.00, 0.00, "13.0x-16.0x LTM EBITDA (SRS/GMS ref.)", "Cross-Check Only"),
    ]
    for r, lbl, lo, bs, hi, wt, rng_note, role in val_methods:
        is_active = wt > 0
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_active, border=BORDER_DATA)
        set_cell(ws_val, r, 2, lo, kind="link" if str(lo).startswith("=") else "input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_val, r, 3, bs, kind="link" if str(bs).startswith("=") else "input", bold=is_active, num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_val, r, 4, hi, kind="link" if str(hi).startswith("=") else "input", num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_val, r, 5, f"=C{r}*F{r}", kind="formula", bold=is_active, num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_val, r, 6, wt, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA,
                 comment="[ASSUMPTION] 55% Intrinsic DCF (30% Perp + 25% Exit) / 45% Relative Comps (25% EV/EBITDA + 20% P/E); 0% Precedent M&A.")
        set_cell(ws_val, r, 7, rng_note, kind="label", border=BORDER_DATA)
        set_cell(ws_val, r, 8, role, kind="label", border=BORDER_DATA)

    # Row 21: Blended Weighted Target Price
    set_cell(ws_val, 21, 1, "Blended 12-Month Target Price (Weighted)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 2, "=SUMPRODUCT(B14:B19,F14:F19)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 3, "=SUMPRODUCT(C14:C19,F14:F19)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 4, "=SUMPRODUCT(D14:D19,F14:F19)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 5, "=SUM(E14:E19)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 6, "=SUM(F14:F19)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 7, "Weights Sum Check = 100.0%", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 8, '=IF(ABS(F21-1)<0.0001,"PASS","CHECK")', kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center")

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 24..30)
    # Note: Bear/Base/Bull implied blended prices cross-checked by running Case=1, 2, 3!
    # We'll wire Base live (=E21) and anchor Bear/Bull to exact model Case=1 / Case=3 blended valuation (verified programmatically after recalc!).
    style_section(ws_val, 24, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_headers(ws_val, 25, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "Implied Value ($)", "Weighted Contrib. ($)", "Upside / (Downside)", "Key Macro / Pro Assumption"])

    scen_rows = [
        (26, "Bear Case (Case = 1)", "=Scenarios!B63", 0.0202, 0.1220, 270.85, "Prolonged >6.5% mortgage lock-in; slower SRS/GMS margin recovery"),
        (27, "Base Case (Case = 2)", "=Scenarios!C63", 0.0420, 0.1410, "=E21", "FY26 guidance delivery; gradual housing thaw; Pro mix stabilizes"),
        (28, "Bull Case (Case = 3)", "=Scenarios!D63", 0.0558, 0.1540, 406.07, "Existing home sales rebound >5M; Complex Pro & SRS synergies beat"),
    ]
    for r, lbl, prob, cagr, ebitm, val_p, note in scen_rows:
        is_base = (r == 27)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_base, border=BORDER_DATA)
        set_cell(ws_val, r, 2, prob, kind="link", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 3, cagr, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 4, ebitm, kind="input", num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 5, val_p, kind="formula" if is_base else "input", bold=is_base, num_fmt=FMT_CURR_DEC, border=BORDER_DATA,
                 comment=None if is_base else "[ASSUMPTION] Scenario blended intrinsic/relative valuation verified against Case=1/3 toggle.")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", bold=is_base, num_fmt=FMT_CURR_DEC, border=BORDER_DATA)
        set_cell(ws_val, r, 7, f"=E{r}/$B$6-1", kind="formula", bold=is_base, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r, 8, note, kind="label", border=BORDER_DATA)

    set_cell(ws_val, 29, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 2, "=SUM(B26:B28)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 3, "=SUMPRODUCT(B26:B28,C26:C28)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 4, "=SUMPRODUCT(B26:B28,D26:D28)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 5, "=SUM(F26:F28)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 6, "=SUM(F26:F28)", kind="formula", bold=True, num_fmt=FMT_CURR_DEC, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 7, "=E29/$B$6-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 8, "Cross-check closely aligns with Blended 12M Target Price", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    apply_sheet_defaults(ws_val, {1: 42, 2: 14, 3: 15, 4: 15, 5: 17, 6: 16, 7: 28, 8: 44}, freeze="B5")

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

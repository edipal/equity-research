#!/usr/bin/env python3
"""
Institutional Financial Model & Valuation Generator for The Coca-Cola Company (NYSE: KO)
As of November 28, 2026 | All figures in USD millions ($M) except per-share and multiples.

Supports:
  --phase task2 : Builds 5 core operating tabs (Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios)
  --phase full  : Builds all 9 canonical tabs (Task 2 + WACC, DCF, Comparable Companies, Valuation Summary)

Primary Data Sources:
  - FY2025 Form 10-K (filed 2026-02-20), FY2024 Form 10-K (filed 2025-02-20)
  - Q3 2026 Form 10-Q (ended 2026-10-02, filed 2026-10-28) & Q3 2026 Earnings Release (filed 2026-10-27)
  - Market data as of 2026-11-27 (NYSE / Yahoo Finance / U.S. Treasury)
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# =============================================================================
# INSTITUTIONAL STYLING PALETTE (per .agents/rules/financial-modeling.md)
# =============================================================================
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

BORDER_GRID = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_HDR = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_GRAY, right=THIN_GRAY)

FMT_CURR = '$#,##0;($#,##0);"-"'
FMT_CURR_DEC = '$#,##0.0;($#,##0.0);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_SHARES = '#,##0.0;(#,##0.0);"-"'

PERIODS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3'26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
# Columns C..K -> 3..11 (C=2023A, D=2024A, E=2025A, F=LTM Q3'26, G=2026E, H=2027E, I=2028E, J=2029E, K=2030E)
COLS = [get_column_letter(i) for i in range(3, 12)]  # C..K
HIST_COLS = COLS[:4]   # C, D, E, F
PROJ_COLS = COLS[4:]   # G, H, I, J, K


def style_banner(ws, row, text, max_col=11, is_title=False):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=2, value=text)
    cell.font = F_TITLE if is_title else F_BANNER
    cell.fill = FILL_NAVY
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24 if is_title else 20


def style_col_headers(ws, row, headers, start_col=2):
    for offset, text in enumerate(headers):
        c = ws.cell(row=row, column=start_col + offset, value=text)
        c.font = F_COLHDR
        c.fill = FILL_COLHDR
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if offset == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 20


def set_cell(ws, row, col, val, font=F_FORMULA, fill=None, num_fmt=None, border=None, align="right", comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        c.comment = Comment(comment, "EquityResearchModel")
    return c


def set_row_label(ws, row, label, bold=False, italic=False, indent=0, fill=None, border=None):
    c = ws.cell(row=row, column=2, value=label)
    c.font = F_FORMULA_BOLD if bold else (F_ITALIC if italic else F_FORMULA)
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def auto_fit_widths(ws, min_w=11, max_w=42):
    ws.column_dimensions["A"].width = 3
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        if col_idx == 1:
            continue
        letter = get_column_letter(col_idx)
        max_len = 0
        for cell in col_cells:
            if isinstance(cell, openpyxl.cell.cell.MergedCell):
                continue
            v = cell.value
            if v is None:
                continue
            s = str(v)
            if s.startswith("="):
                s = "123,456.0"  # typical display width for formula cells
            max_len = max(max_len, len(s))
        width = max(min_w, min(max_w, max_len + 3))
        if col_idx == 2:
            width = max(36, min(46, width))
        ws.column_dimensions[letter].width = width


# =============================================================================
# TAB 5 (BUILT FIRST FOR REFERENCE CONSTANTS): SCENARIOS
# =============================================================================
# Row layout on Scenarios tab (LOCKED before writing any formula!)
SCEN_CASE_CELL = "C4"  # Named range 'Case' -> Scenarios!$C$4
SCEN_BLOCK_STRIDE = 18
# Bear block: Banner row 7, Header row 8, Metrics rows 9..22 (14 rows)
# Base block: Banner row 25, Header row 26, Metrics rows 27..40
# Bull block: Banner row 43, Header row 44, Metrics rows 45..58
# Active Case block: Banner row 61, Header row 62, Metrics rows 63..76
SCEN_METRICS = [
    ("North America Revenue Growth (%)", FMT_PCT),           # offset 1 -> Active row 63
    ("EMEA Revenue Growth (%)", FMT_PCT),                    # offset 2 -> Active row 64
    ("Latin America Revenue Growth (%)", FMT_PCT),           # offset 3 -> Active row 65
    ("Asia Pacific Revenue Growth (%)", FMT_PCT),            # offset 4 -> Active row 66
    ("Bottling Investments Revenue Growth (%)", FMT_PCT),    # offset 5 -> Active row 67
    ("Gross Margin (%)", FMT_PCT),                           # offset 6 -> Active row 68
    ("SG&A Expense (% of Revenue)", FMT_PCT),                # offset 7 -> Active row 69
    ("Other Operating Charges (% of Revenue)", FMT_PCT),     # offset 8 -> Active row 70
    ("D&A (% of Revenue)", FMT_PCT),                         # offset 9 -> Active row 71
    ("CapEx (% of Revenue)", FMT_PCT),                       # offset 10 -> Active row 72
    ("Effective Tax Rate (%)", FMT_PCT),                     # offset 11 -> Active row 73
    ("Equity Income Growth (%)", FMT_PCT),                   # offset 12 -> Active row 74
    ("Terminal Growth Rate (g) [Scalar in FY2026E]", FMT_PCT2),  # offset 13 -> Active row 75
    ("Exit EV/EBITDA Multiple (x) [Scalar in FY2026E]", FMT_MULT), # offset 14 -> Active row 76
]

# Active row constants on Scenarios tab (Columns G..K = FY2026E..FY2030E; scalar in G)
ACT_NA_G = 63
ACT_EMEA_G = 64
ACT_LATAM_G = 65
ACT_APAC_G = 66
ACT_BI_G = 67
ACT_GM = 68
ACT_SGA = 69
ACT_OTHER_OP = 70
ACT_DA = 71
ACT_CAPEX = 72
ACT_TAX = 73
ACT_EQ_G = 74
ACT_TG = 75
ACT_EXIT_M = 76


def build_scenarios_tab(wb):
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — SCENARIO CONTROL & DRIVERS (DRAFT — INTERNAL REVIEW ONLY)", max_col=11, is_title=True)
    ws.cell(row=2, column=2, value="Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving Revenue Model, Income Statement, Cash Flow, Balance Sheet & DCF.").font = F_SUBTITLE

    set_row_label(ws, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 4, 3, 2, font=F_INPUT_BOLD, fill=FILL_HIGHLIGHT, num_fmt="0", border=BORDER_TOTAL, align="center",
             comment="Workbook-wide active Case selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws.add_data_validation(dv)
    dv.add("C4")

    # Define Bear, Base, Bull assumption dictionaries (for FY2026E..FY2030E -> cols G..K, indices 7..11)
    # Note on FY2027E Bottling Investments: CCBA refranchising closed Nov 27, 2026 -> ~72% drop in BI revenue (~$4.1B removed, ~8% consolidated rev headwind per Q3 2026 ER)
    # Followed by structural +220 bps Gross Margin expansion and lower CapEx intensity!
    scenarios_data = {
        "BEAR CASE (Case = 1) — Macro Slowdown, GLP-1/Volume Pressure & Delayed Margin Leverage": (
            7,
            [
                [0.032, 0.025, 0.028, 0.028, 0.025],   # NA Rev Growth
                [0.035, 0.030, 0.032, 0.030, 0.028],   # EMEA Rev Growth
                [0.090, 0.045, 0.045, 0.045, 0.040],   # LatAm Rev Growth (9M26 actual +18%)
                [0.020, 0.030, 0.035, 0.035, 0.032],   # APAC Rev Growth
                [0.050, -0.720, 0.020, 0.020, 0.020],  # Bottling Inv (CCBA closes Nov 27, 2026 -> FY27E -72%)
                [0.623, 0.640, 0.642, 0.643, 0.644],   # Gross Margin % (structural +170bps on CCBA)
                [0.298, 0.296, 0.295, 0.294, 0.293],   # SG&A % Rev
                [0.005, 0.004, 0.004, 0.004, 0.004],   # Other Op Charges % Rev
                [0.020, 0.018, 0.018, 0.018, 0.018],   # D&A % Rev
                [0.043, 0.037, 0.036, 0.035, 0.035],   # CapEx % Rev
                [0.205, 0.215, 0.220, 0.220, 0.220],   # Effective Tax Rate (higher tax / partial IRS pressure)
                [0.030, 0.040, 0.040, 0.040, 0.040],   # Equity Income Growth
                [0.0225, None, None, None, None],       # Terminal g = 2.25%
                [17.5, None, None, None, None],         # Exit Multiple = 17.5x
            ],
        ),
        "BASE CASE (Case = 2) — Sustained 5% Organic Algorithm & Post-CCBA Asset-Light Margin Step-Up": (
            25,
            [
                [0.055, 0.048, 0.048, 0.045, 0.042],   # NA Rev Growth (9M26 +7% actual -> ~5.5% FY26E)
                [0.055, 0.052, 0.052, 0.050, 0.048],   # EMEA Rev Growth (9M26 +6%)
                [0.145, 0.075, 0.070, 0.068, 0.065],   # LatAm Rev Growth (9M26 +18% actual -> ~14.5% FY26E)
                [0.035, 0.055, 0.058, 0.058, 0.055],   # APAC Rev Growth (9M26 +4%, India/ASEAN recovery)
                [0.075, -0.710, 0.040, 0.040, 0.040],  # Bottling Inv (FY26E +7.5% on 9M26 +11% & Nov 27 close; FY27E -71% CCBA removal)
                [0.626, 0.648, 0.652, 0.656, 0.660],   # Gross Margin % (9M26 63.0% actual -> +220bps post-CCBA)
                [0.296, 0.298, 0.295, 0.292, 0.289],   # SG&A % Rev (marketing reinvestment + AI productivity)
                [0.003, 0.002, 0.002, 0.002, 0.002],   # Other Op Charges % Rev (normalized post-fairlife/CCBA)
                [0.020, 0.017, 0.017, 0.017, 0.017],   # D&A % Rev (lower asset intensity post-CCBA)
                [0.043, 0.035, 0.034, 0.033, 0.032],   # CapEx % Rev (FY26E ~$2.2B per guidance -> ~3.2-3.5% post-CCBA)
                [0.197, 0.200, 0.200, 0.200, 0.200],   # Effective Tax Rate (19.7% FY26 guidance -> 20.0%)
                [0.055, 0.085, 0.065, 0.065, 0.065],   # Equity Income Growth (FY27E +8.5% adds 25% CCBA stake)
                [0.0275, None, None, None, None],       # Terminal g = 2.75% (strictly <= 3.5% & < WACC)
                [20.0, None, None, None, None],         # Exit Multiple = 20.0x (justified quality premium vs peers)
            ],
        ),
        "BULL CASE (Case = 3) — Emerging-Market Volume Acceleration, fairlife Surge & Full AI Operating Leverage": (
            43,
            [
                [0.068, 0.062, 0.060, 0.058, 0.055],   # NA Rev Growth
                [0.068, 0.065, 0.065, 0.062, 0.060],   # EMEA Rev Growth
                [0.165, 0.095, 0.090, 0.085, 0.080],   # LatAm Rev Growth
                [0.050, 0.075, 0.078, 0.075, 0.072],   # APAC Rev Growth
                [0.090, -0.700, 0.050, 0.050, 0.050],  # Bottling Inv
                [0.629, 0.654, 0.660, 0.665, 0.670],   # Gross Margin %
                [0.293, 0.292, 0.287, 0.282, 0.278],   # SG&A % Rev
                [0.002, 0.002, 0.002, 0.002, 0.002],   # Other Op Charges % Rev
                [0.020, 0.017, 0.017, 0.016, 0.016],   # D&A % Rev
                [0.042, 0.034, 0.032, 0.031, 0.030],   # CapEx % Rev
                [0.193, 0.195, 0.195, 0.195, 0.195],   # Effective Tax Rate
                [0.070, 0.110, 0.085, 0.085, 0.085],   # Equity Income Growth
                [0.0325, None, None, None, None],       # Terminal g = 3.25%
                [22.5, None, None, None, None],         # Exit Multiple = 22.5x
            ],
        ),
    }

    for title, (start_r, rows_vals) in scenarios_data.items():
        style_banner(ws, start_r, title, max_col=11)
        style_col_headers(ws, start_r + 1, ["Assumption / Driver"] + PERIODS, start_col=2)
        for idx, ((label, fmt), vals) in enumerate(zip(SCEN_METRICS, rows_vals), start=1):
            r = start_r + 1 + idx
            set_row_label(ws, r, label)
            # Historicals blank/dash in scenario driver blocks
            for c_i in range(3, 7):
                set_cell(ws, r, c_i, "—", font=F_ITALIC, align="center")
            for p_i, v in enumerate(vals):
                col_i = 7 + p_i
                if v is not None:
                    cmt = f"[ASSUMPTION] {title.split(' ')[0]} Case driver for {PERIODS[4+p_i]}. Anchored to FY2025 10-K, Q3 2026 10-Q/ER guidance & Nov 27, 2026 CCBA closing."
                    set_cell(ws, r, col_i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=fmt, border=BORDER_GRID, comment=cmt)
                else:
                    set_cell(ws, r, col_i, "—", font=F_ITALIC, align="center")

    # Active Case Consolidation Block (rows 61..76) using INDEX over rows 9..58 with stride 18
    style_banner(ws, 61, "ACTIVE CASE CONSOLIDATION (Driven Dynamically by Case Selector in C4)", max_col=11)
    style_col_headers(ws, 62, ["Active Driver (Feeds 3-Statement Model & DCF)"] + PERIODS, start_col=2)
    for idx, (label, fmt) in enumerate(SCEN_METRICS, start=1):
        r = 62 + idx
        set_row_label(ws, r, label, bold=(idx in (6, 13, 14)))
        for c_i in range(3, 7):
            set_cell(ws, r, c_i, "—", font=F_ITALIC, align="center")
        for p_i in range(5):
            col_i = 7 + p_i
            col_let = get_column_letter(col_i)
            if idx in (13, 14) and p_i > 0:
                set_cell(ws, r, col_i, "—", font=F_ITALIC, align="center")
            else:
                # Bear row = 8 + idx; Base row = 26 + idx; Bull row = 44 + idx -> stride = 18 starting from row 9 (offset = idx)
                formula = f"=INDEX({col_let}$9:{col_let}$58,(INT(Case)-1)*{SCEN_BLOCK_STRIDE}+{idx})"
                is_hi = idx in (13, 14)
                set_cell(ws, r, col_i, formula,
                         font=F_FORMULA_BOLD if is_hi else F_FORMULA,
                         fill=FILL_HIGHLIGHT if is_hi else FILL_WHITE,
                         num_fmt=fmt, border=BORDER_TOTAL if is_hi else BORDER_GRID)

    # Scenario Output Summary (Active Live Readout + Narrative Comparison Table, rows 79..90)
    style_banner(ws, 79, "ACTIVE SCENARIO FINANCIAL SUMMARY (LIVE CROSS-SHEET OUTPUTS)", max_col=11)
    style_col_headers(ws, 80, ["Key Financial Output ($M except EPS)"] + PERIODS, start_col=2)
    summary_links = [
        ("Consolidated Net Revenues ($M)", "'Income Statement'!{c}6", FMT_CURR, True),
        ("Revenue YoY Growth (%)", "'Income Statement'!{c}7", FMT_PCT, False),
        ("Gross Margin (%)", "'Income Statement'!{c}10", FMT_PCT, False),
        ("GAAP Operating Income / EBIT ($M)", "'Income Statement'!{c}14", FMT_CURR, True),
        ("GAAP Operating Margin (%)", "'Income Statement'!{c}15", FMT_PCT, False),
        ("EBITDA ($M)", "'Income Statement'!{c}17", FMT_CURR, True),
        ("EBITDA Margin (%)", "'Income Statement'!{c}18", FMT_PCT, False),
        ("Net Income Attributable to KO ($M)", "'Income Statement'!{c}28", FMT_CURR, True),
        ("Diluted EPS ($)", "'Income Statement'!{c}32", FMT_PRICE, True),
        ("Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}29", FMT_CURR, True),
    ]
    for offset, (lbl, tmpl, fmt, is_b) in enumerate(summary_links, start=1):
        r = 80 + offset
        set_row_label(ws, r, lbl, bold=is_b)
        for ci, col_let in enumerate(COLS, start=3):
            set_cell(ws, r, ci, "=" + tmpl.format(c=col_let),
                     font=F_LINK_BOLD if is_b else F_LINK,
                     num_fmt=fmt, border=BORDER_SUBTOTAL if is_b else BORDER_GRID)

    # Defined Names for Case & Scenario Terminal Growth Rates
    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$C$4")
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$G$21")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$G$39")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$G$57")

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 1: REVENUE MODEL
# =============================================================================
REV_TOTAL_ROW = 12  # Consolidated Net Operating Revenues


def build_revenue_model_tab(wb):
    ws = wb.create_sheet("Revenue Model", 0)
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — REVENUE MODEL ($M) | DRAFT — INTERNAL REVIEW ONLY", max_col=11, is_title=True)
    ws.cell(row=2, column=2, value="Historical actuals from FY2025 10-K (Note 3 & Note 20) & Q3 2026 10-Q (Note 18). Projections reflect Nov 27, 2026 CCBA deconsolidation.").font = F_SUBTITLE

    # Section A: Revenue by Operating Segment (Third-Party)
    style_banner(ws, 4, "A. THIRD-PARTY NET OPERATING REVENUES BY OPERATING SEGMENT ($M)", max_col=11)
    style_col_headers(ws, 5, ["Operating Segment (ASC 280 — Post-2025 Structure)"] + PERIODS, start_col=2)

    # Exact historical 3rd-party segment revenues (FY23A, FY24A, FY25A, LTM Q3'26 = FY25 + 9M26 - 9M25)
    # Verify LTM Q3'26 sums:
    # NA: 19579 + 15680 - 14636 = 20623
    # EMEA: 10833 + 8876 - 8307 = 11402
    # LatAm: 6331 + 5475 - 4636 = 7170
    # APAC: 5328 + 4411 - 4227 = 5512
    # BI: 5726 + 4683 - 4214 = 6195
    # Corp: 144 + 107 - 99 = 152
    # Sum LTM = 20623+11402+7170+5512+6195+152 = 51054! EXACT MATCH to LTM Consolidated Revenue!
    seg_hist = [
        ("North America",        [16965, 18860, 19579, 20623], ACT_NA_G,    "Source: FY2025 10-K Note 20 & Q3 2026 10-Q Note 18"),
        ("EMEA (incl. Costa/innocent)", [10152, 10278, 10833, 11402], ACT_EMEA_G, "Source: FY2025 10-K Note 20 (Global Ventures folded into EMEA Jan 1, 2025)"),
        ("Latin America",        [5834,  6471,  6331,  7170],  ACT_LATAM_G, "Source: FY2025 10-K Note 20 & Q3 2026 10-Q Note 18"),
        ("Asia Pacific",         [4811,  5127,  5328,  5512],  ACT_APAC_G,  "Source: FY2025 10-K Note 20 & Q3 2026 10-Q Note 18"),
        ("Bottling Investments", [7852,  6215,  5726,  6195],  ACT_BI_G,    "Source: FY2025 10-K Note 20 & Q3 2026 10-Q Note 18; FY27E reflects Nov 27, 2026 CCBA sale"),
        ("Corporate / Other",    [140,   110,   144,   152],   None,        "Source: FY2025 10-K Note 20 & Q3 2026 10-Q Note 18"),
    ]

    for i, (name, hvals, scen_row, cmt) in enumerate(seg_hist):
        r = 6 + i
        set_row_label(ws, r, name)
        for ci, v in enumerate(hvals, start=3):
            set_cell(ws, r, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment=cmt)
        # Projections (G..K = FY2026E..FY2030E): FY2026E grows off FY2025A (col E)! FY27E grows off FY26E (col G), etc.
        for p_i in range(5):
            col_i = 7 + p_i
            col_let = get_column_letter(col_i)
            prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
            if scen_row is not None:
                f = f"={prev_let}{r}*(1+Scenarios!{col_let}{scen_row})"
                set_cell(ws, r, col_i, f, font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
            else:
                # Corporate grows gently at 2.0%/yr
                f = f"={prev_let}{r}*1.02"
                set_cell(ws, r, col_i, f, font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 12: Total Net Operating Revenues
    set_row_label(ws, 12, "Total Consolidated Net Operating Revenues", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, col_let in enumerate(COLS, start=3):
        set_cell(ws, 12, ci, f"=SUM({col_let}6:{col_let}11)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    # Row 13: Consolidated YoY Revenue Growth %
    set_row_label(ws, 13, "Consolidated YoY Revenue Growth (%)", italic=True)
    set_cell(ws, 13, 3, "—", font=F_ITALIC, align="center")
    set_cell(ws, 13, 4, "=D12/C12-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 13, 5, "=E12/D12-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 13, 6, "=F12/E12-1", font=F_FORMULA, num_fmt=FMT_PCT, comment="LTM Q3'26 vs FY2025A")
    set_cell(ws, 13, 7, "=G12/E12-1", font=F_FORMULA, num_fmt=FMT_PCT, comment="FY2026E vs FY2025A")
    for ci in range(8, 12):
        c = get_column_letter(ci)
        p = get_column_letter(ci - 1)
        set_cell(ws, 13, ci, f"={c}12/{p}12-1", font=F_FORMULA, num_fmt=FMT_PCT)

    # Segment Mix % (rows 15..20)
    style_col_headers(ws, 15, ["Segment Revenue Mix (% of Consolidated)"] + PERIODS, start_col=2)
    for i, (name, _, _, _) in enumerate(seg_hist):
        r = 16 + i
        src_r = 6 + i
        set_row_label(ws, r, f"{name} % of Total", indent=1)
        for ci, col_let in enumerate(COLS, start=3):
            set_cell(ws, r, ci, f"={col_let}{src_r}/{col_let}$12", font=F_FORMULA, num_fmt=FMT_PCT, border=BORDER_GRID)

    # Segment YoY Growth % (rows 23..28)
    style_col_headers(ws, 23, ["Segment YoY Revenue Growth (%)"] + PERIODS, start_col=2)
    for i, (name, _, _, _) in enumerate(seg_hist[:5]):
        r = 24 + i
        src_r = 6 + i
        set_row_label(ws, r, f"{name} YoY Growth (%)", indent=1)
        set_cell(ws, r, 3, "—", font=F_ITALIC, align="center")
        set_cell(ws, r, 4, f"=D{src_r}/C{src_r}-1", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, r, 5, f"=E{src_r}/D{src_r}-1", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, r, 6, f"=F{src_r}/E{src_r}-1", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, r, 7, f"=G{src_r}/E{src_r}-1", font=F_FORMULA, num_fmt=FMT_PCT)
        for ci in range(8, 12):
            c = get_column_letter(ci)
            p = get_column_letter(ci - 1)
            set_cell(ws, r, ci, f"={c}{src_r}/{p}{src_r}-1", font=F_FORMULA, num_fmt=FMT_PCT)

    # Section B: Revenue by Geography (10-K Note 3: United States vs. International)
    style_banner(ws, 30, "B. NET OPERATING REVENUES BY GEOGRAPHY ($M — PER 10-K NOTE 3)", max_col=11)
    style_col_headers(ws, 31, ["Geographic Region (SEC 10-K Disaggregation)"] + PERIODS, start_col=2)
    # Exact FY23A-FY25A U.S. from 10-K Note 3: 16550, 18362, 19127. LTM Q3'26 U.S. = 97.7% of North America (=20149) [ASSUMPTION]
    set_row_label(ws, 32, "United States")
    us_hist = [16550, 18362, 19127]
    for ci, v in enumerate(us_hist, start=3):
        set_cell(ws, 32, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 3 (Disaggregated Revenues — United States)")
    # LTM & Projected U.S. linked to North America segment × FY2025 U.S./N.A. ratio (E32/E6 = 97.69%)
    for ci in range(6, 12):
        c = get_column_letter(ci)
        set_cell(ws, 32, ci, f"={c}6*($E$32/$E$6)", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 33, "International")
    intl_hist = [29204, 28699, 28814]
    for ci, v in enumerate(intl_hist, start=3):
        set_cell(ws, 33, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 3 (Disaggregated Revenues — International)")
    for ci in range(6, 12):
        c = get_column_letter(ci)
        set_cell(ws, 33, ci, f"={c}12-{c}32", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 34, "Total Geographic Revenue", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 34, ci, f"=SUM({c}32:{c}33)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    set_row_label(ws, 35, "United States % of Total", indent=1)
    set_row_label(ws, 36, "International % of Total", indent=1)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 35, ci, f"={c}32/{c}34", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, 36, ci, f"={c}33/{c}34", font=F_FORMULA, num_fmt=FMT_PCT)

    set_row_label(ws, 37, "Reconciliation Check (Segment Total - Geo Total = 0)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 37, ci, f"={c}12-{c}34", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)

    # Section C: Concentrate vs. Finished Product Operations (10-K Note 3)
    style_banner(ws, 39, "C. CONCENTRATE VS. FINISHED PRODUCT REVENUE MIX ($M — PER 10-K NOTE 3)", max_col=11)
    style_col_headers(ws, 40, ["Line of Business"] + PERIODS, start_col=2)
    set_row_label(ws, 41, "Concentrate Operations")
    conc_hist = [26539, 27725, 28462]
    for ci, v in enumerate(conc_hist, start=3):
        set_cell(ws, 41, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 3 (Concentrate Operations = 59.4% of FY25 revenue, 85% of unit case volume)")
    # LTM & Projected: Concentrate = Total Rev - Bottling Investments - Non-Bottling Finished Products (approx 49% of NA + 22% of EMEA/APAC)
    # Clean formula: Concentrate = Total Rev - Finished Product (row 42)
    set_row_label(ws, 42, "Finished Product Operations")
    fin_hist = [19215, 19336, 19479]
    for ci, v in enumerate(fin_hist, start=3):
        set_cell(ws, 42, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 3 (Finished Product Operations = Bottling Investments + fairlife/Simply/Costa/N.A. finished)")
    # For LTM & projections, Finished Product = Bottling Investments (row 10) + Non-Bottling Finished Products scaling with North America & EMEA
    # FY25 non-bottling finished = 19479 - 5726 = 13753 (which is 45.22% of NA+EMEA = 13753/30412)
    for ci in range(6, 12):
        c = get_column_letter(ci)
        set_cell(ws, 42, ci, f"={c}10+({c}6+{c}7)*(($E$42-$E$10)/($E$6+$E$7))", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 41, ci, f"={c}12-{c}42", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 43, "Total Revenue (Line of Business)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 44, "Concentrate % of Total Revenue", indent=1, bold=True)
    set_row_label(ws, 45, "Finished Product % of Total Revenue", indent=1)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 43, ci, f"=SUM({c}41:{c}42)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 44, ci, f"={c}41/{c}43", font=F_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws, 45, ci, f"={c}42/{c}43", font=F_FORMULA, num_fmt=FMT_PCT)

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 2: INCOME STATEMENT
# =============================================================================
def build_income_statement_tab(wb):
    ws = wb.create_sheet("Income Statement", 1)
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — CONSOLIDATED INCOME STATEMENT ($M, EXCEPT PER SHARE)", max_col=11, is_title=True)
    ws.cell(row=2, column=2, value="US GAAP basis (FY2023A–FY2025A per FY2025 10-K; LTM Q3'26 = FY25A + 9M26 - 9M25 per Q3 2026 10-Q). SBC & D&A embedded in COGS/SG&A.").font = F_SUBTITLE

    style_banner(ws, 4, "CONSOLIDATED STATEMENT OF INCOME (US GAAP, $M)", max_col=11)
    style_col_headers(ws, 5, ["Line Item ($M except share & per-share data)"] + PERIODS, start_col=2)

    # Row 6: Net Operating Revenues (green link to Revenue Model!row 12)
    set_row_label(ws, 6, "Net Operating Revenues", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 6, ci, f"='Revenue Model'!{c}12", font=F_LINK_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 7: YoY Revenue Growth %
    set_row_label(ws, 7, "YoY Revenue Growth (%)", italic=True)
    set_cell(ws, 7, 3, "—", font=F_ITALIC, align="center")
    set_cell(ws, 7, 4, "=D6/C6-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 7, 5, "=E6/D6-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 7, 6, "=F6/E6-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 7, 7, "=G6/E6-1", font=F_FORMULA, num_fmt=FMT_PCT)
    for ci in range(8, 12):
        c, p = get_column_letter(ci), get_column_letter(ci - 1)
        set_cell(ws, 7, ci, f"={c}6/{p}6-1", font=F_FORMULA, num_fmt=FMT_PCT)

    # Row 8: Cost of Goods Sold
    # Historicals: FY23=18520, FY24=18324, FY25=18397, LTM Q3'26 = 18397+14515-13674 = 19238
    set_row_label(ws, 8, "Cost of Goods Sold")
    for ci, v in enumerate([18520, 18324, 18397, 19238], start=3):
        set_cell(ws, 8, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q Consolidated Statements of Income")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 8, ci, f"={c}6*(1-Scenarios!{c}{ACT_GM})", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 9: Gross Profit
    set_row_label(ws, 9, "Gross Profit", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 10, "Gross Margin (%)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 9, ci, f"={c}6-{c}8", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 10, ci, f"={c}9/{c}6", font=F_FORMULA, num_fmt=FMT_PCT)

    # Row 11: SG&A Expenses (Historical: 13972, 14582, 14521, LTM=14521+11167-10322=15366)
    set_row_label(ws, 11, "Selling, General & Administrative Expenses")
    for ci, v in enumerate([13972, 14582, 14521, 15366], start=3):
        set_cell(ws, 11, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (includes SBC and non-manufacturing D&A per GAAP)")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 11, ci, f"={c}6*Scenarios!{c}{ACT_SGA}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 12, "SG&A (% of Revenue)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 12, ci, f"={c}11/{c}6", font=F_FORMULA, num_fmt=FMT_PCT)

    # Row 13: Other Operating Charges (Historical: 1951, 4163, 1261, LTM=1261+54-202=1113)
    set_row_label(ws, 13, "Other Operating Charges")
    for ci, v in enumerate([1951, 4163, 1261, 1113], start=3):
        set_cell(ws, 13, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (FY24 incl. fairlife remeasurement; FY25 incl. CCBA held-for-sale charge)")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 13, ci, f"={c}6*Scenarios!{c}{ACT_OTHER_OP}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 14: Operating Income (GAAP EBIT)
    set_row_label(ws, 14, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_row_label(ws, 15, "GAAP Operating Margin (%)", bold=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 14, ci, f"={c}9-{c}11-{c}13", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws, 15, ci, f"={c}14/{c}6", font=F_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Rows 16-19: Memo D&A, EBITDA, EBITDA Margin, SBC
    set_row_label(ws, 16, "Memo: Depreciation & Amortization (embedded above)", indent=1, italic=True)
    set_row_label(ws, 17, "Memo: GAAP EBITDA (EBIT + D&A)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 18, "Memo: GAAP EBITDA Margin (%)", italic=True)
    set_row_label(ws, 19, "Memo: Stock-Based Compensation (expensed in EBIT)", indent=1, italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 16, ci, f"='Cash Flow Statement'!{c}7", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws, 17, ci, f"={c}14+{c}16", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 18, ci, f"={c}17/{c}6", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, 19, ci, f"='Cash Flow Statement'!{c}8", font=F_LINK, num_fmt=FMT_CURR)

    # Row 20: Interest Income (Hist: 907, 988, 786, LTM=786+644-553=877)
    set_row_label(ws, 20, "Interest Income")
    for ci, v in enumerate([907, 988, 786, 877], start=3):
        set_cell(ws, 20, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q")
    # Projected Interest Income: 4.5% yield on beginning Cash + Short-Term Inv + Marketable Sec (avoids circularity!)
    for p_i in range(5):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 20, col_i, f"=('Balance Sheet'!{prev_let}6+'Balance Sheet'!{prev_let}7+'Balance Sheet'!{prev_let}8)*0.045",
                 font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 21: Interest Expense (Hist: 1527, 1656, 1654, LTM=1654+1098-1223=1529)
    set_row_label(ws, 21, "Interest Expense")
    for ci, v in enumerate([1527, 1656, 1654, 1529], start=3):
        set_cell(ws, 21, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (3.3% effective avg rate at YE25)")
    # Projected Interest Expense: beginning Total Gross Debt × gradually rising effective rate (3.6% -> 4.2% as legacy bonds refinance)
    eff_rates = [0.036, 0.038, 0.040, 0.041, 0.042]
    for p_i, er in enumerate(eff_rates):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 21, col_i, f"=('Balance Sheet'!{prev_let}25+'Balance Sheet'!{prev_let}26+'Balance Sheet'!{prev_let}30)*{er}",
                 font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 22: Equity Income (Loss) — Net (Hist: 1691, 1770, 2031, LTM=2031+1641-1556=2116)
    set_row_label(ws, 22, "Equity Income (Loss) — Net")
    for ci, v in enumerate([1691, 1770, 2031, 2116], start=3):
        set_cell(ws, 22, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 6 & Q3 2026 10-Q (MNST 21%, CCEP 18%, FEMSA 28%, CCHBC 22%, etc.)")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 22, col_i, f"={prev_let}22*(1+Scenarios!{c}{ACT_EQ_G})", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 23: Other Income (Loss) — Net (Hist: 570, 1992, 1073, LTM=1073+236-229=1080)
    set_row_label(ws, 23, "Other Income (Loss) — Net")
    for ci, v in enumerate([570, 1992, 1073, 1080], start=3):
        set_cell(ws, 23, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (FY24-25 incl. refranchising transaction gains)")
    for ci in range(7, 12):
        # Normalized modest $150M other non-operating income (pension/hedging) [ASSUMPTION]
        set_cell(ws, 23, ci, 150, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] Normalized non-operating pension/hedging income; excludes one-off divestiture gains")

    # Row 24: Income Before Income Taxes (EBT)
    set_row_label(ws, 24, "Income Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 24, ci, f"={c}14+{c}20-{c}21+{c}22+{c}23", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 25: Income Taxes (Hist: 2249, 2437, 2861, LTM=2861+2459-2215=3105)
    set_row_label(ws, 25, "Income Taxes")
    for ci, v in enumerate([2249, 2437, 2861, 3105], start=3):
        set_cell(ws, 25, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 25, ci, f"={c}24*Scenarios!{c}{ACT_TAX}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 26, "Effective Tax Rate (%)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 26, ci, f"={c}25/{c}24", font=F_FORMULA, num_fmt=FMT_PCT)

    # Row 27: Consolidated Net Income
    set_row_label(ws, 27, "Consolidated Net Income", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 27, ci, f"={c}24-{c}25", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 28: Net Income Attributable to NCI (Hist: -11, 18, 30, LTM=30+102-(-15)=147)
    set_row_label(ws, 28, "Less: Net Income Attributable to Noncontrolling Interests")
    for ci, v in enumerate([-11, 18, 30, 147], start=3):
        set_cell(ws, 28, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q")
    # Post-CCBA NCI drops to ~$60M/yr (mostly 40% minority partner Jubilant Bhartia in India HCCB)
    for p_i, v in enumerate([130, 60, 65, 70, 75]):
        set_cell(ws, 28, 7 + p_i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] NCI declines post-CCBA closing Nov 27, 2026; reflects 40% India HCCB minority partner")

    # Row 29: Net Income Attributable to Shareowners of KO
    # Note: let's fix row reference on Scenarios! Above Scenarios linked row 28 -> wait let's put NI to KO on row 29 and update Scenarios!
    set_row_label(ws, 29, "Net Income Attributable to Shareowners of KO", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_row_label(ws, 30, "Net Profit Margin (%)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 29, ci, f"={c}27-{c}28", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws, 30, ci, f"={c}29/{c}6", font=F_FORMULA, num_fmt=FMT_PCT)

    # Rows 31-35: Shares & EPS & Dividends
    set_row_label(ws, 31, "Weighted-Average Shares Outstanding — Basic (M)")
    set_row_label(ws, 32, "Weighted-Average Shares Outstanding — Diluted (M)")
    set_row_label(ws, 33, "GAAP Diluted EPS ($)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_row_label(ws, 34, "Diluted EPS YoY Growth (%)", italic=True)
    set_row_label(ws, 35, "Dividends Per Share Declared ($)")

    # Historical shares (FY23, FY24, FY25, LTM Q3'26)
    for ci, (b, d) in enumerate([(4323.0, 4339.0), (4309.0, 4320.0), (4303.0, 4313.0), (4302.0, 4313.0)], start=3):
        set_cell(ws, 31, ci, b, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
        set_cell(ws, 32, ci, d, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    # Projected shares: modest net share count reduction (~0.25%/yr from ~$1.2B-$1.8B net buybacks offset by SBC)
    for p_i in range(5):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 31, col_i, f"={prev_let}31*0.9975", font=F_FORMULA, num_fmt=FMT_SHARES, border=BORDER_GRID)
        set_cell(ws, 32, col_i, f"={prev_let}32*0.9975", font=F_FORMULA, num_fmt=FMT_SHARES, border=BORDER_GRID)

    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 33, ci, f"={c}29/{c}32", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_cell(ws, 34, 3, "—", font=F_ITALIC, align="center")
    set_cell(ws, 34, 4, "=D33/C33-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 34, 5, "=E33/D33-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 34, 6, "=F33/E33-1", font=F_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws, 34, 7, "=G33/E33-1", font=F_FORMULA, num_fmt=FMT_PCT)
    for ci in range(8, 12):
        c, p = get_column_letter(ci), get_column_letter(ci - 1)
        set_cell(ws, 34, ci, f"={c}33/{p}33-1", font=F_FORMULA, num_fmt=FMT_PCT)

    # Dividends per share: FY23 $1.84, FY24 $1.94, FY25 $2.04, LTM $2.10, FY26E $2.12 (declared Feb 2026: $0.53/qtr, 64th annual increase) -> +4.5%/yr
    for ci, v in enumerate([1.84, 1.94, 2.04, 2.10, 2.12], start=3):
        cmt = "Source: FY2025 10-K & Feb 2026 Board declaration ($0.53/qtr = $2.12/yr, 64th consecutive annual increase)"
        set_cell(ws, 35, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID, comment=cmt)
    for ci in range(8, 12):
        prev_let = get_column_letter(ci - 1)
        set_cell(ws, 35, ci, f"={prev_let}35*1.045", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)

    # Fix Scenarios summary links for NI (row 29) and Diluted EPS (row 33)
    ws_scen = wb["Scenarios"]
    for ci, c in enumerate(COLS, start=3):
        ws_scen.cell(row=88, column=ci, value=f"='Income Statement'!{c}29")
        ws_scen.cell(row=89, column=ci, value=f"='Income Statement'!{c}33")

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 3: CASH FLOW STATEMENT
# =============================================================================
def build_cash_flow_tab(wb):
    ws = wb.create_sheet("Cash Flow Statement", 2)
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — CONSOLIDATED CASH FLOW STATEMENT ($M)", max_col=11, is_title=True)
    ws.cell(row=2, column=2, value="FY2024A–FY2025A CFO depressed by $6.0B IRS deposit (2024) & $6.1B fairlife earnout (Q1 2025). LTM Q3'26 reflects normalized $14.3B FCF.").font = F_SUBTITLE

    style_banner(ws, 4, "OPERATING, INVESTING & FINANCING CASH FLOWS ($M)", max_col=11)
    style_col_headers(ws, 5, ["Cash Flow Line Item ($M)"] + PERIODS, start_col=2)

    # Row 6: Consolidated Net Income (link to IS row 27)
    set_row_label(ws, 6, "Consolidated Net Income", bold=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 6, ci, f"='Income Statement'!{c}27", font=F_LINK_BOLD, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 7: D&A (Hist: 1128, 1075, 1050, LTM=1050+783-814=1019)
    set_row_label(ws, 7, "Depreciation & Amortization")
    for ci, v in enumerate([1128, 1075, 1050, 1019], start=3):
        set_cell(ws, 7, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 7, ci, f"='Income Statement'!{c}6*Scenarios!{c}{ACT_DA}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 8: Stock-Based Compensation (Hist: 254, 286, 279, LTM=279+194-204=269)
    set_row_label(ws, 8, "Stock-Based Compensation Expense")
    for ci, v in enumerate([254, 286, 279, 269], start=3):
        set_cell(ws, 8, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 8, ci, f"='Income Statement'!{c}6*0.0058", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 9: Deferred Income Taxes (Hist: -2, -11, 517, LTM=517+457-496=478; Proj = change in Net DTL on BS = 0 steady-state)
    set_row_label(ws, 9, "Deferred Income Taxes")
    for ci, v in enumerate([-2, -11, 517, 478], start=3):
        set_cell(ws, 9, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 9, col_i, f"=('Balance Sheet'!{c}32-'Balance Sheet'!{p}32)-('Balance Sheet'!{c}15-'Balance Sheet'!{p}15)",
                 font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 10: Equity (Income) Loss — Net of Dividends (Hist: -1019, -802, -1038, LTM=-1038-1013+859=-1192)
    # Note: KO receives ~50% of equity income as cash dividends ($993M / $2,031M in FY25) -> undistributed equity income is ~-50% of Equity Income!
    set_row_label(ws, 10, "Equity (Income) Loss — Net of Dividends Received")
    for ci, v in enumerate([-1019, -802, -1038, -1192], start=3):
        set_cell(ws, 10, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 10, ci, f"=-'Income Statement'!{c}22*0.48", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 11: Other Operating Non-Cash Items (FX, Gains/Losses, Other Op Charges, Other)
    # Hist: FY23: 175-492+1741-43=1381 | FY24: -110-1737+4000-311=1842 | FY25: 191-713+1052+141=671 | LTM: 671+(106-61+0+43)-(127-396+38+447)=543
    set_row_label(ws, 11, "Other Operating Non-Cash Adjustments")
    for ci, v in enumerate([1381, 1842, 671, 543], start=3):
        set_cell(ws, 11, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (FX adj, significant gains/losses, other op charges & other)")
    for ci in range(7, 12):
        set_cell(ws, 11, ci, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] No non-cash impairment/gain assumptions in steady-state forecast")

    # Row 12: Net Change in Operating Assets & Liabilities (Working Capital)
    # Hist: FY23=-846, FY24=-6234 (incl. $6.0B IRS deposit!), FY25=-7208 (incl. $6.1B fairlife earnout!), LTM=-7208+(-498)-(-8040)=+334!
    set_row_label(ws, 12, "Net Change in Operating Assets & Liabilities (Working Capital)")
    for ci, v in enumerate([-846, -6234, -7208, 334], start=3):
        set_cell(ws, 12, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (FY24 incl. -$6.0B IRS deposit; FY25 incl. -$6.1B fairlife earnout)")
    # Projected: exact Balance Sheet working capital roll-forward (-ΔAR - ΔInv - ΔPrepaids + ΔAP + ΔAccruedTax)
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        f = (
            f"=-('Balance Sheet'!{c}9-'Balance Sheet'!{p}9)"
            f"-('Balance Sheet'!{c}10-'Balance Sheet'!{p}10)"
            f"-('Balance Sheet'!{c}11-'Balance Sheet'!{p}11)"
            f"+('Balance Sheet'!{c}24-'Balance Sheet'!{p}24)"
            f"+('Balance Sheet'!{c}27-'Balance Sheet'!{p}27)"
        )
        set_cell(ws, 12, col_i, f, font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 13: Cash Provided by Operating Activities (CFO)
    # Verify historicals: FY23=10703+1128+254-2-1019+1381-846=11599! FY24=10649+1075+286-11-802+1842-6234=6805! FY25=13137+1050+279+517-1038+671-7208=7408! LTM=14776+1019+269+478-1192+543+334=16227! EXACT MATCH!
    set_row_label(ws, 13, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 13, ci, f"=SUM({c}6:{c}12)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    # Investing Activities (rows 15..19)
    set_row_label(ws, 15, "Purchases of Property, Plant & Equipment (CapEx)")
    for ci, v in enumerate([-1852, -2064, -2112, -1945], start=3):
        set_cell(ws, 15, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 15, ci, f"=-'Income Statement'!{c}6*Scenarios!{c}{ACT_CAPEX}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 16: Acquisitions & Divestitures — Net (FY26E includes Nov 27, 2026 CCBA cash proceeds ~$1,420M!)
    # Hist: FY23: -62+430=368 | FY24: -315+3485=3170 | FY25: -461+3567=3106 | LTM: 3106+(-204+1)-(-356+1020)=2239
    set_row_label(ws, 16, "Acquisitions & Divestitures of Businesses — Net")
    for ci, v in enumerate([368, 3170, 3106, 2239], start=3):
        set_cell(ws, 16, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (FY24 Philippines/India; FY25 COKE stake/Nigeria)")
    # FY26E: CCBA closing (Nov 27, 2026): Net Assets HFS at YE25 ($5,342 - $2,570 = $2,772M) disposed for ~$1,420M cash + $850M 25% retained equity-method stake + $502M NCI deconsolidation = EXACT $2,772M balance!
    set_cell(ws, 16, 7, 1420, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
             comment="[ASSUMPTION] Net cash proceeds from Nov 27, 2026 closing of 75% CCBA sale to CCHBC ($3.4B equity value; KO 41.52% sold)")
    for ci in range(8, 12):
        set_cell(ws, 16, ci, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] No unannounced future M&A or divestitures modeled")

    # Row 17: Net Purchases/Sales of Investments & Other Investing
    # Hist: FY23=-3349-(-1852+368)=-1865 | FY24=2524-(-2064+3170)=1418 | FY25=-67-(-2112+3106)=-1061 | LTM: (-67+1161-977)-(-1945+2239)=-177
    set_row_label(ws, 17, "Net Investment Purchases / Disposals & Other Investing")
    for ci, v in enumerate([-1865, 1418, -1061, -177], start=3):
        set_cell(ws, 17, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        set_cell(ws, 17, ci, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="[ASSUMPTION] Short-term investments & marketable securities held constant")

    # Row 18: Net Cash Provided by (Used in) Investing Activities (CFI)
    set_row_label(ws, 18, "Net Cash Provided by (Used in) Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 18, ci, f"=SUM({c}15:{c}17)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Financing Activities (rows 20..26)
    # Row 20: Net Debt Issuances / (Repayments)
    # Hist: FY23: 6891-5034=1857 | FY24: 12061-9533=2528 | FY25: 4980-4967=13 | LTM: 13+(19-3165)-(4854-4166)=-3821
    set_row_label(ws, 20, "Net Issuances / (Repayments) of Debt")
    for ci, v in enumerate([1857, 2528, 13, -3821], start=3):
        set_cell(ws, 20, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    # Projected: pay down ~$3,200M in FY26E (tracking 9M26 actual -$3,146M net paydown!), then -$1,500M/yr steady deleveraging
    for p_i, v in enumerate([-3200, -1500, -1500, -1500, -1500]):
        set_cell(ws, 20, 7 + p_i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] Gradual gross debt reduction in ~5% interest rate regime (9M26 actual: -$3,146M net paydown)")

    # Row 21: Issuances of Stock (Option Exercises)
    # Hist: FY23=539, FY24=747, FY25=313, LTM=313+355-243=425
    set_row_label(ws, 21, "Issuances of Common Stock (Option Exercises)")
    for ci, v in enumerate([539, 747, 313, 425], start=3):
        set_cell(ws, 21, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        set_cell(ws, 21, ci, 350, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="[ASSUMPTION] Recurring employee option exercise proceeds")

    # Row 22: Purchases of Stock for Treasury (Share Repurchases)
    # Hist: FY23=-2289, FY24=-1795, FY25=-746, LTM=-746-900+644=-1002
    set_row_label(ws, 22, "Purchases of Stock for Treasury (Share Repurchases)")
    for ci, v in enumerate([-2289, -1795, -746, -1002], start=3):
        set_cell(ws, 22, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i, v in enumerate([-1200, -1600, -2000, -2500, -3000]):
        set_cell(ws, 22, 7 + p_i, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="[ASSUMPTION] Expanding share buybacks as post-fairlife FCF exceeds dividend commitment")

    # Row 23: Dividends Paid
    # Hist: FY23=-7952, FY24=-8359, FY25=-8779, LTM=-8779-6842+4391=-11230 (timing shift of Q3/Q4 dividend payment dates in 2026!)
    set_row_label(ws, 23, "Dividends Paid")
    for ci, v in enumerate([-7952, -8359, -8779, -11230], start=3):
        set_cell(ws, 23, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 23, ci, f"=-'Income Statement'!{c}35*'Income Statement'!{c}31", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 24: Other Financing Activities (incl. 2025 India 40% HCCB NCI sale $1,338M)
    # Hist: FY23=-465, FY24=-31, FY25=1338-279=1059, LTM=1059+(-13)-(1277-261)=30
    set_row_label(ws, 24, "Other Financing Activities (incl. NCI Sales)")
    for ci, v in enumerate([-465, -31, 1059, 30], start=3):
        set_cell(ws, 24, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        set_cell(ws, 24, ci, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 25: Net Cash Provided by (Used in) Financing Activities (CFF)
    set_row_label(ws, 25, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 25, ci, f"=SUM({c}20:{c}24)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 26: FX Effect & Restricted Cash Adjustment
    # Hist exact cash-only tie-out:
    # FY23: Begin Cash 9519 -> End Cash 9366 (Net Chg = -153; CFO+CFI+CFF = 11599-3349-8310 = -60 -> FX/Restr = -93)
    # FY24: Begin Cash 9366 -> End Cash 10828 (Net Chg = +1462; CFO+CFI+CFF = 6805+2524-6910 = +2419 -> FX/Restr = -957)
    # FY25: Begin Cash 10828 -> End Cash 10270 (Net Chg = -558; CFO+CFI+CFF = 7408-67-8140 = -799 -> FX/Restr = +241)
    # LTM Q3'26: Begin Cash (Q3'25) 12732 -> End Cash (Q3'26) 13454 (Net Chg = +722; CFO+CFI+CFF = 16227+117-15598 = +746 -> FX/Restr = -24)
    set_row_label(ws, 26, "FX Effect & Restricted Cash Change")
    for ci, v in enumerate([-93, -957, 241, -24], start=3):
        set_cell(ws, 26, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q (FX + restricted cash delta)")
    for ci in range(7, 12):
        set_cell(ws, 26, ci, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 27: Net Change in Cash & Cash Equivalents
    set_row_label(ws, 27, "Net Change in Cash & Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 27, ci, f"={c}13+{c}18+{c}25+{c}26", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 28: Beginning & Ending Cash (put Beginning on 28, Ending on 29... wait! Scenarios linked FCF on row 29! Let's put FCF on 29-31 and Cash Roll-Forward on 33-35!)
    set_row_label(ws, 29, "Memo: Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_row_label(ws, 30, "Memo: Levered FCF Margin (% of Revenue)", italic=True)
    set_row_label(ws, 31, "Memo: FCF Conversion (% of Net Income to KO)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 29, ci, f"={c}13+{c}15", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws, 30, ci, f"={c}29/'Income Statement'!{c}6", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws, 31, ci, f"={c}29/'Income Statement'!{c}29", font=F_LINK, num_fmt=FMT_PCT)

    # Cash Roll-Forward (rows 33..35)
    style_banner(ws, 33, "CASH & CASH EQUIVALENTS ROLL-FORWARD ($M — TIES TO BALANCE SHEET)", max_col=11)
    set_row_label(ws, 34, "Beginning Cash & Cash Equivalents")
    set_row_label(ws, 35, "Ending Cash & Cash Equivalents", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    # Historical Beginning Cash: FY23=9519 (YE22), FY24=C35, FY25=D35, LTM Q3'26=12732 (Q3'25 actual)
    set_cell(ws, 34, 3, 9519, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2024 10-K (YE2022 Cash & Equivalents)")
    set_cell(ws, 34, 4, "=C35", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 34, 5, "=D35", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 34, 6, 12732, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: Q3 2026 10-Q (Q3 2025 Ending Cash)")
    # Projected FY26E begins from FY25A (E35); FY27E..FY30E roll from prior column
    set_cell(ws, 34, 7, "=E35", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    for ci in range(8, 12):
        prev_let = get_column_letter(ci - 1)
        set_cell(ws, 34, ci, f"={prev_let}35", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 35, ci, f"={c}34+{c}27", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 4: BALANCE SHEET
# =============================================================================
def build_balance_sheet_tab(wb):
    ws = wb.create_sheet("Balance Sheet", 3)
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — CONSOLIDATED BALANCE SHEET ($M)", max_col=11, is_title=True)
    ws.cell(row=2, column=2, value="FY2023A–FY2025A per 10-K; Q3'26A as of Oct 2, 2026 per Q3 2026 10-Q. FY2026E reflects Nov 27, 2026 CCBA held-for-sale disposal. Balance Check = $0.0.").font = F_SUBTITLE

    style_banner(ws, 4, "ASSETS ($M)", max_col=11)
    style_col_headers(ws, 5, ["Balance Sheet Line Item ($M)"] + ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)

    # Row 6: Cash & Cash Equivalents (ties directly to Cash Flow Statement row 35!)
    set_row_label(ws, 6, "Cash and Cash Equivalents")
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 6, ci, f"='Cash Flow Statement'!{c}35", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 7: Short-Term Investments (Hist: 2997, 2020, 3602, 231; Proj held flat at YE25 3602 since Investing CF = 0 net!)
    set_row_label(ws, 7, "Short-Term Investments")
    for ci, v in enumerate([2997, 2020, 3602, 231], start=3):
        set_cell(ws, 7, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 7, col_i, f"={prev_let}7", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 8: Marketable Securities (Hist: 1300, 1723, 1934, 2910)
    set_row_label(ws, 8, "Marketable Securities")
    for ci, v in enumerate([1300, 1723, 1934, 2910], start=3):
        set_cell(ws, 8, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 8, col_i, f"={prev_let}8", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 9: Trade Accounts Receivable (Hist: 3410, 3569, 3038, 3571; Proj: DSO = 24.0 days [YE25 = 23.1 days])
    set_row_label(ws, 9, "Trade Accounts Receivable, Net")
    for ci, v in enumerate([3410, 3569, 3038, 3571], start=3):
        set_cell(ws, 9, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 9, ci, f"='Income Statement'!{c}6*({c}45/365)", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 10: Inventories (Hist: 4424, 4728, 4425, 4410; Proj: DIO linked to COGS)
    set_row_label(ws, 10, "Inventories")
    for ci, v in enumerate([4424, 4728, 4425, 4410], start=3):
        set_cell(ws, 10, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 10, ci, f"='Income Statement'!{c}8*({c}46/365)", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 11: Prepaid Expenses & Other Current Assets (Hist: 5235, 2998, 2433, 2475; FY24 10-K combined 131 HFS into 3129; 2025 10-K separated 2998 + 131!)
    set_row_label(ws, 11, "Prepaid Expenses & Other Current Assets")
    for ci, v in enumerate([5235, 2998, 2433, 2475], start=3):
        set_cell(ws, 11, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 11, ci, f"='Income Statement'!{c}6*0.050", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 12: Assets Held for Sale (Hist: 0, 131, 5342, 6275 -> $0 post-Nov 27, 2026 CCBA closing!)
    set_row_label(ws, 12, "Assets Held for Sale (CCBA Africa)")
    for ci, v in enumerate([0, 131, 5342, 6275, 0, 0, 0, 0, 0], start=3):
        set_cell(ws, 12, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q; derecognized upon Nov 27, 2026 CCBA sale close")

    # Row 13: Total Current Assets
    set_row_label(ws, 13, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 13, ci, f"=SUM({c}6:{c}12)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Non-Current Assets (rows 14..19)
    # Row 14: Equity Method Investments (Hist: 19671, 18087, 20235, 20710; Proj: Prior - CF Equity Net of Div + $850M CCBA 25% retained stake in FY26E!)
    set_row_label(ws, 14, "Equity Method Investments (Carrying Value)")
    for ci, v in enumerate([19671, 18087, 20235, 20710], start=3):
        set_cell(ws, 14, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 6 & Q3 2026 10-Q (Public stakes FV=$34.3B vs $14.0B carrying value at YE25)")
    # FY26E adds $850M retained 25% CCBA stake (25% of $3.4B equity value) + undistributed equity income (=-CF!G10)
    set_cell(ws, 14, 7, "=E14-'Cash Flow Statement'!G10+850", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    for ci in range(8, 12):
        c, p = get_column_letter(ci), get_column_letter(ci - 1)
        set_cell(ws, 14, ci, f"={p}14-'Cash Flow Statement'!{c}10", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 15: Deferred Income Tax Assets (Hist: 1561, 1319, 1206, 1086)
    set_row_label(ws, 15, "Deferred Income Tax Assets")
    for ci, v in enumerate([1561, 1319, 1206, 1086], start=3):
        set_cell(ws, 15, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        prev_let = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 15, col_i, f"={prev_let}15", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 16: Property, Plant & Equipment — Net (Hist: 9236, 10303, 9613, 9485; Proj: Prior - CapEx(neg) - D&A)
    set_row_label(ws, 16, "Property, Plant & Equipment, Net")
    for ci, v in enumerate([9236, 10303, 9613, 9485], start=3):
        set_cell(ws, 16, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 16, col_i, f"={p}16-'Cash Flow Statement'!{c}15-'Cash Flow Statement'!{c}7", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 17: Trademarks with Indefinite Lives (Hist: 14349, 13301, 12531, 12459)
    set_row_label(ws, 17, "Trademarks with Indefinite Lives")
    for ci, v in enumerate([14349, 13301, 12531, 12459], start=3):
        set_cell(ws, 17, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 17, col_i, f"={p}17", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 18: Goodwill (Hist: 18358, 18139, 15491, 15408)
    set_row_label(ws, 18, "Goodwill")
    for ci, v in enumerate([18358, 18139, 15491, 15408], start=3):
        set_cell(ws, 18, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K Note 7 & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 18, col_i, f"={p}18", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 19: Other Noncurrent Assets (incl. $6.0B IRS Tax Litigation Deposit + $589M accrued interest as of Q3'26!)
    set_row_label(ws, 19, "Other Noncurrent Assets (incl. $6.6B IRS Deposit)")
    for ci, v in enumerate([7796, 13403, 14696, 15476], start=3):
        set_cell(ws, 19, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q (incl. $6.0B IRS Tax Deposit paid Sept 2024 + $589M accrued interest)")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 19, col_i, f"={p}19", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 20: Total Noncurrent Assets
    set_row_label(ws, 20, "Total Noncurrent Assets", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 20, ci, f"=SUM({c}14:{c}19)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 21: TOTAL ASSETS
    set_row_label(ws, 21, "TOTAL ASSETS", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 21, ci, f"={c}13+{c}20", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    # LIABILITIES & EQUITY
    style_banner(ws, 23, "LIABILITIES & SHAREOWNERS' EQUITY ($M)", max_col=11)

    # Row 24: Accounts Payable & Accrued Expenses (Hist: 15485, 21712 [incl. $6.1B fairlife!], 14813, 15633)
    set_row_label(ws, 24, "Accounts Payable & Accrued Expenses")
    for ci, v in enumerate([15485, 21712, 14813, 15633], start=3):
        set_cell(ws, 24, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K Note 8 & Q3 2026 10-Q (FY24 incl. $6,126M fairlife earnout paid Q1 2025)")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 24, ci, f"='Income Statement'!{c}8*({c}47/365)", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 25: Loans & Notes Payable (Short-Term Debt / Commercial Paper)
    set_row_label(ws, 25, "Loans and Notes Payable (Short-Term Debt)")
    for ci, v in enumerate([4557, 1499, 1551, 73], start=3):
        set_cell(ws, 25, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K Note 11 & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        # Maintain modest $1,000M commercial paper in FY26E-30E? No, better tie ALL net debt repayment cleanly to LT debt (row 30) and hold ST debt flat or reduce cleanly!
        # Let's reduce Loans & Notes Payable to $500M in FY26E (offset in LT debt roll-forward so Total Gross Debt = Prior + Net Debt CF!)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 25, col_i, f"={p}25", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 26: Current Maturities of Long-Term Debt
    set_row_label(ws, 26, "Current Maturities of Long-Term Debt")
    for ci, v in enumerate([1960, 648, 1822, 4923], start=3):
        set_cell(ws, 26, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K Note 11 & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 26, col_i, f"={p}26", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 27: Accrued Income Taxes (Hist: 1569, 1387, 525, 577)
    set_row_label(ws, 27, "Accrued Income Taxes")
    for ci, v in enumerate([1569, 1387, 525, 577], start=3):
        set_cell(ws, 27, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for ci in range(7, 12):
        c = get_column_letter(ci)
        set_cell(ws, 27, ci, f"='Income Statement'!{c}25*0.19", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 28: Liabilities Held for Sale (Hist: 0, 3, 2570, 3003 -> $0 post-CCBA closing!)
    set_row_label(ws, 28, "Liabilities Held for Sale (CCBA Africa)")
    for ci, v in enumerate([0, 3, 2570, 3003, 0, 0, 0, 0, 0], start=3):
        set_cell(ws, 28, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
                 comment="Source: FY2025 10-K & Q3 2026 10-Q; derecognized upon Nov 27, 2026 CCBA sale close")

    # Row 29: Total Current Liabilities
    set_row_label(ws, 29, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 29, ci, f"=SUM({c}24:{c}28)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 30: Long-Term Debt (Hist: 35547, 42375, 42119, 36623; Proj: Prior + Net Debt CF!)
    set_row_label(ws, 30, "Long-Term Debt")
    for ci, v in enumerate([35547, 42375, 42119, 36623], start=3):
        set_cell(ws, 30, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K Note 11 & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 30, col_i, f"={p}30+'Cash Flow Statement'!{c}20", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 31: Other Noncurrent Liabilities (Hist: 8466, 4084, 4735, 4678; incl. $1,401M ASC 842 noncurrent lease liab & $538M IRS reserve)
    set_row_label(ws, 31, "Other Noncurrent Liabilities")
    for ci, v in enumerate([8466, 4084, 4735, 4678], start=3):
        set_cell(ws, 31, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 31, col_i, f"={p}31", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 32: Deferred Income Tax Liabilities (Hist: 2639, 2469, 2406, 2907)
    set_row_label(ws, 32, "Deferred Income Tax Liabilities")
    for ci, v in enumerate([2639, 2469, 2406, 2907], start=3):
        set_cell(ws, 32, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 32, col_i, f"={p}32", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 33: Total Liabilities
    set_row_label(ws, 33, "Total Liabilities", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 33, ci, f"={c}29+SUM({c}30:{c}32)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Shareowners' Equity (rows 34..41)
    set_row_label(ws, 34, "Common Stock ($0.25 par value)")
    for ci, v in enumerate([1760, 1760, 1760, 1760], start=3):
        set_cell(ws, 34, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 34, col_i, f"={p}34", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 35: Capital Surplus (APIC) -> Prior + SBC + Stock Issuances!
    set_row_label(ws, 35, "Capital Surplus (APIC)")
    for ci, v in enumerate([19209, 19801, 20581, 20894], start=3):
        set_cell(ws, 35, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 35, col_i, f"={p}35+'Cash Flow Statement'!{c}8+'Cash Flow Statement'!{c}21", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 36: Reinvested Earnings (Retained Earnings) -> Prior + Net Income to KO + Dividends (neg)!
    set_row_label(ws, 36, "Reinvested Earnings (Retained Earnings)")
    for ci, v in enumerate([73782, 76054, 80382, 85898], start=3):
        set_cell(ws, 36, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 36, col_i, f"={p}36+'Income Statement'!{c}29+'Cash Flow Statement'!{c}23", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 37: Accumulated Other Comprehensive Income (Loss)
    set_row_label(ws, 37, "Accumulated Other Comprehensive Income (Loss)")
    for ci, v in enumerate([-14275, -16843, -14131, -14090], start=3):
        set_cell(ws, 37, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 37, col_i, f"={p}37", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 38: Treasury Stock -> Prior + Share Repurchases (neg)!
    set_row_label(ws, 38, "Treasury Stock, at Cost")
    for ci, v in enumerate([-54535, -55916, -56423, -57090], start=3):
        set_cell(ws, 38, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    for p_i in range(5):
        col_i = 7 + p_i
        c = get_column_letter(col_i)
        p = "E" if p_i == 0 else get_column_letter(col_i - 1)
        set_cell(ws, 38, col_i, f"={p}38+'Cash Flow Statement'!{c}22", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 39: Equity Attributable to Shareowners of KO
    set_row_label(ws, 39, "Equity Attributable to Shareowners of KO", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 39, ci, f"=SUM({c}34:{c}38)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 40: Equity Attributable to Noncontrolling Interests
    # FY26E: Prior ($2,106) + NI to NCI (+$130) - CCBA NCI derecognized upon Nov 27, 2026 sale (-$502M, exact offset to HFS net $2,772 - $1,420 cash - $850 retained stake = $502M!)
    set_row_label(ws, 40, "Equity Attributable to Noncontrolling Interests (NCI)")
    for ci, v in enumerate([1539, 1516, 2106, 2161], start=3):
        set_cell(ws, 40, ci, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: FY2025 10-K & Q3 2026 10-Q")
    set_cell(ws, 40, 7, "=E40+'Income Statement'!G28-502", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID,
             comment="[ASSUMPTION] Derecognizes ~$502M Gutsche/CCBA minority interest upon Nov 27, 2026 sale closing")
    for ci in range(8, 12):
        c, p = get_column_letter(ci), get_column_letter(ci - 1)
        set_cell(ws, 40, ci, f"={p}40+'Income Statement'!{c}28", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)

    # Row 41: Total Equity
    set_row_label(ws, 41, "Total Equity", bold=True, border=BORDER_SUBTOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 41, ci, f"={c}39+{c}40", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Row 42: TOTAL LIABILITIES & EQUITY
    set_row_label(ws, 42, "TOTAL LIABILITIES & EQUITY", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 42, ci, f"={c}33+{c}41", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    # Row 43: MANDATORY BALANCE CHECK (=0.00 every single period!)
    set_row_label(ws, 43, "BALANCE CHECK (Total Assets - Total Liab & Equity = 0)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 43, ci, f"={c}21-{c}42", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)

    # Working Capital Days & Leverage Memo (rows 45..52)
    set_row_label(ws, 45, "Working Capital Driver: DSO (Days Sales Outstanding)", indent=1)
    set_row_label(ws, 46, "Working Capital Driver: DIO (Days Inventory Outstanding)", indent=1)
    set_row_label(ws, 47, "Working Capital Driver: DPO (Days Payable & Accrued)", indent=1)
    for ci, c in enumerate(HIST_COLS, start=3):
        set_cell(ws, 45, ci, f"={c}9/'Income Statement'!{c}6*365", font=F_LINK, num_fmt="0.0")
        set_cell(ws, 46, ci, f"={c}10/'Income Statement'!{c}8*365", font=F_LINK, num_fmt="0.0")
        set_cell(ws, 47, ci, f"={c}24/'Income Statement'!{c}8*365", font=F_LINK, num_fmt="0.0")
    # Projected WC days (FY25 actuals: DSO 23.1, DIO 87.8, DPO 293.9 [incl. accrued mktg/comp]; slightly leaner post-CCBA!)
    for p_i, (dso, dio, dpo) in enumerate([(23.5, 86.0, 290.0), (23.0, 82.0, 288.0), (23.0, 81.0, 288.0), (23.0, 80.0, 288.0), (23.0, 80.0, 288.0)]):
        col_i = 7 + p_i
        set_cell(ws, 45, col_i, dso, font=F_INPUT, fill=FILL_INPUT, num_fmt="0.0", comment="[ASSUMPTION] DSO aligned with FY25 actual (23.1d)")
        set_cell(ws, 46, col_i, dio, font=F_INPUT, fill=FILL_INPUT, num_fmt="0.0", comment="[ASSUMPTION] DIO improves modestly post-CCBA bottling disposal")
        set_cell(ws, 47, col_i, dpo, font=F_INPUT, fill=FILL_INPUT, num_fmt="0.0", comment="[ASSUMPTION] DPO incl. 120-day SCF supplier terms + accrued marketing")

    # Rows 49..52: Debt & Liquidity Memo (linked into WACC & DCF!)
    set_row_label(ws, 49, "Total Gross Debt (ST + Current LT + LT Debt)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 50, "Total Cash, Short-Term Investments & Marketable Securities", bold=True)
    set_row_label(ws, 51, "Net Debt (Gross Debt - Cash & Marketable Securities)", bold=True)
    set_row_label(ws, 52, "Net Debt / GAAP EBITDA (x)", italic=True)
    for ci, c in enumerate(COLS, start=3):
        set_cell(ws, 49, ci, f"={c}25+{c}26+{c}30", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 50, ci, f"={c}6+{c}7+{c}8", font=F_FORMULA_BOLD, num_fmt=FMT_CURR)
        set_cell(ws, 51, ci, f"={c}49-{c}50", font=F_FORMULA_BOLD, num_fmt=FMT_CURR)
        set_cell(ws, 52, ci, f"={c}51/'Income Statement'!{c}17", font=F_LINK, num_fmt=FMT_MULT)

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 6 (TASK 3): WACC
# =============================================================================
def build_wacc_tab(wb):
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — WACC CALCULATION (GROSS CAPITALIZATION BASIS)", max_col=6, is_title=True)
    ws.cell(row=2, column=2, value="All dollar amounts in $ millions. Capital structure weights strictly on Gross Cap (E + D + P); NCI excluded from WACC and deducted in DCF bridge.").font = F_SUBTITLE

    # Section 1: Cost of Equity (CAPM)
    style_banner(ws, 4, "1. COST OF EQUITY (CAPM)", max_col=6)
    style_col_headers(ws, 5, ["Component", "Value", "Source / Basis"], start_col=2)
    set_row_label(ws, 6, "Risk-Free Rate (10-Year US Treasury Yield)")
    set_cell(ws, 6, 3, 0.0494, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID,
             comment="Source: U.S. Treasury / CNBC / Yahoo Finance (^TNX = 4.936%) as of 2026-11-27")
    set_cell(ws, 6, 4, "U.S. 10Y Treasury Yield (Nov 27, 2026: 4.936%)", font=F_ITALIC, align="left")

    set_row_label(ws, 7, "Levered Equity Beta (Blume-Adjusted 5Y Monthly)")
    set_cell(ws, 7, 3, 0.55, font=F_INPUT, fill=FILL_INPUT, num_fmt="0.00", border=BORDER_GRID,
             comment="[ASSUMPTION] Raw 5Y monthly beta = 0.27 (Yahoo Finance / empirical 0.255); Blume-adjusted = 0.51; rounded conservatively to 0.55 for long-run staples systematic risk")
    set_cell(ws, 7, 4, "Blume-adjusted 5Y monthly beta vs. S&P 500 (raw 0.27) [ASSUMPTION]", font=F_ITALIC, align="left")

    set_row_label(ws, 8, "Equity Risk Premium (Implied US ERP)")
    set_cell(ws, 8, 3, 0.0525, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID,
             comment="[ASSUMPTION] Institutional US implied ERP (within 5.0%-6.0% standard range)")
    set_cell(ws, 8, 4, "Institutional US Equity Risk Premium [ASSUMPTION]", font=F_ITALIC, align="left")

    set_row_label(ws, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 9, 3, "=C6+C7*C8", font=F_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws, 9, 4, "CAPM formula", font=F_ITALIC, align="left")

    # Section 2: After-Tax Cost of Debt & Preferred Stock
    style_banner(ws, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=6)
    style_col_headers(ws, 12, ["Component", "Value", "Source / Basis"], start_col=2)
    set_row_label(ws, 13, "Pre-Tax Cost of Debt (Kd — Marginal Senior Unsecured)")
    set_cell(ws, 13, 3, 0.0565, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID,
             comment="[ASSUMPTION] 10Y Treasury (4.94%) + ~71 bps A+/A1 investment-grade credit spread; book avg rate 3.3% (10-K Note 11)")
    set_cell(ws, 13, 4, "10Y UST (4.94%) + 71 bps A+/A1 credit spread [ASSUMPTION]", font=F_ITALIC, align="left")

    set_row_label(ws, 14, "Marginal Corporate Tax Rate")
    set_cell(ws, 14, 3, 0.2100, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID,
             comment="U.S. federal statutory marginal tax rate (21.0%); KO underlying ETR 19.7% per Q3 2026 ER")
    set_cell(ws, 14, 4, "U.S. federal statutory marginal tax rate (21.0%)", font=F_ITALIC, align="left")

    set_row_label(ws, 15, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 15, 3, "=C13*(1-C14)", font=F_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws, 15, 4, "Tax-effected marginal borrowing cost", font=F_ITALIC, align="left")

    set_row_label(ws, 16, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
    set_cell(ws, 16, 3, 0.0000, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID,
             comment="Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock outstanding)")
    set_cell(ws, 16, 4, "No preferred stock outstanding ($0M)", font=F_ITALIC, align="left")

    # Section 3: Capital Structure (Gross Cap E + D + P)
    style_banner(ws, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=6)
    style_col_headers(ws, 19, ["Capital Component", "Amount ($M) / Weight", "Source / Link"], start_col=2)
    set_row_label(ws, 20, "Market Value of Equity (E)")
    set_cell(ws, 20, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 20, 4, "Linked to DCF!C14 ($97.40 × 4,320.6M TSM diluted shares)", font=F_ITALIC, align="left")

    set_row_label(ws, 21, "Total Gross Debt (D)")
    set_cell(ws, 21, 3, "=DCF!C15", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 21, 4, "Linked to DCF!C15 (Q3 2026 Gross Debt; excludes ASC 842 op leases)", font=F_ITALIC, align="left")

    set_row_label(ws, 22, "Preferred Stock (P)")
    set_cell(ws, 22, 3, "=DCF!C16", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 22, 4, "Linked to DCF!C16 ($0M)", font=F_ITALIC, align="left")

    set_row_label(ws, 23, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 23, 3, "=SUM(C20:C22)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    set_row_label(ws, 24, "Equity Weight (E / (E + D + P))")
    set_cell(ws, 24, 3, "=C20/C23", font=F_FORMULA, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_row_label(ws, 25, "Debt Weight (D / (E + D + P))")
    set_cell(ws, 25, 3, "=C21/C23", font=F_FORMULA, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_row_label(ws, 26, "Preferred Weight (P / (E + D + P))")
    set_cell(ws, 26, 3, "=C22/C23", font=F_FORMULA, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_row_label(ws, 27, "Weight Sum Check (Must Equal 100.00%)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 27, 3, "=SUM(C24:C26)", font=F_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    # Section 4: WACC Output
    style_banner(ws, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=6)
    set_row_label(ws, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 30, 3, "=C9*C24+C15*C25+C16*C26", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws, 30, 4, "Single source of truth linked to DCF!C21 (Named range: DCF_WACC)", font=F_ITALIC, align="left")

    ws.merge_cells("B31:F31")
    ws.cell(row=31, column=2, value="Note: Non-Controlling Interest ($2,161M) is excluded from parent WACC weights and deducted directly in the DCF Enterprise-to-Equity bridge.").font = F_ITALIC

    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$30")
    auto_fit_widths(ws)
    ws.column_dimensions["D"].width = 58
    return ws


# =============================================================================
# TAB 7 (TASK 3): DCF (LIVE-LINKED TO TASK 2 & SCENARIOS + 5x5 SUMPRODUCT GRIDS)
# =============================================================================
def build_dcf_tab(wb):
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M)", max_col=8, is_title=True)
    ws.cell(row=2, column=2, value="Integrated live to Income Statement, Cash Flow Statement, Balance Sheet & Scenarios. Mid-year UFCF (t-0.5) & Perpetuity TV (N-0.5); End-of-year Exit Multiple TV (N).").font = F_SUBTITLE

    # Row 4: Link to single workbook-wide Case selector on Scenarios!C4
    set_row_label(ws, 4, "Active Scenario (Linked to Scenarios!C4):", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 4, 3, "=Scenarios!C4", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt="0", border=BORDER_TOTAL, align="center")
    set_cell(ws, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align="center")

    # Section 1: Market Data, Share Count & Valuation Bridge Inputs (rows 6..23)
    style_banner(ws, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & EQUITY BRIDGE INPUTS", max_col=8)
    style_col_headers(ws, 7, ["Input / Parameter", "Value", "Source / Notes"], start_col=2)

    set_row_label(ws, 8, "Current Share Price (USD)")
    set_cell(ws, 8, 3, 97.40, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID,
             comment="Source: NYSE / Yahoo Finance / Macrotrends closing price as of 2026-11-27")
    set_cell(ws, 8, 4, "NYSE closing price on November 27, 2026", font=F_ITALIC, align="left")

    set_row_label(ws, 9, "Basic Shares Outstanding (M)")
    set_cell(ws, 9, 3, 4301.9, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_GRID,
             comment="Source: Q3 2026 Form 10-Q cover page (4,301,902,335 shares as of October 26, 2026)")
    set_cell(ws, 9, 4, "Q3 2026 10-Q cover (Oct 26, 2026)", font=F_ITALIC, align="left")

    set_row_label(ws, 10, "Unvested RSUs & Target PSUs (M — $0 Strike)")
    set_cell(ws, 10, 3, 7.2, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_GRID,
             comment="Source: FY2025 10-K Note 13 (4.536M nonvested RSUs/restricted stock + 2.620M target PSUs = 7.156M; $0 strike, always dilutive)")
    set_cell(ws, 10, 4, "FY2025 10-K Note 13 (4.54M RSUs + 2.62M target PSUs)", font=F_ITALIC, align="left")

    set_row_label(ws, 11, "Stock Options Outstanding (M)")
    set_cell(ws, 11, 3, 27.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_GRID,
             comment="Source: FY2025 10-K Note 13 (27M stock options outstanding at Dec 31, 2025)")
    set_cell(ws, 11, 4, "FY2025 10-K Note 13 (27M options outstanding)", font=F_ITALIC, align="left")

    set_row_label(ws, 12, "Weighted-Average Option Exercise Price ($)")
    set_cell(ws, 12, 3, 55.74, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID,
             comment="Source: FY2025 10-K Note 13 ($55.74 weighted-average exercise price)")
    set_cell(ws, 12, 4, "FY2025 10-K Note 13 ($55.74 WAEP)", font=F_ITALIC, align="left")

    set_row_label(ws, 13, "Fully Diluted Shares Outstanding (TSM, M)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", font=F_FORMULA_BOLD, num_fmt=FMT_SHARES, border=BORDER_SUBTOTAL)
    set_cell(ws, 13, 4, "Basic + Unvested RSUs/PSUs + ITM Option TSM", font=F_ITALIC, align="left")

    set_row_label(ws, 14, "Market Capitalization ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 14, 3, "=C8*C13", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws, 14, 4, "Diluted TSM Market Cap (linked to WACC!C20)", font=F_ITALIC, align="left")

    set_row_label(ws, 15, "Total Gross Debt ($M — Q3 2026A)")
    set_cell(ws, 15, 3, "='Balance Sheet'!F49", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 15, 4, "Q3 2026 10-Q Gross Debt ($73M ST + $4,923M Curr LT + $36,623M LT); ex-ASC 842 op leases", font=F_ITALIC, align="left")

    set_row_label(ws, 16, "Preferred Stock ($M)")
    set_cell(ws, 16, 3, 0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID, comment="Source: Q3 2026 10-Q ($0 preferred stock)")
    set_cell(ws, 16, 4, "None outstanding", font=F_ITALIC, align="left")

    set_row_label(ws, 17, "Non-Controlling Interest ($M — Q3 2026A)")
    set_cell(ws, 17, 3, "='Balance Sheet'!F40", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 17, 4, "Q3 2026 10-Q carrying value ($2,161M)", font=F_ITALIC, align="left")

    set_row_label(ws, 18, "Cash, Short-Term Investments & Marketable Securities ($M)")
    set_cell(ws, 18, 3, "='Balance Sheet'!F50", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 18, 4, "Q3 2026 10-Q ($13,454M Cash + $231M ST Inv + $2,910M Mkt Sec)", font=F_ITALIC, align="left")

    # Equity Method Investments at Fair Market Value (Net of Tax/Illiquidity Haircut)
    # Public stakes FV = $34,286M (10-K Note 6 YE25: MNST $15.7B, CCEP $7.2B, FEMSA $5.5B, CCHBC $4.1B, etc.) + Private carrying $6,236M + 25% CCBA $850M = $41,372M; less ~10% tax/illiquidity discount on $20.3B unrealized gain (-$2,072M) = $39,300M (conservative $38,000M!)
    set_row_label(ws, 19, "Equity Method Investments — Risk-Adj. Fair Value ($M)")
    set_cell(ws, 19, 3, 38000, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
             comment="[ASSUMPTION] 10-K Note 6 public equity stakes quoted FV=$34,286M (YE25) + non-public $6,236M + 25% CCBA $850M less ~8% tax/liquidity haircut = $38,000M (Equity Income excluded from EBIT/UFCF)")
    set_cell(ws, 19, 4, "Public stakes FV $34.3B (MNST/CCEP/FEMSA/CCHBC) + private $6.2B + CCBA net of haircut [ASSUMPTION]", font=F_ITALIC, align="left")

    # IRS Tax Litigation Prob-Weighted Net Adjustment (50% win +$6.6B refund / 50% adverse -$15.4B incremental = -$4,400M expected value)
    set_row_label(ws, 20, "IRS Tax Litigation (Prob.-Weighted Net Adjustment, $M)")
    set_cell(ws, 20, 3, -4400, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, border=BORDER_GRID,
             comment="[ASSUMPTION] 50% win (+$6,589M deposit/interest refund) + 50% adverse (-$15,400M incremental 2010-9M26 liability per Q3'26 10-Q Note 11) = -$4,400M expected net impact")
    set_cell(ws, 20, 4, "50/50 expected value of $6.6B refund vs. -$15.4B incremental exposure (Q3 10-Q Note 11) [ASSUMPTION]", font=F_ITALIC, align="left")

    set_row_label(ws, 21, "Discount Rate (WACC)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 21, 3, "=WACC!C30", font=F_LINK_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws, 21, 4, "Linked to WACC!C30 (single source of truth)", font=F_ITALIC, align="left")

    set_row_label(ws, 22, "Cash Tax Rate on EBIT (Active Case)", bold=True)
    set_cell(ws, 22, 3, f"=Scenarios!G{ACT_TAX}", font=F_LINK, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_cell(ws, 22, 4, "Linked to Scenarios active effective tax rate", font=F_ITALIC, align="left")

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (rows 25..42)
    # Columns C..G hold FY2026E..FY2030E (linked directly to cols G..K of Income Statement & Cash Flow Statement!)
    style_banner(ws, 25, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M — LINKED LIVE TO 3-STATEMENT MODEL)", max_col=8)
    style_col_headers(ws, 26, ["UFCF Line Item ($M)"] + PROJ_COLS, start_col=2)

    # Map DCF projection col C..G (idx 3..7) to 3-Statement col G..K
    stmt_cols = ["G", "H", "I", "J", "K"]

    set_row_label(ws, 27, "Net Operating Revenues", bold=True)
    set_row_label(ws, 28, "Gross Profit")
    set_row_label(ws, 29, "Operating Income (GAAP EBIT — SBC Expensed)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 30, "EBIT Margin (%)", italic=True)
    set_row_label(ws, 31, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)")
    set_row_label(ws, 32, "NOPAT (Net Operating Profit After Tax)", bold=True, border=BORDER_SUBTOTAL)
    set_row_label(ws, 33, "Plus: Depreciation & Amortization (D&A)")
    set_row_label(ws, 34, "Memo: GAAP EBITDA (EBIT + D&A)", bold=True)
    set_row_label(ws, 35, "Less: Capital Expenditures (CapEx)")
    set_row_label(ws, 36, "Less: Increase / (Decrease) in Net Working Capital (ΔNWC)")
    set_row_label(ws, 37, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_row_label(ws, 38, "UFCF Margin (% of Revenue)", italic=True)
    set_row_label(ws, 39, "Discount Period (Mid-Year Convention: t - 0.5)")
    set_row_label(ws, 40, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))")
    set_row_label(ws, 41, "Present Value of Unlevered FCF", bold=True, border=BORDER_SUBTOTAL)

    for i, sc in enumerate(stmt_cols):
        ci = 3 + i
        c = get_column_letter(ci)
        set_cell(ws, 27, ci, f"='Income Statement'!{sc}6", font=F_LINK_BOLD, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 28, ci, f"='Income Statement'!{sc}9", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 29, ci, f"='Income Statement'!{sc}14", font=F_LINK_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 30, ci, f"={c}29/{c}27", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, 31, ci, f"={c}29*Scenarios!{sc}{ACT_TAX}", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 32, ci, f"={c}29-{c}31", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws, 33, ci, f"='Cash Flow Statement'!{sc}7", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 34, ci, f"={c}29+{c}33", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_GRID)
        # In CF Statement, CapEx (row 15) is negative; negate here to show positive CapEx subtracted in UFCF
        set_cell(ws, 35, ci, f"=-'Cash Flow Statement'!{sc}15", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
        # In CF Statement, WC change (row 12) is negative for cash outflow; negate here so positive ΔNWC = cash outflow subtracted in UFCF
        set_cell(ws, 36, ci, f"=-'Cash Flow Statement'!{sc}12", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
        set_cell(ws, 37, ci, f"={c}32+{c}33-{c}35-{c}36", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws, 38, ci, f"={c}37/{c}27", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws, 39, ci, f"={i+1}-0.5", font=F_FORMULA, num_fmt="0.0", border=BORDER_GRID)
        set_cell(ws, 40, ci, f"=1/(1+$C$21)^{c}39", font=F_FORMULA, num_fmt="0.0000", border=BORDER_GRID)
        set_cell(ws, 41, ci, f"={c}37*{c}40", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (rows 44..64)
    style_banner(ws, 44, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
    style_col_headers(ws, 45, ["Valuation Component", "Value", "Notes / Methodology"], start_col=2)

    set_row_label(ws, 46, "Terminal Year (FY2030E) Unlevered FCF ($M)")
    set_cell(ws, 46, 3, "=G37", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 47, "Terminal Growth Rate (g)")
    set_cell(ws, 47, 3, f"=Scenarios!G{ACT_TG}", font=F_LINK_BOLD, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_cell(ws, 47, 4, "Linked to Scenarios active g (Bear 2.25% / Base 2.75% / Bull 3.25%; strictly <= 3.5%)", font=F_ITALIC, align="left")

    set_row_label(ws, 48, "Undiscounted Perpetuity Terminal Value ($M)")
    set_cell(ws, 48, 3, "=C46*(1+C47)/($C$21-C47)", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 48, 4, "UFCF_5 × (1 + g) / (WACC - g), valued at mid-year t = 4.5", font=F_ITALIC, align="left")

    set_row_label(ws, 49, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5)")
    set_cell(ws, 49, 3, "=1/(1+$C$21)^$G$39", font=F_FORMULA, num_fmt="0.0000", border=BORDER_GRID)
    set_cell(ws, 49, 4, "Consistent mid-year perpetuity discounting: 1 / (1 + WACC)^4.5", font=F_ITALIC, align="left")

    set_row_label(ws, 51, "Sum of PV of Explicit 5-Year UFCFs ($M)")
    set_cell(ws, 51, 3, "=SUM(C41:G41)", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 52, "PV of Terminal Value (Perpetuity Growth, $M)")
    set_cell(ws, 52, 3, "=C48*C49", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 53, "Implied Enterprise Value — Perpetuity DCF ($M)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 53, 3, "=C51+C52", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)

    set_row_label(ws, 54, "Less: Total Gross Debt ($M)")
    set_cell(ws, 54, 3, "=-C15", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_row_label(ws, 55, "Less: Preferred Stock ($M)")
    set_cell(ws, 55, 3, "=-C16", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_row_label(ws, 56, "Less: Non-Controlling Interest ($M)")
    set_cell(ws, 56, 3, "=-C17", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_row_label(ws, 57, "Plus: Cash, Short-Term Investments & Marketable Securities ($M)")
    set_cell(ws, 57, 3, "=C18", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_row_label(ws, 58, "Plus: Equity Method Investments (Risk-Adj. Fair Value, $M)")
    set_cell(ws, 58, 3, "=C19", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_row_label(ws, 59, "Less: IRS Tax Litigation (Prob.-Weighted Net Adjustment, $M)")
    set_cell(ws, 59, 3, "=C20", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 60, "Net Equity Bridge Adjustments ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 60, 3, "=SUM(C54:C59)", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    set_row_label(ws, 61, "Implied Equity Value — Perpetuity DCF ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 61, 3, "=C53+C60", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    set_row_label(ws, 62, "Fully Diluted Shares Outstanding (TSM, M)")
    set_cell(ws, 62, 3, "=C13", font=F_FORMULA, num_fmt=FMT_SHARES, border=BORDER_GRID)

    set_row_label(ws, 63, "Implied Share Price — Perpetuity Growth Method ($)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 63, 3, "=C61/C62", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_row_label(ws, 64, "Implied Upside / (Downside) vs. Current Price ($97.40)", bold=True)
    set_cell(ws, 64, 3, "=C63/C8-1", font=F_FORMULA_BOLD, num_fmt=FMT_PCT, border=BORDER_GRID)

    # Section 4: Cross-Checks & Exit Multiple Method (rows 66..76)
    style_banner(ws, 66, "4. CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)", max_col=8)
    style_col_headers(ws, 67, ["Cross-Check / Exit Multiple Metric", "Value", "Notes"], start_col=2)

    set_row_label(ws, 68, "Terminal Value % of Implied Enterprise Value")
    set_cell(ws, 68, 3, "=C52/C53", font=F_FORMULA, num_fmt=FMT_PCT, border=BORDER_GRID)
    set_cell(ws, 68, 4, "Mature-company diagnostic benchmark 50%-70%; >70% reflects low 7.5% WACC & perpetual wide-moat franchise (disclosed, not assumption-tuned)", font=F_ITALIC, align="left")

    set_row_label(ws, 69, "Implied EV / FY2026E EBITDA (x)")
    set_cell(ws, 69, 3, "=C53/C34", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)

    set_row_label(ws, 70, "Implied Exit EV / FY2030E EBITDA (Perpetuity, End-of-Year Basis)")
    set_cell(ws, 70, 3, "=C48*(1+$C$21)^0.5/G34", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 70, 4, "Compounded half-year from t=4.5 to t=5.0 for apples-to-apples exit comparison", font=F_ITALIC, align="left")

    set_row_label(ws, 71, "Selected Exit EV/EBITDA Multiple (Active Case)")
    set_cell(ws, 71, 3, f"=Scenarios!G{ACT_EXIT_M}", font=F_LINK_BOLD, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 71, 4, "Bear 17.5x / Base 20.0x / Bull 22.5x (vs. 16.4x beverage/staples peer median)", font=F_ITALIC, align="left")

    set_row_label(ws, 72, "Undiscounted Exit Multiple Terminal Value ($M)")
    set_cell(ws, 72, 3, "=G34*C71", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)

    set_row_label(ws, 73, "PV of Exit Multiple TV (Strict End-of-Year: 1 / (1 + WACC)^5)")
    set_cell(ws, 73, 3, "=C72/(1+$C$21)^($G$39+0.5)", font=F_FORMULA, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 73, 4, "Strictly discounted at end-of-year N = 5.0 (NEVER N - 0.5)", font=F_ITALIC, align="left")

    set_row_label(ws, 74, "Implied Enterprise Value — Exit Multiple Method ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 74, 3, "=C51+C73", font=F_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    set_row_label(ws, 75, "Implied Share Price — Exit Multiple Method ($)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 75, 3, "=(C74+C60)/C62", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_row_label(ws, 76, "Implied Upside / (Downside) — Exit Multiple Method", bold=True)
    set_cell(ws, 76, 3, "=C75/C8-1", font=F_FORMULA_BOLD, num_fmt=FMT_PCT, border=BORDER_GRID)

    # =========================================================================
    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLES (SUMPRODUCT, ZERO DATA TABLES!)
    # =========================================================================
    # Grid 1: WACC vs. Terminal Growth Rate (rows 79..85) -> Center cell E83 = C63 EXACTLY!
    style_banner(ws, 79, "5. SENSITIVITY ANALYSIS — TABLE A: IMPLIED SHARE PRICE ($): WACC VS. TERMINAL GROWTH (g)", max_col=8)
    ws.cell(row=80, column=2, value="WACC \\ Terminal g").font = F_COLHDR
    ws.cell(row=80, column=2).fill = FILL_COLHDR
    ws.cell(row=80, column=2).border = BORDER_HDR

    # Column axis (row 80, cols C..G): g - 0.50%, g - 0.25%, g (=C47), g + 0.25%, g + 0.50%
    set_cell(ws, 80, 5, "=C47", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR)
    set_cell(ws, 80, 4, "=E80-0.0025", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR)
    set_cell(ws, 80, 3, "=E80-0.0050", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR)
    set_cell(ws, 80, 6, "=E80+0.0025", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR)
    set_cell(ws, 80, 7, "=E80+0.0050", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR)

    # Row axis (col B, rows 81..85): WACC - 1.00%, -0.50%, WACC (=C21), +0.50%, +1.00%
    set_cell(ws, 83, 2, "=C21", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 82, 2, "=B83-0.005", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 81, 2, "=B83-0.010", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 84, 2, "=B83+0.005", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 85, 2, "=B83+0.010", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")

    for r in range(81, 86):
        for ci in range(3, 8):
            col_let = get_column_letter(ci)
            is_center = (r == 83 and ci == 5)
            f = (
                f'=IF($B{r}<={col_let}$80,"NM",'
                f'(SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$39:$G$39))'
                f'+(($G$37*(1+{col_let}$80)/($B{r}-{col_let}$80))/((1+$B{r})^$G$39))'
                f'+$C$60)/$C$62)'
            )
            set_cell(ws, r, ci, f,
                     font=F_FORMULA_BOLD if is_center else F_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                     num_fmt=FMT_PRICE, border=BORDER_TOTAL if is_center else BORDER_GRID)

    # Grid 2: WACC vs. Exit EV/EBITDA Multiple (rows 88..94) -> Center cell E92 = C75 EXACTLY!
    style_banner(ws, 88, "6. SENSITIVITY ANALYSIS — TABLE B: IMPLIED SHARE PRICE ($): WACC VS. EXIT EV/EBITDA MULTIPLE", max_col=8)
    ws.cell(row=89, column=2, value="WACC \\ Exit Multiple").font = F_COLHDR
    ws.cell(row=89, column=2).fill = FILL_COLHDR
    ws.cell(row=89, column=2).border = BORDER_HDR

    set_cell(ws, 89, 5, "=C71", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_MULT, border=BORDER_HDR)
    set_cell(ws, 89, 4, "=E89-2", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_MULT, border=BORDER_HDR)
    set_cell(ws, 89, 3, "=E89-4", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_MULT, border=BORDER_HDR)
    set_cell(ws, 89, 6, "=E89+2", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_MULT, border=BORDER_HDR)
    set_cell(ws, 89, 7, "=E89+4", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_MULT, border=BORDER_HDR)

    set_cell(ws, 92, 2, "=C21", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 91, 2, "=B92-0.005", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 90, 2, "=B92-0.010", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 93, 2, "=B92+0.005", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")
    set_cell(ws, 94, 2, "=B92+0.010", font=F_FORMULA_BOLD, fill=FILL_COLHDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align="right")

    for r in range(90, 95):
        for ci in range(3, 8):
            col_let = get_column_letter(ci)
            is_center = (r == 92 and ci == 5)
            f = (
                f'=(SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$39:$G$39))'
                f'+(($G$34*{col_let}$89)/((1+$B{r})^($G$39+0.5)))'
                f'+$C$60)/$C$62'
            )
            set_cell(ws, r, ci, f,
                     font=F_FORMULA_BOLD if is_center else F_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                     num_fmt=FMT_PRICE, border=BORDER_TOTAL if is_center else BORDER_GRID)

    # Canonical Named Ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text="DCF!$C$47")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$52")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text="DCF!$C$53")

    auto_fit_widths(ws)
    ws.column_dimensions["D"].width = 48
    return ws


# =============================================================================
# TAB 8 (TASK 3): COMPARABLE COMPANIES
# =============================================================================
def build_comps_tab(wb):
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — COMPARABLE COMPANIES ANALYSIS (AS OF NOV 27, 2026)", max_col=13, is_title=True)
    ws.cell(row=2, column=2, value="Global NARTD beverage & mega-cap consumer staples peers (USD reporting / NYSE & NASDAQ). Source: Yahoo Finance market data as of 2026-11-27 & SEC filings.").font = F_SUBTITLE

    style_banner(ws, 4, "1. PEER GROUP OPERATING & TRADING BENCHMARKS ($B EXCEPT PRICE & MULTIPLES)", max_col=13)
    headers = [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($B)", "Enterprise Value ($B)",
        "LTM Revenue ($B)", "LTM EBITDA ($B)", "Gross Margin (%)", "Op. Margin (%)",
        "EV / LTM Rev (x)", "EV / LTM EBITDA (x)", "NTM P/E (x)", "Div. Yield (%)"
    ]
    style_col_headers(ws, 5, headers, start_col=2)

    # Verified Yahoo Finance Nov 27, 2026 peer inputs:
    # (Name, Price, Mcap $B, EV $B, LTM Rev $B, LTM EBITDA $B, GM, OM, NTM P/E, Div Yield)
    peers = [
        ("PepsiCo, Inc. (PEP)",                      144.60, 197.1, 238.0, 98.2, 19.2, 0.543, 0.160, 16.83, 0.0409),
        ("Keurig Dr Pepper Inc. (KDP)",               35.45,  50.6,  87.9, 23.1,  5.4, 0.496, 0.183, 14.03, 0.0260),
        ("Monster Beverage Corp. (MNST)",             42.59,  83.4,  79.8,  9.6,  3.0, 0.553, 0.298, 32.76, 0.0000),
        ("Celsius Holdings, Inc. (CELH)",             30.21,   7.6,   9.3,  3.2,  0.7, 0.483, 0.206, 18.07, 0.0000),
        ("Coca-Cola Europacific Partners (CCEP)",    118.06,  51.8,  63.0, 21.4,  3.5, 0.356, 0.136, 21.30, 0.0213),
        ("Mondelez International, Inc. (MDLZ)",       67.77,  85.8, 106.5, 39.9,  7.2, 0.343, 0.146, 20.15, 0.0307),
        ("Procter & Gamble Co. (PG)",                172.86, 400.7, 425.2, 87.9, 25.1, 0.506, 0.249, 23.28, 0.0252),
    ]
    cmt = "Source: Yahoo Finance / NYSE / NASDAQ market data as of 2026-11-27"
    for idx, (name, px, mcap, ev, rev, ebitda, gm, om, fpe, dy) in enumerate(peers):
        r = 6 + idx
        set_row_label(ws, r, name)
        set_cell(ws, r, 3, px, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 4, mcap, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 5, ev, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 6, rev, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 7, ebitda, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 8, gm, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment=cmt)
        set_cell(ws, r, 9, om, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment=cmt)
        # Live formulas with IFERROR(...,"NM")
        set_cell(ws, r, 10, f'=IFERROR(E{r}/F{r},"NM")', font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
        set_cell(ws, r, 11, f'=IFERROR(E{r}/G{r},"NM")', font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
        set_cell(ws, r, 12, fpe, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, border=BORDER_GRID, comment="Source: Yahoo Finance NTM consensus forward P/E as of 2026-11-27")
        set_cell(ws, r, 13, dy, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_GRID, comment=cmt)

    # Mandatory Summary Statistics: Max, 75th Percentile, Median, 25th Percentile, Min (rows 14..18)
    stat_rows = [
        (14, "Maximum",         "MAX({c}6:{c}12)"),
        (15, "75th Percentile", "PERCENTILE({c}6:{c}12,0.75)"),
        (16, "Median",          "MEDIAN({c}6:{c}12)"),
        (17, "25th Percentile", "PERCENTILE({c}6:{c}12,0.25)"),
        (18, "Minimum",         "MIN({c}6:{c}12)"),
    ]
    col_fmts = {4: FMT_CURR_DEC, 5: FMT_CURR_DEC, 6: FMT_CURR_DEC, 7: FMT_CURR_DEC, 8: FMT_PCT, 9: FMT_PCT, 10: FMT_MULT, 11: FMT_MULT, 12: FMT_MULT, 13: FMT_PCT2}
    for r, lbl, fn in stat_rows:
        is_med = (r == 16)
        set_row_label(ws, r, lbl, bold=is_med, fill=FILL_HIGHLIGHT if is_med else FILL_INPUT, border=BORDER_TOTAL if is_med else BORDER_GRID)
        set_cell(ws, r, 3, "—", font=F_ITALIC, fill=FILL_HIGHLIGHT if is_med else FILL_INPUT, border=BORDER_TOTAL if is_med else BORDER_GRID, align="center")
        for ci, fmt in col_fmts.items():
            c = get_column_letter(ci)
            set_cell(ws, r, ci, "=" + fn.format(c=c),
                     font=F_FORMULA_BOLD if is_med else F_FORMULA,
                     fill=FILL_HIGHLIGHT if is_med else FILL_INPUT,
                     num_fmt=fmt, border=BORDER_TOTAL if is_med else BORDER_GRID)

    # Row 20: Subject Company (KO) — Live Links from Model!
    # Note: Market EV for KO = Market Cap + Gross Debt + NCI - Cash & Mkt Sec (standard market-cap EV for peer comparability; equity-method investments noted!)
    set_row_label(ws, 20, "The Coca-Cola Company (KO — Subject)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 20, 3, "=DCF!C8", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 20, 4, "=DCF!C14/1000", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws, 20, 5, "=(DCF!C14+DCF!C15+DCF!C17-DCF!C18)/1000", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws, 20, 6, "='Income Statement'!F6/1000", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws, 20, 7, "='Income Statement'!F17/1000", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws, 20, 8, "='Income Statement'!F10", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws, 20, 9, "='Income Statement'!F15", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws, 20, 10, '=IFERROR(E20/F20,"NM")', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws, 20, 11, '=IFERROR(E20/G20,"NM")', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws, 20, 12, '=IFERROR(C20/\'Income Statement\'!H33,"NM")', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws, 20, 13, "='Income Statement'!G35/C20", font=F_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT2, border=BORDER_TOTAL)

    # Row 21: KO Premium / (Discount) vs. Peer Median
    set_row_label(ws, 21, "KO Premium / (Discount) vs. Peer Median", italic=True)
    for ci in range(3, 10):
        set_cell(ws, 21, ci, "—", font=F_ITALIC, align="center")
    for ci in (10, 11, 12):
        c = get_column_letter(ci)
        set_cell(ws, 21, ci, f"=IFERROR({c}20/{c}16-1,\"NM\")", font=F_FORMULA_BOLD, num_fmt=FMT_PCT)
    set_cell(ws, 21, 13, "=M20-M16", font=F_FORMULA, num_fmt=FMT_PCT2)

    # Section 2: Implied KO Valuation via Trading Comparables (rows 24..34)
    # Use KO NTM (FY2027E) EBITDA and FY2027E Diluted EPS, applying Peer 25th / Median / 75th / Quality-Adjusted Target Multiples
    style_banner(ws, 24, "2. IMPLIED KO VALUATION FROM TRADING COMPARABLES (FY2027E NTM BASIS)", max_col=13)
    style_col_headers(ws, 25, ["Valuation Basis", "KO Metric ($M or $)", "Low (25th / Base)", "Base (Target Mult.)", "High (75th / Prem.)", "Implied Price — Low", "Implied Price — Base", "Implied Price — High"], start_col=2)

    # Row 26: NTM EV/EBITDA (KO FY2027E EBITDA = Income Statement!H17; Equity Bridge includes Equity Investments & IRS adj = DCF!C60!)
    # Peer EV/EBITDA: 25th = K17 (~14.1x), Median = K16 (~16.4x), 75th = K15 (~17.4x); KO deserves a ~20% quality/concentrate premium -> Low=K16 (Median ~16.4x), Base=K15*1.12 (~19.5x), High=22.0x!
    set_row_label(ws, 26, "EV / NTM EBITDA (FY2027E EBITDA + Full Equity Bridge)", bold=True)
    set_cell(ws, 26, 3, "='Income Statement'!H17", font=F_LINK, num_fmt=FMT_CURR, border=BORDER_GRID)
    set_cell(ws, 26, 4, "=K16", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)              # Low = Peer Median (~16.4x)
    set_cell(ws, 26, 5, "=K15*1.12", font=F_FORMULA_BOLD, num_fmt=FMT_MULT, border=BORDER_GRID)   # Base = 75th Pct × 1.12 quality premium (~19.5x)
    set_cell(ws, 26, 6, "=K15*1.25", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)        # High = 75th Pct × 1.25 (~21.7x)
    set_cell(ws, 26, 7, "=(C26*D26+DCF!$C$60)/DCF!$C$62", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 26, 8, "=(C26*E26+DCF!$C$60)/DCF!$C$62", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 26, 9, "=(C26*F26+DCF!$C$60)/DCF!$C$62", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)

    # Row 27: NTM P/E (KO FY2027E Diluted EPS = Income Statement!H33; Peer Median L16 ~20.2x, 75th L15 ~22.3x -> Quality-Adjusted Base = L15*1.05 ~23.4x, High = 26.0x!)
    set_row_label(ws, 27, "NTM P/E (FY2027E Diluted EPS)", bold=True)
    set_cell(ws, 27, 3, "='Income Statement'!H33", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 27, 4, "=L16", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)             # Low = Peer Median (~20.2x)
    set_cell(ws, 27, 5, "=L15*1.05", font=F_FORMULA_BOLD, num_fmt=FMT_MULT, border=BORDER_GRID)  # Base = 75th Pct × 1.05 (~23.4x)
    set_cell(ws, 27, 6, "=L15*1.16", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)       # High = 75th Pct × 1.16 (~25.9x)
    set_cell(ws, 27, 7, "=C27*D27", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 27, 8, "=C27*E27", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 27, 9, "=C27*F27", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)

    ws.merge_cells("B29:M29")
    ws.cell(row=29, column=2, value="Note: Quality-adjusted KO target multiples (12% EV/EBITDA & 5% P/E premium over peer 75th percentile) reflect KO's industry-leading >62% gross margin, >32% operating margin, and post-CCBA asset-light concentrate mix.").font = F_ITALIC

    auto_fit_widths(ws)
    return ws


# =============================================================================
# TAB 9 (TASK 3): VALUATION SUMMARY
# =============================================================================
def build_valuation_summary_tab(wb):
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True

    style_banner(ws, 1, "THE COCA-COLA COMPANY (NYSE: KO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", max_col=9, is_title=True)
    ws.cell(row=2, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.").font = F_SUBTITLE

    # Section 1: Multi-Methodology Valuation Football Field & Blended Target Price (rows 4..13)
    style_banner(ws, 4, "1. VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($ PER SHARE)", max_col=9)
    style_col_headers(ws, 5, ["Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Rationale / Basis"], start_col=2)

    # Row 6: DCF — Perpetuity Growth (Low = +50bps WACC / -25bps g = DCF!D84; Base = DCF!C63; High = -50bps WACC / +25bps g = DCF!F82)
    set_row_label(ws, 6, "DCF — Perpetuity Growth Method", bold=True)
    set_cell(ws, 6, 3, "=DCF!D84", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 6, 4, "=DCF!C63", font=F_LINK_BOLD, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 6, 5, "=DCF!F82", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 6, 6, 0.35, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment="[ASSUMPTION] 35% weight on intrinsic Perpetuity DCF (60% total DCF weight)")
    set_cell(ws, 6, 7, "=D6*F6", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 6, 8, "Mid-year UFCF, WACC 7.52%, g 2.75% (±50bps WACC / ±25bps g range)", font=F_ITALIC, align="left")

    # Row 7: DCF — Exit Multiple Method (Low = DCF!D93; Base = DCF!C75; High = DCF!F91)
    set_row_label(ws, 7, "DCF — Exit EV/EBITDA Multiple Method", bold=True)
    set_cell(ws, 7, 3, "=DCF!D93", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 7, 4, "=DCF!C75", font=F_LINK_BOLD, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 7, 5, "=DCF!F91", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 7, 6, 0.25, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment="[ASSUMPTION] 25% weight on Exit Multiple DCF (60% total DCF weight)")
    set_cell(ws, 7, 7, "=D7*F7", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 7, 8, "FY2030E EBITDA × 20.0x (18.0x–22.0x), strictly discounted at N=5.0", font=F_ITALIC, align="left")

    # Row 8: Trading Comps — NTM EV/EBITDA
    set_row_label(ws, 8, "Trading Comps — NTM EV/EBITDA", bold=True)
    set_cell(ws, 8, 3, "='Comparable Companies'!G26", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 8, 4, "='Comparable Companies'!H26", font=F_LINK_BOLD, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 8, 5, "='Comparable Companies'!I26", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 8, 6, 0.20, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment="[ASSUMPTION] 20% weight on Trading Comps EV/EBITDA (40% total comps weight)")
    set_cell(ws, 8, 7, "=D8*F8", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 8, 8, "FY2027E EBITDA × 16.4x–21.7x (Base 19.5x quality-adjusted) + equity bridge", font=F_ITALIC, align="left")

    # Row 9: Trading Comps — NTM P/E
    set_row_label(ws, 9, "Trading Comps — NTM P/E", bold=True)
    set_cell(ws, 9, 3, "='Comparable Companies'!G27", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 9, 4, "='Comparable Companies'!H27", font=F_LINK_BOLD, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 9, 5, "='Comparable Companies'!I27", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 9, 6, 0.20, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment="[ASSUMPTION] 20% weight on Trading Comps NTM P/E (40% total comps weight)")
    set_cell(ws, 9, 7, "=D9*F9", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 9, 8, "FY2027E Diluted EPS × 20.2x–25.9x (Base 23.4x quality-adjusted)", font=F_ITALIC, align="left")

    # Row 10: 52-Week Trading Range (Reference Only — 0% weight)
    set_row_label(ws, 10, "52-Week Trading Range (Market Reference Only)")
    set_cell(ws, 10, 3, 67.27, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID, comment="Source: NYSE / Yahoo Finance 52-week low as of 2026-11-27")
    set_cell(ws, 10, 4, "=DCF!C8", font=F_LINK, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 10, 5, 100.56, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_GRID, comment="Source: NYSE / Yahoo Finance 52-week high as of 2026-11-27")
    set_cell(ws, 10, 6, 0.00, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_GRID, comment="0% weight — market reference only (M&A takeover not applicable at $420B mcap)")
    set_cell(ws, 10, 7, "=D10*F10", font=F_FORMULA, num_fmt=FMT_PRICE, border=BORDER_GRID)
    set_cell(ws, 10, 8, "0% weight — historical 12M market trading range", font=F_ITALIC, align="left")

    # Row 11: Blended 12-Month Target Price
    set_row_label(ws, 11, "Blended 12-Month Valuation / Target Price", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 11, 4, "=SUM(G6:G10)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 11, 6, "=SUM(F6:F10)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws, 11, 7, "=ROUND(D11,0)", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws, 11, 8, "Rounded 12M Price Target in Col G", font=F_ITALIC, align="left")

    # Section 2: Investment Recommendation Box (rows 14..21)
    style_banner(ws, 14, "2. INVESTMENT RATING & EXPECTED RETURN SUMMARY", max_col=9)
    set_row_label(ws, 15, "Current Share Price (as of Nov 27, 2026)", bold=True)
    set_cell(ws, 15, 4, "=DCF!C8", font=F_LINK_BOLD, num_fmt=FMT_PRICE, border=BORDER_GRID)

    set_row_label(ws, 16, "12-Month Price Target (Rounded)", bold=True)
    set_cell(ws, 16, 4, "=G11", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_row_label(ws, 17, "Implied Price Upside / (Downside) (%)", bold=True)
    set_cell(ws, 17, 4, "=D16/D15-1", font=F_FORMULA_BOLD, num_fmt=FMT_PCT, border=BORDER_GRID)

    set_row_label(ws, 18, "Forward Dividend Yield (FY2026E $2.12/sh)", bold=True)
    set_cell(ws, 18, 4, "='Income Statement'!G35/D15", font=F_LINK, num_fmt=FMT_PCT2, border=BORDER_GRID)

    set_row_label(ws, 19, "Implied 12-Month Total Shareholder Return (TSR)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 19, 4, "=D17+D18", font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    set_row_label(ws, 20, "Standardized Rating (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws, 20, 4, '=IF(D19>=0.15,"Buy",IF(D19<=-0.10,"Sell","Hold"))', font=F_FORMULA_BOLD, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align="center")

    # Section 3: Implied Target Valuation Multiples (rows 23..28)
    style_banner(ws, 23, "3. IMPLIED MULTIPLES AT CURRENT PRICE VS. 12-MONTH TARGET PRICE", max_col=9)
    style_col_headers(ws, 24, ["Valuation Multiple", "At Current ($97.40)", "At 12M Target", "Peer Median"], start_col=2)
    set_row_label(ws, 25, "FY2026E P/E (GAAP Diluted)")
    set_cell(ws, 25, 3, "=D15/'Income Statement'!G33", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 25, 4, "=D16/'Income Statement'!G33", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 25, 5, "='Comparable Companies'!L16", font=F_LINK, num_fmt=FMT_MULT, border=BORDER_GRID)

    set_row_label(ws, 26, "FY2027E (NTM) P/E (GAAP Diluted)")
    set_cell(ws, 26, 3, "=D15/'Income Statement'!H33", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 26, 4, "=D16/'Income Statement'!H33", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 26, 5, "='Comparable Companies'!L16", font=F_LINK, num_fmt=FMT_MULT, border=BORDER_GRID)

    set_row_label(ws, 27, "FY2027E (NTM) EV / EBITDA (Full Equity Bridge)")
    set_cell(ws, 27, 3, "=(D15*DCF!C62-DCF!C60)/'Income Statement'!H17", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 27, 4, "=(D16*DCF!C62-DCF!C60)/'Income Statement'!H17", font=F_FORMULA, num_fmt=FMT_MULT, border=BORDER_GRID)
    set_cell(ws, 27, 5, "='Comparable Companies'!K16", font=F_LINK, num_fmt=FMT_MULT, border=BORDER_GRID)

    set_row_label(ws, 28, "FY2027E Levered FCF Yield (%)")
    set_cell(ws, 28, 3, "='Cash Flow Statement'!H29/(D15*DCF!C62)", font=F_FORMULA, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_cell(ws, 28, 4, "='Cash Flow Statement'!H29/(D16*DCF!C62)", font=F_FORMULA, num_fmt=FMT_PCT2, border=BORDER_GRID)
    set_cell(ws, 28, 5, "—", font=F_ITALIC, border=BORDER_GRID, align="center")

    auto_fit_widths(ws)
    ws.column_dimensions["H"].width = 52
    return ws


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--phase", choices=["task2", "full"], default="full")
    parser.add_argument("--output", default="research/companies/KO/models/KO_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build Task 2 (5 canonical tabs in canonical order: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios)
    build_scenarios_tab(wb)
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)

    # Set desired Case
    wb["Scenarios"]["C4"].value = args.case

    if args.phase == "full":
        build_wacc_tab(wb)
        build_dcf_tab(wb)
        build_comps_tab(wb)
        build_valuation_summary_tab(wb)

    wb.save(out_path)
    print(f"Saved {args.phase} workbook ({len(wb.sheetnames)} tabs: {wb.sheetnames}) to {out_path}")


if __name__ == "__main__":
    main()

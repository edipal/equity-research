#!/usr/bin/env python3
"""
Monster Beverage Corporation (NASDAQ: MNST)
Integrated 9-Tab Institutional Financial & Valuation Model
As of November 28, 2026 (USD Millions, except per-share and per-case data)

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

Primary Sources:
  - MNST FY2025 Form 10-K (filed Feb 27, 2026)
  - MNST Q3 2026 Form 10-Q (filed Nov 6, 2026)
  - MNST FY2023 Form 10-K (filed Feb 29, 2024)
  - SEC EDGAR XBRL CompanyFacts (CIK 0000865752)
  - Market data as of Nov 27, 2026 (post-Aug 11, 2026 2-for-1 stock split)
"""

from __future__ import annotations

import argparse
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# Institutional styling palette (.agents/rules/financial-modeling.md)
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_WHITE)
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=COLOR_WHITE)
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_ITAL = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")

FILL_NAVY = PatternFill("solid", fgColor=COLOR_NAVY)
FILL_SUB = PatternFill("solid", fgColor=COLOR_SUBHEADER)
FILL_INP = PatternFill("solid", fgColor=COLOR_INPUT_BG)
FILL_HI = PatternFill("solid", fgColor=COLOR_HIGHLIGHT)

THIN = Side(style="thin", color=COLOR_BORDER)
TOP_THIN = Side(style="thin", color="000000")
DOUBLE = Side(style="double", color="000000")

B_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOT = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)

FMT_M = '$#,##0.0;($#,##0.0);"-"'
FMT_M0 = '$#,##0;($#,##0);"-"'
FMT_B = '$#,##0.0;($#,##0.0);"-"'
FMT_PX = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_DEC1 = '#,##0.0'
FMT_DEC2 = '0.00'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'

# Column mapping across 3-statement & revenue tabs:
# B=FY21A, C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM Q3'26A (Q3'26A on BS),
# H=FY26E, I=FY27E, J=FY28E, K=FY29E, L=FY30E, M=FY31E
PERIOD_HEADERS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
BS_HEADERS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]


def add_banner(ws, title: str, subtitle: str, max_col: int = 13):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def add_section(ws, row: int, text: str, max_col: int = 13):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SECTION
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def add_col_headers(ws, row: int, headers: list[str], first_label: str = "Line Item ($M)"):
    c0 = ws.cell(row, 1, first_label)
    c0.font = F_COLHDR
    c0.fill = FILL_SUB
    c0.border = B_CELL
    c0.alignment = Alignment(horizontal="left", vertical="center")
    for idx, h in enumerate(headers, start=2):
        c = ws.cell(row, idx, h)
        c.font = F_COLHDR
        c.fill = FILL_SUB
        c.border = B_CELL
        c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[row].height = 20


def style_row(
    ws, row: int, label: str, values: list, fmt: str = FMT_M,
    font_data=F_FORM, font_label=F_FORM, fill=None, border=B_CELL,
    comments: dict[int, str] | None = None, indent: int = 0
):
    lbl = ws.cell(row, 1, label)
    lbl.font = font_label
    if fill:
        lbl.fill = fill
    if border:
        lbl.border = border
    lbl.alignment = Alignment(horizontal="left", vertical="center", indent=indent)

    for idx, val in enumerate(values, start=2):
        cell = ws.cell(row, idx, val)
        if isinstance(font_data, dict):
            cell.font = font_data.get(idx, F_FORM)
        else:
            cell.font = font_data
        if fill:
            cell.fill = fill
        elif isinstance(val, (int, float)) and not isinstance(val, bool):
            cell.fill = FILL_INP
        if border:
            cell.border = border
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right", vertical="center")
        if comments and idx in comments:
            cell.comment = Comment(comments[idx], "Equity Research Harness")
    ws.row_dimensions[row].height = 19


def set_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def define_name(wb, name: str, sheet_title: str, cell_ref: str):
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook(output_path: Path, active_case: int = 2, scenario_cache: dict | None = None):
    """
    Build the full 9-tab MNST workbook.
    scenario_cache optionally supplies verified Bear/Base/Bull implied prices & metrics
    obtained from a prior LibreOffice recalculation pass across Case=1, 2, 3.
    """
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build FIRST so row coordinates are locked for links)
    # =========================================================================
    add_banner(
        ws_sc,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]",
        max_col=10,
    )
    add_section(ws_sc, 4, "1. ACTIVE SCENARIO CONTROL (DRIVES ALL OPERATING & VALUATION TABS)", max_col=10)

    ws_sc.cell(5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORM_B
    ws_sc.cell(5, 1).fill = FILL_HI
    ws_sc.cell(5, 1).border = B_CELL
    c_case = ws_sc.cell(5, 2, active_case)
    c_case.font = F_INPUT_B
    c_case.fill = FILL_HI
    c_case.border = B_CELL
    c_case.number_format = "0"
    c_case.alignment = Alignment(horizontal="center")
    c_case.comment = Comment("Workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", "Equity Research Harness")

    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    define_name(wb, "Case", "Scenarios", "$B$5")

    ws_sc.cell(5, 3, "Active Scenario:").font = F_FORM_B
    ws_sc.cell(5, 3).alignment = Alignment(horizontal="right")
    c_lbl = ws_sc.cell(5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = F_FORM_B
    c_lbl.fill = FILL_HI
    c_lbl.border = B_CELL
    c_lbl.alignment = Alignment(horizontal="center")
    ws_sc.row_dimensions[5].height = 22

    # Scenario Operating Assumptions Matrix (Cols B..G = FY26E..FY31E)
    fcst_hdrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    add_section(ws_sc, 7, "2. OPERATING DRIVER ASSUMPTIONS BY SCENARIO [ASSUMPTION]", max_col=10)
    add_col_headers(ws_sc, 8, fcst_hdrs + ["Notes / Rationale"], "Driver / Scenario")
    ws_sc.merge_cells("H8:J8")

    # Segment growth rates — Monster Energy Drinks (Rows 9-12)
    # Historical MED growth: FY22 +11.7%, FY23 +12.4%, FY24 +4.7%, FY25 +11.7%, 9M26 +21.8%
    sc_rows = [
        # (row, label, vals, fmt, note)
        (9,  "Monster Energy Drinks Growth — Bear", [0.182, 0.072, 0.062, 0.054, 0.047, 0.042], FMT_PCT, "U.S. share loss to CELH/Alani Nu & KDP; slower EMEA/APAC"),
        (10, "Monster Energy Drinks Growth — Base", [0.197, 0.114, 0.098, 0.088, 0.078, 0.070], FMT_PCT, "9M26 +21.8% anchor; Nov-26 U.S. pricing + int'l compounding"),
        (11, "Monster Energy Drinks Growth — Bull", [0.210, 0.148, 0.130, 0.115, 0.102, 0.090], FMT_PCT, "Ultra/FLRT share gains + EMEA/APAC/LatAm hypergrowth"),
        (12, "Active Monster Energy Drinks Growth", [f"=CHOOSE(INT(Case),{get_column_letter(c)}9,{get_column_letter(c)}10,{get_column_letter(c)}11)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        (14, "Strategic Brands Growth — Bear", [0.150, 0.080, 0.070, 0.060, 0.055, 0.050], FMT_PCT, "Slower Predator/Fury emerging-market rollout"),
        (15, "Strategic Brands Growth — Base", [0.175, 0.130, 0.120, 0.110, 0.100, 0.090], FMT_PCT, "9M26 +19.0% anchor; Predator/Fury concentrate scaling"),
        (16, "Strategic Brands Growth — Bull", [0.195, 0.170, 0.155, 0.140, 0.125, 0.110], FMT_PCT, "Rapid India/Africa/LatAm affordable energy penetration"),
        (17, "Active Strategic Brands Growth", [f"=CHOOSE(INT(Case),{get_column_letter(c)}14,{get_column_letter(c)}15,{get_column_letter(c)}16)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        (19, "Alcohol Brands Growth — Bear", [-0.160, -0.100, -0.080, -0.050, -0.030, -0.020], FMT_PCT, "Continued craft beer & FMB contraction"),
        (20, "Alcohol Brands Growth — Base", [-0.130, -0.050, -0.020, 0.000, 0.010, 0.020], FMT_PCT, "9M26 -11.6%; gradual stabilization near ~$110M"),
        (21, "Alcohol Brands Growth — Bull", [-0.100, 0.020, 0.040, 0.040, 0.040, 0.040], FMT_PCT, "Nasty Beast & core craft stabilization"),
        (22, "Active Alcohol Brands Growth", [f"=CHOOSE(INT(Case),{get_column_letter(c)}19,{get_column_letter(c)}20,{get_column_letter(c)}21)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        (24, "Other (AFF 3P) Growth — Bear", [-0.200, -0.020, 0.000, 0.000, 0.000, 0.000], FMT_PCT, "Immaterial third-party flavor sales (~0.2% of total)"),
        (25, "Other (AFF 3P) Growth — Base", [-0.180, 0.020, 0.020, 0.020, 0.020, 0.020], FMT_PCT, "Modest inflation-linked growth off FY26E base"),
        (26, "Other (AFF 3P) Growth — Bull", [-0.150, 0.040, 0.040, 0.040, 0.040, 0.040], FMT_PCT, "Modest expansion"),
        (27, "Active Other Growth", [f"=CHOOSE(INT(Case),{get_column_letter(c)}24,{get_column_letter(c)}25,{get_column_letter(c)}26)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        # Gross Margin % (Rows 29-32) — FY25A 55.8%, 9M26A 55.2%, Q3'26A 54.7%
        (29, "Gross Margin % — Bear", [0.546, 0.538, 0.535, 0.533, 0.532, 0.530], FMT_PCT, "Aluminum tariffs + int'l mix + promo pressure"),
        (30, "Gross Margin % — Base", [0.551, 0.554, 0.557, 0.559, 0.560, 0.560], FMT_PCT, "Nov-26 U.S. pricing & concentrate mix offset int'l mix"),
        (31, "Gross Margin % — Bull", [0.555, 0.564, 0.570, 0.574, 0.576, 0.578], FMT_PCT, "Aluminum normalization + strong pricing + concentrate mix"),
        (32, "Active Gross Margin %", [f"=CHOOSE(INT(Case),{get_column_letter(c)}29,{get_column_letter(c)}30,{get_column_letter(c)}31)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        # Operating Expenses % of Revenue (Rows 34-37) — FY25A 26.7%, 9M26A 25.8%
        (34, "Operating Expenses % of Rev — Bear", [0.264, 0.268, 0.270, 0.270, 0.270, 0.270], FMT_PCT, "Higher promo/sponsorship defense & freight costs"),
        (35, "Operating Expenses % of Rev — Base", [0.258, 0.254, 0.250, 0.247, 0.245, 0.244], FMT_PCT, "Gradual SG&A leverage as revenue scales past $10B-$15B"),
        (36, "Operating Expenses % of Rev — Bull", [0.254, 0.246, 0.240, 0.236, 0.233, 0.230], FMT_PCT, "Strong operating leverage across global Coke system"),
        (37, "Active Operating Expenses % of Rev", [f"=CHOOSE(INT(Case),{get_column_letter(c)}34,{get_column_letter(c)}35,{get_column_letter(c)}36)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),

        # CapEx % of Revenue (Rows 39-42) — FY25A 1.6%, 9M26A 1.4%
        (39, "CapEx % of Rev — Bear", [0.017, 0.018, 0.018, 0.018, 0.018, 0.018], FMT_PCT, "Modestly higher supply chain / co-packer investment"),
        (40, "CapEx % of Rev — Base", [0.015, 0.016, 0.016, 0.016, 0.015, 0.015], FMT_PCT, "Asset-light model (~1.5%-1.6% of sales)"),
        (41, "CapEx % of Rev — Bull", [0.014, 0.015, 0.015, 0.014, 0.014, 0.014], FMT_PCT, "High capital efficiency as concentrate mix expands"),
        (42, "Active CapEx % of Rev", [f"=CHOOSE(INT(Case),{get_column_letter(c)}39,{get_column_letter(c)}40,{get_column_letter(c)}41)" for c in range(2, 8)], FMT_PCT, "Live formula linked to Case"),
    ]

    for r, lbl, vals, fmt, note in sc_rows:
        is_act = lbl.startswith("Active ")
        style_row(
            ws_sc, r, lbl, vals, fmt=fmt,
            font_data=F_FORM_B if is_act else F_INPUT,
            font_label=F_FORM_B if is_act else F_FORM,
            fill=FILL_HI if is_act else None,
            border=B_SUBTOT if is_act else B_CELL,
            comments={2: f"[ASSUMPTION] {note}"} if not is_act else None,
        )
        ws_sc.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
        nc = ws_sc.cell(r, 8, note)
        nc.font = F_NOTE
        nc.alignment = Alignment(horizontal="left", vertical="center")

    # Section 3: Valuation & Scenario Output Comparison Summary (Rows 44-53)
    add_section(ws_sc, 44, "3. SCENARIO VALUATION PARAMETERS & SUMMARY OUTPUTS (LIVE ACTIVE + MULTI-CASE COMPARISON)", max_col=10)
    add_col_headers(ws_sc, 45, ["Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Notes / Source"], "Valuation Parameter / Metric")
    ws_sc.merge_cells("F45:J45")

    # Terminal parameters driven here and referenced by DCF!
    val_params = [
        (46, "Terminal Growth Rate (g)", [0.025, 0.030, 0.035, "=CHOOSE(INT(Case),B46,C46,D46)"], FMT_PCT2, "[ASSUMPTION] Strictly < WACC and <= 3.5% / Rf (4.94%)"),
        (47, "Terminal Exit EV/EBITDA Multiple", [16.0, 19.5, 22.5, "=CHOOSE(INT(Case),B47,C47,D47)"], FMT_MULT, "[ASSUMPTION] Anchored vs beverage peers (median 16.3x, KO 27.4x)"),
        (48, "Scenario Probability Weight", [0.25, 0.55, 0.20, "=SUM(B48:D48)"], FMT_PCT, "[ASSUMPTION] Balanced risk weighting"),
    ]
    for r, lbl, vals, fmt, note in val_params:
        fdict = {2: F_INPUT, 3: F_INPUT, 4: F_INPUT, 5: F_FORM_B}
        style_row(ws_sc, r, lbl, vals, fmt=fmt, font_data=fdict, font_label=F_FORM_B)
        ws_sc.cell(r, 5).fill = FILL_HI
        ws_sc.merge_cells(start_row=r, start_column=6, end_row=r, end_column=10)
        ws_sc.cell(r, 6, note).font = F_NOTE

    # Active-case live financial output snapshot + pre-verified 3-case comparison (populated in 2nd pass)
    sc_out_hdr_row = 50
    add_col_headers(ws_sc, sc_out_hdr_row, ["Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case (Live)", "Description"], "Key Output Metric")
    ws_sc.merge_cells("F50:J50")

    sc_cache = scenario_cache or {
        "rev_31": [12697.53, 15148.31, 17363.83],
        "ebitda_31": [3466.43, 4983.79, 6268.34],
        "eps_31": [1.49, 2.14, 2.68],
        "fcf_31": [2816.37, 4028.34, 5029.78],
        "dcf_perp": [21.55, 32.04, 42.73],
        "dcf_exit": [25.63, 41.25, 57.24],
        "blended_pt": [28.67, 37.63, 45.99],
    }

    out_rows = [
        (51, "FY2031E Revenue ($M)", sc_cache["rev_31"] + ["='Income Statement'!M6"], FMT_M, "Terminal explicit year net sales"),
        (52, "FY2031E GAAP EBITDA ($M)", sc_cache["ebitda_31"] + ["='Income Statement'!M16"], FMT_M, "GAAP EBIT + D&A (SBC kept as real expense)"),
        (53, "FY2031E Diluted EPS ($)", sc_cache["eps_31"] + ["='Income Statement'!M29"], FMT_PX, "Split-adjusted GAAP diluted EPS"),
        (54, "FY2031E Levered FCF ($M)", sc_cache["fcf_31"] + ["='Cash Flow Statement'!M27"], FMT_M, "CFO less CapEx"),
        (55, "DCF Implied Price — Perpetuity ($)", sc_cache["dcf_perp"] + ["=DCF!C47"], FMT_PX, "Mid-year UFCF & Perpetuity TV"),
        (56, "DCF Implied Price — Exit Multiple ($)", sc_cache["dcf_exit"] + ["=DCF!C57"], FMT_PX, "End-of-year Exit EV/EBITDA TV"),
        (57, "Blended 12M Target Price ($)", sc_cache["blended_pt"] + ["='Valuation Summary'!F12"], FMT_PX, "50% DCF / 50% Trading Comps"),
    ]
    for r, lbl, vals, fmt, note in out_rows:
        fdict = {2: F_INPUT, 3: F_INPUT, 4: F_INPUT, 5: F_LINK_B}
        style_row(ws_sc, r, lbl, vals, fmt=fmt, font_data=fdict, font_label=F_FORM_B if r == 57 else F_FORM,
                  fill=FILL_HI if r == 57 else None, border=B_TOTAL if r == 57 else B_CELL)
        ws_sc.cell(r, 5).fill = FILL_HI
        ws_sc.merge_cells(start_row=r, start_column=6, end_row=r, end_column=10)
        ws_sc.cell(r, 6, note).font = F_NOTE

    set_widths(ws_sc, {1: 38, 2: 14, 3: 14, 4: 14, 5: 16, 6: 14, 7: 14, 8: 22, 9: 18, 10: 18})

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except case volumes in millions & ASP/case in $) | Sources: FY2023 & FY2025 10-K, Q3 2026 10-Q",
        max_col=13,
    )
    add_section(ws_rev, 4, "A. NET SALES BY REPORTABLE SEGMENT (ASC 280)", max_col=13)
    add_col_headers(ws_rev, 5, PERIOD_HEADERS, "Segment ($M)")

    # Historicals FY21A-FY25A + LTM Q3'26A (exact from SEC filings in $M)
    med_hist = [5220.673, 5833.211, 6555.089, 6864.597, 7665.871, 8904.326]
    sb_hist  = [294.762,  353.490,  376.589,  432.233,  468.716,  536.797]
    alc_hist = [0.0,      101.405,  184.855,  172.313,  134.720,  122.409]
    oth_hist = [25.917,   22.944,   23.494,   23.566,   25.036,   21.338]

    # Projection formulas for Cols H..M (8..13) link FY26E (Col H) to FY25A (Col F) * (1 + Scenarios!B..), then Col I..M roll sequentially!
    def seg_proj(row_num: int, sc_row: int):
        res = []
        # Col H (FY26E) grows from Col F (FY25A) using Scenarios!Col B (col 2)
        res.append(f"=F{row_num}*(1+Scenarios!B{sc_row})")
        # Cols I..M (FY27E..FY31E) grow from H..L using Scenarios!C..G (cols 3..7)
        for i, col_idx in enumerate(range(9, 14), start=3):
            prev_col = get_column_letter(col_idx - 1)
            sc_col = get_column_letter(i)
            res.append(f"={prev_col}{row_num}*(1+Scenarios!{sc_col}{sc_row})")
        return res

    f_hist_proj = {c: F_INPUT for c in range(2, 8)}
    f_hist_proj.update({c: F_LINK for c in range(8, 14)})

    style_row(ws_rev, 6, "Monster Energy® Drinks", med_hist + seg_proj(6, 12), FMT_M, f_hist_proj, F_FORM,
              comments={2: "FY2023 10-K Note 17", 6: "FY2025 10-K Note 17", 7: "LTM = FY25A - 9M25A + 9M26A (Q3 2026 10-Q)", 8: "[ASSUMPTION] Driven by Scenarios!Active MED Growth"})
    style_row(ws_rev, 7, "Strategic Brands (TCCC Brands + Predator/Fury)", sb_hist + seg_proj(7, 17), FMT_M, f_hist_proj, F_FORM,
              comments={6: "FY2025 10-K Note 17 (68.7% GM concentrate model)", 8: "[ASSUMPTION] Driven by Scenarios!Active Strategic Brands Growth"})
    style_row(ws_rev, 8, "Alcohol Brands (Monster Brewing / CANarchy)", alc_hist + seg_proj(8, 22), FMT_M, f_hist_proj, F_FORM,
              comments={3: "CANarchy acquired Feb 2022", 6: "FY2025 10-K Note 17"})
    style_row(ws_rev, 9, "Other (AFF Third-Party Flavor Sales)", oth_hist + seg_proj(9, 27), FMT_M, f_hist_proj, F_FORM,
              comments={6: "FY2025 10-K Note 17"})
    style_row(ws_rev, 10, "Total Consolidated Net Sales", [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}9)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)

    # YoY Growth % (Col B N/A; Col G LTM vs FY25A; Col H FY26E vs FY25A; Cols I..M vs prior year)
    def yoy_row(src_row: int):
        vals = ["—"]
        for c in range(3, 14):
            col_l = get_column_letter(c)
            prev_l = "F" if c == 8 else get_column_letter(c - 1)
            vals.append(f'=IFERROR({col_l}{src_row}/{prev_l}{src_row}-1, 0)')
        return vals

    style_row(ws_rev, 11, "  Total Net Sales YoY Growth %", yoy_row(10), FMT_PCT, F_ITAL, F_ITAL)
    style_row(ws_rev, 12, "  Monster Energy® Drinks YoY Growth %", yoy_row(6), FMT_PCT, F_ITAL, F_ITAL)
    style_row(ws_rev, 13, "  Strategic Brands YoY Growth %", yoy_row(7), FMT_PCT, F_ITAL, F_ITAL)
    style_row(ws_rev, 14, "  Alcohol Brands YoY Growth %", yoy_row(8), FMT_PCT, F_ITAL, F_ITAL)

    # Segment Mix %
    style_row(ws_rev, 15, "  Monster Energy® Drinks (% of Total)", [f"={get_column_letter(c)}6/{get_column_letter(c)}10" for c in range(2, 14)], FMT_PCT, F_NOTE, F_NOTE)
    style_row(ws_rev, 16, "  Strategic Brands (% of Total)", [f"={get_column_letter(c)}7/{get_column_letter(c)}10" for c in range(2, 14)], FMT_PCT, F_NOTE, F_NOTE)
    style_row(ws_rev, 17, "  Alcohol Brands (% of Total)", [f"={get_column_letter(c)}8/{get_column_letter(c)}10" for c in range(2, 14)], FMT_PCT, F_NOTE, F_NOTE)

    # B. NET SALES BY GEOGRAPHY (Rows 19-32)
    add_section(ws_rev, 19, "B. NET SALES BY GEOGRAPHIC REGION (10-K / 10-Q DISAGGREGATION)", max_col=13)
    add_col_headers(ws_rev, 20, PERIOD_HEADERS, "Region ($M)")

    usca_hist  = [3640.011, 4115.544, 4610.069, 4721.853, 5072.691, 5529.422]
    emea_hist  = [1103.428, 1228.742, 1390.659, 1563.366, 1899.568, 2371.161]
    apac_hist  = [472.834,  456.186,  514.449,  541.036,  624.113,  759.740]
    latam_hist = [325.079,  510.578,  624.850,  666.454,  697.971,  924.547]

    # Regional Mix Target % for FY26E-FY31E (International shifts smoothly from 38.8% FY25A / 42.3% LTM / 46% 9M26 to ~51.5% by FY31E;
    # U.S. & Canada is plugged as Total - EMEA - APAC - LatAm so Segment Total === Geo Total in ALL Cases!)
    # Wait: let's express EMEA, APAC, LatAm as explicit % shares of Total Revenue (expanding structurally), and U.S. & Canada = Total - Int'l!
    emea_mix_fcst  = [0.256, 0.270, 0.283, 0.295, 0.306, 0.316]  # 9M26A already 25.5%
    apac_mix_fcst  = [0.082, 0.087, 0.092, 0.097, 0.101, 0.105]  # 9M26A already 8.2%
    latam_mix_fcst = [0.096, 0.100, 0.104, 0.108, 0.111, 0.114]  # 9M26A already 9.5%

    style_row(ws_rev, 21, "  EMEA Target Revenue Share % [ASSUMPTION]", ["—"]*6 + emea_mix_fcst, FMT_PCT,
              {c: F_INPUT for c in range(8, 14)}, F_NOTE, comments={8: "[ASSUMPTION] Anchored to 9M26 actual 25.5% EMEA share"})
    style_row(ws_rev, 22, "  Asia Pacific & Oceania Target Share % [ASSUMPTION]", ["—"]*6 + apac_mix_fcst, FMT_PCT,
              {c: F_INPUT for c in range(8, 14)}, F_NOTE, comments={8: "[ASSUMPTION] Anchored to 9M26 actual 8.2% APAC share"})
    style_row(ws_rev, 23, "  Latin America & Caribbean Target Share % [ASSUMPTION]", ["—"]*6 + latam_mix_fcst, FMT_PCT,
              {c: F_INPUT for c in range(8, 14)}, F_NOTE, comments={8: "[ASSUMPTION] Anchored to 9M26 actual 9.5% LatAm share"})

    emea_fcst  = [f"={get_column_letter(c)}10*{get_column_letter(c)}21" for c in range(8, 14)]
    apac_fcst  = [f"={get_column_letter(c)}10*{get_column_letter(c)}22" for c in range(8, 14)]
    latam_fcst = [f"={get_column_letter(c)}10*{get_column_letter(c)}23" for c in range(8, 14)]
    usca_fcst  = [f"={get_column_letter(c)}10-SUM({get_column_letter(c)}25:{get_column_letter(c)}27)" for c in range(8, 14)]

    f_geo = {c: F_INPUT for c in range(2, 8)}
    f_geo.update({c: F_FORM for c in range(8, 14)})

    style_row(ws_rev, 24, "U.S. and Canada", usca_hist + usca_fcst, FMT_M, f_geo, F_FORM,
              comments={6: "FY2025 10-K Note 17 (U.S. & Canada)", 7: "Q3 2026 10-Q LTM"})
    style_row(ws_rev, 25, "EMEA (Europe, Middle East & Africa)", emea_hist + emea_fcst, FMT_M, f_geo, F_FORM)
    style_row(ws_rev, 26, "Asia Pacific (incl. Oceania)", apac_hist + apac_fcst, FMT_M, f_geo, F_FORM)
    style_row(ws_rev, 27, "Latin America & Caribbean", latam_hist + latam_fcst, FMT_M, f_geo, F_FORM)
    style_row(ws_rev, 28, "Total Net Sales by Geography", [f"=SUM({get_column_letter(c)}24:{get_column_letter(c)}27)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    style_row(ws_rev, 29, "  Segment vs. Geography Reconciliation Check (= 0)", [f"=ROUND({get_column_letter(c)}10-{get_column_letter(c)}28, 4)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB)
    style_row(ws_rev, 30, "  International (ex-U.S./Canada) Net Sales ($M)", [f"=SUM({get_column_letter(c)}25:{get_column_letter(c)}27)" for c in range(2, 14)],
              FMT_M, F_FORM, F_FORM)
    style_row(ws_rev, 31, "  International (ex-U.S./Canada) % of Total", [f"={get_column_letter(c)}30/{get_column_letter(c)}28" for c in range(2, 14)],
              FMT_PCT, F_FORM_B, F_FORM_B)
    style_row(ws_rev, 32, "  U.S. & Canada YoY Growth %", yoy_row(24), FMT_PCT, F_ITAL, F_ITAL)
    style_row(ws_rev, 33, "  International (ex-U.S./Canada) YoY Growth %", yoy_row(30), FMT_PCT, F_ITAL, F_ITAL)

    # C. OPERATING KPIs: ENERGY DRINK CASE VOLUME & NET SALES PER CASE (Rows 35-42)
    add_section(ws_rev, 35, "C. ENERGY DRINK OPERATING KPIs (192-OZ CASE EQUIVALENTS — MILLIONS)", max_col=13)
    add_col_headers(ws_rev, 36, PERIOD_HEADERS, "Operating KPI")

    # Historical energy drink case volume (FY23-FY25 from FY25 10-K; LTM = 958.955 - 720.823 + 884.306 = 1,122.438M; FY21-22 estimated from ASP)
    # Wait: let's ONLY put disclosed actuals for FY23-FY25 & LTM and mark FY21-FY22 as "—" so ZERO fabricated historicals!
    med_cases_hist = ["—", "—", 632.950, 671.015, 755.743, 869.749]  # LTM: 755.743 - 562.395 + 676.401 = 869.749
    sb_cases_hist  = ["—", "—", 136.291, 175.648, 203.212, 252.689]  # LTM: 203.212 - 158.428 + 207.905 = 252.689
    asp_fcst = [8.32, 8.42, 8.48, 8.53, 8.58, 8.62]  # [ASSUMPTION] Nov-26 U.S. pricing partially offset by int'l/concentrate mix

    style_row(ws_rev, 37, "Energy Drink Adjusted Net Sales (MED + Strategic, $M)",
              [f"={get_column_letter(c)}6+{get_column_letter(c)}7" for c in range(2, 14)], FMT_M, F_FORM, F_FORM)
    tot_cases_vals = ["—", "—"] + [f"={get_column_letter(c)}39+{get_column_letter(c)}40" for c in range(4, 8)] + [f"={get_column_letter(c)}37/{get_column_letter(c)}41" for c in range(8, 14)]
    style_row(ws_rev, 38, "Total Energy Drink Case Volume (M 192-oz Cases)", tot_cases_vals, FMT_DEC1, F_FORM_B, F_FORM_B, fill=FILL_HI)
    style_row(ws_rev, 39, "  Monster Energy® Drinks Case Volume (M)", med_cases_hist + ["—"]*6, FMT_DEC1, {c: F_INPUT for c in range(4, 8)}, F_FORM,
              comments={4: "FY2025 10-K Item 7", 7: "Q3 2026 10-Q LTM"})
    style_row(ws_rev, 40, "  Strategic Brands Case Volume (M)", sb_cases_hist + ["—"]*6, FMT_DEC1, {c: F_INPUT for c in range(4, 8)}, F_FORM)
    asp_vals = ["—", "—"] + [f"={get_column_letter(c)}37/{get_column_letter(c)}38" for c in range(4, 8)] + asp_fcst
    style_row(ws_rev, 41, "Average Net Sales per Energy Drink Case ($)", asp_vals, FMT_PX,
              {4: F_FORM, 5: F_FORM, 6: F_FORM, 7: F_FORM, 8: F_INPUT, 9: F_INPUT, 10: F_INPUT, 11: F_INPUT, 12: F_INPUT, 13: F_INPUT}, F_FORM_B,
              comments={8: "[ASSUMPTION] Reflects Nov 1, 2026 U.S. price increase offset by faster int'l & concentrate mix"})

    set_widths(ws_rev, {1: 44, **{c: 13.5 for c in range(2, 14)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    add_banner(
        ws_is,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except split-adjusted per-share data, post-Aug 11, 2026 2-for-1 split) | GAAP Basis",
        max_col=13,
    )
    add_section(ws_is, 4, "CONSOLIDATED STATEMENTS OF INCOME (FY2021A – FY2031E)", max_col=13)
    add_col_headers(ws_is, 5, PERIOD_HEADERS, "Income Statement ($M)")

    # Row 6: Net Sales (green link to Revenue Model!Row 10)
    style_row(ws_is, 6, "Net Sales", [f"='Revenue Model'!{get_column_letter(c)}10" for c in range(2, 14)],
              FMT_M, F_LINK_B, F_FORM_B, fill=FILL_HI, border=B_SUBTOT)
    style_row(ws_is, 7, "  YoY Revenue Growth %", yoy_row(6), FMT_PCT, F_ITAL, F_ITAL)

    # Row 8: Cost of Sales (Hist actuals; Forecast = Rev * (1 - Scenarios!Active GM))
    cogs_hist = [2432.839, 3136.483, 3345.821, 3443.831, 3662.148, 4287.819]
    cogs_fcst = [f"={get_column_letter(c)}6*(1-Scenarios!{get_column_letter(c-6)}32)" for c in range(8, 14)]
    f_hp_link = {c: F_INPUT for c in range(2, 8)}
    f_hp_link.update({c: F_LINK for c in range(8, 14)})
    style_row(ws_is, 8, "Cost of Sales", cogs_hist + cogs_fcst, FMT_M, f_hp_link, F_FORM,
              comments={6: "FY2025 10-K", 7: "Q3 2026 10-Q LTM", 8: "[ASSUMPTION] Driven by Scenarios!Active Gross Margin %"})

    # Row 9: Gross Profit & Row 10: Gross Margin %
    style_row(ws_is, 9, "Gross Profit", [f"={get_column_letter(c)}6-{get_column_letter(c)}8" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)
    style_row(ws_is, 10, "  Gross Profit Margin %", [f"={get_column_letter(c)}9/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_ITAL, F_ITAL)

    # Row 11: Operating Expenses (Hist actuals; Forecast = Rev * Scenarios!Active OpEx %)
    opex_hist = [1311.046, 1589.846, 1840.851, 2118.584, 2212.841, 2565.299]
    opex_fcst = [f"={get_column_letter(c)}6*Scenarios!{get_column_letter(c-6)}37" for c in range(8, 14)]
    style_row(ws_is, 11, "Operating Expenses (Distribution, Selling, G&A & Impairments)", opex_hist + opex_fcst, FMT_M, f_hp_link, F_FORM,
              comments={5: "FY2024 includes $127.1M Alcohol Brands goodwill/intangible impairment", 6: "FY2025 includes $38.4M Alcohol intangibles impairment", 8: "[ASSUMPTION] Driven by Scenarios!Active OpEx %"})
    style_row(ws_is, 12, "  Operating Expenses % of Net Sales", [f"={get_column_letter(c)}11/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_ITAL, F_ITAL)

    # Row 13: Operating Income (EBIT) & Row 14: EBIT Margin %
    style_row(ws_is, 13, "Operating Income (GAAP EBIT)", [f"={get_column_letter(c)}9-{get_column_letter(c)}11" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_SUBTOT)
    style_row(ws_is, 14, "  GAAP Operating (EBIT) Margin %", [f"={get_column_letter(c)}13/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_FORM_B, F_ITAL)

    # Memo D&A (Row 15) & GAAP EBITDA (Row 16) & SBC Memo (Row 18) — Note D&A and SBC are embedded inside COGS/OpEx
    da_hist = [50.155, 61.241, 68.898, 80.434, 114.441, 122.305]
    da_fcst = [f"={get_column_letter(c)}6*0.013" for c in range(8, 14)]  # 1.3% of rev (FY25 1.38%, 9M26 1.21%)
    style_row(ws_is, 15, "  Memo: Depreciation & Amortization (embedded in COGS/OpEx)", da_hist + da_fcst, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_NOTE,
              comments={6: "FY2025 10-K CF Statement", 8: "[ASSUMPTION] 1.3% of Net Sales matching FY25-9M26 run rate"})
    style_row(ws_is, 16, "  Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", [f"={get_column_letter(c)}13+{get_column_letter(c)}15" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB)
    style_row(ws_is, 17, "  Memo: GAAP EBITDA Margin %", [f"={get_column_letter(c)}16/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_ITAL, F_ITAL)

    sbc_hist = [70.483, 64.109, 68.836, 90.985, 125.687, 133.307]
    sbc_fcst = [f"={get_column_letter(c)}6*0.013" for c in range(8, 14)]
    style_row(ws_is, 18, "  Memo: Stock-Based Compensation (embedded in OpEx)", sbc_hist + sbc_fcst, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_NOTE,
              comments={6: "FY2025 10-K CF Statement; treated as real economic expense in GAAP EBIT & UFCF", 8: "[ASSUMPTION] 1.3% of Net Sales"})

    # Row 19: Interest & Other Income, Net (Forecast linked to BEGINNING Cash + ST/LT Investments * 3.8% blended yield to avoid circularity!)
    # For FY26E (Col H), beginning balance is FY25A (Col F); for FY27E..FY31E (Cols I..M), beginning is prior year (Cols H..L)
    oth_inc_hist = [3.952, -12.757, 115.127, 59.165, 63.175, 108.429]
    oth_inc_fcst = ["=('Balance Sheet'!F6+'Balance Sheet'!F7+'Balance Sheet'!F13)*0.036"] + [
        f"=('Balance Sheet'!{get_column_letter(c-1)}6+'Balance Sheet'!{get_column_letter(c-1)}7+'Balance Sheet'!{get_column_letter(c-1)}13)*0.036"
        for c in range(9, 14)
    ]
    style_row(ws_is, 19, "Interest and Other Income (Expense), Net", oth_inc_hist + oth_inc_fcst, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={7: "9M26 actual $82.8M on rising Treasury/bond portfolio; $0 bank debt", 8: "[ASSUMPTION] 3.6% blended yield on beginning cash & marketable securities (non-circular)"})

    # Row 20: Pre-Tax Income (EBT)
    style_row(ws_is, 20, "Income Before Provision for Income Taxes (EBT)", [f"={get_column_letter(c)}13+{get_column_letter(c)}19" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    # Row 21: Provision for Income Taxes & Row 22: Effective Tax Rate
    tax_hist = [423.944, 380.340, 437.494, 480.411, 577.097, 668.539]
    tax_rate_fcst = [0.240] * 6
    style_row(ws_is, 22, "  Effective Tax Rate %",
              [f"={get_column_letter(c)}21/{get_column_letter(c)}20" for c in range(2, 8)] + tax_rate_fcst,
              FMT_PCT, {**{c: F_ITAL for c in range(2, 8)}, **{c: F_INPUT for c in range(8, 14)}}, F_ITAL,
              comments={8: "[ASSUMPTION] 24.0% matching FY24A (24.1%) & 9M26A (24.2%)"})
    tax_fcst = [f"={get_column_letter(c)}20*{get_column_letter(c)}22" for c in range(8, 14)]
    style_row(ws_is, 21, "Provision for Income Taxes", tax_hist + tax_fcst, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)

    # Row 23: GAAP Net Income & Row 24: Net Margin %
    style_row(ws_is, 23, "GAAP Net Income", [f"={get_column_letter(c)}20-{get_column_letter(c)}21" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    style_row(ws_is, 24, "  GAAP Net Profit Margin %", [f"={get_column_letter(c)}23/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_ITAL, F_ITAL)

    # Rows 26-29: Split-Adjusted Shares (ALL post-Aug 11, 2026 2-for-1 split basis!) & EPS
    # FY21-FY25 10-K shares multiplied by 2.0 for 2026 2-for-1 split consistency:
    # Basic: 2115.06, 2107.12, 2089.77, 2009.13, 1951.77, LTM/9M26: 1957.54
    # Diluted: 2142.56, 2132.88, 2115.96, 2026.21, 1968.90, LTM/9M26: 1978.20
    sh_basic_hist = [2115.060, 2107.120, 2089.774, 2009.132, 1951.774, 1957.535]
    sh_dil_hist   = [2142.560, 2132.880, 2115.962, 2026.214, 1968.902, 1978.204]

    # Forecast shares: shrink via ongoing buybacks (~$400M FY26E, ~$1,200M/yr FY27E-31E) net of ~5M/yr employee option/RSU grants
    # Buyback shares retired = Buyback $ / assumed escalating repurchase price ($43, $45, $48, $51, $54, $58)
    sh_basic_fcst = [
        "=F26-('Cash Flow Statement'!H21/43.0)+5.5",
        "=H26-('Cash Flow Statement'!I21/45.0)+5.0",
        "=I26-('Cash Flow Statement'!J21/48.0)+5.0",
        "=J26-('Cash Flow Statement'!K21/51.0)+5.0",
        "=K26-('Cash Flow Statement'!L21/54.0)+5.0",
        "=L26-('Cash Flow Statement'!M21/58.0)+5.0",
    ]
    sh_dil_fcst = [f"={get_column_letter(c)}26+20.5" for c in range(8, 14)]  # ~20.5M net dilutive options/RSUs (matching Q3'26A 20.7M spread)

    style_row(ws_is, 26, "Weighted-Average Basic Shares (M, split-adjusted)", sh_basic_hist + sh_basic_fcst, FMT_DEC1,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={2: "FY21-FY25 10-K shares x2 for Aug 11, 2026 2-for-1 split", 7: "Q3 2026 10-Q 9M26 weighted avg (post-split)", 8: "[ASSUMPTION] Net of buybacks & option exercises"})
    style_row(ws_is, 27, "Weighted-Average Diluted Shares (M, split-adjusted)", sh_dil_hist + sh_dil_fcst, FMT_DEC1,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_is, 28, "GAAP Basic EPS ($, split-adjusted)", [f"={get_column_letter(c)}23/{get_column_letter(c)}26" for c in range(2, 14)],
              FMT_PX, F_FORM, F_FORM)
    style_row(ws_is, 29, "GAAP Diluted EPS ($, split-adjusted)", [f"={get_column_letter(c)}23/{get_column_letter(c)}27" for c in range(2, 14)],
              FMT_PX, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    style_row(ws_is, 30, "  Diluted EPS YoY Growth %", yoy_row(29), FMT_PCT, F_ITAL, F_ITAL)

    set_widths(ws_is, {1: 48, **{c: 13.5 for c in range(2, 14)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Define coordinates cleanly alongside CF Statement)
    # =========================================================================
    add_banner(
        ws_bs,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Q3'26A = Sep 30, 2026 Actuals (Used in DCF Equity Bridge); FY26E Rolls Forward from FY25A",
        max_col=13,
    )
    add_section(ws_bs, 4, "ASSETS ($M)", max_col=13)
    add_col_headers(ws_bs, 5, BS_HEADERS, "Balance Sheet ($M)")

    # Historical Assets FY21A..FY25A + Q3'26A (exact from SEC filings)
    bs_cash_h   = [1326.462, 1307.141, 2297.675, 1533.287, 2088.117, 2148.401]
    bs_stinv_h  = [1749.730, 1362.314,  955.605,    0.000,  677.084, 1555.851]
    bs_ar_h     = [ 896.655, 1016.203, 1193.964, 1221.646, 1618.072, 1957.774]
    bs_inv_h    = [ 593.362,  935.631,  971.406,  737.107,  799.623,  920.090]
    bs_prep_h   = [ 115.905,  143.608,  170.346,  149.464,  178.188,  248.158]  # Prepaid exp + Prepaid income taxes
    # Check Total Current Assets hist:
    # 21: 4682.114 | 22: 4764.897 | 23: 5588.996 | 24: 3641.504 | 25: 5361.084 | Q3'26: 6830.274 -> EXACT!

    bs_ltinv_h  = [  99.420,   61.443,   76.431,    0.000,  487.329,  927.011]
    bs_ppe_h    = [ 313.750,  516.897,  890.796, 1047.024, 1081.544, 1059.051]
    bs_gw_h     = [1331.643, 1417.941, 1417.941, 1331.643, 1331.643, 1331.643]
    bs_intang_h = [1072.390, 1220.410, 1427.139, 1414.252, 1379.268, 1381.006]
    bs_otha_h   = [ 305.467,  311.517,  285.219,  284.666,  348.077,  393.282]  # Deferred tax assets + Other noncurrent assets
    # Check Total Assets hist:
    # 21: 7804.784 | 22: 8293.105 | 23: 9686.522 | 24: 7719.089 | 25: 9988.945 | Q3'26: 11922.267 -> EXACT!

    # Forecast Balance Sheet Roll-Forwards (Cols H..M = FY26E..FY31E; Col H rolls from Col F [FY25A]!)
    def prev_col_bs(c: int) -> str:
        return "F" if c == 8 else get_column_letter(c - 1)

    # Row 6: Cash & Cash Equivalents (= Cash Flow Statement Ending Cash!)
    bs_cash_f = [f"='Cash Flow Statement'!{get_column_letter(c)}25" for c in range(8, 14)]
    # Row 7: Short-Term Investments (rolls from FY25A + Net AFS Purchases in CF!Row 17 — hold ST inv at $1,555.9M in FY26E+ by netting $878.8M AFS purchase in FY26E, then $0 net purchases FY27E-31E)
    bs_stinv_f = [f"={prev_col_bs(c)}7-'Cash Flow Statement'!{get_column_letter(c)}17" for c in range(8, 14)]
    # Row 8: Accounts Receivable (DSO driver ~66 days; FY25A = 71.2d, FY24A = 59.5d)
    bs_ar_f    = [f"='Income Statement'!{get_column_letter(c)}6*(66/365)" for c in range(8, 14)]
    # Row 9: Inventories (DIO driver ~78 days; FY25A = 79.7d, FY24A = 78.1d)
    bs_inv_f   = [f"='Income Statement'!{get_column_letter(c)}8*(78/365)" for c in range(8, 14)]
    # Row 10: Prepaids & Other Current Assets (2.2% of Net Sales)
    bs_prep_f  = [f"='Income Statement'!{get_column_letter(c)}6*0.022" for c in range(8, 14)]

    style_row(ws_bs, 6, "Cash and Cash Equivalents", bs_cash_h + bs_cash_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={6: "FY2025 10-K BS", 7: "Q3 2026 10-Q BS (Sep 30, 2026)", 8: "Links to Cash Flow Statement Ending Cash"})
    style_row(ws_bs, 7, "Short-Term Investments (Marketable Debt Securities)", bs_stinv_h + bs_stinv_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={7: "U.S. Treasuries, corp bonds, commercial paper (Q3 2026 10-Q Note 4)"})
    style_row(ws_bs, 8, "Accounts Receivable, Net", bs_ar_h + bs_ar_f, FMT_M, f_hp_link, F_FORM,
              comments={8: "[ASSUMPTION] 66 DSO (consistent with FY23-FY25 average)"})
    style_row(ws_bs, 9, "Inventories", bs_inv_h + bs_inv_f, FMT_M, f_hp_link, F_FORM,
              comments={8: "[ASSUMPTION] 78 DIO (consistent with FY24-FY25 actuals)"})
    style_row(ws_bs, 10, "Prepaid Expenses, Income Taxes & Other Current Assets", bs_prep_h + bs_prep_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_bs, 11, "Total Current Assets", [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}10)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    # Non-Current Assets (Rows 13-18)
    # Row 13: Long-Term Investments (Marketable Bonds >1yr maturity; $927.0M at Q3'26A, rolled via CF!Row 18 LT AFS purchases)
    bs_ltinv_f = [f"={prev_col_bs(c)}13-'Cash Flow Statement'!{get_column_letter(c)}18" for c in range(8, 14)]
    # Row 14: PP&E, Net = Prior PP&E + CapEx (-CF!Row 16) - D&A (IS!Row 15)
    bs_ppe_f   = [f"={prev_col_bs(c)}14-'Cash Flow Statement'!{get_column_letter(c)}16-'Income Statement'!{get_column_letter(c)}15" for c in range(8, 14)]
    # Row 15: Goodwill (flat)
    bs_gw_f    = [f"={prev_col_bs(c)}15" for c in range(8, 14)]
    # Row 16: Other Intangible Assets, Net (flat — mostly indefinite-lived Monster/Strategic Brands trademarks)
    bs_intang_f = [f"={prev_col_bs(c)}16" for c in range(8, 14)]
    # Row 17: Deferred Tax Assets & Other Non-Current Assets (flat)
    bs_otha_f  = [f"={prev_col_bs(c)}17" for c in range(8, 14)]

    style_row(ws_bs, 13, "Investments (Long-Term Marketable Debt Securities)", bs_ltinv_h + bs_ltinv_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={7: "Available-for-sale Treasuries & IG corporate bonds >1yr maturity (Q3 2026 10-Q Note 4)"})
    style_row(ws_bs, 14, "Property and Equipment, Net", bs_ppe_h + bs_ppe_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 15, "Goodwill", bs_gw_h + bs_gw_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 16, "Other Intangible Assets, Net", bs_intang_h + bs_intang_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 17, "Deferred Income Taxes & Other Non-Current Assets", bs_otha_h + bs_otha_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 18, "Total Assets", [f"={get_column_letter(c)}11+SUM({get_column_letter(c)}13:{get_column_letter(c)}17)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)

    # LIABILITIES & EQUITY (Rows 20-36)
    add_section(ws_bs, 20, "LIABILITIES & STOCKHOLDERS' EQUITY ($M)", max_col=13)

    # Current Liabilities Hist: AP, Accrued Promo Allowances, Accrued Liab/Comp/Tax, Deferred Rev Current
    # 2021 residual check: Total CL = 965.076; AP=404.263, DefRevCurr=42.530, Accrued+Comp+Promo+Tax = 518.283
    bs_ap_h      = [404.263, 444.265, 564.379, 466.775, 565.974, 686.617]
    bs_accr_h    = [518.283, 514.402, 555.396, 584.935, 836.483, 1055.762]  # Accrued liab + Accrued promo + Accrued comp + Tax payable
    bs_defrev_ch = [ 42.530,  43.311,  41.914,  45.809,  45.323,   47.911]
    # Check Total CL hist: 21: 965.076 | 22: 1001.978 | 23: 1161.689 | 24: 1097.519 | 25: 1447.780 | Q3'26: 1790.290 -> EXACT!

    bs_defrev_nch = [243.249, 223.800, 204.251, 179.008, 159.991, 146.693]
    bs_ltdebt_h   = [  0.000,   0.000,   0.000, 373.951,   0.000,   0.000]
    bs_othl_h     = [ 29.508,  42.286,  91.838, 110.893, 127.066, 146.369]
    # Check Total Liabilities hist:
    # 21: 1237.833 | 22: 1268.064 | 23: 1457.778 | 24: 1761.371 | 25: 1734.837 | Q3'26: 2083.352
    # Check Total Equity hist:
    # 21: 6566.951 | 22: 7025.041 | 23: 8228.744 | 24: 5957.718 | 25: 8254.108 | Q3'26: 9838.915
    # Sum L+E:
    # 21: 7804.784 | 22: 8293.105 | 23: 9686.522 | 24: 7719.089 | 25: 9988.945 | Q3'26: 11922.267 -> EXACT TO $0.001M!!

    # Forecast Liabilities
    bs_ap_f       = [f"='Income Statement'!{get_column_letter(c)}8*(56/365)" for c in range(8, 14)]  # 56 DPO (FY25 56.4d)
    bs_accr_f     = [f"='Income Statement'!{get_column_letter(c)}6*0.102" for c in range(8, 14)]     # 10.2% of Net Sales (FY25 10.1%)
    bs_defrev_cf  = [f"={prev_col_bs(c)}23" for c in range(8, 14)]
    bs_defrev_ncf = [f"=MAX(0, {prev_col_bs(c)}25-18.0)" for c in range(8, 14)]  # Bottler deferred revenue amortizes ~$18M/yr
    bs_ltdebt_f   = [f"={prev_col_bs(c)}26+'Cash Flow Statement'!{get_column_letter(c)}20" for c in range(8, 14)]  # $0 debt
    bs_othl_f     = [f"={prev_col_bs(c)}27" for c in range(8, 14)]

    style_row(ws_bs, 21, "Accounts Payable", bs_ap_h + bs_ap_f, FMT_M, f_hp_link, F_FORM,
              comments={8: "[ASSUMPTION] 56 DPO matching FY25A (56.4 days)"})
    style_row(ws_bs, 22, "Accrued Liabilities, Promo Allowances, Comp & Taxes", bs_accr_h + bs_accr_f, FMT_M, f_hp_link, F_FORM,
              comments={8: "[ASSUMPTION] 10.2% of Net Sales (FY25A 10.1%)"})
    style_row(ws_bs, 23, "Deferred Revenue (Current)", bs_defrev_ch + bs_defrev_cf, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 24, "Total Current Liabilities", [f"=SUM({get_column_letter(c)}21:{get_column_letter(c)}23)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    style_row(ws_bs, 25, "Deferred Revenue (Non-Current)", bs_defrev_nch + bs_defrev_ncf, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM,
              comments={8: "[ASSUMPTION] TCCC bottler upfront distribution fees amortizing ~$18M/yr"})
    style_row(ws_bs, 26, "Long-Term Debt (Bank / Credit Facilities)", bs_ltdebt_h + bs_ltdebt_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM,
              comments={5: "FY24 Term Loan for $3B tender offer", 6: "Repaid in full April 2025; $500M RCF undrawn"})
    style_row(ws_bs, 27, "Other Non-Current Liabilities", bs_othl_h + bs_othl_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 28, "Total Liabilities", [f"={get_column_letter(c)}24+SUM({get_column_letter(c)}25:{get_column_letter(c)}27)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    # Stockholders' Equity (Rows 30-34): Common/APIC, Retained Earnings, Treasury Stock, AOCI
    # Exact FY25A & Q3'26A breakdown + clean historicals (FY21 from 10-K/XBRL)
    bs_apic_h  = [4719.222, 4783.222, 4980.728, 5150.554, 5436.512, 5621.896]  # Common stock + APIC
    bs_re_h    = [7809.549, 9001.173, 5939.736, 7448.784, 9354.216, 11076.668]
    bs_trea_h  = [-5829.257, -6600.281, -2566.383, -6372.133, -6475.779, -6710.177]
    bs_aoci_h  = [-132.563, -159.073, -125.337, -269.487, -60.841, -149.472]
    # Verify FY21 Equity sum: 4719.222 + 7809.549 - 5829.257 - 132.563 = 6566.951 -> EXACT!
    # Verify FY22 Equity sum: 4783.222 + 9001.173 - 6600.281 - 159.073 = 7025.041 -> EXACT!
    # Verify FY23 Equity sum: 4980.728 + 5939.736 - 2566.383 - 125.337 = 8228.744 -> EXACT!
    # Verify FY24 Equity sum: 5150.554 + 7448.784 - 6372.133 - 269.487 = 5957.718 -> EXACT!
    # Verify FY25 Equity sum: 5436.512 + 9354.216 - 6475.779 - 60.841 = 8254.108 -> EXACT!
    # Verify Q3'26 Equity sum: 5621.896 + 11076.668 - 6710.177 - 149.472 = 9838.915 -> EXACT!

    # Forecast Equity Roll-Forwards (100% tied to IS & CF!)
    bs_apic_f = [f"={prev_col_bs(c)}30+'Income Statement'!{get_column_letter(c)}18+'Cash Flow Statement'!{get_column_letter(c)}22" for c in range(8, 14)]
    bs_re_f   = [f"={prev_col_bs(c)}31+'Income Statement'!{get_column_letter(c)}23" for c in range(8, 14)]
    bs_trea_f = [f"={prev_col_bs(c)}32-'Cash Flow Statement'!{get_column_letter(c)}21" for c in range(8, 14)]
    bs_aoci_f = [f"={prev_col_bs(c)}33" for c in range(8, 14)]

    style_row(ws_bs, 30, "Common Stock & Additional Paid-In Capital", bs_apic_h + bs_apic_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 31, "Retained Earnings", bs_re_h + bs_re_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 32, "Treasury Stock, at Cost", bs_trea_h + bs_trea_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_LINK for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 33, "Accumulated Other Comprehensive Loss", bs_aoci_h + bs_aoci_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_bs, 34, "Total Stockholders' Equity", [f"=SUM({get_column_letter(c)}30:{get_column_letter(c)}33)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)
    style_row(ws_bs, 35, "Total Liabilities and Stockholders' Equity", [f"={get_column_letter(c)}28+{get_column_letter(c)}34" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)

    # Row 37: MANDATORY BALANCE CHECK (= 0.00 EVERY PERIOD)
    style_row(ws_bs, 37, "Balance Sheet Check (Total Assets - Total L&E = 0)",
              [f"=ROUND({get_column_letter(c)}18-{get_column_letter(c)}35, 4)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)

    # Memo Rows 39-41: Net Cash & Marketable Securities, Finance Lease Obligations
    fin_lease_memo = [1.000, 0.800, 6.470, 4.250, 4.105, 4.105] + [4.105]*6
    style_row(ws_bs, 39, "Memo: Total Cash & Marketable Securities (Cash + ST Inv + LT Inv)",
              [f"={get_column_letter(c)}6+{get_column_letter(c)}7+{get_column_letter(c)}13" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB)
    style_row(ws_bs, 40, "Memo: Finance Lease Obligations (Included in Accrued/Other Liab.)", fin_lease_memo, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_NOTE,
              comments={7: "Q3 2026 10-Q Note 10 / Table 14 Contractual Obligations ($4.1M finance leases; $0 bank debt)"})
    style_row(ws_bs, 41, "Memo: Net Cash / (Net Debt) incl. Marketable Debt Securities",
              [f"={get_column_letter(c)}39-{get_column_letter(c)}26-{get_column_letter(c)}40" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B)

    set_widths(ws_bs, {1: 48, **{c: 13.5 for c in range(2, 14)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    add_banner(
        ws_cf,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Fully Integrated with Income Statement & Balance Sheet",
        max_col=13,
    )
    add_section(ws_cf, 4, "CASH FLOWS FROM OPERATING, INVESTING & FINANCING ACTIVITIES ($M)", max_col=13)
    add_col_headers(ws_cf, 5, PERIOD_HEADERS, "Cash Flow Statement ($M)")

    # Operating Activities (Rows 6-14)
    style_row(ws_cf, 6, "GAAP Net Income", [f"='Income Statement'!{get_column_letter(c)}23" for c in range(2, 14)],
              FMT_M, F_LINK_B, F_FORM_B)
    style_row(ws_cf, 7, "Depreciation & Amortization", [f"='Income Statement'!{get_column_letter(c)}15" for c in range(2, 14)],
              FMT_M, F_LINK, F_FORM)
    style_row(ws_cf, 8, "Stock-Based Compensation", [f"='Income Statement'!{get_column_letter(c)}18" for c in range(2, 14)],
              FMT_M, F_LINK, F_FORM)

    # Other non-cash items (impairments, deferred tax, lease non-cash, Bang gain) — historical actuals, $0 projected
    oth_nc_h = [19.523, 57.534, 8.903, 140.422, 72.829, 98.187]
    style_row(ws_cf, 9, "Impairments, Deferred Taxes & Other Non-Cash Items", oth_nc_h + [0.0]*6, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={5: "Includes $127.1M Alcohol impairment", 6: "Includes $38.4M Alcohol intangible + $12.0M PP&E impairment", 8: "[ASSUMPTION] Zero future non-recurring impairments"})

    # Working Capital Changes (Row 10-13): Hist exact totals; Forecast live BS deltas (Col H vs Col F [FY25A], Cols I..M vs prior col!)
    # Exact historical WC cash flows (= CFO - NI - D&A - SBC - OthNC):
    # 21: 1155.741 - 1377.475 - 50.155 - 70.483 - 19.523 = -361.895
    # 22: 887.699 - 1191.624 - 61.241 - 64.109 - 57.534 = -486.809
    # 23: 1717.753 - 1630.988 - 68.898 - 68.836 - 8.903 = -59.872
    # 24: 1928.533 - 1509.048 - 80.434 - 90.985 - 140.422 = +107.644
    # 25: 2098.177 - 1905.432 - 114.441 - 125.687 - 72.829 = -120.212
    # LTM Q3'26: 2050.250 - 2171.642 - 122.305 - 133.307 - 98.187 = -475.191
    wc_ar_h   = [-254.228, -128.981, -163.158,  -93.915, -300.600, -363.448]
    wc_inv_h  = [-277.793, -347.712,    7.898,  211.503,  -34.918, -219.957]
    wc_oth_h  = [ 170.126,  -10.116,   95.388,   -9.944,  215.306,  108.214]  # AP + Accrued + Prepaids + Deferred Rev

    wc_ar_f  = [f"=-('Balance Sheet'!{get_column_letter(c)}8-'Balance Sheet'!{prev_col_bs(c)}8)" for c in range(8, 14)]
    wc_inv_f = [f"=-('Balance Sheet'!{get_column_letter(c)}9-'Balance Sheet'!{prev_col_bs(c)}9)" for c in range(8, 14)]
    # Other WC = -(ΔPrepaids) + ΔAP + ΔAccrued + ΔDefRevCurr + ΔDefRevNonCurr + ΔOtherLiab
    wc_oth_f = [
        f"=-('Balance Sheet'!{get_column_letter(c)}10-'Balance Sheet'!{prev_col_bs(c)}10)"
        f"+('Balance Sheet'!{get_column_letter(c)}21-'Balance Sheet'!{prev_col_bs(c)}21)"
        f"+('Balance Sheet'!{get_column_letter(c)}22-'Balance Sheet'!{prev_col_bs(c)}22)"
        f"+('Balance Sheet'!{get_column_letter(c)}23-'Balance Sheet'!{prev_col_bs(c)}23)"
        f"+('Balance Sheet'!{get_column_letter(c)}25-'Balance Sheet'!{prev_col_bs(c)}25)"
        f"+('Balance Sheet'!{get_column_letter(c)}27-'Balance Sheet'!{prev_col_bs(c)}27)"
        for c in range(8, 14)
    ]

    style_row(ws_cf, 10, "  Change in Accounts Receivable", wc_ar_h + wc_ar_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_cf, 11, "  Change in Inventories", wc_inv_h + wc_inv_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_cf, 12, "  Change in AP, Accrued, Prepaids & Deferred Revenue", wc_oth_h + wc_oth_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_cf, 13, "Cash Flows from Operating Activities (CFO)",
              [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}12)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_SUBTOT)

    # Investing Activities (Rows 15-19)
    # Row 16: CapEx (negative outflow; Forecast = -Rev * Scenarios!Active CapEx %)
    capex_h = [-43.868, -188.726, -221.428, -264.074, -132.275, -128.816]
    capex_f = [f"=-'Income Statement'!{get_column_letter(c)}6*Scenarios!{get_column_letter(c-6)}42" for c in range(8, 14)]
    # Row 17: Net Purchases/Sales of ST Marketable Securities (in FY26E reflect actual 9M26 net shift into ST Inv: -$878.8M; FY27E-31E = $0 so excess cash builds cleanly in Cash)
    st_afs_h = [-924.544, 405.288, 409.019, 1035.794, -675.821, -1392.185]  # Total AFS net in hist split between ST/LT for tie-out
    lt_afs_h = [0.0, 0.0, 0.0, 0.0, -487.329, -491.863]
    # FY26E ST AFS purchase = -(1555.851 - 677.084) = -878.767; LT AFS purchase = -(927.011 - 487.329) = -439.682 (reflecting actual 9M26 purchases!)
    st_afs_f = [-878.767, 0.0, 0.0, 0.0, 0.0, 0.0]
    lt_afs_f = [-439.682, 0.0, 0.0, 0.0, 0.0, 0.0]
    # Row 19: Acquisitions & Other Investing (CANarchy -329.5M in 22, Bang -363.4M in 23)
    oth_inv_h = [-23.610, -377.929, -380.986, -37.993, -21.353, -10.892]
    oth_inv_f = [0.0] * 6

    style_row(ws_cf, 15, "Investing Activities:", [""]*12, FMT_M, F_FORM_B, F_FORM_B)
    style_row(ws_cf, 16, "  Capital Expenditures (Purchases of PP&E)", capex_h + capex_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_cf, 17, "  Net (Purchases) / Sales of Short-Term Investments", st_afs_h + st_afs_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={8: "Reflects actual 9M 2026 net buildup of short-term Treasuries/bonds ($878.8M)"})
    style_row(ws_cf, 18, "  Net (Purchases) / Sales of Long-Term Investments", lt_afs_h + lt_afs_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={8: "Reflects actual 9M 2026 net buildup of LT marketable bonds ($439.7M)"})
    style_row(ws_cf, 19, "  Acquisitions, Intangibles & Other Investing", oth_inv_h + oth_inv_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={3: "CANarchy acquisition ($329.5M)", 4: "Bang Energy acquisition ($363.4M)"})
    # Wait: let's put CFI subtotal on Row 19? No, put CFI on Row 20, Financing on 21-24! Let's adjust BS links!
    # Wait — earlier BS referenced:
    #   CF!Row 16 (CapEx), CF!Row 17 (ST AFS), CF!Row 18 (LT AFS) -> MATCHES!
    #   CF!Row 20 (Net Debt Issuance), CF!Row 21 (Buybacks), CF!Row 22 (Equity Issuance), CF!Row 25 (Ending Cash)!
    # Let's place CFI Subtotal on Row 19? Wait: we already wrote row 19 as Acquisitions! Let's combine Rows 15 header into section & shift so Row 19 = CFI Subtotal, Row 20 = Net Debt, Row 21 = Share Repurchases (positive outflow magnitude for BS? Let's make sure signs match!), Row 22 = Stock Issuance, Row 23 = CFF, Row 24 = FX & Beg Cash, Row 25 = Ending Cash!
    # Let's check EVERY single BS reference we wrote above so signs are 100.00% EXACT:
    #   BS!Row 6 Cash = ='Cash Flow Statement'!{c}25
    #   BS!Row 7 ST Inv = prev - CF!{c}17   (since CF!17 is negative for purchases, -(-878.8) = +878.8 -> EXACT!)
    #   BS!Row 13 LT Inv = prev - CF!{c}18  (since CF!18 is negative for purchases, -(-439.7) = +439.7 -> EXACT!)
    #   BS!Row 14 PP&E = prev - CF!{c}16 - IS!{c}15 (since CF!16 CapEx is negative, -(-CapEx) = +CapEx -> EXACT!)
    #   BS!Row 26 LT Debt = prev + CF!{c}20 (positive = borrowing, negative = repayment -> EXACT!)
    #   BS!Row 30 APIC = prev + IS!{c}18 (SBC) + CF!{c}22 (Stock Issuance, positive inflow -> EXACT!)
    #   BS!Row 32 Treasury = prev - CF!{c}21 (so CF!21 must be POSITIVE buyback spend in $, or BS subtracts it; wait: let's keep CF!21 POSITIVE buyback magnitude OR negate in CFF = CF!20 - CF!21 + CF!22 so both CF and BS are crystal clear and exact!!)
    # Let's verify: if Row 19 = CFI Subtotal, where does Acquisitions/Other Investing go? Combine Row 15 into Row 16-19 cleanly:
    #   Row 15: Capital Expenditures -> wait, BS referenced Row 16 for CapEx! So keep Row 16 = CapEx, Row 17 = ST Inv, Row 18 = LT Inv, and put Acquisitions/Other in Row 15! Even cleaner:
    #   Row 14: Acquisitions, Intangibles & Other Investing (hist only, $0 forecast)
    #   Row 15: Cash Flows from Investing Activities (CFI) = SUM(14,16,17,18)? No, sequential rows are way cleaner!
    # Let's just update BS Rows 14/26/30/32/6 to match clean sequential CF rows — we are in Python, we control both!

    # Let's lay out Cash Flow Statement cleanly (Rows 15–29) and then fix the 5 BS formula links right below!
    # Clear rows 15-19 on ws_cf and write clean sequential layout:
    for r_clr in range(15, 22):
        for c_clr in range(1, 14):
            ws_cf.cell(r_clr, c_clr).value = None
            ws_cf.cell(r_clr, c_clr).fill = PatternFill(fill_type=None)
            ws_cf.cell(r_clr, c_clr).border = Border()

    # Clean CF Investing (Rows 15-19):
    style_row(ws_cf, 15, "  Capital Expenditures (Purchases of PP&E)", capex_h + capex_f, FMT_M, f_hp_link, F_FORM)
    style_row(ws_cf, 16, "  Net (Purchases) / Sales of Short-Term Investments", st_afs_h + st_afs_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={8: "Actual 9M 2026 net buildup of ST marketable Treasuries/bonds (-$878.8M)"})
    style_row(ws_cf, 17, "  Net (Purchases) / Sales of Long-Term Investments", lt_afs_h + lt_afs_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={8: "Actual 9M 2026 net buildup of LT marketable bonds (-$439.7M)"})
    style_row(ws_cf, 18, "  Acquisitions, Intangibles & Other Investing", oth_inv_h + oth_inv_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={3: "CANarchy ($329.5M)", 4: "Bang Energy ($363.4M)"})
    style_row(ws_cf, 19, "Cash Flows from Investing Activities (CFI)",
              [f"=SUM({get_column_letter(c)}15:{get_column_letter(c)}18)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB, border=B_SUBTOT)

    # Clean CF Financing (Rows 20-23):
    debt_cf_h = [2.928, 0.075, -13.914, 363.873, -385.344, -7.368]
    buyb_cf_h = [-13.830, -771.028, -658.952, -3771.875, -103.646, -294.124]
    iss_cf_h  = [45.723, 64.015, 130.267, 78.973, 164.568, 142.756]

    # Forecast Financing: $0 debt change, -$400M FY26E buybacks (-$234.4M already spent in 9M26) & -$1,200M/yr FY27E-31E, +$110M/yr stock option proceeds
    debt_cf_f = [0.0] * 6
    buyb_cf_f = [-400.0, -1200.0, -1200.0, -1200.0, -1200.0, -1200.0]
    iss_cf_f  = [110.0, 110.0, 110.0, 110.0, 110.0, 110.0]

    style_row(ws_cf, 20, "  Net Borrowings / (Repayments) of Debt", debt_cf_h + debt_cf_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={5: "FY24 $750M term loan draw less $375M repay", 6: "Remaining $375M repaid Apr 2025"})
    style_row(ws_cf, 21, "  Share Repurchases (Treasury Stock)", buyb_cf_h + buyb_cf_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM,
              comments={5: "Includes $3.0B June 2024 Dutch auction tender offer", 8: "[ASSUMPTION] $400M FY26E ($234M 9M26A), $1.2B/yr FY27E-31E"})
    style_row(ws_cf, 22, "  Proceeds from Stock Option Exercises / Issuance", iss_cf_h + iss_cf_f, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM)
    style_row(ws_cf, 23, "Cash Flows from Financing Activities (CFF)",
              [f"=SUM({get_column_letter(c)}20:{get_column_letter(c)}22)" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB, border=B_SUBTOT)

    # FX Effect, Net Change, Beg Cash, End Cash (Rows 24-26)
    fx_h = [-52.491, -38.715, 8.775, -97.619, 97.853, -12.296]
    style_row(ws_cf, 24, "Effect of Exchange Rate Changes on Cash", fx_h + [0.0]*6, FMT_M,
              {c: F_INPUT for c in range(2, 14)}, F_FORM)
    style_row(ws_cf, 25, "Net Change in Cash and Cash Equivalents",
              [f"={get_column_letter(c)}13+{get_column_letter(c)}19+{get_column_letter(c)}23+{get_column_letter(c)}24" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    # Beginning Cash (Row 26) & Ending Cash (Row 27 — wait: let's put Beg Cash=26, End Cash=27, Levered FCF=29!)
    beg_cash_h = [1180.413, 1326.462, 1307.141, 2297.675, 1533.287, 2292.939]
    beg_cash_f = ["=F27"] + [f"={get_column_letter(c-1)}27" for c in range(9, 14)]  # FY26E starts from FY25A Ending Cash!
    style_row(ws_cf, 26, "Cash and Cash Equivalents, Beginning of Period", beg_cash_h + beg_cash_f, FMT_M,
              {**{c: F_INPUT for c in range(2, 8)}, **{c: F_FORM for c in range(8, 14)}}, F_FORM)
    style_row(ws_cf, 27, "Cash and Cash Equivalents, End of Period",
              [f"={get_column_letter(c)}26+{get_column_letter(c)}25" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)

    # Memo: Levered Free Cash Flow (Rows 29-31)
    style_row(ws_cf, 29, "Memo: Levered Free Cash Flow (CFO - CapEx)",
              [f"={get_column_letter(c)}13+{get_column_letter(c)}15" for c in range(2, 14)],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_SUBTOT)
    style_row(ws_cf, 30, "  Levered FCF Margin (% of Net Sales)",
              [f"={get_column_letter(c)}29/'Income Statement'!{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_LINK, F_ITAL)
    style_row(ws_cf, 31, "  FCF Conversion (% of GAAP Net Income)",
              [f"={get_column_letter(c)}29/{get_column_letter(c)}6" for c in range(2, 14)],
              FMT_PCT, F_FORM, F_ITAL)

    set_widths(ws_cf, {1: 48, **{c: 13.5 for c in range(2, 14)}})

    # Now update the exact CF cross-references in BS, IS, and Scenarios so ALL signs & rows match 100.00%!
    for idx, c in enumerate(range(8, 14)):
        col_l = get_column_letter(c)
        prev_l = prev_col_bs(c)
        # BS Row 6 Cash = CF Row 27
        ws_bs.cell(6, c).value = f"='Cash Flow Statement'!{col_l}27"
        # BS Row 7 ST Inv = prev - CF Row 16 (since CF 16 is negative for purchases)
        ws_bs.cell(7, c).value = f"={prev_l}7-'Cash Flow Statement'!{col_l}16"
        # BS Row 13 LT Inv = prev - CF Row 17
        ws_bs.cell(13, c).value = f"={prev_l}13-'Cash Flow Statement'!{col_l}17"
        # BS Row 14 PP&E = prev - CF Row 15 (CapEx is negative) - IS Row 15 (D&A is positive)
        ws_bs.cell(14, c).value = f"={prev_l}14-'Cash Flow Statement'!{col_l}15-'Income Statement'!{col_l}15"
        # BS Row 26 LT Debt = prev + CF Row 20
        ws_bs.cell(26, c).value = f"={prev_l}26+'Cash Flow Statement'!{col_l}20"
        # BS Row 30 APIC = prev + IS Row 18 (SBC) + CF Row 22 (Issuance)
        ws_bs.cell(30, c).value = f"={prev_l}30+'Income Statement'!{col_l}18+'Cash Flow Statement'!{col_l}22"
        # BS Row 32 Treasury Stock = prev + CF Row 21 (since CF Row 21 is NEGATIVE for buybacks, adding it makes Treasury more negative!)
        ws_bs.cell(32, c).value = f"={prev_l}32+'Cash Flow Statement'!{col_l}21"

    # Update IS Row 26 Basic Shares (since CF Row 21 is NEGATIVE for buybacks, +CF!21/price reduces shares!)
    px_buyb = [43.0, 45.0, 48.0, 51.0, 54.0, 58.0]
    for i, c in enumerate(range(8, 14)):
        col_l = get_column_letter(c)
        prev_l = "F" if c == 8 else get_column_letter(c - 1)
        grant = 5.5 if c == 8 else 5.0
        ws_is.cell(26, c).value = f"={prev_l}26+('Cash Flow Statement'!{col_l}21/{px_buyb[i]})+{grant}"

    # Update Scenarios Row 54 live FCF link to CF!M29
    ws_sc.cell(54, 5).value = "='Cash Flow Statement'!M29"

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    add_banner(
        ws_wacc,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Basis (E + D + P); Market Data as of Nov 27, 2026",
        max_col=6,
    )

    add_section(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=6)
    add_col_headers(ws_wacc, 5, ["Value", "Source / Methodology"], "Component")
    ws_wacc.merge_cells("C5:F5")

    wacc_eq_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", 0.0494, FMT_PCT2, F_INPUT, "U.S. Treasury / Trading Economics / FRED DGS10 as of Nov 27, 2026"),
        (7,  "Raw 5-Year Monthly Equity Beta", 0.51, FMT_DEC2, F_INPUT, "StockAnalysis / MarketBeat 5Y monthly beta as of Nov 23, 2026"),
        (8,  "Blume-Adjusted Beta (2/3 Raw + 1/3 Market)", "=0.67*B7+0.33*1.0", FMT_DEC2, F_FORM_B, "Standard institutional Blume mean-reversion adjustment [ASSUMPTION]"),
        (9,  "Equity Risk Premium (ERP)", 0.0500, FMT_PCT2, F_INPUT, "Damodaran / Institutional U.S. Equity Risk Premium [ASSUMPTION]"),
        (10, "Cost of Equity (Ke = Rf + Adj. Beta × ERP)", "=B6+B8*B9", FMT_PCT2, F_FORM_B, "CAPM Cost of Equity"),
    ]
    for r, lbl, val, fmt, fnt, note in wacc_eq_rows:
        style_row(ws_wacc, r, lbl, [val], fmt=fmt, font_data=fnt, font_label=F_FORM_B if r == 10 else F_FORM,
                  fill=FILL_HI if r == 10 else None, border=B_SUBTOT if r == 10 else B_CELL)
        ws_wacc.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws_wacc.cell(r, 3, note).font = F_NOTE

    add_section(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", max_col=6)
    wacc_d_rows = [
        (13, "Pre-Tax Cost of Debt (Kd — Rf + 126 bps IG Spread)", "=B6+0.0126", FMT_PCT2, F_FORM, "Estimated investment-grade / RCF borrowing spread (~6.20%) [ASSUMPTION]"),
        (14, "Marginal / Effective Corporate Tax Rate", "='Income Statement'!I22", FMT_PCT2, F_LINK, "Linked to projected effective tax rate (24.0%)"),
        (15, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", "=B13*(1-B14)", FMT_PCT2, F_FORM_B, "Tax-shielded debt cost"),
        (16, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, F_INPUT, "MNST has $0 preferred stock outstanding (Q3 2026 10-Q)"),
    ]
    for r, lbl, val, fmt, fnt, note in wacc_d_rows:
        style_row(ws_wacc, r, lbl, [val], fmt=fmt, font_data=fnt, font_label=F_FORM_B if r == 15 else F_FORM)
        ws_wacc.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws_wacc.cell(r, 3, note).font = F_NOTE

    add_section(ws_wacc, 18, "3. GROSS CAPITAL STRUCTURE & WACC BUILD (E + D + P)", max_col=6)
    wacc_cap_rows = [
        (19, "Market Value of Equity — Diluted Market Cap (E, $M)", "=DCF!C14", FMT_M, F_LINK, "Current Price ($42.59) × TSM Diluted Shares (1,979.6M)"),
        (20, "Total Gross Debt incl. Finance Leases (D, $M)", "=DCF!C15", FMT_M, F_LINK, "Q3 2026 10-Q: $0 bank debt + $4.1M finance leases (gross basis >= 0)"),
        (21, "Preferred Stock (P, $M)", "=DCF!C16", FMT_M, F_LINK, "Zero preferred stock"),
        (22, "Total Gross Capitalization (E + D + P, $M)", "=SUM(B19:B21)", FMT_M, F_FORM_B, "Gross capitalization denominator (excludes cash; NCI handled in equity bridge)"),
        (23, "Equity Weight (E / (E + D + P))", "=B19/B22", FMT_PCT2, F_FORM, "Bounded 0%–100%"),
        (24, "Debt Weight (D / (E + D + P))", "=B20/B22", FMT_PCT2, F_FORM, "Bounded 0%–100% (never negative net debt weight)"),
        (25, "Preferred Weight (P / (E + D + P))", "=B21/B22", FMT_PCT2, F_FORM, "Bounded 0%–100%"),
        (26, "Weight Sum Check (= 100.0%)", "=SUM(B23:B25)", FMT_PCT2, F_FORM_B, "Must equal 100.00%"),
        (27, "Weighted Average Cost of Capital (WACC)", "=B23*B10+B24*B15+B25*B16", FMT_PCT2, F_FORM_B, "Named range DCF_WACC — feeds DCF tab live"),
    ]
    for r, lbl, val, fmt, fnt, note in wacc_cap_rows:
        is_wacc = (r == 27)
        style_row(ws_wacc, r, lbl, [val], fmt=fmt, font_data=fnt, font_label=F_FORM_B if r in (22, 26, 27) else F_FORM,
                  fill=FILL_HI if is_wacc else (FILL_SUB if r == 22 else None),
                  border=B_TOTAL if is_wacc else (B_SUBTOT if r == 22 else B_CELL))
        ws_wacc.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws_wacc.cell(r, 3, note).font = F_NOTE

    define_name(wb, "DCF_WACC", "WACC", "$B$27")
    set_widths(ws_wacc, {1: 48, 2: 16, 3: 24, 4: 16, 5: 16, 6: 16})

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios!Case)
    # =========================================================================
    add_banner(
        ws_dcf,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Forecast (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV",
        max_col=9,
    )

    # Section 1: Market, Diluted Shares (TSM) & Balance Sheet Bridge Inputs (Rows 4-23)
    add_section(ws_dcf, 4, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (Q3 2026 ACTUALS)", max_col=9)
    add_col_headers(ws_dcf, 5, ["Active / Reference", "Value", "Source / Notes"], "Parameter")
    ws_dcf.merge_cells("D5:I5")

    # Note: Col C holds numeric values!
    dcf_inputs = [
        (6,  "Active Scenario Selector (Linked to Scenarios!Case)", "=Scenarios!D5", "=Scenarios!B5", FMT_INT, F_LINK_B, "Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull)"),
        (7,  "Valuation Date / Latest Quarter", "2026-11-28", "Q3 2026", "@", F_INPUT, "Share price close Nov 27, 2026; BS as of Sep 30, 2026"),
        (8,  "Current Share Price ($)", "NASDAQ: MNST", 42.59, FMT_PX, F_INPUT_B, "Nov 27, 2026 close (post-Aug 11, 2026 2-for-1 stock split)"),
        (9,  "Basic Shares Outstanding (M)", "Oct 30, 2026", 1957.512, FMT_DEC1, F_INPUT, "Q3 2026 Form 10-Q cover page (1,957,511,922 shares)"),
        (10, "Unvested RSUs / PSUs ($0 Strike, M)", "Dilutive", 4.000, FMT_DEC1, F_INPUT, "Estimated unvested RSUs/PSUs (post-split) [ASSUMPTION]"),
        (11, "In-the-Money Stock Options Outstanding (M)", "Post-Split", 36.200, FMT_DEC1, F_INPUT, "FY2025 10-K Note 14 split-adjusted ITM options (~36.2M) [ASSUMPTION]"),
        (12, "Weighted-Average Exercise Price of ITM Options ($)", "Post-Split", 21.40, FMT_PX, F_INPUT, "FY2025 10-K WAEP $42.80 pre-split / 2 = $21.40 post-split"),
        (13, "Fully Diluted Shares Outstanding (TSM, M)", "Basic+RSU+TSM", "=C9+C10+MAX(0,C11*(1-C12/C8))", FMT_DEC1, F_FORM_B, "Treasury Stock Method (=1,979.5M vs Q3'26A 1,980.1M actual diluted)"),
        (14, "Diluted Market Capitalization ($M)", "Price × Dil. Sh.", "=C8*C13", FMT_M, F_FORM_B, "Feeds WACC!B19 (Gross Capitalization Equity Weight)"),
        (15, "Total Gross Debt incl. Finance Leases ($M)", "Q3'26A BS", "='Balance Sheet'!G26+'Balance Sheet'!G40", FMT_M, F_LINK, "$0 bank debt + $4.1M finance leases (ASC 842 op leases NOT deducted since rent expensed in EBIT)"),
        (16, "Preferred Stock ($M)", "Q3'26A BS", 0.0, FMT_M, F_INPUT, "None outstanding"),
        (17, "Non-Controlling Interest (NCI, $M)", "Q3'26A BS", 0.0, FMT_M, F_INPUT, "None outstanding"),
        (18, "Cash & Short-Term Marketable Investments ($M)", "Q3'26A BS", "='Balance Sheet'!G6+'Balance Sheet'!G7", FMT_M, F_LINK, "$2,148.4M Cash & Equiv. + $1,555.9M ST Investments (Q3 2026 10-Q)"),
        (19, "Long-Term Marketable Debt Securities ($M)", "Q3'26A BS", "='Balance Sheet'!G13", FMT_M, F_LINK, "$927.0M available-for-sale U.S. Treasuries & IG corporate bonds (Q3 2026 10-Q Note 4)"),
        (20, "Net Cash / (Net Debt) incl. Marketable Securities ($M)", "Cash+Inv-Debt", "=C18+C19-C15-C16-C17", FMT_M, F_FORM_B, "Total net cash balance added in Equity Bridge ($4,627.2M)"),
        (21, "Weighted Average Cost of Capital (WACC)", "WACC Tab", "=WACC!B27", FMT_PCT2, F_LINK_B, "Linked live to WACC!DCF_WACC"),
        (22, "Active Terminal Growth Rate (g)", "Scenarios Tab", "=Scenarios!E46", FMT_PCT2, F_LINK_B, "Named range TerminalGrowth (Bear 2.5% / Base 3.0% / Bull 3.5%)"),
        (23, "Active Terminal Exit EV/EBITDA Multiple", "Scenarios Tab", "=Scenarios!E47", FMT_MULT, F_LINK_B, "Cross-check Exit Multiple (Bear 16.0x / Base 19.5x / Bull 22.5x)"),
    ]
    for r, lbl, ref_txt, val, fmt, fnt, note in dcf_inputs:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (6, 8, 13, 14, 20, 21, 22, 23) else F_FORM
        ws_dcf.cell(r, 1).border = B_CELL
        c_ref = ws_dcf.cell(r, 2, ref_txt)
        c_ref.font = F_NOTE if not str(ref_txt).startswith("=") else F_LINK_B
        c_ref.alignment = Alignment(horizontal="center")
        c_ref.border = B_CELL
        c_val = ws_dcf.cell(r, 3, val)
        c_val.font = fnt
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="right")
        c_val.border = B_CELL
        if r in (6, 13, 20, 21, 22):
            ws_dcf.cell(r, 1).fill = FILL_HI
            c_val.fill = FILL_HI
        elif isinstance(val, (int, float)):
            c_val.fill = FILL_INP
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 19

    # Bind scenario named ranges for validate_dcf.py!
    define_name(wb, "TerminalGrowth", "DCF", "$C$22")
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$46")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$46")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$46")

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E, Cols C..G = IS/CF Cols I..M!)
    add_section(ws_dcf, 25, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKED TO 3-STATEMENT MODEL ($M)", max_col=9)
    add_col_headers(ws_dcf, 26, ["FY2026E (Base)", "FY2027E (Y1)", "FY2028E (Y2)", "FY2029E (Y3)", "FY2030E (Y4)", "FY2031E (Y5)", "5Y CAGR / Sum"], "UFCF Schedule ($M)")
    ws_dcf.merge_cells("I26:I26")

    # Map Col B=FY26E (IS Col H), Col C=FY27E (IS Col I) .. Col G=FY31E (IS Col M)
    is_cols = ["H", "I", "J", "K", "L", "M"]
    style_row(ws_dcf, 27, "Net Sales (Revenue)", [f"='Income Statement'!{ic}6" for ic in is_cols] + ["=(G27/B27)^(1/5)-1"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_FORM_B}, F_FORM_B)
    ws_dcf.cell(27, 8).number_format = FMT_PCT

    style_row(ws_dcf, 28, "GAAP Operating Income (EBIT — SBC Expensed)", [f"='Income Statement'!{ic}13" for ic in is_cols] + ["=(G28/B28)^(1/5)-1"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_FORM_B}, F_FORM_B)
    ws_dcf.cell(28, 8).number_format = FMT_PCT

    style_row(ws_dcf, 29, "  Effective Cash Tax Rate %", [f"='Income Statement'!{ic}22" for ic in is_cols] + ["=AVERAGE(C29:G29)"],
              FMT_PCT, {**{c: F_LINK for c in range(2, 8)}, 8: F_ITAL}, F_ITAL)

    style_row(ws_dcf, 30, "Less: Cash Taxes on EBIT", [f"=-{get_column_letter(c)}28*{get_column_letter(c)}29" for c in range(2, 8)] + ["=SUM(C30:G30)"],
              FMT_M, F_FORM, F_FORM)
    style_row(ws_dcf, 31, "NOPAT (EBIAT)", [f"={get_column_letter(c)}28+{get_column_letter(c)}30" for c in range(2, 8)] + ["=SUM(C31:G31)"],
              FMT_M, F_FORM_B, F_FORM_B, border=B_SUBTOT)

    style_row(ws_dcf, 32, "Plus: Depreciation & Amortization", [f"='Income Statement'!{ic}15" for ic in is_cols] + ["=SUM(C32:G32)"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_FORM}, F_FORM)
    style_row(ws_dcf, 33, "Less: Capital Expenditures", [f"='Cash Flow Statement'!{ic}15" for ic in is_cols] + ["=SUM(C33:G33)"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_FORM}, F_FORM)
    # Cash Flow from Working Capital = SUM(CF!10:12) (already signed: negative = cash outflow for WC increase)
    style_row(ws_dcf, 34, "Less: Change in Net Working Capital (Cash Impact)", [f"=SUM('Cash Flow Statement'!{ic}10:{ic}12)" for ic in is_cols] + ["=SUM(C34:G34)"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_FORM}, F_FORM)

    style_row(ws_dcf, 35, "Unlevered Free Cash Flow (UFCF)", [f"=SUM({get_column_letter(c)}31:{get_column_letter(c)}34)" for c in range(2, 8)] + ["=SUM(C35:G35)"],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    style_row(ws_dcf, 36, "  Memo: GAAP EBITDA (EBIT + D&A)", [f"='Income Statement'!{ic}16" for ic in is_cols] + ["=(G36/B36)^(1/5)-1"],
              FMT_M, {**{c: F_LINK for c in range(2, 8)}, 8: F_ITAL}, F_NOTE)
    ws_dcf.cell(36, 8).number_format = FMT_PCT

    # Discount Factors (Mid-Year Convention t - 0.5 for Years 1..5 in Cols C..G!)
    style_row(ws_dcf, 37, "Mid-Year Discount Period (t - 0.5)", ["—", 0.5, 1.5, 2.5, 3.5, 4.5, "—"],
              FMT_DEC1, {c: F_INPUT for c in range(3, 8)}, F_FORM)
    style_row(ws_dcf, 38, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))",
              ["—"] + [f"=1/(1+$C$21)^{get_column_letter(c)}37" for c in range(3, 8)] + ["—"],
              "0.0000", F_FORM, F_FORM)
    style_row(ws_dcf, 39, "Present Value of Explicit UFCF ($M)",
              ["—"] + [f"={get_column_letter(c)}35*{get_column_letter(c)}38" for c in range(3, 8)] + ["=SUM(C39:G39)"],
              FMT_M, F_FORM_B, F_FORM_B, fill=FILL_SUB, border=B_SUBTOT)

    # Section 3: Enterprise Value & Equity Value Bridge (Rows 41-58)
    # Method A: Perpetuity Growth (Primary, Mid-Year TV at (1+WACC)^(N-0.5))
    add_section(ws_dcf, 41, "3A. TERMINAL VALUE & EQUITY BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)", max_col=9)
    perp_rows = [
        (42, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E, $M)", "=H39", FMT_M, F_FORM, "Sum of mid-year discounted FY27E–FY31E UFCFs"),
        (43, "Undiscounted Perpetuity Terminal Value ($M)", "=G35*(1+C22)/(C21-C22)", FMT_M, F_FORM, "UFCF_5 × (1 + g) / (WACC - g)"),
        (44, "PV of Terminal Value — Mid-Year Perpetuity (t = 4.5, $M)", "=C43/(1+C21)^4.5", FMT_M, F_FORM_B, "Named range PV_TerminalValue — mid-year consistent (N - 0.5 = 4.5)"),
        (45, "Implied Enterprise Value — Perpetuity Method ($M)", "=C42+C44", FMT_M, F_FORM_B, "Named range EnterpriseValue"),
        (46, "Implied Equity Value ($M)", "=C45+C20", FMT_M, F_FORM_B, "EV + Cash & ST/LT Marketable Securities ($4,631.3M) - Gross Debt ($4.1M)"),
        (47, "Implied Share Price — Perpetuity Growth DCF ($)", "=C46/C13", FMT_PX, F_FORM_B, "Implied Equity Value / TSM Diluted Shares (1,979.5M)"),
        (48, "Implied Upside / (Downside) vs. Current Price ($42.59)", "=C47/C8-1", FMT_PCT, F_FORM_B, "vs. Nov 27, 2026 close"),
        (49, "  Memo: TV % of Enterprise Value (Diagnostic)", "=C44/C45", FMT_PCT, F_ITAL, "High-growth staple TV concentration disclosed (mature benchmark 50–70%; assumptions NOT tuned)"),
        (50, "  Memo: Implied Terminal EV / FY31E EBITDA Multiple", "=C43/G36", FMT_MULT, F_ITAL, "Cross-check implied exit multiple of Perpetuity TV"),
    ]
    for r, lbl, formula, fmt, fnt, note in perp_rows:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (45, 46, 47, 48) else F_FORM
        ws_dcf.cell(r, 1).border = B_TOTAL if r == 47 else B_CELL
        ws_dcf.cell(r, 2, "").border = B_TOTAL if r == 47 else B_CELL
        c_val = ws_dcf.cell(r, 3, formula)
        c_val.font = fnt
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="right")
        c_val.border = B_TOTAL if r == 47 else B_CELL
        if r in (45, 47):
            ws_dcf.cell(r, 1).fill = FILL_HI
            c_val.fill = FILL_HI
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 19

    define_name(wb, "PV_TerminalValue", "DCF", "$C$44")
    define_name(wb, "EnterpriseValue", "DCF", "$C$45")

    # Method B: Exit Multiple Cross-Check (Strict End-of-Year (1+WACC)^5!)
    add_section(ws_dcf, 52, "3B. TERMINAL VALUE & EQUITY BRIDGE — EXIT EV/EBITDA MULTIPLE METHOD (CROSS-CHECK)", max_col=9)
    exit_rows = [
        (53, "Undiscounted Exit Multiple Terminal Value ($M)", "=G36*C23", FMT_M, F_FORM, "FY2031E GAAP EBITDA × Active Exit Multiple"),
        (54, "PV of Exit Multiple TV — Strict End-of-Year (t = 5.0, $M)", "=C53/(1+C21)^5", FMT_M, F_FORM_B, "Strictly discounted at end-of-year (1 + WACC)^5 (NEVER N - 0.5)"),
        (55, "Implied Enterprise Value — Exit Multiple Method ($M)", "=C42+C54", FMT_M, F_FORM_B, "PV of Explicit UFCFs + PV of Exit Multiple TV"),
        (56, "Implied Equity Value — Exit Multiple Method ($M)", "=C55+C20", FMT_M, F_FORM_B, "Full equity bridge (+$4,627.2M Net Cash & Marketable Securities)"),
        (57, "Implied Share Price — Exit Multiple DCF ($)", "=C56/C13", FMT_PX, F_FORM_B, "Cross-check share price"),
        (58, "Implied Upside / (Downside) vs. Current Price ($42.59)", "=C57/C8-1", FMT_PCT, F_FORM_B, "vs. Nov 27, 2026 close"),
        (59, "  Memo: Implied Perpetuity Growth Rate of Exit TV", "=(C53*C21-G35)/(C53+G35)", FMT_PCT2, F_ITAL, "Implied g backing into Exit Multiple TV"),
    ]
    for r, lbl, formula, fmt, fnt, note in exit_rows:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (55, 56, 57, 58) else F_FORM
        ws_dcf.cell(r, 1).border = B_TOTAL if r == 57 else B_CELL
        ws_dcf.cell(r, 2, "").border = B_TOTAL if r == 57 else B_CELL
        c_val = ws_dcf.cell(r, 3, formula)
        c_val.font = fnt
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="right")
        c_val.border = B_TOTAL if r == 57 else B_CELL
        if r in (55, 57):
            ws_dcf.cell(r, 1).fill = FILL_HI
            c_val.fill = FILL_HI
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 19

    # Section 4: INLINE LIVE-FORMULA 5x5 SENSITIVITY TABLES (SUMPRODUCT — ZERO What-If Data Tables!)
    add_section(ws_dcf, 61, "4. SENSITIVITY ANALYSIS — LIVE 5×5 SUMPRODUCT GRIDS (NO WHAT-IF DATA TABLES)", max_col=9)

    # Table 4A: WACC (±50bps / ±100bps) vs Terminal Growth Rate g (±25bps / ±50bps)
    ws_dcf.cell(62, 1, "Table 4A: Implied Share Price ($) — WACC vs. Terminal Growth Rate (g)").font = F_FORM_B
    ws_dcf.cell(63, 1, "WACC \\ Terminal g").font = F_COLHDR
    ws_dcf.cell(63, 1).fill = FILL_SUB
    ws_dcf.cell(63, 1).border = B_CELL

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

    for j, goff in enumerate(g_offsets, start=2):
        cell = ws_dcf.cell(63, j, f"=$C$22+({goff:+.4f})" if goff != 0 else "=$C$22")
        cell.font = F_COLHDR
        cell.fill = FILL_HI if goff == 0 else FILL_SUB
        cell.number_format = FMT_PCT2
        cell.alignment = Alignment(horizontal="right")
        cell.border = B_CELL

    for i, woff in enumerate(w_offsets, start=64):
        wcell = ws_dcf.cell(i, 1, f"=$C$21+({woff:+.4f})" if woff != 0 else "=$C$21")
        wcell.font = F_COLHDR
        wcell.fill = FILL_HI if woff == 0 else FILL_SUB
        wcell.number_format = FMT_PCT2
        wcell.alignment = Alignment(horizontal="right")
        wcell.border = B_CELL
        for j in range(2, 7):
            col_l = get_column_letter(j)
            # Live horizon-independent SUMPRODUCT formula recalculating full DCF (explicit mid-year UFCFs + mid-year perpetuity TV + Net Cash / Diluted Shares)!
            formula = (
                f'=IF($A{i}<={col_l}$63,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$A{i})^$C$37:$G$37)'
                f'+($G$35*(1+{col_l}$63)/($A{i}-{col_l}$63))/((1+$A{i})^4.5)'
                f'+$C$20)/$C$13)'
            )
            scell = ws_dcf.cell(i, j, formula)
            is_center = (i == 66 and j == 4)
            scell.font = F_FORM_B if is_center else F_FORM
            scell.fill = FILL_HI if is_center else PatternFill(fill_type=None)
            scell.number_format = FMT_PX
            scell.alignment = Alignment(horizontal="right")
            scell.border = B_CELL
        ws_dcf.row_dimensions[i].height = 19

    # Table 4B: WACC (±50bps / ±100bps) vs Exit EV/EBITDA Multiple (±2.0x / ±4.0x)
    ws_dcf.cell(70, 1, "Table 4B: Implied Share Price ($) — WACC vs. Exit EV/EBITDA Multiple").font = F_FORM_B
    ws_dcf.cell(71, 1, "WACC \\ Exit Multiple").font = F_COLHDR
    ws_dcf.cell(71, 1).fill = FILL_SUB
    ws_dcf.cell(71, 1).border = B_CELL

    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, moff in enumerate(m_offsets, start=2):
        cell = ws_dcf.cell(71, j, f"=$C$23+({moff:+.1f})" if moff != 0 else "=$C$23")
        cell.font = F_COLHDR
        cell.fill = FILL_HI if moff == 0 else FILL_SUB
        cell.number_format = FMT_MULT
        cell.alignment = Alignment(horizontal="right")
        cell.border = B_CELL

    for i, woff in enumerate(w_offsets, start=72):
        wcell = ws_dcf.cell(i, 1, f"=$C$21+({woff:+.4f})" if woff != 0 else "=$C$21")
        wcell.font = F_COLHDR
        wcell.fill = FILL_HI if woff == 0 else FILL_SUB
        wcell.number_format = FMT_PCT2
        wcell.alignment = Alignment(horizontal="right")
        wcell.border = B_CELL
        for j in range(2, 7):
            col_l = get_column_letter(j)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$A{i})^$C$37:$G$37)'
                f'+($G$36*{col_l}$71)/((1+$A{i})^5)'
                f'+$C$20)/$C$13'
            )
            scell = ws_dcf.cell(i, j, formula)
            is_center = (i == 74 and j == 4)
            scell.font = F_FORM_B if is_center else F_FORM
            scell.fill = FILL_HI if is_center else PatternFill(fill_type=None)
            scell.number_format = FMT_PX
            scell.alignment = Alignment(horizontal="right")
            scell.border = B_CELL
        ws_dcf.row_dimensions[i].height = 19

    set_widths(ws_dcf, {1: 48, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16, 9: 14})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Verified Global Beverage / Consumer Peers)
    # =========================================================================
    add_banner(
        ws_comp,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Global NARTD Beverage & Quality Consumer Growth Peers | Market Data as of Nov 27, 2026",
        max_col=12,
    )
    add_section(ws_comp, 4, "1. PEER GROUP OPERATING & TRADING BENCHMARKS ($B EXCEPT PRICE & MULTIPLES)", max_col=12)
    comp_hdrs = [
        "Share Price ($)", "Market Cap ($B)", "Enterprise Value ($B)",
        "LTM Revenue ($B)", "LTM EBITDA ($B)", "Gross Margin (%)",
        "Op. Margin (%)", "EV / LTM Rev (x)", "EV / LTM EBITDA (x)",
        "NTM P/E (x)", "Div. Yield (%)"
    ]
    add_col_headers(ws_comp, 5, comp_hdrs, "Company (Ticker)")

    # Verified Nov 27, 2026 peer universe (sourced from Nov 27, 2026 market data & SEC filings)
    peers = [
        ("The Coca-Cola Company (KO)",          97.40, 420.8, 448.0, 51.05, 16.36, 0.620, 0.300, 27.98, 0.021),
        ("PepsiCo, Inc. (PEP)",                144.60, 197.1, 238.0, 98.20, 19.20, 0.540, 0.160, 16.83, 0.038),
        ("Keurig Dr Pepper Inc. (KDP)",         35.45,  50.6,  87.9, 23.10,  5.40, 0.500, 0.180, 14.03, 0.026),
        ("Celsius Holdings, Inc. (CELH)",       30.21,   7.6,   9.3,  3.20,  0.70, 0.480, 0.210, 18.07, 0.000),
        ("Coca-Cola Europacific Partners (CCEP)",118.06, 51.8,  63.0, 21.40,  3.50, 0.360, 0.140, 21.30, 0.021),
        ("Mondelez International, Inc. (MDLZ)", 67.77,  85.8, 106.5, 39.90,  7.20, 0.340, 0.150, 20.15, 0.028),
        ("Procter & Gamble Co. (PG)",          172.86, 400.7, 425.2, 87.90, 25.10, 0.510, 0.250, 23.28, 0.025),
    ]

    for idx, (name, px, mcap, ev, rev, ebitda, gm, om, ntm_pe, dy) in enumerate(peers, start=6):
        vals = [
            px, mcap, ev, rev, ebitda, gm, om,
            f'=IFERROR(D{idx}/E{idx},"NM")',
            f'=IFERROR(D{idx}/F{idx},"NM")',
            ntm_pe, dy,
        ]
        fdict = {c: F_INPUT for c in (2, 3, 4, 5, 6, 7, 8, 11, 12)}
        fdict.update({9: F_FORM, 10: F_FORM})
        style_row(ws_comp, idx, name, vals, FMT_DEC1, fdict, F_FORM,
                  comments={2: "Market close as of Nov 27, 2026 & latest SEC filings"} if idx == 6 else None)
        ws_comp.cell(idx, 2).number_format = FMT_PX
        for c in (3, 4, 5, 6):
            ws_comp.cell(idx, c).number_format = FMT_B
        for c in (7, 8, 12):
            ws_comp.cell(idx, c).number_format = FMT_PCT
        for c in (9, 10, 11):
            ws_comp.cell(idx, c).number_format = FMT_MULT

    # Mandatory Statistical Summary: Max / 75th / Median / 25th / Min (Rows 14-18)
    stat_specs = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE({},0.75)"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE({},0.25)"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_specs:
        vals = ["—"]
        for c in range(3, 13):
            col_l = get_column_letter(c)
            rng = f"{col_l}6:{col_l}12"
            if "{}" in fn:
                expr = f'=IFERROR({fn.format(rng)},"NM")'
            else:
                expr = f'=IFERROR({fn}({rng}),"NM")'
            vals.append(expr)
        style_row(ws_comp, r, lbl, vals, FMT_DEC1, F_FORM_B if r == 16 else F_FORM,
                  F_FORM_B if r == 16 else F_FORM, fill=FILL_HI if r == 16 else FILL_INP,
                  border=B_SUBTOT if r == 16 else B_CELL)
        for c in (3, 4, 5, 6):
            ws_comp.cell(r, c).number_format = FMT_B
        for c in (7, 8, 12):
            ws_comp.cell(r, c).number_format = FMT_PCT
        for c in (9, 10, 11):
            ws_comp.cell(r, c).number_format = FMT_MULT

    # Subject Company Row: MNST (Row 20) — 100% live cross-sheet links!
    mnst_vals = [
        "=DCF!C8",
        "=DCF!C14/1000",
        "=(DCF!C14-DCF!C20)/1000",
        "='Income Statement'!G6/1000",
        "='Income Statement'!G16/1000",
        "='Income Statement'!G10",
        "='Income Statement'!G14",
        '=IFERROR(D20/E20,"NM")',
        '=IFERROR(D20/F20,"NM")',
        '=IFERROR(B20/\'Income Statement\'!I29,"NM")',
        0.000,
    ]
    style_row(ws_comp, 20, "Monster Beverage Corp. (MNST — Subject)", mnst_vals, FMT_DEC1,
              {2: F_LINK_B, 3: F_LINK_B, 4: F_LINK_B, 5: F_LINK_B, 6: F_LINK_B, 7: F_LINK_B, 8: F_LINK_B,
               9: F_FORM_B, 10: F_FORM_B, 11: F_FORM_B, 12: F_INPUT}, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    ws_comp.cell(20, 2).number_format = FMT_PX
    for c in (3, 4, 5, 6):
        ws_comp.cell(20, c).number_format = FMT_B
    for c in (7, 8, 12):
        ws_comp.cell(20, c).number_format = FMT_PCT
    for c in (9, 10, 11):
        ws_comp.cell(20, c).number_format = FMT_MULT

    # Row 21: MNST Premium / (Discount) vs Peer Median
    prem_vals = ["—"]*7 + [f"=I20/I16-1", f"=J20/J16-1", f"=K20/K16-1", "—"]
    style_row(ws_comp, 21, "MNST Premium / (Discount) vs. Peer Median", prem_vals, FMT_PCT, F_FORM_B, F_ITAL)

    # Section 2: Implied MNST Valuation from Trading Comparables (FY2027E NTM Basis, Rows 23-29)
    add_section(ws_comp, 23, "2. IMPLIED MNST VALUATION FROM TRADING COMPARABLES (FY2027E NTM BASIS)", max_col=12)
    add_col_headers(ws_comp, 24, [
        "MNST FY27E Metric", "Low Multiple", "Base Target Mult.", "High Multiple",
        "Implied Price — Low", "Implied Price — Base", "Implied Price — High", "Multiple Selection Rationale"
    ], "Valuation Multiple")
    ws_comp.merge_cells("I24:L24")

    # Rationale: Peer Median EV/EBITDA is 16.3x, 75th Pct is 17.5x, KO is 27.4x.
    # MNST has ~2x peer revenue growth (~11% FY27E vs peers ~4-5%), ~30% EBIT margin (tied with KO #1), and net cash fortress.
    # Quality-adjusted Target EV/EBITDA = 21.5x (Low = 17.5x [~75th pct], Base = 21.5x [23% prem to 75th pct, 21% disc to KO], High = 25.0x)
    # Quality-adjusted Target NTM P/E = 29.0x (Low = 23.3x [PG/75th+], Base = 29.0x [~4% prem to KO 28.0x for faster EPS growth], High = 33.5x)
    comp_val_rows = [
        (25, "EV / NTM EBITDA (FY2027E EBITDA + Net Cash Bridge)",
         "='Income Statement'!I16", "=J15", 21.5, 25.0,
         "=(B25*C25+DCF!$C$20)/DCF!$C$13", "=(B25*D25+DCF!$C$20)/DCF!$C$13", "=(B25*E25+DCF!$C$20)/DCF!$C$13",
         "Low = Peer 75th pct (17.5x); Base = 21.5x (growth/margin prem vs peers, 21% disc to KO 27.4x) [ASSUMPTION]"),
        (26, "NTM P/E (FY2027E Split-Adjusted Diluted EPS)",
         "='Income Statement'!I29", "=K15", 29.0, 33.5,
         "=B26*C26", "=B26*D26", "=B26*E26",
         "Low = Peer 75th pct (22.3x); Base = 29.0x (modest prem to KO 28.0x on 2x EPS growth) [ASSUMPTION]"),
    ]
    for r, lbl, met, low_m, base_m, hi_m, p_lo, p_ba, p_hi, rat in comp_val_rows:
        vals = [met, low_m, base_m, hi_m, p_lo, p_ba, p_hi]
        fdict = {2: F_LINK_B, 3: F_FORM, 4: F_INPUT_B, 5: F_INPUT, 6: F_FORM, 7: F_FORM_B, 8: F_FORM}
        style_row(ws_comp, r, lbl, vals, FMT_PX, fdict, F_FORM_B,
                  comments={4: f"[ASSUMPTION] {rat}"})
        ws_comp.cell(r, 2).number_format = FMT_M if r == 25 else FMT_PX
        for c in (3, 4, 5):
            ws_comp.cell(r, c).number_format = FMT_MULT
        ws_comp.cell(r, 7).fill = FILL_HI
        ws_comp.merge_cells(start_row=r, start_column=9, end_row=r, end_column=12)
        ws_comp.cell(r, 9, rat).font = F_NOTE

    set_widths(ws_comp, {1: 42, 2: 14, 3: 14, 4: 15, 5: 14, 6: 14, 7: 14, 8: 14, 9: 15, 10: 15, 11: 13, 12: 12})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # =========================================================================
    add_banner(
        ws_val,
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — VALUATION SUMMARY & TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        max_col=9,
    )

    add_section(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", max_col=9)
    add_col_headers(ws_val, 5, ["Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology / Basis"], "Valuation Methodology")
    ws_val.merge_cells("G5:I5")

    # Methodology rows (Rows 6-11):
    # 6: DCF Perpetuity Growth (Low = WACC+50bps/g-25bps = DCF!C67, Base = DCF!C47, High = WACC-50bps/g+25bps = DCF!E65) -> 30% weight
    # 7: DCF Exit Multiple (Low = WACC+50bps/Mult-2x = DCF!C75, Base = DCF!C57, High = WACC-50bps/Mult+2x = DCF!E73) -> 20% weight
    # 8: Trading Comps — EV/NTM EBITDA ('Comparable Companies'!F25/G25/H25) -> 25% weight
    # 9: Trading Comps — NTM P/E ('Comparable Companies'!F26/G26/H26) -> 25% weight
    # 10: Precedent Beverage M&A Cross-Check (20x-24x LTM EBITDA, 0% weight since M&A unlikely given KO 20.9% stake)
    # 11: 52-Week Trading Range Reference ($35.43 - $42.59 - $50.17, 0% weight)
    val_rows = [
        (6,  "DCF Analysis — Perpetuity Growth (Mid-Year)", "=DCF!C67", "=DCF!C47", "=DCF!E65", 0.30, "=C6*E6", "5Y UFCF (FY27E-31E); WACC 8.30%, g 3.00% (±50bp WACC / ±25bp g)"),
        (7,  "DCF Analysis — Exit EV/EBITDA (End-of-Year)", "=DCF!C75", "=DCF!C57", "=DCF!E73", 0.20, "=C7*E7", "5Y UFCF + 19.5x FY31E EBITDA discounted at (1+WACC)^5"),
        (8,  "Trading Comps — EV / FY2027E EBITDA", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "=C8*E8", "17.5x–21.5x–25.0x FY27E EBITDA + $4.63B net cash bridge"),
        (9,  "Trading Comps — FY2027E NTM P/E", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.25, "=C9*E9", "22.3x–29.0x–33.5x FY27E split-adjusted diluted EPS"),
        (10, "Precedent Beverage M&A (Cross-Check Only)", "=('Income Statement'!G16*20.0+DCF!C20)/DCF!C13", "=('Income Statement'!G16*22.0+DCF!C20)/DCF!C13", "=('Income Statement'!G16*24.0+DCF!C20)/DCF!C13", 0.00, "=C10*E10", "20x–24x LTM EBITDA takeover cross-check; 0% weight (M&A unlikely)"),
        (11, "52-Week Trading Range (Reference Only)", 35.43, "=DCF!C8", 50.17, 0.00, "=C11*E11", "Split-adjusted 52-week range ($35.43–$50.17); 0% weight"),
    ]
    for r, lbl, lo, ba, hi, wt, wb_f, note in val_rows:
        fdict = {2: F_LINK if str(lo).startswith("=") else F_INPUT,
                 3: F_LINK_B if str(ba).startswith("=") else F_INPUT,
                 4: F_LINK if str(hi).startswith("=") else F_INPUT,
                 5: F_INPUT, 6: F_FORM_B}
        style_row(ws_val, r, lbl, [lo, ba, hi, wt, wb_f], FMT_PX, fdict, F_FORM)
        ws_val.cell(r, 5).number_format = FMT_PCT
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        ws_val.cell(r, 7, note).font = F_NOTE

    # Row 12: Blended 12-Month Target Price (Weighted Sum!)
    style_row(ws_val, 12, "Blended 12-Month Target Price (Weighted Average)",
              ["=SUMPRODUCT(B6:B11,E6:E11)", "=SUMPRODUCT(C6:C11,E6:E11)", "=SUMPRODUCT(D6:D11,E6:E11)", "=SUM(E6:E11)", "=SUM(F6:F11)"],
              FMT_PX, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    ws_val.cell(12, 5).number_format = FMT_PCT
    ws_val.merge_cells("G12:I12")
    ws_val.cell(12, 7, "50% DCF (30% Perpetuity / 20% Exit Mult.) + 50% Comps (25% EV/EBITDA / 25% P/E)").font = F_NOTE

    # Section 2: Investment Recommendation Box (Rows 14-20)
    add_section(ws_val, 14, "2. INVESTMENT RATING & RETURN SUMMARY", max_col=9)
    rec_rows = [
        (15, "Current Share Price (Nov 27, 2026 Close)", "=DCF!C8", FMT_PX, F_LINK_B),
        (16, "12-Month Target Price (Rounded to Nearest $0.50)", "=ROUND(F12*2,0)/2", FMT_PX, F_FORM_B),
        (17, "Implied 12-Month Price Return (%)", "=B16/B15-1", FMT_PCT, F_FORM_B),
        (18, "Dividend Yield (%)", 0.000, FMT_PCT, F_INPUT),
        (19, "Expected 12-Month Total Return (%)", "=B17+B18", FMT_PCT, F_FORM_B),
        (20, "Standardized Investment Rating", '=IF(B19>=0.15,"BUY",IF(B19<=-0.10,"SELL","HOLD"))', "@", F_FORM_B),
    ]
    for r, lbl, val, fmt, fnt in rec_rows:
        style_row(ws_val, r, lbl, [val], fmt=fmt, font_data=fnt, font_label=F_FORM_B,
                  fill=FILL_HI if r in (16, 19, 20) else None,
                  border=B_TOTAL if r == 20 else B_CELL)
        ws_val.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
        if r == 20:
            ws_val.cell(r, 3, "Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%").font = F_NOTE
        elif r == 16:
            ws_val.cell(r, 3, "Unrounded Blended Value shown in Row 12").font = F_NOTE

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 22-27)
    add_section(ws_val, 22, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL)", max_col=9)
    add_col_headers(ws_val, 23, ["Probability", "Implied Target ($)", "Weighted Contrib. ($)", "Implied Return (%)", "Key Scenario Drivers"], "Scenario")
    ws_val.merge_cells("F23:I23")

    sc_val_rows = [
        (24, "Bear Case (Case 1)", "=Scenarios!B48", "=Scenarios!B57", "=B24*C24", "=C24/$B$15-1", "5.3% 5Y Rev CAGR, 53.0% GM, 16.0x Exit / 2.5% g"),
        (25, "Base Case (Case 2)", "=Scenarios!C48", "=Scenarios!C57", "=B25*C25", "=C25/$B$15-1", "8.9% 5Y Rev CAGR, 56.0% GM, 19.5x Exit / 3.0% g"),
        (26, "Bull Case (Case 3)", "=Scenarios!D48", "=Scenarios!D57", "=B26*C26", "=C26/$B$15-1", "11.6% 5Y Rev CAGR, 57.8% GM, 22.5x Exit / 3.5% g"),
    ]
    for r, lbl, prob, tgt, wc, ret, drv in sc_val_rows:
        style_row(ws_val, r, lbl, [prob, tgt, wc, ret], FMT_PX,
                  {2: F_LINK, 3: F_LINK_B, 4: F_FORM, 5: F_FORM}, F_FORM_B if r == 25 else F_FORM)
        ws_val.cell(r, 2).number_format = FMT_PCT
        ws_val.cell(r, 5).number_format = FMT_PCT
        ws_val.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        ws_val.cell(r, 6, drv).font = F_NOTE

    style_row(ws_val, 27, "Probability-Weighted Expected Value",
              ["=SUM(B24:B26)", "=SUM(D24:D26)", "=SUM(D24:D26)", "=C27/$B$15-1"],
              FMT_PX, F_FORM_B, F_FORM_B, fill=FILL_HI, border=B_TOTAL)
    ws_val.cell(27, 2).number_format = FMT_PCT
    ws_val.cell(27, 5).number_format = FMT_PCT
    ws_val.merge_cells("F27:I27")
    ws_val.cell(27, 6, "Cross-check vs. Blended 12M Target Price (Row 16)").font = F_NOTE

    set_widths(ws_val, {1: 42, 2: 14, 3: 15, 4: 15, 5: 14, 6: 16, 7: 20, 8: 18, 9: 18})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved workbook: {output_path} (Case={active_case})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/MNST/models/MNST_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--case", type=int, default=2)
    args = parser.parse_args()
    build_workbook(Path(args.output), active_case=args.case)

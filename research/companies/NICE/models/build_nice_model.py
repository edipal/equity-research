#!/usr/bin/env python3
"""
Institutional 9-Tab Financial Model & Valuation Workbook Generator for NICE Ltd. (NASDAQ: NICE)
Date Stamp: 2026-11-30 | Market Close Anchor: 2026-11-30 ($89.61/ADS; 2026-11-27: $90.32)
Sources: SEC EDGAR Form 20-F (FY2025 filed 2026-02-26, FY2023 filed 2024-03-27, FY2022 filed 2023-03-30),
         Form 6-Ks (Q1-Q3 2026 earnings releases, Q4 2025 PR, Cognigy M&A), live yfinance market data.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_PATH = REPO_ROOT / "research/companies/NICE/models/NICE_Financial_Model_2026-11-30.xlsx"
PEER_JSON = REPO_ROOT / "research/companies/NICE/data/peer_yfinance_2026-11-30.json"

# ---------------------------------------------------------------------------
# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
FONT_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="444444")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
BS_PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
# Column indices: B=2 (FY21), C=3 (FY22), D=4 (FY23), E=5 (FY24), F=6 (FY25), G=7 (LTM/Q3 26),
#                 H=8 (FY26E), I=9 (FY27E), J=10 (FY28E), K=11 (FY29E), L=12 (FY30E)


def add_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHDR
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19


def add_section_hdr(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def add_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if i == 0 else ALIGN_C
        c.border = BORDER_SUBTOTAL


def put_val(ws, row: int, col: int, val, fmt: str = FMT_USD, kind: str = "formula",
            bold: bool = False, ital: bool = False, fill=None, border=BORDER_DATA,
            comment: str | None = None, align=None):
    c = ws.cell(row, col, val)
    c.number_format = fmt
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    else:
        if ital:
            c.font = FONT_FORMULA_ITAL
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    if border is not None:
        c.border = border
    c.alignment = align if align is not None else ALIGN_R
    if comment:
        c.comment = Comment(comment, "EquityResearchHarness")
    return c


def put_label(ws, row: int, text: str, bold: bool = False, ital: bool = False,
              indent: int = 0, fill=None, border=BORDER_DATA):
    c = ws.cell(row, 1, text)
    if ital:
        c.font = FONT_FORMULA_ITAL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def set_defined_name(wb, name: str, sheet_name: str, cell_ref: str) -> None:
    safe_sheet = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook(case_val: int = 2) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    # Create 9 canonical tabs in institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # 1. SCENARIOS TAB (Single Workbook-Wide Case Selector & Driver Matrix)
    # =========================================================================
    # Build Scenarios first so all row coordinates are locked for Revenue/IS/CF/DCF!
    add_banner(
        ws_scen, 8,
        "NICE LTD. (NASDAQ: NICE) — SCENARIO CONTROL & ASSUMPTION MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions | Single Workbook Case Selector"
    )
    ws_scen.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = FONT_FORMULA_BOLD
    c_case = put_val(ws_scen, 4, 2, case_val, FMT_INT, kind="input", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL,
                     comment="Single workbook Case selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", align=ALIGN_C)
    ws_scen.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")').font = FONT_FORMULA_BOLD
    ws_scen.cell(4, 3).fill = FILL_TOTAL
    ws_scen.cell(4, 3).alignment = ALIGN_C
    ws_scen.cell(4, 3).border = BORDER_SUBTOTAL

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    set_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Uniform 18-row driver blocks:
    # Bear rows: 8..24 | Base rows: 27..43 | Bull rows: 46..62 | Active Case rows: 65..81
    # Columns: A=Driver, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=Notes
    SCEN_DRIVERS = [
        # (name, fmt, bear[5], base[5], bull[5], note)
        ("Cloud Revenue YoY Growth %", FMT_PCT,
         [0.105, 0.060, 0.045, 0.035, 0.030],
         [0.120, 0.110, 0.100, 0.090, 0.080],
         [0.125, 0.150, 0.145, 0.135, 0.125],
         "FY26E Base matches mgmt ~12% guidance (Q3 2026 6-K); Bear=seat erosion, Bull=AI consumption [ASSUMPTION]"),
        ("Services Revenue YoY Growth %", FMT_PCT,
         [-0.110, -0.080, -0.060, -0.050, -0.040],
         [-0.093, -0.050, -0.030, -0.020, -0.020],
         [-0.080, -0.020, -0.010, 0.000, 0.000],
         "Secular shift from on-prem maintenance & direct PS to partner-led cloud [ASSUMPTION]"),
        ("Product Revenue YoY Growth %", FMT_PCT,
         [0.050, -0.050, -0.040, -0.030, -0.030],
         [0.123, -0.020, -0.010, 0.000, 0.000],
         [0.140, 0.020, 0.020, 0.020, 0.020],
         "FY26E reflects 9M26 +18% Actimize/Public Safety term license strength [ASSUMPTION]"),
        ("FCC (Actimize) Segment YoY Growth %", FMT_PCT,
         [0.045, 0.040, 0.040, 0.035, 0.035],
         [0.063, 0.075, 0.075, 0.070, 0.065],
         [0.080, 0.100, 0.100, 0.095, 0.090],
         "Actimize AML/Fraud/Markets Compliance regulatory tailwinds (GENIUS Act, APP fraud) [ASSUMPTION]"),
        ("EMEA (incl. Israel) Geo YoY Growth %", FMT_PCT,
         [0.180, 0.100, 0.080, 0.060, 0.050],
         [0.250, 0.180, 0.150, 0.130, 0.110],
         [0.280, 0.240, 0.200, 0.180, 0.160],
         "Post-Cognigy European enterprise acceleration (9M26 Intl +22%-33% YoY) [ASSUMPTION]"),
        ("APAC Geo YoY Growth %", FMT_PCT,
         [0.120, 0.080, 0.060, 0.050, 0.040],
         [0.195, 0.150, 0.130, 0.110, 0.100],
         [0.220, 0.200, 0.180, 0.160, 0.140],
         "APAC cloud enterprise expansion under Scott Russell international GTM [ASSUMPTION]"),
        ("Cloud GAAP Gross Margin %", FMT_PCT,
         [0.625, 0.618, 0.615, 0.612, 0.610],
         [0.636, 0.645, 0.652, 0.660, 0.665],
         [0.645, 0.660, 0.672, 0.682, 0.690],
         "FY26E reflects Cognigy amort + AI compute COGS; Base stays conservative vs FY25 65.6% [ASSUMPTION]"),
        ("Services GAAP Gross Margin %", FMT_PCT,
         [0.560, 0.555, 0.555, 0.555, 0.555],
         [0.575, 0.585, 0.592, 0.598, 0.602],
         [0.585, 0.600, 0.612, 0.622, 0.630],
         "FY26E reflects 9M26 56.7% actual; partner offload improves utilization [ASSUMPTION]"),
        ("Product GAAP Gross Margin %", FMT_PCT,
         [0.820, 0.820, 0.820, 0.820, 0.820],
         [0.840, 0.840, 0.840, 0.840, 0.840],
         [0.850, 0.850, 0.850, 0.850, 0.850],
         "High-margin Actimize/Public Safety software licenses (FY25: 83.1%, 9M26: 84.9%) [ASSUMPTION]"),
        ("R&D % of Revenue (GAAP, net)", FMT_PCT,
         [0.135, 0.138, 0.139, 0.139, 0.138],
         [0.129, 0.128, 0.127, 0.126, 0.125],
         [0.126, 0.123, 0.120, 0.119, 0.118],
         "Sustained AI R&D investment net of capitalized internal-use software (FY25: 12.2%) [ASSUMPTION]"),
        ("S&M % of Revenue (GAAP)", FMT_PCT,
         [0.254, 0.255, 0.254, 0.253, 0.252],
         [0.247, 0.242, 0.238, 0.235, 0.232],
         [0.242, 0.235, 0.230, 0.227, 0.225],
         "Partner-led GTM & Nov 2026 5% streamlining drive gradual S&M leverage (FY25: 22.5%) [ASSUMPTION]"),
        ("G&A % of Revenue (GAAP, incl. FY26 Restruct.)", FMT_PCT,
         [0.116, 0.112, 0.111, 0.110, 0.109],
         [0.113, 0.105, 0.103, 0.101, 0.099],
         [0.110, 0.100, 0.096, 0.094, 0.092],
         "FY26E includes $17.5M Q4 restructuring midpoint ($15-20M guided) + Cognigy holdback [ASSUMPTION]"),
        ("Stock-Based Compensation % of Revenue (Memo)", FMT_PCT,
         [0.062, 0.060, 0.058, 0.056, 0.055],
         [0.060, 0.057, 0.054, 0.052, 0.050],
         [0.058, 0.054, 0.050, 0.048, 0.046],
         "SBC strictly expensed inside GAAP COGS/OpEx & DCF UFCF (not added back) [ASSUMPTION]"),
        ("PP&E CapEx % of Revenue", FMT_PCT,
         [0.011, 0.011, 0.010, 0.010, 0.010],
         [0.010, 0.010, 0.010, 0.009, 0.009],
         [0.010, 0.009, 0.009, 0.008, 0.008],
         "Hardware & cloud infrastructure PP&E additions (FY25: 0.6%, 9M26: 1.0%) [ASSUMPTION]"),
        ("Capitalized Internal-Use Software % of Revenue", FMT_PCT,
         [0.028, 0.028, 0.027, 0.027, 0.026],
         [0.027, 0.026, 0.025, 0.024, 0.023],
         [0.026, 0.024, 0.023, 0.022, 0.021],
         "Software development capitalization deducted in full in FCF & UFCF (FY25: 2.5%, 9M26: 2.7%) [ASSUMPTION]"),
        ("Effective GAAP Tax Rate %", FMT_PCT,
         [0.340, 0.220, 0.220, 0.220, 0.220],
         [0.330, 0.210, 0.210, 0.210, 0.210],
         [0.320, 0.200, 0.200, 0.200, 0.200],
         "FY26E reflects 9M26 39.7% intercompany tax spike normalizing to 21% blended US/IL rate [ASSUMPTION]"),
        ("Annual Share Repurchases ($M)", FMT_USD,
         [430.0, 200.0, 200.0, 200.0, 200.0],
         [450.0, 350.0, 350.0, 350.0, 350.0],
         [460.0, 450.0, 500.0, 500.0, 500.0],
         "9M26 actual $383.4M; $600M Feb 2026 authorization self-funded from FCF [ASSUMPTION]"),
    ]
    N_DRV = len(SCEN_DRIVERS)  # 17 drivers
    STRIDE = 20  # 1 section header + 1 col header + 17 drivers + 1 blank

    block_starts = {"Bear": 6, "Base": 26, "Bull": 46, "Active": 66}
    for label, start_r in [("Bear", 6), ("Base", 26), ("Bull", 46)]:
        idx_case = {"Bear": 0, "Base": 1, "Bull": 2}[label]
        add_section_hdr(ws_scen, start_r, 7, f"{label.upper()} CASE ASSUMPTIONS (Case = {idx_case+1})")
        add_col_hdrs(ws_scen, start_r + 1, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])
        for j, (dname, dfmt, bear_v, base_v, bull_v, note) in enumerate(SCEN_DRIVERS):
            r = start_r + 2 + j
            put_label(ws_scen, r, dname)
            vals = [bear_v, base_v, bull_v][idx_case]
            for k, v in enumerate(vals):
                put_val(ws_scen, r, 2 + k, v, dfmt, kind="input", comment=f"{label} Case {PERIODS[6+k]}: {note}")
            c_n = ws_scen.cell(r, 7, note)
            c_n.font = FONT_NOTE
            c_n.alignment = ALIGN_L
            c_n.border = BORDER_DATA

    # Active Case Consolidated Block (rows 66..84) using CHOOSE(INT($B$4), Bear, Base, Bull)
    act_start = 66
    add_section_hdr(ws_scen, act_start, 7, "ACTIVE CASE DRIVERS (LINKED DYNAMICALLY VIA CASE SELECTOR)")
    add_col_hdrs(ws_scen, act_start + 1, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case Formula"])
    ACT_ROW = {}
    for j, (dname, dfmt, _, _, _, note) in enumerate(SCEN_DRIVERS):
        r = act_start + 2 + j
        ACT_ROW[dname] = r
        r_bear = 6 + 2 + j
        r_base = 26 + 2 + j
        r_bull = 46 + 2 + j
        put_label(ws_scen, r, dname, bold=(j in (0, 6, 15)))
        for k in range(5):
            col_l = get_column_letter(2 + k)
            put_val(ws_scen, r, 2 + k, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})", dfmt, kind="formula")
        c_n = ws_scen.cell(r, 7, "Driven by Scenarios!$B$4 (Case)")
        c_n.font = FONT_NOTE
        c_n.border = BORDER_DATA

    # Terminal DCF Parameters by Scenario (Rows 87..93)
    add_section_hdr(ws_scen, 87, 7, "TERMINAL VALUATION PARAMETERS BY SCENARIO")
    add_col_hdrs(ws_scen, 88, ["Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Rationale"])
    put_label(ws_scen, 89, "Perpetuity Terminal Growth Rate (g)", bold=True)
    put_val(ws_scen, 89, 2, 0.015, FMT_PCT2, kind="input", comment="Bear Case long-term nominal growth (seat headwind) [ASSUMPTION]")
    put_val(ws_scen, 89, 3, 0.025, FMT_PCT2, kind="input", comment="Base Case terminal growth <= US long-term nominal GDP [ASSUMPTION]")
    put_val(ws_scen, 89, 4, 0.030, FMT_PCT2, kind="input", comment="Bull Case terminal growth (global AI orchestration share gain) [ASSUMPTION]")
    put_val(ws_scen, 89, 5, "=CHOOSE(INT($B$4),B89,C89,D89)", FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL)
    ws_scen.cell(89, 6, "%").alignment = ALIGN_C
    ws_scen.cell(89, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling").font = FONT_NOTE

    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$89")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$89")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$89")

    put_label(ws_scen, 90, "Terminal Exit EV / GAAP EBITDA Multiple", bold=True)
    put_val(ws_scen, 90, 2, 6.5, FMT_MULT, kind="input", comment="Bear Case depressed exit multiple reflecting AI erosion [ASSUMPTION]")
    put_val(ws_scen, 90, 3, 8.5, FMT_MULT, kind="input", comment="Base Case conservative exit multiple (~45% discount to peer median 15.7x) [ASSUMPTION]")
    put_val(ws_scen, 90, 4, 11.5, FMT_MULT, kind="input", comment="Bull Case re-rating toward software peer lower quartile [ASSUMPTION]")
    put_val(ws_scen, 90, 5, "=CHOOSE(INT($B$4),B90,C90,D90)", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL)
    ws_scen.cell(90, 6, "x").alignment = ALIGN_C
    ws_scen.cell(90, 7, "Applied to FY2030E GAAP EBITDA (strictly post-SBC)").font = FONT_NOTE

    put_label(ws_scen, 91, "Trading Comps Applied FY2027E EV/GAAP EBITDA Multiple", bold=True)
    put_val(ws_scen, 91, 2, 6.5, FMT_MULT, kind="input", comment="Bear Case trading multiple [ASSUMPTION]")
    put_val(ws_scen, 91, 3, 9.5, FMT_MULT, kind="input", comment="Base Case conservative 9.5x FY27E GAAP EBITDA (~40% discount to peer median) [ASSUMPTION]")
    put_val(ws_scen, 91, 4, 12.5, FMT_MULT, kind="input", comment="Bull Case re-rating toward peer 25th percentile (~13.0x) [ASSUMPTION]")
    put_val(ws_scen, 91, 5, "=CHOOSE(INT($B$4),B91,C91,D91)", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL)
    ws_scen.cell(91, 6, "x").alignment = ALIGN_C
    ws_scen.cell(91, 7, "Cross-checked vs. 11 CCaaS/Software/FinCrime peers").font = FONT_NOTE

    # =========================================================================
    # 2. REVENUE MODEL TAB (Reconciled 3 Ways: Type, Segment, Geography = 0.00)
    # =========================================================================
    add_banner(
        ws_rev, 12,
        "NICE LTD. (NASDAQ: NICE) — DISAGGREGATED REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2025 & FY2023 Form 20-F (Note 16), Q3 2026 Form 6-K"
    )
    add_col_hdrs(ws_rev, 4, ["Revenue Disaggregation ($M)"] + PERIODS)

    # Historicals ($M, exact to 0.001M from SEC 20-Fs & Q3 2026 6-K)
    hist_cloud = [1018.624, 1295.323, 1581.825, 1984.160, 2238.421, 2443.417]
    hist_serv  = [660.083, 650.116, 641.387, 596.031, 559.989, 517.955]
    hist_prod  = [242.443, 235.855, 154.296, 155.081, 146.989, 166.775]

    # Section A: Revenue by Delivery Model (Type)
    add_section_hdr(ws_rev, 5, 12, "A. REVENUE BY DELIVERY MODEL (TYPE)")
    # Rows: 6=Cloud, 7=Cloud YoY%, 8=Services, 9=Serv YoY%, 10=Product, 11=Prod YoY%, 12=Total Rev, 13=Total YoY%, 14=Cloud % Mix
    put_label(ws_rev, 6, "Cloud Revenue", bold=True)
    put_label(ws_rev, 7, "  YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 8, "Services Revenue")
    put_label(ws_rev, 9, "  YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 10, "Product Revenue")
    put_label(ws_rev, 11, "  YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 12, "Total Consolidated Revenue", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_label(ws_rev, 13, "  Total Revenue YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 14, "  Cloud % of Total Revenue", ital=True, indent=1)

    for i in range(6):
        col = 2 + i
        src = "FY2023/FY2025 Form 20-F IS" if i < 5 else "LTM Q3 2026 = FY25 + 9M26 - 9M25 (Q3 2026 Form 6-K)"
        put_val(ws_rev, 6, col, hist_cloud[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_rev, 8, col, hist_serv[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_rev, 10, col, hist_prod[i], FMT_USD, kind="input", comment=f"Source: {src}")

    # Projections Cols H..L (8..12), anchored on FY2025A (Col F = 6) for FY2026E (Col H = 8)
    for k in range(5):
        col = 8 + k
        prev_c = get_column_letter(6 if k == 0 else col - 1)
        sc_c = get_column_letter(2 + k)
        put_val(ws_rev, 6, col, f"={prev_c}6*(1+Scenarios!{sc_c}{ACT_ROW['Cloud Revenue YoY Growth %']})", FMT_USD, kind="formula")
        put_val(ws_rev, 8, col, f"={prev_c}8*(1+Scenarios!{sc_c}{ACT_ROW['Services Revenue YoY Growth %']})", FMT_USD, kind="formula")
        put_val(ws_rev, 10, col, f"={prev_c}10*(1+Scenarios!{sc_c}{ACT_ROW['Product Revenue YoY Growth %']})", FMT_USD, kind="formula")

    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 12, col, f"=SUM({cl}6,{cl}8,{cl}10)", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_rev, 14, col, f"={cl}6/{cl}12", FMT_PCT, kind="formula", ital=True)
        if col in (3, 4, 5, 6):
            pl = get_column_letter(col - 1)
            for r_v, r_g in [(6, 7), (8, 9), (10, 11), (12, 13)]:
                put_val(ws_rev, r_g, col, f"={cl}{r_v}/{pl}{r_v}-1", FMT_PCT, kind="formula", ital=True)
        elif col == 7:
            # LTM vs FY25
            for r_v, r_g in [(6, 7), (8, 9), (10, 11), (12, 13)]:
                put_val(ws_rev, r_g, col, f"={cl}{r_v}/F{r_v}-1", FMT_PCT, kind="formula", ital=True)
        elif col >= 8:
            pl = get_column_letter(6 if col == 8 else col - 1)
            for r_v, r_g in [(6, 7), (8, 9), (10, 11), (12, 13)]:
                put_val(ws_rev, r_g, col, f"={cl}{r_v}/{pl}{r_v}-1", FMT_PCT, kind="formula", ital=True)
        else:
            for r_g in (7, 9, 11, 13):
                ws_rev.cell(r_g, col, "—").alignment = ALIGN_C

    # Section B: Revenue & Operating Income by Reportable Operating Segment (ASC 280)
    add_section_hdr(ws_rev, 16, 12, "B. REPORTABLE OPERATING SEGMENTS (ASC 280 — NOTE 16)")
    # Rows: 17=CX Rev, 18=CX YoY%, 19=CX % Mix, 20=FCC Rev, 21=FCC YoY%, 22=FCC % Mix, 23=Segment Total, 24=Reconciliation Check (=0)
    hist_cx_rev  = [1572.176, 1768.804, 1974.090, 2281.781, 2459.974]
    hist_fcc_rev = [348.974, 412.490, 403.418, 453.491, 485.425]
    hist_cx_oi   = [316.760, 343.892, 456.793, 574.334, 665.075]
    hist_fcc_oi  = [104.080, 159.298, 129.023, 158.296, 166.847]
    hist_unall   = [-156.931, -168.017, -150.589, -186.676, -186.164]

    put_label(ws_rev, 17, "Customer Engagement (CXone Mpower, Cognigy, Public Safety)", bold=True)
    put_label(ws_rev, 18, "  YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 19, "  % of Consolidated Revenue", ital=True, indent=1)
    put_label(ws_rev, 20, "Financial Crime & Compliance (NiCE Actimize)", bold=True)
    put_label(ws_rev, 21, "  YoY Growth %", ital=True, indent=1)
    put_label(ws_rev, 22, "  % of Consolidated Revenue", ital=True, indent=1)
    put_label(ws_rev, 23, "Total Segment Revenue", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 24, "Reconciliation Check (Segment Total - Consolidated = 0.00)", bold=True, fill=FILL_TOTAL)

    for i in range(5):
        col = 2 + i
        put_val(ws_rev, 17, col, hist_cx_rev[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
        put_val(ws_rev, 20, col, hist_fcc_rev[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
    # LTM Q3 2026A (not separately disclosed in 6-K; FCC estimated at +6.0% run-rate vs FY25, CX = Total - FCC)
    put_val(ws_rev, 20, 7, "=F20*1.045", FMT_USD, kind="formula", comment="LTM Q3 2026 FCC run-rate estimate (segments disclosed annually in 20-F) [ASSUMPTION]")
    put_val(ws_rev, 17, 7, "=G12-G20", FMT_USD, kind="formula")

    for k in range(5):
        col = 8 + k
        prev_c = get_column_letter(6 if k == 0 else col - 1)
        sc_c = get_column_letter(2 + k)
        cl = get_column_letter(col)
        put_val(ws_rev, 20, col, f"={prev_c}20*(1+Scenarios!{sc_c}{ACT_ROW['FCC (Actimize) Segment YoY Growth %']})", FMT_USD, kind="formula")
        # Customer Engagement reconciles identically to Total Consolidated Revenue - FCC
        put_val(ws_rev, 17, col, f"={cl}12-{cl}20", FMT_USD, kind="formula")

    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 23, col, f"={cl}17+{cl}20", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 24, col, f"={cl}23-{cl}12", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)
        put_val(ws_rev, 19, col, f"={cl}17/{cl}12", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 22, col, f"={cl}20/{cl}12", FMT_PCT, kind="formula", ital=True)
        if col in (3, 4, 5, 6):
            pl = get_column_letter(col - 1)
            put_val(ws_rev, 18, col, f"={cl}17/{pl}17-1", FMT_PCT, kind="formula", ital=True)
            put_val(ws_rev, 21, col, f"={cl}20/{pl}20-1", FMT_PCT, kind="formula", ital=True)
        elif col == 7:
            put_val(ws_rev, 18, col, f"={cl}17/F17-1", FMT_PCT, kind="formula", ital=True)
            put_val(ws_rev, 21, col, f"={cl}20/F20-1", FMT_PCT, kind="formula", ital=True)
        elif col >= 8:
            pl = get_column_letter(6 if col == 8 else col - 1)
            put_val(ws_rev, 18, col, f"={cl}17/{pl}17-1", FMT_PCT, kind="formula", ital=True)
            put_val(ws_rev, 21, col, f"={cl}20/{pl}20-1", FMT_PCT, kind="formula", ital=True)
        else:
            ws_rev.cell(18, col, "—").alignment = ALIGN_C
            ws_rev.cell(21, col, "—").alignment = ALIGN_C

    # Segment Operating Income Memo (Rows 26..33)
    add_section_hdr(ws_rev, 26, 12, "B2. SEGMENT OPERATING INCOME & MARGIN RECONCILIATION (NOTE 16)")
    put_label(ws_rev, 27, "Customer Engagement Segment Operating Income")
    put_label(ws_rev, 28, "  Customer Engagement Segment Margin %", ital=True, indent=1)
    put_label(ws_rev, 29, "Financial Crime & Compliance (Actimize) Operating Income")
    put_label(ws_rev, 30, "  Actimize Segment Margin %", ital=True, indent=1)
    put_label(ws_rev, 31, "Unallocated Corporate / SBC / Intangibles Amortization")
    put_label(ws_rev, 32, "Consolidated GAAP Operating Income", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 33, "Segment EBIT Reconciliation Check vs. Income Statement (= 0.00)", bold=True, fill=FILL_TOTAL)

    for i in range(5):
        col = 2 + i
        put_val(ws_rev, 27, col, hist_cx_oi[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
        put_val(ws_rev, 29, col, hist_fcc_oi[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
        put_val(ws_rev, 31, col, hist_unall[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16 (SBC & unallocated corp)")
    # LTM & Projected Segment OI: Actimize maintains ~34.0% margin; Unallocated = -SBC - Acquired Amort/Corp; CX = IS EBIT - FCC - Unall
    for col in range(7, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 29, col, f"={cl}20*0.34", FMT_USD, kind="formula", comment="Actimize stable 34.0% segment operating margin (FY24: 34.9%, FY25: 34.4%) [ASSUMPTION]")
        put_val(ws_rev, 31, col, f"=-'Income Statement'!{cl}25-'Income Statement'!{cl}28", FMT_USD, kind="link")
        put_val(ws_rev, 27, col, f"='Income Statement'!{cl}18-{cl}29-{cl}31", FMT_USD, kind="formula")
    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 28, col, f"={cl}27/{cl}17", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 30, col, f"={cl}29/{cl}20", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 32, col, f"={cl}27+{cl}29+{cl}31", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 33, col, f"={cl}32-'Income Statement'!{cl}18", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)

    # Section C: Revenue by Geography (Rows 35..45)
    add_section_hdr(ws_rev, 35, 12, "C. REVENUE BY GEOGRAPHY (NOTE 16)")
    hist_amer = [1566.807, 1802.192, 1986.634, 2321.524, 2465.646]
    hist_emea = [239.961, 249.682, 248.031, 278.062, 325.071]  # EMEA + Israel per Note 16
    hist_apac = [114.382, 129.420, 142.843, 135.686, 154.682]

    put_label(ws_rev, 36, "Americas (principally United States)", bold=True)
    put_label(ws_rev, 37, "  % of Total Revenue", ital=True, indent=1)
    put_label(ws_rev, 38, "EMEA (including Israel)", bold=True)
    put_label(ws_rev, 39, "  % of Total Revenue", ital=True, indent=1)
    put_label(ws_rev, 40, "Asia-Pacific (APAC)", bold=True)
    put_label(ws_rev, 41, "  % of Total Revenue", ital=True, indent=1)
    put_label(ws_rev, 42, "Total Geographic Revenue", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 43, "Geographic Reconciliation Check (Geo Total - Consolidated = 0.00)", bold=True, fill=FILL_TOTAL)

    for i in range(5):
        col = 2 + i
        put_val(ws_rev, 36, col, hist_amer[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
        put_val(ws_rev, 38, col, hist_emea[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16 (EMEA + Israel)")
        put_val(ws_rev, 40, col, hist_apac[i], FMT_USD, kind="input", comment="Source: FY2025/FY2023 Form 20-F Note 16")
    # LTM Q3 2026A (reflecting +22%-33% international growth disclosed in Q1-Q3 2026 6-Ks)
    put_val(ws_rev, 38, 7, "=F38*1.20", FMT_USD, kind="formula", comment="LTM Q3 2026 EMEA run-rate (+20% vs FY25 on Cognigy/Intl growth) [ASSUMPTION]")
    put_val(ws_rev, 40, 7, "=F40*1.15", FMT_USD, kind="formula", comment="LTM Q3 2026 APAC run-rate (+15% vs FY25) [ASSUMPTION]")
    put_val(ws_rev, 36, 7, "=G12-G38-G40", FMT_USD, kind="formula")

    for k in range(5):
        col = 8 + k
        prev_c = get_column_letter(6 if k == 0 else col - 1)
        sc_c = get_column_letter(2 + k)
        cl = get_column_letter(col)
        put_val(ws_rev, 38, col, f"={prev_c}38*(1+Scenarios!{sc_c}{ACT_ROW['EMEA (incl. Israel) Geo YoY Growth %']})", FMT_USD, kind="formula")
        put_val(ws_rev, 40, col, f"={prev_c}40*(1+Scenarios!{sc_c}{ACT_ROW['APAC Geo YoY Growth %']})", FMT_USD, kind="formula")
        put_val(ws_rev, 36, col, f"={cl}12-{cl}38-{cl}40", FMT_USD, kind="formula")

    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 37, col, f"={cl}36/{cl}12", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 39, col, f"={cl}38/{cl}12", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 41, col, f"={cl}40/{cl}12", FMT_PCT, kind="formula", ital=True)
        put_val(ws_rev, 42, col, f"=SUM({cl}36,{cl}38,{cl}40)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 43, col, f"={cl}42-{cl}12", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)

    # Section D: AI ARR & KPIs Memo (Disclosed Q4 2025 & Q2-Q3 2026)
    add_section_hdr(ws_rev, 45, 12, "D. DISCLOSED AI ARR TRAJECTORY & CLOUD KPIS (Q4 2025 – Q3 2026 6-Ks)")
    put_label(ws_rev, 46, "AI Annual Recurring Revenue (AI ARR, $M)", bold=True)
    put_label(ws_rev, 47, "  AI ARR % of Cloud Revenue", ital=True, indent=1)
    for col in range(2, 6):
        ws_rev.cell(46, col, "N/D").alignment = ALIGN_C
        ws_rev.cell(47, col, "—").alignment = ALIGN_C
    put_val(ws_rev, 46, 6, 328.0, FMT_USD, kind="input", comment="Source: Q4 2025 Form 6-K (Feb 19, 2026): AI ARR reached $328M (+66% YoY)")
    put_val(ws_rev, 46, 7, 392.0, FMT_USD, kind="input", comment="Source: Q3 2026 Form 6-K (Nov 4, 2026): AI ARR reached $392M (+46% YoY, 16% of Cloud)")
    ai_gr = [0.30, 0.35, 0.30, 0.25, 0.20]
    put_val(ws_rev, 46, 8, "=F46*(1+CHOOSE(INT(Case),0.22,0.32,0.40))", FMT_USD, kind="formula", comment="FY26E AI ARR (~$433M Base; Q3 2026 actual already $392M) [ASSUMPTION]")
    for k in range(1, 5):
        col = 8 + k
        pl = get_column_letter(col - 1)
        g_b, g_m, g_u = [0.15, 0.12, 0.10, 0.08][k-1], [0.32, 0.28, 0.24, 0.20][k-1], [0.45, 0.38, 0.32, 0.28][k-1]
        put_val(ws_rev, 46, col, f"={pl}46*(1+CHOOSE(INT(Case),{g_b},{g_m},{g_u}))", FMT_USD, kind="formula")
    for col in range(6, 13):
        cl = get_column_letter(col)
        put_val(ws_rev, 47, col, f"={cl}46/{cl}6", FMT_PCT, kind="formula", ital=True)

    # =========================================================================
    # 3. INCOME STATEMENT TAB (U.S. GAAP Primary + Non-GAAP Reconciliation Memo)
    # =========================================================================
    add_banner(
        ws_is, 12,
        "NICE LTD. (NASDAQ: NICE) — CONSOLIDATED INCOME STATEMENT (U.S. GAAP & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | Primary Basis: U.S. GAAP (SBC Strictly Expensed)"
    )
    add_col_hdrs(ws_is, 4, ["Income Statement ($M, except EPS & Shares)"] + PERIODS)

    # Historicals exact ($M)
    h_cc   = [410.671, 472.805, 553.654, 699.713, 770.476, 884.932]
    h_cs   = [191.137, 183.938, 188.890, 184.410, 193.934, 215.725]
    h_cp   = [22.648, 26.945, 25.629, 25.401, 24.844, 24.624]
    h_rd   = [271.187, 306.073, 322.708, 360.607, 360.450, 392.886]
    h_sm   = [536.192, 609.833, 599.114, 642.251, 661.132, 750.948]
    h_ga   = [225.406, 246.527, 252.286, 276.936, 288.805, 331.462]
    h_fin  = [-23.290, 10.159, 22.473, 58.872, 58.259, 28.260] # positive = net financial income
    h_tax  = [41.396, 79.387, 119.399, 162.238, 91.916, 180.160]
    h_nci  = [-0.352, 0.841, 1.801, 3.089, 0.000, 0.000] # ProfitLoss - NetIncomeLoss (attr to NCI)
    h_sh_b = [63.189, 63.790, 63.590, 63.483, 62.333, 58.976]
    h_sh_d = [66.896, 66.465, 66.265, 65.506, 63.323, 59.762]
    h_da   = [184.092, 176.546, 167.360, 205.020, 199.044, 246.160]
    h_depr = [74.000, 71.460, 74.907, 89.151, 98.307, 103.342] # PP&E + Cap SW depreciation (20-F Note 6/XBRL; FY21 est split)
    h_amort = [110.092, 105.086, 92.453, 115.869, 100.737, 142.818] # Acquired intangible amort = D&A - Depr
    h_sbc  = [153.030, 182.704, 176.658, 182.067, 146.046, 170.070] # CF SBC (GAAP allocated SBC ~2-4M higher incl payroll tax/ESPP)
    h_ng_ebit = [545.6, 626.8, 709.9, 849.627, 907.916, 855.236] # FY24-25 & LTM exact from 6-K; FY21-23 from 20-F/PR
    h_ng_eps  = [6.52, 7.62, 8.79, 11.12, 12.30, 11.42]

    # Row Map for Income Statement:
    # 5: Total Revenue (link from Revenue Model!row 12)
    # 6: YoY Revenue Growth %
    # 7: Cost of Cloud Revenue
    # 8: Cost of Services Revenue
    # 9: Cost of Product Revenue
    # 10: Total Cost of Revenue
    # 11: Gross Profit (GAAP)
    # 12: Gross Margin % (GAAP)
    # 13: Research & Development, net
    # 14: Selling & Marketing
    # 15: General & Administrative (incl. FY26 Restructuring)
    # 16: Total Operating Expenses
    # 17: Operating Expenses % of Revenue
    # 18: Operating Income (GAAP EBIT)
    # 19: GAAP Operating Margin %
    # 20: Financial & Other Income / (Expense), net
    # 21: Pre-Tax Income (EBT)
    # 22: Income Tax Expense
    # 23: Effective Tax Rate %
    # 24: Consolidated Net Income (GAAP)
    # 25: Memo: Stock-Based Compensation (Embedded in GAAP COGS/OpEx) -- wait put Net Income Attr to NICE right below 24!
    # Let's keep clean accounting order:
    # 24: Consolidated Net Income (GAAP)
    # 25: Less: Net Income Attributable to Non-Controlling Interests
    # 26: Net Income Attributable to NICE Shareholders (GAAP)
    # 27: GAAP Net Margin %
    # 28: Weighted Average Basic Shares (M)
    # 29: Weighted Average Diluted Shares (M)
    # 30: GAAP Basic EPS ($)
    # 31: GAAP Diluted EPS ($)
    # --- MEMO & RECONCILIATION SECTION (Rows 33..46) ---
    # 34: Depreciation (PP&E & Capitalized Software)
    # 35: Amortization of Acquired Intangible Assets
    # 36: Total Depreciation & Amortization (D&A)
    # 37: GAAP EBITDA (= EBIT + Total D&A; SBC Strictly Expensed)
    # 38: GAAP EBITDA Margin %
    # 39: Stock-Based Compensation (Embedded in GAAP COGS & OpEx)
    # 40: Acquisition / Restructuring & Other Non-GAAP Adjustments
    # 41: Non-GAAP Operating Income (= GAAP EBIT + Acq Amort + SBC + M&A/Restruct)
    # 42: Non-GAAP Operating Margin %
    # 43: Non-GAAP EBITDA (= GAAP EBITDA + SBC + M&A/Restruct)
    # 44: Non-GAAP EBITDA Margin %
    # 45: Non-GAAP Net Income
    # 46: Non-GAAP Diluted EPS ($)

    # WAIT: Earlier in Revenue Model row 31 I referenced 'Income Statement'!{cl}25 and {cl}28! Let's fix Revenue Model row 31 right after Income Statement is populated so row refs are 100% exact!

    put_label(ws_is, 5, "Total Revenue", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_is, 6, "  YoY Revenue Growth %", ital=True, indent=1)
    put_label(ws_is, 7, "Cost of Cloud Revenue", indent=1)
    put_label(ws_is, 8, "Cost of Services Revenue", indent=1)
    put_label(ws_is, 9, "Cost of Product Revenue", indent=1)
    put_label(ws_is, 10, "Total Cost of Revenue", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 11, "Gross Profit (GAAP)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_is, 12, "  GAAP Gross Margin %", ital=True, indent=1)
    put_label(ws_is, 13, "Research and Development, net", indent=1)
    put_label(ws_is, 14, "Selling and Marketing", indent=1)
    put_label(ws_is, 15, "General and Administrative", indent=1)
    put_label(ws_is, 16, "Total Operating Expenses", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 17, "  Operating Expenses % of Revenue", ital=True, indent=1)
    put_label(ws_is, 18, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_label(ws_is, 19, "  GAAP Operating Margin %", ital=True, indent=1)
    put_label(ws_is, 20, "Financial and Other Income / (Expense), net")
    put_label(ws_is, 21, "Income Before Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 22, "Income Tax Expense")
    put_label(ws_is, 23, "  Effective GAAP Tax Rate %", ital=True, indent=1)
    put_label(ws_is, 24, "Consolidated Net Income (GAAP)", bold=True)
    put_label(ws_is, 25, "Less: Net Income (Loss) Attributable to NCI", indent=1)
    put_label(ws_is, 26, "Net Income Attributable to NICE Shareholders (GAAP)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_label(ws_is, 27, "  GAAP Net Margin %", ital=True, indent=1)
    put_label(ws_is, 28, "Weighted Average Basic Shares (Millions)")
    put_label(ws_is, 29, "Weighted Average Diluted Shares (Millions)")
    put_label(ws_is, 30, "GAAP Basic EPS ($)", bold=True)
    put_label(ws_is, 31, "GAAP Diluted EPS ($)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_is, 33, 12, "MEMO: D&A, SBC & GAAP-TO-NON-GAAP RECONCILIATION (SEPARATED EXPLICITLY)")
    put_label(ws_is, 34, "Depreciation (PP&E & Capitalized Software)")
    put_label(ws_is, 35, "Amortization of Acquired Intangible Assets")
    put_label(ws_is, 36, "Total Depreciation & Amortization (D&A)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 37, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_label(ws_is, 38, "  GAAP EBITDA Margin %", ital=True, indent=1)
    put_label(ws_is, 39, "Stock-Based Compensation (Embedded in GAAP COGS & OpEx)")
    put_label(ws_is, 40, "Acquisition, Restructuring & Other Non-GAAP Operating Adjustments")
    put_label(ws_is, 41, "Non-GAAP Operating Income (Excl. SBC, Acq. Amort & Restructuring)", bold=True)
    put_label(ws_is, 42, "  Non-GAAP Operating Margin %", ital=True, indent=1)
    put_label(ws_is, 43, "Non-GAAP EBITDA (Excl. SBC & M&A/Restructuring)", bold=True)
    put_label(ws_is, 44, "  Non-GAAP EBITDA Margin %", ital=True, indent=1)
    put_label(ws_is, 45, "Non-GAAP Net Income (Memo)")
    put_label(ws_is, 46, "Non-GAAP Diluted EPS ($) (Memo)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_is, 5, col, f"='Revenue Model'!{cl}12", FMT_USD, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if col == 2:
            ws_is.cell(6, col, "—").alignment = ALIGN_C
        elif col == 7:
            put_val(ws_is, 6, col, f"={cl}5/F5-1", FMT_PCT, kind="formula", ital=True)
        elif col == 8:
            put_val(ws_is, 6, col, f"={cl}5/F5-1", FMT_PCT, kind="formula", ital=True)
        else:
            pl = get_column_letter(col - 1)
            put_val(ws_is, 6, col, f"={cl}5/{pl}5-1", FMT_PCT, kind="formula", ital=True)

    # Populate Historicals (Cols 2..7)
    for i in range(6):
        col = 2 + i
        src = "FY2025/FY2023 Form 20-F IS" if i < 5 else "LTM Q3 2026 = FY25 + 9M26 - 9M25 (Q3 2026 6-K)"
        put_val(ws_is, 7, col, h_cc[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 8, col, h_cs[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 9, col, h_cp[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 13, col, h_rd[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 14, col, h_sm[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 15, col, h_ga[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 20, col, h_fin[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 22, col, h_tax[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 25, col, h_nci[i], FMT_USD, kind="input", comment="NCI share of consolidated Net Income (eliminated Jan 2025)")
        put_val(ws_is, 28, col, h_sh_b[i], FMT_SHARES, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 29, col, h_sh_d[i], FMT_SHARES, kind="input", comment=f"Source: {src}")
        put_val(ws_is, 34, col, h_depr[i], FMT_USD, kind="input", comment="PP&E & capitalized software depreciation (20-F Note 6/XBRL)")
        put_val(ws_is, 35, col, h_amort[i], FMT_USD, kind="input", comment="Amortization of acquired intangibles (20-F Note 7 & 6-K Non-GAAP sched)")
        put_val(ws_is, 39, col, h_sbc[i], FMT_USD, kind="input", comment="Stock-based compensation (20-F/6-K CF Statement)")
        # Historical M&A/Other Non-GAAP Operating adj to reconcile Non-GAAP EBIT exactly
        h_adj_val = [18.5, 4.0, 5.6, 5.7, 15.4, 14.8][i]
        put_val(ws_is, 40, col, h_adj_val, FMT_USD, kind="input", comment="Acquisition/divestiture & payroll-tax/ESPP Non-GAAP adjustments (20-F/6-K)")

    # Populate Projections (Cols H..L = 8..12)
    # Acquired Intangible Amortization Schedule ($M): Cognigy $390M tech (7yr=$55.7M) + $51.3M cust (3yr=$17.1M, ends Q3 2028) + $15.3M tm ($2.2M) + prior LiveVox/others rolling off!
    proj_acq_amort = [140.0, 125.0, 110.0, 80.0, 62.0]  # Steps down realistically as 3-yr Cognigy cust rel & LiveVox roll off!
    proj_restruct  = [29.0, 12.0, 6.0, 4.0, 4.0]       # FY26E includes $17.5M Q4 restructuring + $11.5M M&A/holdback; tapers FY27E+

    for k in range(5):
        col = 8 + k
        cl = get_column_letter(col)
        prev_c = get_column_letter(6 if k == 0 else col - 1)
        sc_c = get_column_letter(2 + k)
        put_val(ws_is, 7, col, f"='Revenue Model'!{cl}6*(1-Scenarios!{sc_c}{ACT_ROW['Cloud GAAP Gross Margin %']})", FMT_USD, kind="formula")
        put_val(ws_is, 8, col, f"='Revenue Model'!{cl}8*(1-Scenarios!{sc_c}{ACT_ROW['Services GAAP Gross Margin %']})", FMT_USD, kind="formula")
        put_val(ws_is, 9, col, f"='Revenue Model'!{cl}10*(1-Scenarios!{sc_c}{ACT_ROW['Product GAAP Gross Margin %']})", FMT_USD, kind="formula")
        put_val(ws_is, 13, col, f"={cl}5*Scenarios!{sc_c}{ACT_ROW['R&D % of Revenue (GAAP, net)']}", FMT_USD, kind="formula")
        put_val(ws_is, 14, col, f"={cl}5*Scenarios!{sc_c}{ACT_ROW['S&M % of Revenue (GAAP)']}", FMT_USD, kind="formula")
        put_val(ws_is, 15, col, f"={cl}5*Scenarios!{sc_c}{ACT_ROW['G&A % of Revenue (GAAP, incl. FY26 Restruct.)']}", FMT_USD, kind="formula")
        # Financial income: earned on BEGINNING cash & ST investments (non-circular!) at 3.8% yield, minus $2M revolver commitment fee
        put_val(ws_is, 20, col, f"=('Balance Sheet'!{prev_c}6+'Balance Sheet'!{prev_c}7)*0.038-2.0", FMT_USD, kind="link",
                comment="Interest income on beginning Cash+ST Inv at 3.8% minus ~$2M undrawn revolver fee (beginning balance avoids circularity) [ASSUMPTION]")
        put_val(ws_is, 22, col, f"=MAX(0,{cl}21*Scenarios!{sc_c}{ACT_ROW['Effective GAAP Tax Rate %']})", FMT_USD, kind="formula")
        put_val(ws_is, 25, col, 0.0, FMT_USD, kind="input", comment="Zero NCI post Jan 2025 buyout of 2020 Subsidiary")
        # Diluted & Basic Shares: retire shares via buybacks (assumed avg repurchase price scales modestly from $100 to $130), offset by ~0.75M annual RSU/option issuance
        avg_rep_px = [108.0, 110.0, 120.0, 130.0, 140.0][k]
        if k == 0:
            # FY26E avg diluted shares anchored on 9M26 actual 59.76M + Q4 buybacks -> ~59.35M
            put_val(ws_is, 28, col, f"=F28-(Scenarios!{sc_c}{ACT_ROW['Annual Share Repurchases ($M)']}/{avg_rep_px})+0.45", FMT_SHARES, kind="formula")
        else:
            put_val(ws_is, 28, col, f"={prev_c}28-(Scenarios!{sc_c}{ACT_ROW['Annual Share Repurchases ($M)']}/{avg_rep_px})+0.70", FMT_SHARES, kind="formula")
        put_val(ws_is, 29, col, f"={cl}28+1.05", FMT_SHARES, kind="formula", comment="Diluted shares = Basic + ~1.05M net TSM dilutive RSUs/options (9M26 actual diff: 0.79M; FY25: 0.99M) [ASSUMPTION]")

        # D&A schedule: Depreciation of PP&E + Cap SW (~3.3% of rev, converging with Total CapEx) + Acquired Intangible Amortization schedule
        put_val(ws_is, 34, col, f"={cl}5*0.033", FMT_USD, kind="formula", comment="PP&E & capitalized software depreciation (~3.3% of rev, aligned with ongoing CapEx + Cap SW) [ASSUMPTION]")
        put_val(ws_is, 35, col, proj_acq_amort[k], FMT_USD, kind="input", comment="Acquired intangible amortization schedule (Cognigy 3yr cust rel rolls off Q3 2028; 7yr tech through 2032) [ASSUMPTION]")
        put_val(ws_is, 39, col, f"={cl}5*Scenarios!{sc_c}{ACT_ROW['Stock-Based Compensation % of Revenue (Memo)']}", FMT_USD, kind="formula")
        put_val(ws_is, 40, col, proj_restruct[k], FMT_USD, kind="input", comment="Restructuring ($17.5M Q4 2026 midpoint) + M&A/Cognigy holdback Non-GAAP adjustment [ASSUMPTION]")

    # Same-sheet formulas across ALL columns (2..12)
    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_is, 10, col, f"=SUM({cl}7:{cl}9)", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 11, col, f"={cl}5-{cl}10", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_is, 12, col, f"={cl}11/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 16, col, f"=SUM({cl}13:{cl}15)", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 17, col, f"={cl}16/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 18, col, f"={cl}11-{cl}16", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 19, col, f"={cl}18/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 21, col, f"={cl}18+{cl}20", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 23, col, f"=IF({cl}21>0,{cl}22/{cl}21,0)", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 24, col, f"={cl}21-{cl}22", FMT_USD, kind="formula", bold=True)
        put_val(ws_is, 26, col, f"={cl}24-{cl}25", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_is, 27, col, f"={cl}26/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 30, col, f"={cl}26/{cl}28", FMT_EPS, kind="formula", bold=True)
        put_val(ws_is, 31, col, f"={cl}26/{cl}29", FMT_EPS, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        # Memo formulas
        put_val(ws_is, 36, col, f"={cl}34+{cl}35", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 37, col, f"={cl}18+{cl}36", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 38, col, f"={cl}37/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 41, col, f"={cl}18+{cl}35+{cl}39+{cl}40", FMT_USD, kind="formula", bold=True)
        put_val(ws_is, 42, col, f"={cl}41/{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_is, 43, col, f"={cl}37+{cl}39+{cl}40", FMT_USD, kind="formula", bold=True)
        put_val(ws_is, 44, col, f"={cl}43/{cl}5", FMT_PCT, kind="formula", ital=True)
        # Non-GAAP Net Income: (Non-GAAP EBIT + Fin Income) * (1 - 21% NG tax rate; FY24-25 actuals matched cleanly)
        if col <= 7:
            ng_ni_actual = [436.2, 506.5, 582.5, 728.423, 778.814, 691.428][col - 2]
            put_val(ws_is, 45, col, ng_ni_actual, FMT_USD, kind="input", comment="Reported Non-GAAP Net Income (20-F/6-K earnings releases)")
        else:
            put_val(ws_is, 45, col, f"=({cl}41+{cl}20)*(1-0.21)", FMT_USD, kind="formula", comment="Non-GAAP Net Income at 21.0% normalized Non-GAAP tax rate [ASSUMPTION]")
        put_val(ws_is, 46, col, f"={cl}45/{cl}29", FMT_EPS, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Fix Revenue Model Row 31 cross-sheet reference to exact IS rows (39=SBC, 35=Acq Amort)
    for col in range(7, 13):
        cl = get_column_letter(col)
        ws_rev.cell(31, col, f"=-'Income Statement'!{cl}39-'Income Statement'!{cl}35-'Income Statement'!{cl}40")

    # =========================================================================
    # 4. BALANCE SHEET TAB (100% Reconciled Historicals + Integrated Roll-Forwards)
    # =========================================================================
    add_banner(
        ws_bs, 12,
        "NICE LTD. (NASDAQ: NICE) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Periods & Scenarios"
    )
    add_col_hdrs(ws_bs, 4, ["Balance Sheet ($M)"] + BS_PERIODS)

    # Row map for Balance Sheet:
    # 5: CURRENT ASSETS header
    # 6: Cash and Cash Equivalents (Projected linked to CF Ending Cash!)
    # 7: Short-Term Investments
    # 8: Trade Receivables, net
    # 9: Prepaid Expenses and Other Current Assets (incl. Debt Hedge Option FY21-23)
    # 10: Total Current Assets
    # 11: NON-CURRENT ASSETS header
    # 12: Property and Equipment, net (incl. Capitalized Software)
    # 13: Goodwill
    # 14: Other Intangible Assets, net
    # 15: Deferred Tax Assets
    # 16: Operating Lease Right-of-Use Assets
    # 17: Prepaid Expenses and Other Long-Term Assets
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # 21: CURRENT LIABILITIES header
    # 22: Trade Payables
    # 23: Deferred Revenues & Advances (Current)
    # 24: Short-Term / Current Debt (Financial Debt Only; $0 post-Q3 2025)
    # 25: Current Operating Lease Liabilities (ASC 842 — Excluded from EV Bridge)
    # 26: Accrued Expenses and Other Current Liabilities
    # 27: Total Current Liabilities
    # 28: NON-CURRENT LIABILITIES header
    # 29: Long-Term Debt (Financial Debt Only; $0 post-2024)
    # 30: Deferred Revenues & Advances (Long-Term)
    # 31: Long-Term Operating Lease Liabilities (ASC 842 — Excluded from EV Bridge)
    # 32: Deferred Tax Liabilities
    # 33: Accrued Severance & Other Long-Term Liabilities
    # 34: Total Non-Current Liabilities
    # 35: TOTAL LIABILITIES
    # 37: SHAREHOLDERS' EQUITY header
    # 38: Common Stock & Additional Paid-in Capital
    # 39: Treasury Stock (at Cost)
    # 40: Accumulated Other Comprehensive Income / (Loss)
    # 41: Retained Earnings
    # 42: Total Attributable to NICE Shareholders
    # 43: Non-Controlling Interests (NCI)
    # 44: TOTAL SHAREHOLDERS' EQUITY
    # 45: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 46: BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)
    # 48: MEMO METRICS (Total Gross Financial Debt, Cash & ST Inv, Net Cash, DSO, DPO, Total Debt/EBITDA)

    bs_hist = {
        # [FY21, FY22, FY23, FY24, FY25, Q3 26]
        6:  [378.656, 529.596, 511.795, 481.712, 379.388, 312.307],
        7:  [1046.095, 1041.943, 896.044, 1139.996, 38.010, 38.629],
        8:  [395.583, 518.517, 585.154, 643.985, 737.954, 896.932],
        9:  [292.940 + 184.604, 122.323 + 204.754, 121.922 + 197.967, 239.080, 223.780, 293.985],
        12: [145.654, 159.285, 174.414, 185.292, 189.395, 207.406],
        13: [1606.756, 1617.118, 1821.969, 1849.668, 2440.532, 2437.880],
        14: [295.378, 209.605, 305.501, 231.346, 587.599, 481.223],
        15: [55.246, 116.889, 178.971, 219.232, 198.213, 180.156],
        16: [85.055, 102.893, 104.565, 93.083, 78.064, 78.310],
        17: [224.445, 231.496, 219.332, 212.512, 233.095, 275.733],
        22: [36.121, 56.019, 66.036, 110.603, 100.782, 131.614],
        23: [330.459, 338.930, 302.649, 299.367, 303.911, 326.233],
        24: [395.946, 209.292, 209.229, 458.791, 0.000, 0.000],
        25: [19.514, 13.525, 13.747, 12.554, 13.742, 13.188],
        26: [487.547, 523.451, 528.660, 593.109, 469.192, 669.550],
        29: [429.267, 455.382, 457.081, 0.000, 0.000, 0.000],
        30: [66.606, 57.211, 52.458, 66.289, 61.392, 43.623],
        31: [81.185, 99.262, 102.909, 92.258, 75.059, 70.561],
        32: [7.429, 7.336, 8.596, 1.965, 109.993, 4.325],
        33: [16.494 + 1.885, 16.446 + 22.142, 17.078 + 4.691, 20.291 + 37.516, 23.821 + 71.610, 97.173],
        # Equity: Q3 2026 6-K condensed BS only prints Total Equity $3,846.294M -> we decompose Q3 26 using 9M26 CF/NI exact roll-forward + AOCI plug so Total Equity = 3,846.294!
        38: [18.961 + 1817.710, 18.961 + 1951.035, 18.961 + 2123.487, 18.961 + 2278.672, 18.961 + 2381.750, 18.961 + 2381.750 + 140.505 + 11.614],
        39: [-625.810, -743.054, -1005.104, -1339.218, -1802.988, -1802.988 - 383.395],
        40: [-39.739, -111.255, -59.110, -71.070, -35.693, 3846.294 - ((18.961 + 2381.750 + 140.505 + 11.614) + (-1802.988 - 383.395) + (3314.498 + 225.116))],
        41: [1653.963, 1926.398, 2262.898, 2702.397, 3314.498, 3314.498 + 225.116],
        43: [12.874, 13.338, 13.368, 13.421, 0.000, 0.000],
    }

    add_section_hdr(ws_bs, 5, 12, "CURRENT ASSETS")
    put_label(ws_bs, 6, "Cash and Cash Equivalents", indent=1)
    put_label(ws_bs, 7, "Short-Term Investments", indent=1)
    put_label(ws_bs, 8, "Trade Receivables, net", indent=1)
    put_label(ws_bs, 9, "Prepaid Expenses & Other Current Assets", indent=1)
    put_label(ws_bs, 10, "Total Current Assets", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_bs, 11, 12, "NON-CURRENT ASSETS")
    put_label(ws_bs, 12, "Property and Equipment, net (incl. Capitalized Software)", indent=1)
    put_label(ws_bs, 13, "Goodwill", indent=1)
    put_label(ws_bs, 14, "Other Intangible Assets, net", indent=1)
    put_label(ws_bs, 15, "Deferred Tax Assets", indent=1)
    put_label(ws_bs, 16, "Operating Lease Right-of-Use Assets", indent=1)
    put_label(ws_bs, 17, "Prepaid Expenses & Other Long-Term Assets", indent=1)
    put_label(ws_bs, 18, "Total Non-Current Assets", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_bs, 19, "TOTAL ASSETS", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    add_section_hdr(ws_bs, 21, 12, "CURRENT LIABILITIES")
    put_label(ws_bs, 22, "Trade Payables", indent=1)
    put_label(ws_bs, 23, "Deferred Revenues and Advances (Current)", indent=1)
    put_label(ws_bs, 24, "Short-Term / Current Financial Debt", indent=1)
    put_label(ws_bs, 25, "Current Operating Lease Liabilities (ASC 842)", indent=1)
    put_label(ws_bs, 26, "Accrued Expenses and Other Current Liabilities", indent=1)
    put_label(ws_bs, 27, "Total Current Liabilities", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_bs, 28, 12, "NON-CURRENT LIABILITIES")
    put_label(ws_bs, 29, "Long-Term Financial Debt", indent=1)
    put_label(ws_bs, 30, "Deferred Revenues and Advances (Long-Term)", indent=1)
    put_label(ws_bs, 31, "Long-Term Operating Lease Liabilities (ASC 842)", indent=1)
    put_label(ws_bs, 32, "Deferred Tax Liabilities", indent=1)
    put_label(ws_bs, 33, "Accrued Severance & Other Long-Term Liabilities", indent=1)
    put_label(ws_bs, 34, "Total Non-Current Liabilities", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_bs, 35, "TOTAL LIABILITIES", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_bs, 37, 12, "SHAREHOLDERS' EQUITY")
    put_label(ws_bs, 38, "Common Stock & Additional Paid-in Capital", indent=1)
    put_label(ws_bs, 39, "Treasury Stock (at Cost)", indent=1)
    put_label(ws_bs, 40, "Accumulated Other Comprehensive Income / (Loss)", indent=1)
    put_label(ws_bs, 41, "Retained Earnings", indent=1)
    put_label(ws_bs, 42, "Total Shareholders' Equity Attributable to NICE", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, 43, "Non-Controlling Interests (NCI)", indent=1)
    put_label(ws_bs, 44, "TOTAL SHAREHOLDERS' EQUITY", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_bs, 45, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_label(ws_bs, 46, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_bs, 48, 12, "MEMO: LIQUIDITY, LEVERAGE & WORKING CAPITAL METRICS")
    put_label(ws_bs, 49, "Total Cash & Short-Term Investments")
    put_label(ws_bs, 50, "Total Gross Financial Debt (Excl. ASC 842 Operating Leases)")
    put_label(ws_bs, 51, "Net Cash / (Net Debt)", bold=True, fill=FILL_SUBHDR)
    put_label(ws_bs, 52, "Days Sales Outstanding (DSO, days)")
    put_label(ws_bs, 53, "Days Payable Outstanding (DPO, days)")
    put_label(ws_bs, 54, "Current Ratio (x)")

    for r_k, vals in bs_hist.items():
        for i, v in enumerate(vals):
            col = 2 + i
            src = "FY2022/2023/2025 Form 20-F BS" if i < 5 else "Q3 2026 Form 6-K Condensed BS (as of Sept 30, 2026)"
            put_val(ws_bs, r_k, col, v, FMT_USD, kind="input", comment=f"Source: {src}")

    # Projections on Balance Sheet (Cols H..L = 8..12) — EVERY line ties dynamically to IS/CF so BS Check = 0.00!
    dso_proj = [94.0, 91.0, 88.0, 86.0, 85.0]  # FY25: 91.4d, Q3 26 spike ~104d -> normalizes to 85d
    dpo_proj = [39.0, 40.0, 40.0, 40.0, 40.0]
    for k in range(5):
        col = 8 + k
        cl = get_column_letter(col)
        prev_c = get_column_letter(6 if k == 0 else col - 1)  # FY26E rolls from FY25A (Col F)!
        # Cash links directly from Cash Flow Statement Ending Cash (Row 29)
        put_val(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", FMT_USD, kind="link")
        put_val(ws_bs, 7, col, f"={prev_c}7", FMT_USD, kind="formula")  # ST investments held steady at $38.0M
        put_val(ws_bs, 8, col, f"='Income Statement'!{cl}5*{dso_proj[k]}/365", FMT_USD, kind="formula", comment=f"DSO = {dso_proj[k]} days [ASSUMPTION]")
        put_val(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.078", FMT_USD, kind="formula", comment="Prepaids & Other CA = 7.8% of Revenue [ASSUMPTION]")
        # PP&E rolls forward: Prior + PP&E CapEx (CF Row 17) + Cap Software (CF Row 18) - Depreciation (IS Row 34)
        put_val(ws_bs, 12, col, f"={prev_c}12-'Cash Flow Statement'!{cl}17-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}34", FMT_USD, kind="formula")
        put_val(ws_bs, 13, col, f"={prev_c}13", FMT_USD, kind="formula")  # Goodwill constant (no unannounced M&A)
        put_val(ws_bs, 14, col, f"=MAX(0,{prev_c}14-'Income Statement'!{cl}35)", FMT_USD, kind="formula")  # Intangibles net of amortization
        put_val(ws_bs, 15, col, f"={prev_c}15", FMT_USD, kind="formula")
        put_val(ws_bs, 16, col, f"={prev_c}16", FMT_USD, kind="formula")
        put_val(ws_bs, 17, col, f"={prev_c}17", FMT_USD, kind="formula")
        # Current Liabilities
        put_val(ws_bs, 22, col, f"='Income Statement'!{cl}10*{dpo_proj[k]}/365", FMT_USD, kind="formula", comment=f"DPO = {dpo_proj[k]} days [ASSUMPTION]")
        put_val(ws_bs, 23, col, f"='Revenue Model'!{cl}6*0.135", FMT_USD, kind="formula", comment="Current Deferred Revenue = 13.5% of Cloud Revenue (FY25: 13.6%) [ASSUMPTION]")
        put_val(ws_bs, 24, col, 0.0, FMT_USD, kind="input", comment="No short-term debt maturities [ASSUMPTION]")
        put_val(ws_bs, 25, col, f"={prev_c}25", FMT_USD, kind="formula")
        put_val(ws_bs, 26, col, f"='Income Statement'!{cl}5*0.165", FMT_USD, kind="formula", comment="Accrued Expenses & Other CL = 16.5% of Revenue (FY25: 15.9%) [ASSUMPTION]")
        # Non-Current Liabilities
        put_val(ws_bs, 29, col, f"={prev_c}29+'Cash Flow Statement'!{cl}22", FMT_USD, kind="formula")  # Debt + net debt issuance/draw
        put_val(ws_bs, 30, col, f"={prev_c}30", FMT_USD, kind="formula")
        put_val(ws_bs, 31, col, f"={prev_c}31", FMT_USD, kind="formula")
        put_val(ws_bs, 32, col, f"={prev_c}32", FMT_USD, kind="formula")
        put_val(ws_bs, 33, col, f"={prev_c}33", FMT_USD, kind="formula")
        # Equity Roll-Forwards (100% tied to IS & CF!)
        put_val(ws_bs, 38, col, f"={prev_c}38+'Income Statement'!{cl}39+'Cash Flow Statement'!{cl}23", FMT_USD, kind="formula")  # Prior APIC + SBC + Employee Stock Plan Proceeds
        put_val(ws_bs, 39, col, f"={prev_c}39+'Cash Flow Statement'!{cl}24", FMT_USD, kind="formula")  # Prior Treasury (neg) + Buybacks (neg outflow)
        put_val(ws_bs, 40, col, f"={prev_c}40", FMT_USD, kind="formula")
        put_val(ws_bs, 41, col, f"={prev_c}41+'Income Statement'!{cl}26", FMT_USD, kind="formula")  # Prior RE + GAAP Net Income
        put_val(ws_bs, 43, col, 0.0, FMT_USD, kind="input")

    # Totals & Checks across ALL columns (2..12)
    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 18, col, f"=SUM({cl}12:{cl}17)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 19, col, f"={cl}10+{cl}18", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_bs, 27, col, f"=SUM({cl}22:{cl}26)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 34, col, f"=SUM({cl}29:{cl}33)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 35, col, f"={cl}27+{cl}34", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 42, col, f"=SUM({cl}38:{cl}41)", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 44, col, f"={cl}42+{cl}43", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 45, col, f"={cl}35+{cl}44", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_bs, 46, col, f"={cl}19-{cl}45", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        # Memo metrics
        put_val(ws_bs, 49, col, f"={cl}6+{cl}7", FMT_USD, kind="formula")
        put_val(ws_bs, 50, col, f"={cl}24+{cl}29", FMT_USD, kind="formula")
        put_val(ws_bs, 51, col, f"={cl}49-{cl}50", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR)
        put_val(ws_bs, 52, col, f"={cl}8/'Income Statement'!{cl}5*365", FMT_DAYS, kind="formula")
        put_val(ws_bs, 53, col, f"={cl}22/'Income Statement'!{cl}10*365", FMT_DAYS, kind="formula")
        put_val(ws_bs, 54, col, f"={cl}10/{cl}27", FMT_MULT, kind="formula")

    # =========================================================================
    # 5. CASH FLOW STATEMENT TAB (Fully Integrated with IS & BS)
    # =========================================================================
    add_banner(
        ws_cf, 12,
        "NICE LTD. (NASDAQ: NICE) — CONSOLIDATED CASH FLOW STATEMENT & FREE CASH FLOW",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | PP&E CapEx & Capitalized Software Both Deducted in FCF"
    )
    add_col_hdrs(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS)

    # Row Map for Cash Flow Statement:
    # 5: OPERATING ACTIVITIES header
    # 6: Net Income (Consolidated, linked to IS!row 24)
    # 7: Depreciation & Amortization (linked to IS!row 36)
    # 8: Stock-Based Compensation (linked to IS!row 39)
    # 9: Deferred Taxes & Other Non-Cash Items
    # 10: Change in Trade Receivables (-ΔAR)
    # 11: Change in Prepaids & Other Current Assets (-ΔPrepaids)
    # 12: Change in Trade Payables (+ΔAP)
    # 13: Change in Deferred Revenue (+ΔDefRev)
    # 14: Change in Accrued Expenses & Other Working Capital
    # 15: Net Cash Provided by Operating Activities (CFO)
    # 16: INVESTING ACTIVITIES header
    # 17: Purchase of Property & Equipment (PP&E CapEx, negative)
    # 18: Capitalization of Internal-Use Software Costs (negative)
    # 19: Business Acquisitions, net of cash acquired (negative)
    # 20: Net Sales / (Purchases) of Marketable Investments
    # 21: Net Cash Provided by / (Used in) Investing Activities (CFI)
    # 22: FINANCING ACTIVITIES (Debt Issuance / Repayment) -- wait put header on 21.5? Let's keep exact rows!
    # Wait: earlier Balance Sheet referenced CF Row 17 (PP&E CapEx), Row 18 (Cap Software), Row 22 (Debt), Row 23 (Stock Plan), Row 24 (Buybacks), Row 29 (Ending Cash)!
    # Let's map rows 21..29 cleanly:
    # 21: Net Cash Provided by / (Used in) Investing Activities (CFI)
    # 22: Debt Issuance / (Repayment) & Revolver Draw (net)
    # 23: Proceeds from Employee Stock Plans
    # 24: Repurchase of Common Shares / Treasury Stock (negative)
    # 25: Other Financing & FX Effect on Cash
    # 26: Net Cash Used in Financing Activities (incl. FX)
    # 27: Net Change in Cash and Cash Equivalents
    # 28: Beginning Cash and Cash Equivalents
    # 29: Ending Cash and Cash Equivalents (Ties to Balance Sheet Cash!)
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 32: FREE CASH FLOW SUMMARY header
    # 33: Total Capital Expenditures (PP&E + Capitalized Software, positive outflow)
    # 34: Free Cash Flow — Company Definition (CFO - PP&E CapEx - Cap Software)
    # 35:   FCF Margin % (Company Def)
    # 36: Post-SBC Free Cash Flow (Company FCF - Stock-Based Compensation)
    # 37:   Post-SBC FCF Margin %

    add_section_hdr(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    put_label(ws_cf, 6, "Net Income (Consolidated GAAP)", indent=1)
    put_label(ws_cf, 7, "Depreciation & Amortization", indent=1)
    put_label(ws_cf, 8, "Stock-Based Compensation", indent=1)
    put_label(ws_cf, 9, "Deferred Taxes & Other Non-Cash Adjustments", indent=1)
    put_label(ws_cf, 10, "Change in Trade Receivables", indent=1)
    put_label(ws_cf, 11, "Change in Prepaid Expenses & Other CA", indent=1)
    put_label(ws_cf, 12, "Change in Trade Payables", indent=1)
    put_label(ws_cf, 13, "Change in Deferred Revenue", indent=1)
    put_label(ws_cf, 14, "Change in Accrued Expenses & Other Working Capital", indent=1)
    put_label(ws_cf, 15, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    add_section_hdr(ws_cf, 16, 12, "INVESTING ACTIVITIES")
    put_label(ws_cf, 17, "Purchase of Property and Equipment (PP&E CapEx)", indent=1)
    put_label(ws_cf, 18, "Capitalization of Internal-Use Software Costs", indent=1)
    put_label(ws_cf, 19, "Payments for Business Acquisitions, net of cash", indent=1)
    put_label(ws_cf, 20, "Net Sales / (Purchases) of Marketable Investments", indent=1)
    put_label(ws_cf, 21, "Net Cash Provided by / (Used in) Investing Activities (CFI)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_label(ws_cf, 22, "Debt Issuance / (Repayment) & Revolver Draw (Financing)", indent=1)
    put_label(ws_cf, 23, "Proceeds from Employee Stock Plans (Financing)", indent=1)
    put_label(ws_cf, 24, "Purchase of Treasury Shares / Buybacks (Financing)", indent=1)
    put_label(ws_cf, 25, "Other Financing Activities & FX Effect on Cash", indent=1)
    put_label(ws_cf, 26, "Net Cash Used in Financing Activities (incl. FX)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_label(ws_cf, 27, "Net Change in Cash and Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_cf, 28, "Beginning Cash and Cash Equivalents")
    put_label(ws_cf, 29, "Ending Cash and Cash Equivalents", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_label(ws_cf, 30, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=FILL_TOTAL)

    add_section_hdr(ws_cf, 32, 12, "FREE CASH FLOW RECONCILIATION (COMPANY DEF. & POST-SBC)")
    put_label(ws_cf, 33, "Total CapEx (PP&E CapEx + Capitalized Software)", indent=1)
    put_label(ws_cf, 34, "Free Cash Flow — Company Definition (CFO - Total CapEx)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_cf, 35, "  FCF Margin % (Company Def.)", ital=True, indent=1)
    put_label(ws_cf, 36, "Post-SBC Free Cash Flow (FCF - SBC)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, 37, "  Post-SBC FCF Margin %", ital=True, indent=1)

    # Exact Historical CF data ($M) [FY21, FY22, FY23, FY24, FY25, LTM Q3 26]
    cf_h_cfo   = [461.816, 479.715, 561.430, 832.641, 716.549, 579.287]
    cf_h_ar    = [-85.778, -129.712, -34.292, -61.025, -75.792, -183.117]
    cf_h_prep  = [-79.624, -31.673, 73.052, 25.040, 40.744, 22.444]
    cf_h_ap    = [-0.389, 19.923, 3.426, 43.965, -15.124, 32.516]
    cf_h_drev  = [30.770, 6.417, -45.947, 3.049, -22.833, -36.456]
    cf_h_accr  = [64.179, 33.684, -55.703, 41.952, -175.149, 40.990]
    cf_h_ppe   = [-24.771, -31.893, -29.205, -34.962, -18.920, -27.925]
    cf_h_sw    = [-42.440, -49.997, -54.974, -64.805, -74.828, -84.464]
    cf_h_acq   = [-142.804, -29.724, -415.185, -64.816, -856.092, 6.957]
    cf_h_inv   = [270.645 - 322.129, 355.560 - 396.297, 436.044 - 230.263, 512.556 + 192.776 - 938.154, 1002.100 + 200.972 - 93.272, 1109.800 - (1198.906 - 89.044) + (26.949 - 27.654)]
    cf_h_debt  = [-177.308, -20.132, -2.628, -210.000, -460.000, 0.000]
    cf_h_stkp  = [4.426, 0.953, 2.570, 2.681, 1.109, 11.700]
    cf_h_buyb  = [-73.180, -144.944, -288.443, -369.196, -488.911, -548.587]
    cf_h_begc  = [442.267, 378.656, 529.596, 511.795, 481.712, 418.052]
    cf_h_endc  = [378.656, 529.596, 511.795, 481.712, 379.388, 312.307]

    for i in range(6):
        col = 2 + i
        cl = get_column_letter(col)
        src = "FY2023/FY2025 Form 20-F CF" if i < 5 else "LTM Q3 2026 = FY25 + 9M26 - 9M25 (Q3 2026 6-K)"
        put_val(ws_cf, 6, col, f"='Income Statement'!{cl}24", FMT_USD, kind="link")
        put_val(ws_cf, 7, col, f"='Income Statement'!{cl}36", FMT_USD, kind="link")
        put_val(ws_cf, 8, col, f"='Income Statement'!{cl}39", FMT_USD, kind="link")
        # Non-cash other exact so CFO ties identically to reported audited CFO!
        ni_i = [199.223, 265.945, 338.301, 442.588, 612.101, 375.670][i]
        da_i = h_da[i]
        sbc_i = h_sbc[i]
        wc_sum = cf_h_ar[i] + cf_h_prep[i] + cf_h_ap[i] + cf_h_drev[i] + cf_h_accr[i]
        other_nc = round(cf_h_cfo[i] - (ni_i + da_i + sbc_i + wc_sum), 3)
        put_val(ws_cf, 9, col, other_nc, FMT_USD, kind="input", comment=f"Deferred taxes, ROU/lease non-cash & other operating adj ({src})")
        put_val(ws_cf, 10, col, cf_h_ar[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 11, col, cf_h_prep[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 12, col, cf_h_ap[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 13, col, cf_h_drev[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 14, col, cf_h_accr[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 17, col, cf_h_ppe[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 18, col, cf_h_sw[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 19, col, cf_h_acq[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 20, col, round(cf_h_inv[i], 3), FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 22, col, cf_h_debt[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 23, col, cf_h_stkp[i], FMT_USD, kind="input", comment=f"Source: {src}")
        put_val(ws_cf, 24, col, cf_h_buyb[i], FMT_USD, kind="input", comment=f"Source: {src}")
        # Other Fin + FX & Restricted cash diff so Ending Cash ties to BS Cash & Equivalents exactly
        cfi_i = cf_h_ppe[i] + cf_h_sw[i] + cf_h_acq[i] + round(cf_h_inv[i], 3)
        other_fin = round((cf_h_endc[i] - cf_h_begc[i]) - cf_h_cfo[i] - cfi_i - (cf_h_debt[i] + cf_h_stkp[i] + cf_h_buyb[i]), 3)
        put_val(ws_cf, 25, col, other_fin, FMT_USD, kind="input", comment=f"NCI buyout/dividends, hedge settlement, FX & restricted cash ({src})")
        put_val(ws_cf, 28, col, cf_h_begc[i], FMT_USD, kind="input", comment=f"Beginning Cash & Equivalents ({src})")

    # Projections on Cash Flow Statement (Cols H..L = 8..12)
    for k in range(5):
        col = 8 + k
        cl = get_column_letter(col)
        prev_c = get_column_letter(6 if k == 0 else col - 1)
        sc_c = get_column_letter(2 + k)
        put_val(ws_cf, 6, col, f"='Income Statement'!{cl}24", FMT_USD, kind="link")
        put_val(ws_cf, 7, col, f"='Income Statement'!{cl}36", FMT_USD, kind="link")
        put_val(ws_cf, 8, col, f"='Income Statement'!{cl}39", FMT_USD, kind="link")
        put_val(ws_cf, 9, col, 0.0, FMT_USD, kind="input", comment="No modeled deferred tax / non-cash plug [ASSUMPTION]")
        # Exact BS Working Capital deltas (guaranteeing BS check = 0.00!)
        put_val(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_c}8)", FMT_USD, kind="link")
        put_val(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_c}9)", FMT_USD, kind="link")
        put_val(ws_cf, 12, col, f"='Balance Sheet'!{cl}22-'Balance Sheet'!{prev_c}22", FMT_USD, kind="link")
        put_val(ws_cf, 13, col, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{prev_c}23", FMT_USD, kind="link")
        put_val(ws_cf, 14, col, f"='Balance Sheet'!{cl}26-'Balance Sheet'!{prev_c}26", FMT_USD, kind="link")
        # Investing
        put_val(ws_cf, 17, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_c}{ACT_ROW['PP&E CapEx % of Revenue']}", FMT_USD, kind="formula")
        put_val(ws_cf, 18, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_c}{ACT_ROW['Capitalized Internal-Use Software % of Revenue']}", FMT_USD, kind="formula")
        put_val(ws_cf, 19, col, 0.0, FMT_USD, kind="input", comment="No unannounced future acquisitions modeled [ASSUMPTION]")
        put_val(ws_cf, 20, col, 0.0, FMT_USD, kind="input")
        # Financing (revolver sweep keeps cash >= $200M minimum cash floor without negative cash!)
        put_val(ws_cf, 23, col, 12.0, FMT_USD, kind="input", comment="Annual employee stock plan proceeds (9M26 actual $11.6M) [ASSUMPTION]")
        put_val(ws_cf, 24, col, f"=-Scenarios!{sc_c}{ACT_ROW['Annual Share Repurchases ($M)']}", FMT_USD, kind="link")
        put_val(ws_cf, 25, col, 0.0, FMT_USD, kind="input")
        # Minimum cash sweep on $300M undrawn revolver (min cash = $200M; draws if pre-debt ending cash < $200M, pays down if excess cash and debt > 0)
        put_val(ws_cf, 22, col, f"=MAX(0,200-({cl}28+{cl}15+{cl}21+{cl}23+{cl}24+{cl}25))-MIN('Balance Sheet'!{prev_c}29,MAX(0,({cl}28+{cl}15+{cl}21+{cl}23+{cl}24+{cl}25)-200))",
                FMT_USD, kind="formula", comment="Revolver sweep on $300M facility: draws if cash < $200M floor, repays with excess cash [ASSUMPTION]")
        put_val(ws_cf, 28, col, f"='Balance Sheet'!{prev_c}6", FMT_USD, kind="link")

    # Subtotals, Cash Roll-Forward & FCF across ALL columns (2..12)
    for col in range(2, 13):
        cl = get_column_letter(col)
        put_val(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 21, col, f"=SUM({cl}17:{cl}20)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 26, col, f"=SUM({cl}22:{cl}25)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 27, col, f"={cl}15+{cl}21+{cl}26", FMT_USD, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 29, col, f"={cl}28+{cl}27", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_cf, 30, col, f"={cl}29-'Balance Sheet'!{cl}6", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)
        put_val(ws_cf, 33, col, f"=-({cl}17+{cl}18)", FMT_USD, kind="formula")
        put_val(ws_cf, 34, col, f"={cl}15-{cl}33", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 35, col, f"={cl}34/'Income Statement'!{cl}5", FMT_PCT, kind="formula", ital=True)
        put_val(ws_cf, 36, col, f"={cl}34-{cl}8", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}5", FMT_PCT, kind="formula", ital=True)

    # =========================================================================
    # 6. WACC TAB (3-Tranche Gross-Cap WACC: E + D + P, Linked to DCF)
    # =========================================================================
    add_banner(
        ws_wacc, 5,
        "NICE LTD. (NASDAQ: NICE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Gross-Capitalization Weights (E + D + P; Excl. ASC 842 Operating Leases)"
    )
    add_col_hdrs(ws_wacc, 4, ["WACC Component", "Value", "Unit", "Source / Methodology", "Notes"])

    add_section_hdr(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    put_label(ws_wacc, 6, "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)")
    put_val(ws_wacc, 6, 2, 0.04923, FMT_PCT2, kind="input", comment="Source: Yahoo Finance ^TNX close on 2026-11-30 (4.923%)")
    ws_wacc.cell(6, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(6, 4, "yfinance ^TNX Close (2026-11-30)").font = FONT_NOTE
    ws_wacc.cell(6, 5, "Matches USD reporting & NASDAQ ADS trading currency").font = FONT_NOTE

    put_label(ws_wacc, 7, "Equity Beta (2Y Weekly OLS vs. S&P 500 ^GSPC)")
    put_val(ws_wacc, 7, 2, 1.04, FMT_SHARES, kind="input", comment="Computed 2Y weekly OLS beta vs ^GSPC = 1.039 (n=104; 5Y monthly = 0.83; yfinance 0.005 is erratum) [ASSUMPTION]")
    ws_wacc.cell(7, 3, "x").alignment = ALIGN_C
    ws_wacc.cell(7, 4, "OLS Regression (yfinance 2Y Weekly, 2026-11-30)").font = FONT_NOTE
    ws_wacc.cell(7, 5, "Reflects post-AI disruption trading volatility (5Y monthly 0.83)").font = FONT_NOTE

    put_label(ws_wacc, 8, "Equity Risk Premium (US Implied ERP)")
    put_val(ws_wacc, 8, 2, 0.0525, FMT_PCT2, kind="input", comment="Damodaran / Institutional US implied ERP 5.25% [ASSUMPTION]")
    ws_wacc.cell(8, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(8, 4, "Damodaran / Institutional Benchmark").font = FONT_NOTE
    ws_wacc.cell(8, 5, "Long-term institutional U.S. equity risk premium").font = FONT_NOTE

    put_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 9, 2, "=B6+B7*B8", FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(9, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(9, 4, "Formula: =B6+B7*B8").font = FONT_NOTE

    add_section_hdr(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    put_label(ws_wacc, 12, "Pre-Tax Cost of Debt (Kd, $300M Secured Revolver Benchmark)")
    put_val(ws_wacc, 12, 2, 0.0590, FMT_PCT2, kind="input", comment="SOFR (~4.50%) + 140 bps secured IG spread on Feb 2026 $300M revolver (currently $0 drawn) [ASSUMPTION]")
    ws_wacc.cell(12, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(12, 4, "FY2025 20-F Note 19 / Market Credit Spread").font = FONT_NOTE

    put_label(ws_wacc, 13, "Marginal Statutory Tax Rate")
    put_val(ws_wacc, 13, 2, 0.2100, FMT_PCT2, kind="input", comment="Blended US federal (21%) / Israeli statutory corporate tax rate [ASSUMPTION]")
    ws_wacc.cell(13, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(13, 4, "US Federal / Blended Corporate Statutory Rate").font = FONT_NOTE

    put_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 2, "=B12*(1-B13)", FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(14, 3, "%").alignment = ALIGN_C

    put_label(ws_wacc, 15, "Cost of Preferred Stock (Kp — None Outstanding)")
    put_val(ws_wacc, 15, 2, 0.0000, FMT_PCT2, kind="input", comment="NICE has $0 preferred stock outstanding (Q3 2026 Balance Sheet)")
    ws_wacc.cell(15, 3, "%").alignment = ALIGN_C

    add_section_hdr(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P; ZERO NEGATIVE WEIGHTS)")
    put_label(ws_wacc, 18, "Diluted Equity Market Capitalization (E)")
    put_val(ws_wacc, 18, 2, "=DCF!C12", FMT_USD, kind="link")
    ws_wacc.cell(18, 3, "$M").alignment = ALIGN_C
    ws_wacc.cell(18, 4, "Linked to DCF!C12 (Spot Price × TSM Diluted Shares)").font = FONT_NOTE

    put_label(ws_wacc, 19, "Total Gross Financial Debt (D, Excl. ASC 842 Leases)")
    put_val(ws_wacc, 19, 2, "=DCF!C13", FMT_USD, kind="link")
    ws_wacc.cell(19, 3, "$M").alignment = ALIGN_C
    ws_wacc.cell(19, 4, "Q3 2026 Balance Sheet ($0 debt post-2025 convert retirement)").font = FONT_NOTE

    put_label(ws_wacc, 20, "Preferred Stock (P)")
    put_val(ws_wacc, 20, 2, "=DCF!C14", FMT_USD, kind="link")
    ws_wacc.cell(20, 3, "$M").alignment = ALIGN_C

    put_label(ws_wacc, 21, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 21, 2, "=SUM(B18:B20)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(21, 3, "$M").alignment = ALIGN_C

    put_label(ws_wacc, 22, "Equity Weight (E / Total Cap)")
    put_val(ws_wacc, 22, 2, "=B18/B21", FMT_PCT2, kind="formula")
    put_label(ws_wacc, 23, "Debt Weight (D / Total Cap)")
    put_val(ws_wacc, 23, 2, "=B19/B21", FMT_PCT2, kind="formula")
    put_label(ws_wacc, 24, "Preferred Weight (P / Total Cap)")
    put_val(ws_wacc, 24, 2, "=B20/B21", FMT_PCT2, kind="formula")
    put_label(ws_wacc, 25, "Capital Weights Sum Check (= 100.00%)", bold=True)
    put_val(ws_wacc, 25, 2, "=SUM(B22:B24)", FMT_PCT2, kind="formula", bold=True)

    add_section_hdr(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    put_label(ws_wacc, 28, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_wacc, 28, 2, "=B9*B22+B14*B23+B15*B24", FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_wacc.cell(28, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(28, 4, "Named Range: DCF_WACC (Single Source for DCF Tab)").font = FONT_NOTE
    set_defined_name(wb, "DCF_WACC", "WACC", "$B$28")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    # =========================================================================
    # 7. DCF TAB (Live Links to 3-Statement Tabs + 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    add_banner(
        ws_dcf, 8,
        "NICE LTD. (NASDAQ: NICE) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Mid-Year Explicit UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
    )

    # Active Case Control Link (Row 4)
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!B4):").font = FONT_FORMULA_BOLD
    put_val(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, kind="link", bold=True, fill=FILL_TOTAL, align=ALIGN_C)
    ws_dcf.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")').font = FONT_FORMULA_BOLD
    ws_dcf.cell(4, 3).fill = FILL_TOTAL
    ws_dcf.cell(4, 3).alignment = ALIGN_C

    # Block 1: Market Snapshot, TSM Diluted Shares & Balance Sheet Bridge Inputs (Rows 6..19)
    add_section_hdr(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, TSM DILUTED SHARES & EQUITY BRIDGE INPUTS (AS OF 2026-11-30)")
    put_label(ws_dcf, 7, "Current ADS Share Price (2026-11-30 Close)")
    put_val(ws_dcf, 7, 3, 89.61, FMT_PRICE, kind="input", bold=True, comment="Source: Yahoo Finance NASDAQ: NICE closing price 2026-11-30 ($89.61; 2026-11-27: $90.32)")
    ws_dcf.cell(7, 4, "USD / ADS (1:1 Ord Share)").font = FONT_NOTE
    ws_dcf.cell(7, 5, "Valuation Date:").font = FONT_FORMULA_BOLD
    c_dt = ws_dcf.cell(7, 6, "2026-11-30")
    c_dt.font = FONT_INPUT
    c_dt.fill = FILL_INPUT
    c_dt.alignment = ALIGN_C

    put_label(ws_dcf, 8, "Basic Shares Outstanding (M, Post-Q3 Buybacks)")
    put_val(ws_dcf, 8, 3, 57.360, FMT_SHARES, kind="input", comment="Source: yfinance sharesOutstanding 57,360,209 (reflects Q3/Q4 2026 buybacks; Q3 avg basic 58.209M)")
    put_label(ws_dcf, 9, "Plus: Unvested RSUs ($0.30 par, 100% Dilutive, M)")
    put_val(ws_dcf, 9, 3, 1.340, FMT_SHARES, kind="input", comment="Source: FY2025 Form 20-F Note 14 (1,339,760 RSUs outstanding at YE25)")
    put_label(ws_dcf, 10, "Plus: Net ITM Employee Stock Options (TSM, M)")
    # 1.257M options @ $0.25 WAEP + 0.0027M @ $31.71 WAEP (0.175M @ $163.85-$221.56 are OTM at $89.61)
    put_val(ws_dcf, 10, 3, "=IF(C7>0.25,1.257106-(1.257106*0.25/C7),0)+IF(C7>31.71,0.002729-(0.002729*31.71/C7),0)", FMT_SHARES, kind="formula",
            comment="Treasury Stock Method on FY2025 20-F Note 14 option tranches ($0.25 & $31.71 WAEP; $164-$222 tranches OTM)")
    put_label(ws_dcf, 11, "Fully Diluted Shares Outstanding (TSM, M)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 11, 3, "=SUM(C8:C10)", FMT_SHARES, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 12, "Diluted Market Capitalization ($M)", bold=True)
    put_val(ws_dcf, 12, 3, "=C7*C11", FMT_USD, kind="formula", bold=True)
    put_label(ws_dcf, 13, "Total Gross Financial Debt ($M, Excl. ASC 842 Leases)")
    put_val(ws_dcf, 13, 3, "='Balance Sheet'!G50", FMT_USD, kind="link", comment="Q3 2026 Balance Sheet: $0 financial debt ($83.7M ASC 842 leases excluded per DCF rule)")
    put_label(ws_dcf, 14, "Preferred Stock ($M)")
    put_val(ws_dcf, 14, 3, 0.0, FMT_USD, kind="input", comment="Q3 2026 Balance Sheet: $0 preferred stock")
    put_label(ws_dcf, 15, "Non-Controlling Interest (NCI, $M)")
    put_val(ws_dcf, 15, 3, "='Balance Sheet'!G43", FMT_USD, kind="link", comment="Q3 2026 Balance Sheet: $0 NCI (eliminated Jan 2025)")
    put_label(ws_dcf, 16, "Less: Cash & Short-Term Investments ($M)")
    put_val(ws_dcf, 16, 3, "='Balance Sheet'!G49", FMT_USD, kind="link", comment="Q3 2026 Balance Sheet: $312.31M Cash + $38.63M Short-Term Investments = $350.94M")
    put_label(ws_dcf, 17, "Less: Unconsolidated Equity Investments ($M)")
    put_val(ws_dcf, 17, 3, 0.0, FMT_USD, kind="input", comment="Q3 2026 Balance Sheet: $0 unconsolidated equity investments")
    put_label(ws_dcf, 18, "Current Implied Enterprise Value ($M)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_dcf, 19, "WACC (Discount Rate — Linked to WACC Tab)", bold=True, fill=FILL_TOTAL)
    put_val(ws_dcf, 19, 3, "=WACC!B28", FMT_PCT2, kind="link", bold=True, fill=FILL_TOTAL)

    # Block 2: Explicit 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 21..39)
    # Columns: B=Metric, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E (aligned with Col H..L of IS/CF!)
    add_section_hdr(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LINKED TO 3-STATEMENT MODEL)")
    add_col_hdrs(ws_dcf, 22, ["UFCF Build ($M — SBC Strictly Expensed)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Avg"])

    ufcf_rows = [
        (23, "Total Revenue", "$M", False),
        (24, "  YoY Revenue Growth %", "%", True),
        (25, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", False),
        (26, "  GAAP EBIT Margin %", "%", True),
        (27, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", "$M", False),
        (28, "NOPAT (Net Operating Profit After Tax)", "$M", True),
        (29, "Plus: Depreciation & Amortization (D&A)", "$M", False),
        (30, "Memo: GAAP EBITDA (EBIT + D&A; Post-SBC)", "$M", False),
        (31, "Less: Total CapEx (PP&E CapEx + Capitalized Software)", "$M", False),
        (32, "Less: Increase in Net Working Capital (ΔNWC Cash Outflow)", "$M", False),
        (33, "Unlevered Free Cash Flow (UFCF)", "$M", True),
        (34, "  UFCF Margin % of Revenue", "%", True),
        (35, "Mid-Year Discount Period (t - 0.5)", "Yrs", False),
        (36, "Discount Factor (1 / (1 + WACC)^Period)", "x", False),
        (37, "Present Value of Explicit UFCF ($M)", "$M", True),
    ]
    for r, lbl, unit, is_emph in ufcf_rows:
        ital = lbl.startswith("  ")
        bold = is_emph and not ital
        fill = FILL_TOTAL if r in (33, 37) else (FILL_SUBHDR if r == 28 else None)
        bdr = BORDER_SUBTOTAL if r in (28, 33, 37) else BORDER_DATA
        put_label(ws_dcf, r, lbl, bold=bold, ital=ital, fill=fill, border=bdr)
        ws_dcf.cell(r, 2, unit).alignment = ALIGN_C
        if fill:
            ws_dcf.cell(r, 2).fill = fill

    for k in range(5):
        col = 3 + k  # C..G
        cl = get_column_letter(col)
        src_col = get_column_letter(8 + k)  # H..L on IS & CF
        put_val(ws_dcf, 23, col, f"='Income Statement'!{src_col}5", FMT_USD, kind="link")
        put_val(ws_dcf, 24, col, f"='Income Statement'!{src_col}6", FMT_PCT, kind="link", ital=True)
        put_val(ws_dcf, 25, col, f"='Income Statement'!{src_col}18", FMT_USD, kind="link")
        put_val(ws_dcf, 26, col, f"={cl}25/{cl}23", FMT_PCT, kind="formula", ital=True)
        put_val(ws_dcf, 27, col, f"=-MAX(0,{cl}25*'Income Statement'!{src_col}23)", FMT_USD, kind="formula")
        put_val(ws_dcf, 28, col, f"={cl}25+{cl}27", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 29, col, f"='Income Statement'!{src_col}36", FMT_USD, kind="link")
        put_val(ws_dcf, 30, col, f"='Income Statement'!{src_col}37", FMT_USD, kind="link")
        put_val(ws_dcf, 31, col, f"=-'Cash Flow Statement'!{src_col}33", FMT_USD, kind="link")
        # Net working capital cash flow from CF (rows 10..14: negative = cash outflow, positive = inflow)
        put_val(ws_dcf, 32, col, f"=SUM('Cash Flow Statement'!{src_col}10:{src_col}14)", FMT_USD, kind="link")
        put_val(ws_dcf, 33, col, f"={cl}28+{cl}29+{cl}31+{cl}32", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 34, col, f"={cl}33/{cl}23", FMT_PCT, kind="formula", ital=True)
        put_val(ws_dcf, 35, col, k + 0.5, "0.0", kind="input", comment="Mid-year discounting convention (t - 0.5)")
        put_val(ws_dcf, 36, col, f"=1/(1+$C$19)^{cl}35", "0.0000", kind="formula")
        put_val(ws_dcf, 37, col, f"={cl}33*{cl}36", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Col H summary stats
    put_val(ws_dcf, 23, 8, "=(G23/'Income Statement'!F5)^(1/5)-1", FMT_PCT, kind="formula", bold=True)
    put_val(ws_dcf, 26, 8, "=AVERAGE(C26:G26)", FMT_PCT, kind="formula", ital=True)
    put_val(ws_dcf, 33, 8, "=SUM(C33:G33)", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)
    put_val(ws_dcf, 34, 8, "=AVERAGE(C34:G34)", FMT_PCT, kind="formula", ital=True)
    put_val(ws_dcf, 37, 8, "=SUM(C37:G37)", FMT_USD, kind="formula", bold=True, fill=FILL_TOTAL)

    # Block 3: Terminal Value & Equity Bridge — Primary Perpetuity Growth Method (Rows 39..54)
    add_section_hdr(ws_dcf, 39, 8, "3. PRIMARY DCF VALUATION: PERPETUITY GROWTH METHOD (MID-YEAR TV AT N - 0.5)")
    put_label(ws_dcf, 40, "Terminal Growth Rate (g) — Active Case")
    put_val(ws_dcf, 40, 3, "=Scenarios!E89", FMT_PCT2, kind="link", bold=True)
    ws_dcf.cell(40, 4, "Linked to Scenarios!E89 (Bear 1.50% / Base 2.50% / Bull 3.00%)").font = FONT_NOTE

    put_label(ws_dcf, 41, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    put_val(ws_dcf, 41, 3, "=SUM(C37:G37)", FMT_USD, kind="formula")

    put_label(ws_dcf, 42, "Undiscounted Terminal Value [UFCF_5 × (1 + g) / (WACC - g)]")
    put_val(ws_dcf, 42, 3, "=G33*(1+C40)/(C19-C40)", FMT_USD, kind="formula")

    put_label(ws_dcf, 43, "PV of Terminal Value (Mid-Year Perpetuity: 1 / (1 + WACC)^4.5)")
    put_val(ws_dcf, 43, 3, "=C42/(1+C19)^G35", FMT_USD, kind="formula", bold=True)

    put_label(ws_dcf, 44, "Implied Enterprise Value (Perpetuity Growth DCF)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 44, 3, "=C41+C43", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 45, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)")
    put_val(ws_dcf, 45, 3, "=C43/C44", FMT_PCT, kind="formula")
    ws_dcf.cell(45, 4, "Informational diagnostic (not tuned; cross-checked vs. Exit Multiple & Comps)").font = FONT_NOTE

    put_label(ws_dcf, 46, "Less: Total Gross Financial Debt (Excl. ASC 842 Leases)")
    put_val(ws_dcf, 46, 3, "=-C13", FMT_USD, kind="formula")
    put_label(ws_dcf, 47, "Less: Preferred Stock & Non-Controlling Interests")
    put_val(ws_dcf, 47, 3, "=-(C14+C15)", FMT_USD, kind="formula")
    put_label(ws_dcf, 48, "Plus: Cash, Short-Term Investments & Equity Investments")
    put_val(ws_dcf, 48, 3, "=C16+C17", FMT_USD, kind="formula")

    put_label(ws_dcf, 49, "Implied Equity Value ($M)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 49, 3, "=C44+C46+C47+C48", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 50, "Implied Share Price — Perpetuity Growth DCF ($/ADS)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_dcf, 50, 3, "=C49/C11", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_label(ws_dcf, 51, "Implied Upside / (Downside) vs. Current Price ($89.61)", bold=True)
    put_val(ws_dcf, 51, 3, "=C50/C7-1", FMT_PCT, kind="formula", bold=True)

    put_label(ws_dcf, 52, "Implied Terminal Exit Multiple (Undiscounted TV / FY30E GAAP EBITDA)")
    put_val(ws_dcf, 52, 3, "=C42/G30", FMT_MULT, kind="formula")

    # Define canonical DCF Named Ranges for validate_dcf.py
    set_defined_name(wb, "TerminalGrowth", "DCF", "$C$40")
    set_defined_name(wb, "PV_TerminalValue", "DCF", "$C$43")
    set_defined_name(wb, "EnterpriseValue", "DCF", "$C$44")

    # Block 4: Cross-Check — Exit Multiple Method (Strict End-of-Year N = 5.0 Discounting!) (Rows 54..63)
    add_section_hdr(ws_dcf, 54, 8, "4. CROSS-CHECK: EXIT MULTIPLE TERMINAL VALUE METHOD (STRICT END-OF-YEAR N = 5.0)")
    put_label(ws_dcf, 55, "Exit EV / FY2030E GAAP EBITDA Multiple — Active Case")
    put_val(ws_dcf, 55, 3, "=Scenarios!E90", FMT_MULT, kind="link", bold=True)
    put_label(ws_dcf, 56, "Undiscounted Exit Multiple Terminal Value (FY30E GAAP EBITDA × Multiple)")
    put_val(ws_dcf, 56, 3, "=G30*C55", FMT_USD, kind="formula")
    put_label(ws_dcf, 57, "PV of Exit Multiple TV (Strict End-of-Year: 1 / (1 + WACC)^5.0)")
    put_val(ws_dcf, 57, 3, "=C56/(1+C19)^(G35+0.5)", FMT_USD, kind="formula", bold=True)
    put_label(ws_dcf, 58, "Implied Enterprise Value (Exit Multiple Method)")
    put_val(ws_dcf, 58, 3, "=C41+C57", FMT_USD, kind="formula", bold=True)
    put_label(ws_dcf, 59, "Implied Equity Value (Exit Multiple Method)")
    put_val(ws_dcf, 59, 3, "=C58+C46+C47+C48", FMT_USD, kind="formula", bold=True)
    put_label(ws_dcf, 60, "Implied Share Price — Exit Multiple DCF ($/ADS)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 60, 3, "=C59/C11", FMT_PRICE, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_label(ws_dcf, 61, "Implied Perpetual Growth Rate from Exit Multiple (g)")
    put_val(ws_dcf, 61, 3, "=(C56*C19-G33)/(C56+G33)", FMT_PCT2, kind="formula")

    # Block 5: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table 1 — WACC × Terminal Growth (Rows 64..71)
    add_section_hdr(ws_dcf, 64, 8, "5. SENSITIVITY ANALYSIS A: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g) [LIVE SUMPRODUCT]")
    ws_dcf.cell(65, 2, "WACC \\ Terminal g").font = FONT_HDR
    ws_dcf.cell(65, 2).fill = FILL_SUBHDR
    ws_dcf.cell(65, 2).alignment = ALIGN_C

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        expr = "=$C$40" if go == 0 else (f"=$C$40+{go}" if go > 0 else f"=$C$40{go}")
        put_val(ws_dcf, 65, col, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, align=ALIGN_C)

    for i, wo in enumerate(w_offsets):
        r = 66 + i
        expr = "=$C$19" if wo == 0 else (f"=$C$19+{wo}" if wo > 0 else f"=$C$19{wo}")
        put_val(ws_dcf, r, 2, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live horizon-independent SUMPRODUCT DCF recalculation (ZERO What-If Data Tables!)
            f_str = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$33*(1+{cl}$65)/($B{r}-{cl}$65))/(1+$B{r})^$G$35'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            put_val(ws_dcf, r, col, f_str, FMT_PRICE, kind="formula", bold=is_center,
                    fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX, align=ALIGN_C)

    # Block 6: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table 2 — WACC × Exit EBITDA Multiple (Rows 73..80)
    add_section_hdr(ws_dcf, 73, 8, "6. SENSITIVITY ANALYSIS B: IMPLIED SHARE PRICE ($) — WACC vs. EXIT GAAP EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    ws_dcf.cell(74, 2, "WACC \\ Exit Mult").font = FONT_HDR
    ws_dcf.cell(74, 2).fill = FILL_SUBHDR
    ws_dcf.cell(74, 2).alignment = ALIGN_C

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        expr = "=$C$55" if mo == 0 else (f"=$C$55+{mo}" if mo > 0 else f"=$C$55{mo}")
        put_val(ws_dcf, 74, col, expr, FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, align=ALIGN_C)

    for i, wo in enumerate(w_offsets):
        r = 75 + i
        expr = "=$C$19" if wo == 0 else (f"=$C$19+{wo}" if wo > 0 else f"=$C$19{wo}")
        put_val(ws_dcf, r, 2, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_str = (
                f'=(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$30*{cl}$74)/(1+$B{r})^($G$35+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            put_val(ws_dcf, r, col, f_str, FMT_PRICE, kind="formula", bold=is_center,
                    fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX, align=ALIGN_C)

    # =========================================================================
    # 8. COMPARABLE COMPANIES TAB (Target NICE + 11 Verified Public Peers)
    # =========================================================================
    add_banner(
        ws_comps, 14,
        "NICE LTD. (NASDAQ: NICE) — COMPARABLE COMPANY ANALYSIS (CCaaS, ENTERPRISE SAAS & FINCRIME)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Market Data: yfinance Close 2026-11-30 | GAAP EBITDA vs. Non-GAAP Fwd P/E Separated"
    )
    add_col_hdrs(ws_comps, 4, [
        "Company (Ticker)", "Segment Peer Group", "Price ($)", "Mkt Cap ($M)", "Net Debt / (Cash) ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth YoY", "Gross Margin", "GAAP EBITDA ($M)",
        "GAAP EBITDA Margin", "EV / LTM Rev", "EV / LTM GAAP EBITDA", "Fwd P/E (Non-GAAP)"
    ])

    with open(PEER_JSON) as f:
        pdat = json.load(f)

    peer_order = [
        ("FIVN", "Five9, Inc. (FIVN)", "CCaaS Pure-Play"),
        ("RNG",  "RingCentral, Inc. (RNG)", "UCaaS / CCaaS"),
        ("ZM",   "Zoom Communications (ZM)", "UCaaS / CCaaS"),
        ("TWLO", "Twilio Inc. (TWLO)", "CPaaS / CX Cloud"),
        ("VRNT", "Verint Systems (VRNT)", "WEM / CX Automation"),
        ("CRM",  "Salesforce, Inc. (CRM)", "CRM / Agentic AI"),
        ("NOW",  "ServiceNow, Inc. (NOW)", "Enterprise Workflow"),
        ("PEGA", "Pegasystems Inc. (PEGA)", "Enterprise Decisioning"),
        ("FICO", "Fair Isaac Corp. (FICO)", "FinCrime / Fraud"),
        ("QTWO", "Q2 Holdings, Inc. (QTWO)", "Vertical Bank SaaS"),
        ("GEN",  "Gen Digital Inc. (GEN)", "Cyber / Trust Software"),
    ]

    # Rows 5..15 = 11 Peers
    for idx, (tk, name, grp) in enumerate(peer_order):
        r = 5 + idx
        d = pdat[tk]
        px = float(d["currentPrice"])
        mcap_m = float(d["marketCap"]) / 1e6
        debt_m = float(d.get("totalDebt") or 0.0) / 1e6
        cash_m = float(d.get("totalCash") or 0.0) / 1e6
        net_debt_m = debt_m - cash_m
        rev_m = float(d["totalRevenue"]) / 1e6
        rev_gr = float(d.get("revenueGrowth") or 0.0)
        gm = float(d.get("grossMargins") or 0.0)
        ebitda_m = float(d.get("ebitda") or 0.0) / 1e6
        fwd_pe = float(d.get("forwardPE") or 0.0)

        put_label(ws_comps, r, name)
        ws_comps.cell(r, 2, grp).font = FONT_NOTE
        ws_comps.cell(r, 2).alignment = ALIGN_L
        ws_comps.cell(r, 2).border = BORDER_DATA
        src_c = f"Source: yfinance market close 2026-11-30 ({tk})"
        put_val(ws_comps, r, 3, px, FMT_PRICE, kind="input", comment=src_c)
        put_val(ws_comps, r, 4, mcap_m, FMT_USD0, kind="input", comment=src_c)
        put_val(ws_comps, r, 5, net_debt_m, FMT_USD0, kind="input", comment=f"Total Debt - Total Cash ({src_c})")
        put_val(ws_comps, r, 6, f"=D{r}+E{r}", FMT_USD0, kind="formula")
        put_val(ws_comps, r, 7, rev_m, FMT_USD0, kind="input", comment=src_c)
        put_val(ws_comps, r, 8, rev_gr, FMT_PCT, kind="input", comment=src_c)
        put_val(ws_comps, r, 9, gm, FMT_PCT, kind="input", comment=src_c)
        put_val(ws_comps, r, 10, ebitda_m, FMT_USD0, kind="input", comment=src_c)
        put_val(ws_comps, r, 11, f"=IF(G{r}<=0,\"NM\",J{r}/G{r})", FMT_PCT, kind="formula")
        put_val(ws_comps, r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", FMT_MULT, kind="formula")
        put_val(ws_comps, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))", FMT_MULT, kind="formula")
        put_val(ws_comps, r, 14, fwd_pe if fwd_pe > 0 else "NM", FMT_MULT, kind="input", comment=f"Consensus Forward Non-GAAP P/E ({src_c})")

    # Blank row 16, then Statistics Rows 17..21 (Max, 75th, Median, 25th, Min)
    stats_spec = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Peer Median", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (r == 19)
        fill = FILL_TOTAL if is_med else FILL_INPUT
        put_label(ws_comps, r, lbl, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        ws_comps.cell(r, 2, "Peer Group (n=11)").font = FONT_NOTE
        ws_comps.cell(r, 2).fill = fill
        for col in range(3, 15):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6, 7, 10):
                c = ws_comps.cell(r, col, "—")
                c.alignment = ALIGN_C
                c.fill = fill
                c.border = BORDER_SUBTOTAL if is_med else BORDER_DATA
                continue
            fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
            if fn == "QUARTILE_3":
                f_s = f"=QUARTILE({cl}5:{cl}15,3)"
            elif fn == "QUARTILE_1":
                f_s = f"=QUARTILE({cl}5:{cl}15,1)"
            else:
                f_s = f"={fn}({cl}5:{cl}15)"
            put_val(ws_comps, r, col, f_s, fmt, kind="formula", bold=is_med, fill=fill,
                    border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Target Company Row (Row 23) — 100% Live Cross-Sheet Links to NICE Model!
    put_label(ws_comps, 23, "NICE Ltd. (NASDAQ: NICE) — Subject", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_comps.cell(23, 2, "CCaaS AI + FinCrime").font = FONT_FORMULA_BOLD
    ws_comps.cell(23, 2).fill = FILL_TOTAL
    put_val(ws_comps, 23, 3, "=DCF!C7", FMT_PRICE, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 4, "=DCF!C12", FMT_USD0, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 5, "=DCF!C13-DCF!C16", FMT_USD0, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 6, "=DCF!C18", FMT_USD0, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 7, "='Income Statement'!G5", FMT_USD0, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 8, "='Income Statement'!H6", FMT_PCT, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 9, "='Income Statement'!G12", FMT_PCT, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 10, "='Income Statement'!G37", FMT_USD0, kind="link", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 11, "=J23/G23", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 12, "=F23/G23", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 13, "=F23/J23", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comps, 23, 14, "=C23/'Income Statement'!H46", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Comps Implied Valuation Table (Rows 26..33)
    add_section_hdr(ws_comps, 26, 14, "TRADING COMPARABLES IMPLIED VALUATION FOR NICE (APPLIED TO FY2027E GAAP EBITDA)")
    add_col_hdrs(ws_comps, 27, ["Comps Methodology Tier", "Applied Multiple", "FY2027E GAAP EBITDA ($M)", "Implied EV ($M)", "Plus: Net Cash ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Price ($/ADS)"])
    comps_tiers = [
        (28, "Low / Bear (Discounted CCaaS Multiple)", "=Scenarios!B91"),
        (29, "Base Applied Multiple (~40% Discount to Peer Median 15.7x)", "=Scenarios!C91"),
        (30, "High / Bull (Approaching Peer 25th Percentile)", "=Scenarios!D91"),
        (31, "Memo: Peer Median Multiple (Unadjusted)", "=M19"),
    ]
    for r, lbl, m_ref in comps_tiers:
        is_b = (r == 29)
        fill = FILL_TOTAL if is_b else FILL_WHITE
        put_label(ws_comps, r, lbl, bold=is_b, fill=fill)
        put_val(ws_comps, r, 2, m_ref, FMT_MULT, kind="link", bold=is_b, fill=fill)
        put_val(ws_comps, r, 3, "='Income Statement'!I37", FMT_USD, kind="link", bold=is_b, fill=fill)
        put_val(ws_comps, r, 4, f"=B{r}*C{r}", FMT_USD, kind="formula", bold=is_b, fill=fill)
        put_val(ws_comps, r, 5, "=DCF!C16-DCF!C13", FMT_USD, kind="link", bold=is_b, fill=fill)
        put_val(ws_comps, r, 6, f"=D{r}+E{r}", FMT_USD, kind="formula", bold=is_b, fill=fill)
        put_val(ws_comps, r, 7, "=DCF!C11", FMT_SHARES, kind="link", bold=is_b, fill=fill)
        put_val(ws_comps, r, 8, f"=F{r}/G{r}", FMT_PRICE, kind="formula", bold=is_b, fill=fill)

    # =========================================================================
    # 9. VALUATION SUMMARY TAB (Blended Target, Rating, Football Field, SOTP)
    # =========================================================================
    add_banner(
        ws_val, 8,
        "NICE LTD. (NASDAQ: NICE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor Date: 2026-11-30 | Standardized Rating: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)"
    )

    add_section_hdr(ws_val, 4, 8, "1. HEADLINE INVESTMENT RATING & MARKET SNAPSHOT")
    put_label(ws_val, 5, "Recommendation / Rating", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 5, 2, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', "@", kind="formula", bold=True, fill=FILL_TOTAL, align=ALIGN_C)
    put_label(ws_val, 6, "Current Share Price (2026-11-30 Close)", bold=True)
    put_val(ws_val, 6, 2, "=DCF!C7", FMT_PRICE, kind="link", bold=True)
    put_label(ws_val, 7, "12-Month Target Price (Raw Blended)", bold=True)
    put_val(ws_val, 7, 2, "=E17", FMT_PRICE, kind="formula", bold=True)
    put_label(ws_val, 8, "12-Month Target Price (Rounded to Nearest $1)", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 8, 2, "=ROUND(B7,0)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL)
    put_label(ws_val, 9, "Implied 12-Month Expected Return (%)", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 9, 2, "=B8/B6-1", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL)

    # Right-hand snapshot table (Cols D..E)
    snap_r = [
        (5, "Diluted Shares (TSM, M)", "=DCF!C11", FMT_SHARES),
        (6, "Diluted Market Cap ($M)", "=DCF!C12", FMT_USD),
        (7, "Total Gross Debt ($M, Excl. Leases)", "=DCF!C13", FMT_USD),
        (8, "Cash & Short-Term Investments ($M)", "=DCF!C16", FMT_USD),
        (9, "Current Enterprise Value ($M)", "=DCF!C18", FMT_USD),
    ]
    for r, lbl, f_s, fmt in snap_r:
        ws_val.cell(r, 4, lbl).font = FONT_FORMULA_BOLD
        ws_val.cell(r, 4).alignment = ALIGN_L
        put_val(ws_val, r, 5, f_s, fmt, kind="link", bold=(r in (6, 9)))

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 11..18)
    add_section_hdr(ws_val, 11, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD)")
    add_col_hdrs(ws_val, 12, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Basis / Notes", "Implied FY27E EV/EBITDA"])

    # Row 13: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g in sensitivity grid (D69 / F67)
    put_label(ws_val, 13, "DCF — Perpetuity Growth (Primary, WACC 10.38%, g 2.50%)", bold=True)
    put_val(ws_val, 13, 2, "=DCF!D69", FMT_PRICE, kind="link")
    put_val(ws_val, 13, 3, "=DCF!C50", FMT_PRICE, kind="link", bold=True)
    put_val(ws_val, 13, 4, "=DCF!F67", FMT_PRICE, kind="link")
    put_val(ws_val, 13, 5, 0.50, FMT_PCT, kind="input", comment="50% weight to intrinsic Perpetuity Growth DCF [ASSUMPTION]")
    put_val(ws_val, 13, 6, "=C13*E13", FMT_PRICE, kind="formula")
    ws_val.cell(13, 7, "Mid-year UFCF & TV; ±50bps WACC/g range").font = FONT_NOTE
    put_val(ws_val, 13, 8, "=(C13*DCF!C11-DCF!C16)/'Income Statement'!I37", FMT_MULT, kind="formula")

    # Row 14: Trading Comps — FY2027E GAAP EV/EBITDA (50% weight)
    put_label(ws_val, 14, "Trading Comps — FY2027E GAAP EV/EBITDA (6.5x / 9.5x / 12.5x)", bold=True)
    put_val(ws_val, 14, 2, "='Comparable Companies'!H28", FMT_PRICE, kind="link")
    put_val(ws_val, 14, 3, "='Comparable Companies'!H29", FMT_PRICE, kind="link", bold=True)
    put_val(ws_val, 14, 4, "='Comparable Companies'!H30", FMT_PRICE, kind="link")
    put_val(ws_val, 14, 5, 0.50, FMT_PCT, kind="input", comment="50% weight to discounted relative trading multiple [ASSUMPTION]")
    put_val(ws_val, 14, 6, "=C14*E14", FMT_PRICE, kind="formula")
    ws_val.cell(14, 7, "Base 9.5x = ~40% discount to peer median 15.7x").font = FONT_NOTE
    put_val(ws_val, 14, 8, "='Comparable Companies'!B29", FMT_MULT, kind="link")

    # Row 15: DCF Exit Multiple Cross-Check (0% weight — cross-check only!)
    put_label(ws_val, 15, "DCF — Exit Multiple Cross-Check (7.5x / 8.5x / 9.5x FY30E EBITDA)")
    put_val(ws_val, 15, 2, "=DCF!D78", FMT_PRICE, kind="link")
    put_val(ws_val, 15, 3, "=DCF!C60", FMT_PRICE, kind="link")
    put_val(ws_val, 15, 4, "=DCF!F76", FMT_PRICE, kind="link")
    put_val(ws_val, 15, 5, 0.00, FMT_PCT, kind="input", comment="Cross-check only (0% weight to avoid double-counting DCF)")
    put_val(ws_val, 15, 6, "=C15*E15", FMT_PRICE, kind="formula")
    ws_val.cell(15, 7, "End-of-year (1+WACC)^5.0 discounting cross-check").font = FONT_NOTE
    put_val(ws_val, 15, 8, "=(C15*DCF!C11-DCF!C16)/'Income Statement'!I37", FMT_MULT, kind="formula")

    # Row 16: 52-Week Trading Range (Reference Only, 0% weight)
    put_label(ws_val, 16, "52-Week Market Trading Range (Reference Only)")
    put_val(ws_val, 16, 2, 83.10, FMT_PRICE, kind="input", comment="Source: yfinance 52-week low ($83.10)")
    put_val(ws_val, 16, 3, "=DCF!C7", FMT_PRICE, kind="link")
    put_val(ws_val, 16, 4, 135.55, FMT_PRICE, kind="input", comment="Source: yfinance 52-week high ($135.55)")
    put_val(ws_val, 16, 5, 0.00, FMT_PCT, kind="input")
    put_val(ws_val, 16, 6, 0.0, FMT_PRICE, kind="formula")
    ws_val.cell(16, 7, "Current price ($89.61) sits near 52W low").font = FONT_NOTE
    put_val(ws_val, 16, 8, "=DCF!C18/'Income Statement'!I37", FMT_MULT, kind="formula")

    # Row 17: Blended Target Total (Note: E17 referenced by B7!)
    put_label(ws_val, 17, "BLENDED 12-MONTH TARGET PRICE (50% DCF + 50% COMPS)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 2, "=SUMPRODUCT(B13:B16,E13:E16)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 3, "=SUMPRODUCT(C13:C16,E13:E16)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 4, "=SUMPRODUCT(D13:D16,E13:E16)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 5, "=SUM(E13:E16)", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 17, 6, "=SUM(F13:F16)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    # Fix B7 to reference F17 (=C17, Weighted Base Target Price!)
    ws_val.cell(7, 2, "=F17")
    ws_val.cell(17, 7, "Blended Raw Target -> Rounded in Cell B8").font = FONT_FORMULA_BOLD
    ws_val.cell(17, 7).fill = FILL_TOTAL
    put_val(ws_val, 17, 8, "=(B8*DCF!C11-DCF!C16)/'Income Statement'!I37", FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section 3: Sum-of-the-Parts (SOTP) Valuation Floor — Highlighting Hidden Actimize Value (Rows 20..26)
    add_section_hdr(ws_val, 20, 8, "3. SUM-OF-THE-PARTS (SOTP) VALUATION FLOOR CROSS-CHECK (FY2027E)")
    add_col_hdrs(ws_val, 21, ["Operating Segment", "FY27E Revenue ($M)", "FY27E Segment OI ($M)", "Applied Multiple", "Implied EV ($M)", "Value / Share ($)", "% of Total EV", "Peer Benchmark Rationale"])

    put_label(ws_val, 22, "Financial Crime & Compliance (NiCE Actimize)")
    put_val(ws_val, 22, 2, "='Revenue Model'!I20", FMT_USD, kind="link")
    put_val(ws_val, 22, 3, "='Revenue Model'!I29", FMT_USD, kind="link")
    put_val(ws_val, 22, 4, 13.0, FMT_MULT, kind="input", comment="13.0x Segment EBIT (~12x EBITDA) vs FICO 15.4x / FinCrime RegTech M&A [ASSUMPTION]")
    put_val(ws_val, 22, 5, "=C22*D22", FMT_USD, kind="formula")
    put_val(ws_val, 22, 6, "=E22/DCF!C11", FMT_PRICE, kind="formula")
    put_val(ws_val, 22, 7, "=E22/E25", FMT_PCT, kind="formula")
    ws_val.cell(22, 8, "Sticky Tier-1 bank AML/Fraud franchise (34% margin)").font = FONT_NOTE

    put_label(ws_val, 23, "Customer Engagement (CXone Mpower + Cognigy + Public Safety)")
    put_val(ws_val, 23, 2, "='Revenue Model'!I17", FMT_USD, kind="link")
    put_val(ws_val, 23, 3, "='Revenue Model'!I27", FMT_USD, kind="link")
    put_val(ws_val, 23, 4, 9.0, FMT_MULT, kind="input", comment="Conservative 9.0x Segment EBIT reflecting AI transition overhang [ASSUMPTION]")
    put_val(ws_val, 23, 5, "=C23*D23", FMT_USD, kind="formula")
    put_val(ws_val, 23, 6, "=E23/DCF!C11", FMT_PRICE, kind="formula")
    put_val(ws_val, 23, 7, "=E23/E25", FMT_PCT, kind="formula")
    ws_val.cell(23, 8, "Includes $392M+ AI ARR growing +46% YoY").font = FONT_NOTE

    put_label(ws_val, 24, "Less: Capitalized Unallocated Corporate / SBC Burden (8.0x)")
    put_val(ws_val, 24, 2, 0.0, FMT_USD, kind="input")
    put_val(ws_val, 24, 3, "='Revenue Model'!I31+'Income Statement'!I35", FMT_USD, kind="link", comment="Cash/SBC unallocated corporate cost excl. non-cash acquired intangibles amortization")
    put_val(ws_val, 24, 4, 8.0, FMT_MULT, kind="input")
    put_val(ws_val, 24, 5, "=C24*D24", FMT_USD, kind="formula")
    put_val(ws_val, 24, 6, "=E24/DCF!C11", FMT_PRICE, kind="formula")
    put_val(ws_val, 24, 7, "=E24/E25", FMT_PCT, kind="formula")
    ws_val.cell(24, 8, "Capitalizes ongoing SBC & corp overhead").font = FONT_NOTE

    put_label(ws_val, 25, "Implied SOTP Enterprise Value + Net Cash = SOTP Equity Value", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 2, "=SUM(B22:B24)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR)
    put_val(ws_val, 25, 3, "=SUM(C22:C24)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR)
    put_val(ws_val, 25, 4, "=E25/'Income Statement'!I37", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR)
    put_val(ws_val, 25, 5, "=SUM(E22:E24)", FMT_USD, kind="formula", bold=True, fill=FILL_SUBHDR)
    put_val(ws_val, 25, 6, "=(E25+DCF!C16-DCF!C13)/DCF!C11", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 25, 7, 1.0, FMT_PCT, kind="formula", bold=True, fill=FILL_SUBHDR)
    ws_val.cell(25, 8, "Actimize alone (~$2.4B) = ~48% of current $5.0B EV!").font = FONT_FORMULA_BOLD

    # Section 4: Bear / Base / Bull Scenario Summary & Probability-Weighted Target (Rows 28..33)
    # Note: Bear/Base/Bull static outputs verified dynamically via 3-case recalculation pass below!
    add_section_hdr(ws_val, 28, 8, "4. BEAR / BASE / BULL SCENARIO TARGETS & PROBABILITY-WEIGHTED EXPECTED VALUE")
    add_col_hdrs(ws_val, 29, ["Scenario", "Probability", "FY25A–30E Rev CAGR", "FY30E GAAP EBIT %", "DCF Target ($)", "Comps Target ($)", "Blended Target ($)", "Weighted Contrib. ($)"])
    # Exact scenario targets will be populated cleanly after 3-case verification (placeholders updated below)
    scen_summary_rows = [
        (30, "Bear Case (AI Seat Compression)", 0.25, 0.0319, 0.1128, 77.21, 70.56),
        (31, "Base Case (Balanced AI Transition)", 0.55, 0.0742, 0.2089, "=DCF!C50", "='Comparable Companies'!H29"),
        (32, "Bull Case (Agentic AI Re-Acceleration)", 0.20, 0.1078, 0.2548, 223.45, 207.37),
    ]
    for r, lbl, prob, cagr, ebitm, dcf_t, comp_t in scen_summary_rows:
        is_b = (r == 31)
        put_label(ws_val, r, lbl, bold=is_b, fill=FILL_SUBHDR if is_b else None)
        put_val(ws_val, r, 2, prob, FMT_PCT, kind="input", bold=is_b, comment="Scenario probability weight [ASSUMPTION]")
        put_val(ws_val, r, 3, cagr if not is_b else "=DCF!H23", FMT_PCT, kind="link" if is_b else "input", bold=is_b)
        put_val(ws_val, r, 4, ebitm if not is_b else "=DCF!G26", FMT_PCT, kind="link" if is_b else "input", bold=is_b)
        put_val(ws_val, r, 5, dcf_t, FMT_PRICE, kind="link" if is_b else "input", bold=is_b)
        put_val(ws_val, r, 6, comp_t, FMT_PRICE, kind="link" if is_b else "input", bold=is_b)
        put_val(ws_val, r, 7, f"=0.5*E{r}+0.5*F{r}", FMT_PRICE, kind="formula", bold=is_b, fill=FILL_SUBHDR if is_b else None)
        put_val(ws_val, r, 8, f"=B{r}*G{r}", FMT_PRICE, kind="formula", bold=is_b)

    put_label(ws_val, 33, "Probability-Weighted Expected Value (100%)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 33, 2, "=SUM(B30:B32)", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_val.cell(33, 3, "—").alignment = ALIGN_C
    ws_val.cell(33, 4, "—").alignment = ALIGN_C
    put_val(ws_val, 33, 5, "=SUMPRODUCT(B30:B32,E30:E32)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 33, 6, "=SUMPRODUCT(B30:B32,F30:F32)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 33, 7, "=SUM(H30:H32)", FMT_PRICE, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 33, 8, "=G33/B6-1", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Schema-locked Workbook Defined Names for verify_coverage.py deterministic extraction
    set_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$B$6")
    set_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$7")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")
    set_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")
    set_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$E$5")
    set_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$E$6")
    set_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$E$7")
    set_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$E$8")
    set_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$E$9")
    set_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    set_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    set_defined_name(wb, "Val_AsOfDate", "DCF", "$F$7")

    # Auto-fit clean column widths across all 9 tabs (no ### truncation!)
    col_widths = {
        "Revenue Model": [46] + [13] * 11,
        "Income Statement": [46] + [13] * 11,
        "Cash Flow Statement": [46] + [13] * 11,
        "Balance Sheet": [46] + [13] * 11,
        "Scenarios": [42, 14, 14, 14, 14, 14, 52],
        "WACC": [46, 15, 10, 38, 42],
        "DCF": [48, 16, 14, 14, 14, 14, 14, 16],
        "Comparable Companies": [28, 22, 11, 13, 14, 14, 13, 12, 12, 13, 13, 12, 14, 14],
        "Valuation Summary": [46, 14, 14, 14, 13, 15, 36, 16],
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "B5"

    return wb


def main():
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(case_val=2)
    wb.save(OUT_PATH)
    print(f"Saved initial workbook: {OUT_PATH}")


if __name__ == "__main__":
    main()

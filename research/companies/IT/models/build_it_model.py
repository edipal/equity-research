#!/usr/bin/env python3
"""
Gartner, Inc. (NYSE: IT, CIK 0000749251) — Integrated 9-Tab Financial & Valuation Model
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($186.56/sh)
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs (9 Canonical Initiation Tabs):
  1. Revenue Model         (Segments: Insights, Conferences, Consulting, Other + Geographies + CV KPIs)
  2. Income Statement      (FY2022A-FY2025A, LTM Q3 2026, FY2026E-FY2030E; GAAP + Non-GAAP Memo)
  3. Cash Flow Statement   (CFO, CFI, CFF, Levered FCF, Cash Roll-Forward tying to BS)
  4. Balance Sheet         (Full BS, WC drivers, Equity Roll-Forward, Balance Check = 0.00)
  5. Scenarios             (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + drivers/outputs)
  6. WACC                  (3-tranche Gross-Cap E+D+P, ^TNX Rf, Blume Beta, 5.0% ERP, Baa3/BBB-/BBB Kd)
  7. DCF                   (Live-linked UFCF, EOY discounting, PG & EM TV, Bridge, TSM, 2x 5x5 live grids)
  8. Comparable Companies  (IT + 10 verified peers, live formulas, NM guards, Max/75th/Med/25th/Min)
  9. Valuation Summary     (50% DCF PG / 25% DCF EM / 25% Comps, Football Field, Scenario Table, Rating)
"""

from __future__ import annotations

import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_PATH = REPO_ROOT / "research/companies/IT/models/IT_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = REPO_ROOT / "research/companies/IT/data/yfinance_market_peers.json"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_COL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color=WHITE)
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_FAMILY, size=9, italic=True, color="444444")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color=NAVY)
DOUBLE_SIDE = Side(border_style="double", color="000000")
TOP_THIN_DARK = Side(border_style="thin", color="000000")

BDR_DATA = Border(bottom=THIN_SIDE)
BDR_SUBTOTAL = Border(top=TOP_THIN_DARK, bottom=TOP_THIN_DARK)
BDR_TOTAL = Border(top=TOP_THIN_DARK, bottom=DOUBLE_SIDE)
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BDR_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD_INT = "#,##0;(#,##0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.000"
FMT_DEC2 = "0.00"
FMT_INT = "#,##0"

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
# Columns C..L -> indices 3..12 (C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM/Q3 26A, H=FY26E..L=FY30E)
P_COLS = [get_column_letter(i) for i in range(3, 13)]


def style_banner(ws, row: int, text: str, max_col: int, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = F_SUBTITLE
        sc.alignment = AL_L
        ws.row_dimensions[row + 1].height = 17


def style_section(ws, row: int, text: str, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC_HDR
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for i, lbl in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lbl)
        c.font = F_COL_HDR
        c.fill = FILL_COL_HDR
        c.border = BDR_HDR
        c.alignment = AL_L if (start_col + i == 1) else AL_C


def set_cell(
    ws, row: int, col: int, val, *,
    font=F_FORMULA, fill=None, num_format=None, border=None,
    alignment=AL_R, comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_format is not None:
        c.number_format = num_format
    if border is not None:
        c.border = border
    if alignment is not None:
        c.alignment = alignment
    if comment:
        c.comment = Comment(comment, "EquityResearchHarness")
    return c


def set_label(ws, row: int, text: str, *, bold=False, italic=False, indent=0, fill=None, border=None):
    c = ws.cell(row=row, column=1, value=("  " * indent) + text)
    c.font = F_LABEL_B if bold else (F_LABEL_I if italic else F_LABEL)
    c.alignment = AL_L
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    return c


def set_units(ws, row: int, unit_str: str, *, fill=None, border=None):
    c = ws.cell(row=row, column=2, value=unit_str)
    c.font = F_LABEL_I
    c.alignment = AL_C
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    return c


def define_name(wb: Workbook, name: str, sheet: str, cell_ref: str):
    q_sheet = f"'{sheet}'" if (" " in sheet or "&" in sheet) else sheet
    dn = DefinedName(name=name, attr_text=f"{q_sheet}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook(case_default: int = 2) -> Workbook:
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in exact institutional order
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
    # TAB 5: SCENARIOS (Build coordinates first so Tabs 1-4 & 7 link cleanly!)
    # =========================================================================
    # Single workbook-wide Case selector at Scenarios!C4 (named range: Case)
    # 1 = Bear Case, 2 = Base Case, 3 = Bull Case
    style_banner(
        ws_scen, 1,
        "GARTNER, INC. (NYSE: IT) — SCENARIO CONTROL & ASSUMPTION DRIVERS (BEAR / BASE / BULL)",
        10,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | All $ in USD Millions unless noted"
    )

    set_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL, border=BDR_BOX)
    set_units(ws_scen, 4, "1-3", fill=FILL_TOTAL, border=BDR_BOX)
    set_cell(
        ws_scen, 4, 3, case_default, font=F_INPUT_B, fill=FILL_TOTAL, num_format="0",
        border=BDR_BOX, alignment=AL_C,
        comment="Workbook-wide Case Selector: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]"
    )
    set_cell(
        ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
        font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_BOX, alignment=AL_C
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    define_name(wb, "Case", "Scenarios", "$C$4")

    # Stacked Bear (rows 8-20), Base (rows 22-34), Bull (rows 36-48), Active Case (rows 51-63)
    # Columns C..G = FY2026E..FY2030E (cols 3..7)
    proj_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    scen_blocks = {
        "Bear": {
            "hdr_row": 7,
            "start_row": 8,
            "ins_g": [0.015, -0.015, -0.020, -0.015, -0.010],
            "conf_g": [0.095, -0.020, -0.010, 0.000, 0.005],
            "cons_g": [-0.075, -0.050, -0.020, -0.010, 0.000],
            "cos_pct": [0.297, 0.305, 0.312, 0.318, 0.322],     # 1 - GM (70.3% -> 67.8%)
            "sga_pct": [0.483, 0.492, 0.498, 0.502, 0.503],     # SG&A incl. SBC (no add-back)
            "depr_pct": [0.0160, 0.0160, 0.0160, 0.0160, 0.0160],
            "capex_pct": [0.0160, 0.0160, 0.0160, 0.0160, 0.0160],
            "sbc_pct": [0.0255, 0.0260, 0.0260, 0.0260, 0.0260],
            "tax_rate": [0.245, 0.245, 0.245, 0.245, 0.245],
            "buybacks": [1370.0, 600.0, 550.0, 500.0, 500.0],
            "def_rev_pct": [0.540, 0.530, 0.520, 0.515, 0.510], # Deferred Rev % of Insights Rev
            "tgr": 0.0150,
            "exit_mult": 8.5,
        },
        "Base": {
            "hdr_row": 22,
            "start_row": 23,
            "ins_g": [0.023, 0.038, 0.048, 0.052, 0.050],
            "conf_g": [0.103, 0.050, 0.045, 0.045, 0.040],
            "cons_g": [-0.066, 0.025, 0.035, 0.035, 0.030],
            "cos_pct": [0.292, 0.290, 0.287, 0.284, 0.282],     # GM 70.8% -> 71.8%
            "sga_pct": [0.478, 0.476, 0.473, 0.471, 0.468],     # SG&A incl. SBC
            "depr_pct": [0.0155, 0.0155, 0.0155, 0.0155, 0.0155],
            "capex_pct": [0.0150, 0.0160, 0.0160, 0.0160, 0.0160],
            "sbc_pct": [0.0250, 0.0250, 0.0250, 0.0245, 0.0245],
            "tax_rate": [0.245, 0.245, 0.245, 0.245, 0.245],
            "buybacks": [1370.0, 950.0, 1000.0, 1050.0, 1100.0],
            "def_rev_pct": [0.555, 0.558, 0.562, 0.565, 0.568], # Deferred Rev % of Insights Rev
            "tgr": 0.0225,
            "exit_mult": 10.5,
        },
        "Bull": {
            "hdr_row": 37,
            "start_row": 38,
            "ins_g": [0.030, 0.070, 0.085, 0.090, 0.085],
            "conf_g": [0.115, 0.075, 0.070, 0.065, 0.060],
            "cons_g": [-0.055, 0.055, 0.060, 0.060, 0.055],
            "cos_pct": [0.288, 0.280, 0.274, 0.269, 0.265],     # GM 71.2% -> 73.5%
            "sga_pct": [0.472, 0.464, 0.456, 0.449, 0.443],     # SG&A incl. SBC
            "depr_pct": [0.0150, 0.0150, 0.0150, 0.0150, 0.0150],
            "capex_pct": [0.0150, 0.0160, 0.0160, 0.0160, 0.0160],
            "sbc_pct": [0.0245, 0.0240, 0.0235, 0.0235, 0.0230],
            "tax_rate": [0.245, 0.245, 0.245, 0.245, 0.245],
            "buybacks": [1370.0, 1150.0, 1300.0, 1450.0, 1600.0],
            "def_rev_pct": [0.560, 0.570, 0.578, 0.585, 0.590], # Deferred Rev % of Insights Rev
            "tgr": 0.0275,
            "exit_mult": 13.0,
        },
    }

    driver_rows_spec = [
        ("Insights Revenue Growth %", "ins_g", FMT_PCT, "%", "Projected Insights segment revenue YoY growth [ASSUMPTION]"),
        ("Conferences Revenue Growth %", "conf_g", FMT_PCT, "%", "Projected Conferences segment revenue YoY growth [ASSUMPTION]"),
        ("Consulting Revenue Growth %", "cons_g", FMT_PCT, "%", "Projected Consulting segment revenue YoY growth [ASSUMPTION]"),
        ("Cost of Services & Product Dev (% of Rev)", "cos_pct", FMT_PCT, "%", "GAAP COS % of total revenue [ASSUMPTION]"),
        ("SG&A Expense (% of Rev, incl. SBC)", "sga_pct", FMT_PCT, "%", "GAAP SG&A % of total revenue, inclusive of SBC [ASSUMPTION]"),
        ("Depreciation (% of Rev)", "depr_pct", FMT_PCT2, "%", "PP&E Depreciation % of revenue [ASSUMPTION]"),
        ("Capital Expenditures (% of Rev)", "capex_pct", FMT_PCT2, "%", "CapEx % of total revenue [ASSUMPTION]"),
        ("Stock-Based Compensation (% of Rev, Memo)", "sbc_pct", FMT_PCT2, "%", "Non-cash SBC % of revenue (embedded in COS/SG&A; never added back to EBIT/UFCF) [ASSUMPTION]"),
        ("Effective Cash / GAAP Tax Rate", "tax_rate", FMT_PCT, "%", "Normalized GAAP/cash tax rate (21% US Fed + state + Ireland/Malta/foreign mix) [ASSUMPTION]"),
        ("Annual Share Repurchases ($M)", "buybacks", FMT_USD, "$M", "Annual common stock repurchases funded from FCF (FY26E = $1,220M 9M actual + $150M Q4E) [ASSUMPTION]"),
        ("Ending Deferred Revenue (% of Insights Rev)", "def_rev_pct", FMT_PCT, "%", "Prepaid subscription float % of Insights revenue (FY25A = 55.4%) [ASSUMPTION]"),
    ]

    style_col_headers(ws_scen, 6, ["Scenario Driver Assumptions", "Units"] + proj_yrs + ["Terminal g", "Exit EV/EBITDA", "Notes"])

    for sname, sdict in scen_blocks.items():
        hr = sdict["hdr_row"]
        style_section(ws_scen, hr, f"{sname.upper()} CASE DRIVERS ({'Case = 1' if sname=='Bear' else 'Case = 2' if sname=='Base' else 'Case = 3'})", 10)
        for idx, (lbl, key, fmt, unit, cmt) in enumerate(driver_rows_spec):
            r = sdict["start_row"] + idx
            set_label(ws_scen, r, lbl)
            set_units(ws_scen, r, unit)
            for j, val in enumerate(sdict[key]):
                set_cell(ws_scen, r, 3 + j, val, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=BDR_DATA, comment=f"{sname} Case: {cmt}")
            if idx == 0:
                # Terminal g and Exit Multiple placed cleanly on first row of each scenario block
                set_cell(ws_scen, r, 8, sdict["tgr"], font=F_INPUT_B, fill=FILL_INPUT, num_format=FMT_PCT2, border=BDR_BOX, comment=f"{sname} Case perpetuity terminal growth rate g [ASSUMPTION]")
                set_cell(ws_scen, r, 9, sdict["exit_mult"], font=F_INPUT_B, fill=FILL_INPUT, num_format=FMT_MULT, border=BDR_BOX, comment=f"{sname} Case FY2030E GAAP EBITDA exit multiple [ASSUMPTION]")
                set_cell(ws_scen, r, 10, f"Terminal g & Exit Multiple ({sname})", font=F_LABEL_I, alignment=AL_L)

    # Named ranges for scenario terminal growth rates (used by validate_dcf.py)
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$H$8")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$H$23")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$H$38")

    # Active Case Block (rows 53..63; hdr row 52)
    ACTIVE_START = 53
    style_section(ws_scen, 52, "ACTIVE CASE DRIVERS (DRIVEN BY SINGLE WORKBOOK CASE SELECTOR)", 10)
    for idx, (lbl, key, fmt, unit, _) in enumerate(driver_rows_spec):
        r = ACTIVE_START + idx
        r_bear = 8 + idx
        r_base = 23 + idx
        r_bull = 38 + idx
        set_label(ws_scen, r, lbl, bold=(idx in (0, 3, 4)))
        set_units(ws_scen, r, unit)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            formula = f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r, 3 + j, formula, font=F_FORMULA_B if idx in (0, 3, 4) else F_FORMULA, fill=FILL_TOTAL if idx == 0 else FILL_WHITE, num_format=fmt, border=BDR_DATA)
        if idx == 0:
            set_cell(ws_scen, r, 8, "=CHOOSE(INT($C$4),H8,H23,H38)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT2, border=BDR_BOX)
            set_cell(ws_scen, r, 9, "=CHOOSE(INT($C$4),I8,I23,I38)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_MULT, border=BDR_BOX)
            set_cell(ws_scen, r, 10, "=D4", font=F_FORMULA_B, fill=FILL_TOTAL, alignment=AL_C, border=BDR_BOX)

    # Active Case Output Summary Table (rows 66..76) — links to IS/CF/DCF once populated
    style_section(ws_scen, 66, "ACTIVE CASE FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)", 10)
    style_col_headers(ws_scen, 67, ["Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Δ", "Active Case"])

    # Written Scenario Rationale (rows 79..85)
    style_section(ws_scen, 79, "SCENARIO THESIS & ASSUMPTION RATIONALE [ASSUMPTION]", 10)
    rationale = [
        ("Bear Case (Case 1)", "GenAI research agents & LLM workflow tools erode syndicated IT research seat counts; prolonged enterprise IT budget scrutiny + public sector cuts push Insights CV into -1% to -2% contraction; analyst/AI defense investments keep SG&A ~50% of revenue and compress GAAP EBITDA margin from 23.2% LTM to 17.5%; deferred revenue negative-NWC float reverses into a cash outflow. Terminal g = 1.50%, Exit Multiple = 8.5x GAAP EBITDA."),
        ("Base Case (Case 2)", "Federal/DOGE headwinds anniversary in 2026; Q3 2026 3-quarter CV acceleration (+2.5% YoY / +2.8% ex-Fed) gradually normalizes to +4.8%–5.2% Insights growth via 3% annual pricing + AskGartner client engagement + AI ROI governance demand (still well below Gartner's 10%+ historical target). Digital Markets divestiture structurally lifts gross margin to 70.8%–71.8%, while QBH/analyst reinvestment limits GAAP EBITDA margin expansion to 23.0%->25.0% (25.5%->27.5% Adj. EBITDA ex-SBC). Terminal g = 2.25%, Exit Multiple = 10.5x GAAP EBITDA."),
        ("Bull Case (Case 3)", "Enterprise GenAI proliferation creates acute vendor selection & ROI governance complexity, positioning Gartner's proprietary CIO benchmarks, Magic Quadrant, and AskGartner as indispensable decision insurance. Insights CV re-accelerates to +7.0%–9.0% with 3.5%–4% pricing power and >102% wallet retention; operating leverage lifts GAAP EBITDA margin to 29.2% (31.5% Adj.) alongside robust negative-NWC float cash generation and $6.9B 5Y buybacks. Terminal g = 2.75%, Exit Multiple = 13.0x GAAP EBITDA."),
    ]
    for i, (sc_lbl, desc) in enumerate(rationale):
        r = 80 + i
        set_label(ws_scen, r, sc_lbl, bold=True)
        ws_scen.merge_cells(start_row=r, start_column=2, end_row=r, end_column=10)
        set_cell(ws_scen, r, 2, desc, font=F_LABEL, alignment=AL_L_WRAP, border=BDR_DATA)
        ws_scen.row_dimensions[r].height = 42

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1,
        "GARTNER, INC. (NYSE: IT) — SEGMENT & GEOGRAPHIC REVENUE MODEL",
        12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q (Note: Q2/Q3 2025 recast Digital Markets to Other; sold Feb 5, 2026)"
    )
    style_col_headers(ws_rev, 4, ["Line Item", "Units"] + PERIODS)

    # Section A: Revenue by Reportable Segment
    style_section(ws_rev, 5, "A. REVENUE BY REPORTABLE SEGMENT (ASC 280)", 12)
    # Historical segment revenues ($M, exact to $thousands from 10-K / 10-Q)
    # Note FY2022A Research ($4,604.791M) included Digital Markets prior to Q3 2025 segment recast; FY23A-LTM Q3 26 reflect recast!
    hist_seg = {
        "insights":    [4604.791, 4516.035, 4829.051, 5072.570, 5159.271],
        "conferences": [ 389.273,  505.164,  583.224,  644.743,  694.670],
        "consulting":  [ 481.782,  514.746,  558.537,  552.499,  521.025],
        "other":       [   0.000,  371.011,  296.599,  227.414,   69.379],
    }
    seg_rows = [
        (6, "Business & Technology Insights (fka Research)", "insights", 53, "FY23-25 10-K Note 16 & Q3 2026 10-Q (FY22A Research pre-recast incl. Digital Markets)"),
        (7, "Conferences", "conferences", 54, "FY23-25 10-K Note 16 & Q3 2026 10-Q"),
        (8, "Consulting", "consulting", 55, "FY23-25 10-K Note 16 & Q3 2026 10-Q"),
        (9, "Other (Digital Markets — Divested Feb 5, 2026)", "other", None, "FY25 10-K Note 16 & Q3 2026 10-Q ($19.392M Jan-Feb 5, 2026 stub before G2 sale)"),
    ]

    for r, lbl, key, scen_row, src in seg_rows:
        set_label(ws_rev, r, lbl)
        set_units(ws_rev, r, "$M")
        # Historicals cols C..G (3..7)
        for j, val in enumerate(hist_seg[key]):
            set_cell(ws_rev, r, 3 + j, val, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment=f"Source: {src}")
        # Projections cols H..L (8..12)
        for j in range(5):
            col_i = 8 + j
            # FY26E (j=0) grows off FY25A (col F = col 6); FY27E..30E grow off prior proj col
            prev_col_l = "F" if j == 0 else get_column_letter(col_i - 1)
            scen_col_l = get_column_letter(3 + j)
            if scen_row is not None:
                set_cell(ws_rev, r, col_i, f"={prev_col_l}{r}*(1+Scenarios!{scen_col_l}{scen_row})", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            else:
                val_oth = 19.392 if j == 0 else 0.0
                set_cell(ws_rev, r, col_i, val_oth, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: Q3 2026 Form 10-Q — actual Jan 1 to Feb 5, 2026 stub prior to sale of Digital Markets to G2; $0 thereafter")

    # Row 10: Total Revenue
    REV_TOT_ROW = 10
    set_label(ws_rev, REV_TOT_ROW, "Total Consolidated Revenue", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_rev, REV_TOT_ROW, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_rev, REV_TOT_ROW, col_i, f"=SUM({cl}6:{cl}9)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)

    # Row 11: Total Core Revenue (Ex-Divested Digital Markets)
    set_label(ws_rev, 11, "Memo: Core Revenue (Ex-Digital Markets / Other)", italic=True)
    set_units(ws_rev, 11, "$M")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_rev, 11, col_i, f"=SUM({cl}6:{cl}8)", font=F_FORMULA_I, num_format=FMT_USD, border=BDR_DATA)

    # Rows 13-17: Segment YoY Growth %
    style_section(ws_rev, 13, "B. SEGMENT YOY GROWTH RATES (%)", 12)
    growth_specs = [
        (14, "Insights YoY Growth %", 6),
        (15, "Conferences YoY Growth %", 7),
        (16, "Consulting YoY Growth %", 8),
        (17, "Total Consolidated Revenue YoY Growth %", 10),
        (18, "Core Revenue (Ex-Other) YoY Growth %", 11),
    ]
    for r, lbl, src_r in growth_specs:
        is_tot = (src_r == 10)
        set_label(ws_rev, r, lbl, bold=is_tot, italic=(src_r == 11))
        set_units(ws_rev, r, "%")
        for j in range(10):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            if j == 0:
                set_cell(ws_rev, r, col_i, "n/a", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)
            elif j == 4:  # LTM Q3 2026 vs FY2025A
                set_cell(ws_rev, r, col_i, f"=IFERROR({cl}{src_r}/F{src_r}-1,0)", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
            else:
                prev_l = "F" if j == 5 else get_column_letter(col_i - 1)
                set_cell(ws_rev, r, col_i, f"=IFERROR({cl}{src_r}/{prev_l}{src_r}-1,0)", font=F_FORMULA_B if is_tot else F_FORMULA, num_format=FMT_PCT, border=BDR_DATA)

    # Rows 20-24: Segment Revenue Mix %
    style_section(ws_rev, 20, "C. SEGMENT REVENUE MIX (% OF TOTAL)", 12)
    for idx, (lbl, src_r) in enumerate([
        ("Insights % of Total", 6), ("Conferences % of Total", 7),
        ("Consulting % of Total", 8), ("Other (Digital Markets) % of Total", 9),
    ]):
        r = 21 + idx
        set_label(ws_rev, r, lbl)
        set_units(ws_rev, r, "%")
        for j in range(10):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            set_cell(ws_rev, r, col_i, f"={cl}{src_r}/{cl}10", font=F_FORMULA, num_format=FMT_PCT, border=BDR_DATA)

    # Section D: Revenue by Geography (Mirrors 10-K Note 9 / 10-Q Note 4)
    style_section(ws_rev, 26, "D. REVENUE BY PRIMARY GEOGRAPHIC MARKET (10-K NOTE 9 / 10-Q NOTE 4)", 12)
    hist_geo = {
        "us_can": [3619.382, 3911.042, 4017.730, 4032.601, 3907.606],
        "emea":   [1234.659, 1332.070, 1517.815, 1693.732, 1761.947],
        "other":  [ 621.805,  663.844,  731.866,  770.893,  774.792],
    }
    # Projected Geo Mix Assumptions (rows 27-29: US & Canada %, EMEA %, Other Int'l = 1 - sum)
    geo_mix_proj = {
        "us_can": [0.606, 0.603, 0.600, 0.597, 0.594],  # Gradual international expansion as US Federal stabilizes
        "emea":   [0.273, 0.275, 0.277, 0.279, 0.281],
    }
    set_label(ws_rev, 27, "U.S. & Canada Share of Revenue (Projected Driver)", italic=True)
    set_units(ws_rev, 27, "%")
    set_label(ws_rev, 28, "EMEA Share of Revenue (Projected Driver)", italic=True)
    set_units(ws_rev, 28, "%")
    set_label(ws_rev, 29, "Other International Share of Revenue (Residual)", italic=True)
    set_units(ws_rev, 29, "%")
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_rev, 27, 3 + j, f"={cl}30/{cl}33", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_rev, 28, 3 + j, f"={cl}31/{cl}33", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_rev, 29, 3 + j, f"={cl}32/{cl}33", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        set_cell(ws_rev, 27, col_i, geo_mix_proj["us_can"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment="Projected US & Canada mix shift reflecting 9M 2026 run-rate (60.4%) & EMEA/APAC outperformance [ASSUMPTION]")
        set_cell(ws_rev, 28, col_i, geo_mix_proj["emea"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment="Projected EMEA mix shift reflecting 9M 2026 run-rate (27.2%) [ASSUMPTION]")
        set_cell(ws_rev, 29, col_i, f"=1-{cl}27-{cl}28", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    for idx, (lbl, key, mix_r) in enumerate([
        ("United States and Canada", "us_can", 27),
        ("Europe, Middle East and Africa (EMEA)", "emea", 28),
        ("Other International (APAC / LATAM)", "other", 29),
    ]):
        r = 30 + idx
        set_label(ws_rev, r, lbl)
        set_units(ws_rev, r, "$M")
        for j, val in enumerate(hist_geo[key]):
            set_cell(ws_rev, r, 3 + j, val, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY2023/FY2025 10-K Note 9 & Q3 2026 10-Q Note 4")
        for j in range(5):
            col_i = 8 + j
            cl = get_column_letter(col_i)
            set_cell(ws_rev, r, col_i, f"={cl}10*{cl}{mix_r}", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)

    set_label(ws_rev, 33, "Total Revenue by Geography", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_rev, 33, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_label(ws_rev, 34, "Reconciliation Check (Segment Total - Geography Total)", bold=True)
    set_units(ws_rev, 34, "$M")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_rev, 33, col_i, f"=SUM({cl}30:{cl}32)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)
        set_cell(ws_rev, 34, col_i, f"={cl}10-{cl}33", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_DATA)

    # Section E: Key Operating KPIs (Contract Value, Retention & Sales Capacity — 10-K/10-Q/Q3 Supplement)
    style_section(ws_rev, 36, "E. INSIGHTS CONTRACT VALUE (CV), RETENTION & OPERATING KPIs (MEMO)", 12)
    kpi_rows = [
        (37, "Total Contract Value (CV, Ending, FX-Neutral)", "$M", [4500.0, 4800.0, 5140.0, 5200.0, 5300.0], FMT_USD, "Source: FY23-FY25 10-K MD&A & Q3 2026 Earnings Release ($5.3B at Sept 30, 2026, +2.5% YoY)"),
        (38, "Global Technology Sales (GTS) CV", "$M", [3500.0, 3700.0, 3920.0, 3920.0, 4000.0], FMT_USD, "Source: FY23-FY25 10-K MD&A & Q3 2026 Earnings Release ($4.0B at Sept 30, 2026, +2.1% YoY)"),
        (39, "Global Business Sales (GBS) CV", "$M", [1000.0, 1100.0, 1220.0, 1280.0, 1300.0], FMT_USD, "Source: FY23-FY25 10-K MD&A & Q3 2026 Earnings Release ($1.3B at Sept 30, 2026, +3.7% YoY)"),
        (40, "GTS Wallet Retention (NVR)", "%", [1.06, 1.02, 1.02, 0.96, 0.98], FMT_PCT, "Source: FY23-FY25 10-K & Q3 2026 10-Q MD&A (98% at Q3 2026 vs 96% at YE 2025)"),
        (41, "GBS Wallet Retention (NVR)", "%", [1.12, 1.06, 1.06, 0.99, 0.99], FMT_PCT, "Source: FY23-FY25 10-K & Q3 2026 10-Q MD&A (99% at Q3 2026)"),
        (42, "GTS Client Retention", "%", [0.86, 0.85, 0.84, 0.85, 0.85], FMT_PCT, "Source: FY23-FY25 10-K & Q3 2026 10-Q MD&A"),
        (43, "GBS Client Retention", "%", [0.87, 0.86, 0.87, 0.86, 0.87], FMT_PCT, "Source: FY23-FY25 10-K & Q3 2026 10-Q MD&A"),
        (44, "Quota-Bearing Sales Associates (GTS + GBS)", "#", [4650, 4880, 5020, 4980, 4929], FMT_INT, "Source: Q3 2026 10-Q MD&A (3,637 GTS + 1,292 GBS = 4,929 at Sept 30, 2026; FY22-25 approximate from 10-K)"),
    ]
    for r, lbl, unit, hvals, fmt, cmt in kpi_rows:
        set_label(ws_rev, r, lbl)
        set_units(ws_rev, r, unit)
        for j, v in enumerate(hvals):
            set_cell(ws_rev, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=fmt, border=BDR_DATA, comment=cmt)
        # Project CV dynamically off Insights growth for rows 37-39; leave retention/QBH as transparent memos
        for j in range(5):
            col_i = 8 + j
            cl = get_column_letter(col_i)
            prev_l = "F" if j == 0 else get_column_letter(col_i - 1)
            scen_l = get_column_letter(3 + j)
            if r == 37:
                set_cell(ws_rev, r, col_i, f"={cl}38+{cl}39", font=F_FORMULA, num_format=fmt, border=BDR_DATA)
            elif r == 38:
                set_cell(ws_rev, r, col_i, f"={prev_l}38*(1+Scenarios!{scen_l}53)", font=F_LINK, num_format=fmt, border=BDR_DATA)
            elif r == 39:
                set_cell(ws_rev, r, col_i, f"={prev_l}39*(1+Scenarios!{scen_l}53+0.01)", font=F_LINK, num_format=fmt, border=BDR_DATA)
            else:
                set_cell(ws_rev, r, col_i, "-", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1,
        "GARTNER, INC. (NYSE: IT) — CONSOLIDATED INCOME STATEMENT",
        12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share data | GAAP Basis (SBC fully expensed in COS & SG&A; Non-GAAP memo explicitly separated)"
    )
    style_col_headers(ws_is, 4, ["Line Item", "Units"] + PERIODS)
    style_section(ws_is, 5, "CONSOLIDATED STATEMENT OF OPERATIONS (GAAP)", 12)

    # Historicals ($M, exact to $thousands from FY23 10-K, FY25 10-K, Q3 2026 10-Q)
    hist_is = {
        "cos":       [1693.771, 1903.240, 2023.022, 2053.575, 1921.955],
        "sga":       [2480.944, 2701.542, 2884.814, 3067.631, 3035.661],
        "depr":      [  93.410,   98.645,  112.083,  118.015,  103.431],
        "amort":     [  98.536,   92.458,   90.232,   82.294,   80.121],
        "acq_int":   [   9.079,    9.587,    0.973,    0.000,    0.000],
        "gw_imp":    [   0.000,    0.000,    0.000,  150.000,    0.000],
        "gain_div":  [   0.000, -135.410,    0.000,    0.000,   -6.785],
        "int_inc":   [   4.880,   38.526,   61.558,   64.716,   54.500],  # LTM split of -$86.023M net int: ~$54.5M inc / -$140.523M exp
        "int_exp":   [-126.203, -132.772, -131.046, -125.277, -140.523],
        "ins_other": [  48.412,    4.481,  300.575,    2.968,   -7.388],  # Event cancellation ins gain ($300M FY24) + Other inc/exp net
        "tax":       [ 219.396,  264.663,  133.659,  238.887,  262.138],
        "sh_basic":  [  80.178,   79.004,   77.785,   75.355,   66.683],  # LTM col uses 9M 2026 weighted avg for EPS memo; FY26E uses ~65.7M avg
        "sh_dil":    [  81.067,   79.680,   78.338,   75.605,   66.841],
        "sbc":       [  90.566,  129.841,  154.784,  155.877,  157.442],
    }
    # Note: In Q3 2026 10-Q, Interest expense, net is reported on a single line (-$66.955M 9M26 vs -$41.493M 9M25 -> LTM net = -$86.023M).
    # Verify: 54.500 + (-140.523) = -86.023M exact!

    # Exact GAAP Intangible Amortization Schedule from Q3 2026 10-Q Note 3 ($M):
    # FY26E = $60.145M (9M actual) + $19.961M (Q4 est) = $80.106M; FY27E = $79.237M; FY28E = $77.766M; FY29E = $77.688M; FY30E = $20.286M
    amort_sched = [80.106, 79.237, 77.766, 77.688, 20.286]

    # Row map on Income Statement:
    # 6: Total Revenue (green link from Revenue Model!10)
    # 7: YoY Revenue Growth %
    # 8: Cost of Services & Product Development
    # 9: Gross Profit (GAAP)
    # 10: Gross Margin %
    # 11: Selling, General & Administrative (incl. SBC)
    # 12: Depreciation
    # 13: Amortization of Intangibles
    # 14: Acquisition & Integration Charges
    # 15: Goodwill Impairment
    # 16: Gain from Sale of Divested Operation (negative = gain reducing expense)
    # 17: Total Operating Costs & Expenses
    # 18: Operating Income (GAAP EBIT)
    # 19: EBIT Margin %
    # 20: Interest Income
    # 21: Interest Expense
    # 22: Other Income / (Expense) & Insurance Gains, Net
    # 23: Pre-Tax Income (EBT)
    # 24: Provision for Income Taxes
    # 25: Effective Tax Rate %
    # 26: Net Income (GAAP)
    # 27: Net Margin %
    # 29: Basic Weighted-Average Shares (M)
    # 30: Diluted Weighted-Average Shares (M)
    # 31: Basic EPS ($)
    # 32: Diluted EPS ($)
    # 34: MEMO SECTION: GAAP EBITDA & NON-GAAP ADJUSTED EBITDA RECONCILIATION
    # 35: Total Depreciation & Amortization (D&A)
    # 36: GAAP EBITDA (EBIT + D&A; SBC Expensed)
    # 37: GAAP EBITDA Margin %
    # 38: Memo: Stock-Based Compensation (Embedded in COS & SG&A)
    # 39: Memo: One-Time Items (Goodwill Imp. / Acq. / Divestiture Gain)
    # 40: Non-GAAP Adjusted EBITDA (Ex-SBC & One-Time Items)
    # 41: Non-GAAP Adjusted EBITDA Margin %

    set_label(ws_is, 6, "Total Revenue", bold=True)
    set_units(ws_is, 6, "$M")
    set_label(ws_is, 7, "YoY Revenue Growth %", italic=True)
    set_units(ws_is, 7, "%")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 6, col_i, f"='Revenue Model'!{cl}10", font=F_LINK_B, num_format=FMT_USD, border=BDR_DATA)
        if j == 0:
            set_cell(ws_is, 7, col_i, "n/a", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)
        else:
            prev_l = "F" if j in (4, 5) else get_column_letter(col_i - 1)
            set_cell(ws_is, 7, col_i, f"=IFERROR({cl}6/{prev_l}6-1,0)", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # Row 8: COS
    set_label(ws_is, 8, "Cost of Services & Product Development")
    set_units(ws_is, 8, "$M")
    for j, v in enumerate(hist_is["cos"]):
        set_cell(ws_is, 8, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        sl = get_column_letter(3 + j)
        set_cell(ws_is, 8, col_i, f"={cl}6*Scenarios!{sl}56", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

    # Row 9-10: Gross Profit & Margin
    set_label(ws_is, 9, "Gross Profit (GAAP)", bold=True)
    set_units(ws_is, 9, "$M")
    set_label(ws_is, 10, "Gross Margin %", italic=True)
    set_units(ws_is, 10, "%")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 9, col_i, f"={cl}6-{cl}8", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_is, 10, col_i, f"={cl}9/{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # Row 11: SG&A
    set_label(ws_is, 11, "Selling, General & Administrative (incl. SBC)")
    set_units(ws_is, 11, "$M")
    for j, v in enumerate(hist_is["sga"]):
        set_cell(ws_is, 11, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q (inclusive of SBC)")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        sl = get_column_letter(3 + j)
        set_cell(ws_is, 11, col_i, f"={cl}6*Scenarios!{sl}57", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

    # Row 12: Depreciation
    set_label(ws_is, 12, "Depreciation")
    set_units(ws_is, 12, "$M")
    for j, v in enumerate(hist_is["depr"]):
        set_cell(ws_is, 12, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        sl = get_column_letter(3 + j)
        set_cell(ws_is, 12, col_i, f"={cl}6*Scenarios!{sl}58", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

    # Row 13: Amortization of Intangibles
    set_label(ws_is, 13, "Amortization of Acquired Intangibles")
    set_units(ws_is, 13, "$M")
    for j, v in enumerate(hist_is["amort"]):
        set_cell(ws_is, 13, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
    for j, v in enumerate(amort_sched):
        set_cell(ws_is, 13, 8 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: Q3 2026 Form 10-Q Note 3 exact finite-lived intangible amortization schedule ($274.9M remaining)")

    # Rows 14-16: One-time op items
    for r, lbl, key, proj_vals, cmt in [
        (14, "Acquisition & Integration Charges", "acq_int", [0.0, 0.0, 0.0, 0.0, 0.0], "Source: FY23/FY25 10-K"),
        (15, "Goodwill Impairment", "gw_imp", [0.0, 0.0, 0.0, 0.0, 0.0], "Source: FY25 10-K ($150.0M Digital Markets impairment in Q3 2025)"),
        (16, "Gain from Sale of Divested Operation", "gain_div", [-6.785, 0.0, 0.0, 0.0, 0.0], "Source: FY23 10-K (-$135.4M) & Q3 2026 10-Q (-$6.785M Digital Markets sale Feb 5, 2026)"),
    ]:
        set_label(ws_is, r, lbl)
        set_units(ws_is, r, "$M")
        for j, v in enumerate(hist_is[key]):
            set_cell(ws_is, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment=cmt)
        for j, v in enumerate(proj_vals):
            set_cell(ws_is, r, 8 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment=cmt)

    # Row 17: Total Operating Costs & Expenses
    set_label(ws_is, 17, "Total Operating Costs & Expenses", bold=True)
    set_units(ws_is, 17, "$M")
    # Row 18-19: Operating Income (GAAP EBIT) & Margin
    set_label(ws_is, 18, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_units(ws_is, 18, "$M", fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_label(ws_is, 19, "GAAP EBIT Margin %", italic=True)
    set_units(ws_is, 19, "%")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 17, col_i, f"={cl}8+SUM({cl}11:{cl}16)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_is, 18, col_i, f"={cl}6-{cl}17", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_is, 19, col_i, f"={cl}18/{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # Rows 20-22: Interest Income, Interest Expense (linked to Beg Cash/Debt to prevent circularity!), Other
    set_label(ws_is, 20, "Interest Income")
    set_units(ws_is, 20, "$M")
    set_label(ws_is, 21, "Interest Expense")
    set_units(ws_is, 21, "$M")
    set_label(ws_is, 22, "Other Income / (Expense) & Insurance Gains, Net")
    set_units(ws_is, 22, "$M")
    for j in range(5):
        set_cell(ws_is, 20, 3 + j, hist_is["int_inc"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K (LTM splits -$86.0M net interest)")
        set_cell(ws_is, 21, 3 + j, hist_is["int_exp"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
        set_cell(ws_is, 22, 3 + j, hist_is["ins_other"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K ($300M event cancellation insurance gain in FY24) & Q3 2026 10-Q")

    # Projected Interest: Beginning Cash * 3.25% yield; Beginning Total Debt * 4.35% weighted-avg coupon (+ $4M deferred fee amort) -> non-circular!
    for j in range(5):
        col_i = 8 + j
        prev_bs_col = "F" if j == 0 else get_column_letter(col_i - 1)
        # BS Cash is Row 6; BS Current Debt is Row 22, LT Debt is Row 25
        set_cell(ws_is, 20, col_i, f"='Balance Sheet'!{prev_bs_col}6*0.0325", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Interest income at 3.25% on beginning-of-year cash balance (non-circular) [ASSUMPTION]")
        set_cell(ws_is, 21, col_i, f"=-('Balance Sheet'!{prev_bs_col}22+'Balance Sheet'!{prev_bs_col}25)*0.0445", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Interest expense at 4.45% effective rate (4.34% fixed coupon + deferred fee amort) on beginning debt (non-circular) [ASSUMPTION]")
        set_cell(ws_is, 22, col_i, -6.052 if j == 0 else 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="FY26E = 9M actual other expense (-$6.052M); $0 thereafter [ASSUMPTION]")

    # Row 23: EBT, Row 24: Tax, Row 25: Eff Tax Rate, Row 26: Net Income, Row 27: Net Margin
    set_label(ws_is, 23, "Pre-Tax Income (EBT)", bold=True)
    set_units(ws_is, 23, "$M")
    set_label(ws_is, 24, "Provision for Income Taxes")
    set_units(ws_is, 24, "$M")
    set_label(ws_is, 25, "Effective Tax Rate %", italic=True)
    set_units(ws_is, 25, "%")
    set_label(ws_is, 26, "Net Income (GAAP)", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_is, 26, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_label(ws_is, 27, "GAAP Net Margin %", italic=True)
    set_units(ws_is, 27, "%")

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 23, col_i, f"={cl}18+SUM({cl}20:{cl}22)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        if j < 5:
            set_cell(ws_is, 24, col_i, hist_is["tax"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K (FY24 reflects $161.9M IP transfer tax benefit) & Q3 2026 10-Q")
        else:
            sl = get_column_letter(3 + (j - 5))
            set_cell(ws_is, 24, col_i, f"=MAX(0,{cl}23*Scenarios!{sl}61)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_is, 25, col_i, f"=IFERROR({cl}24/{cl}23,0)", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_is, 26, col_i, f"={cl}23-{cl}24", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)
        set_cell(ws_is, 27, col_i, f"={cl}26/{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # Rows 29-32: Share Counts & EPS
    style_section(ws_is, 28, "SHARE COUNTS & EARNINGS PER SHARE (GAAP)", 12)
    set_label(ws_is, 29, "Weighted-Average Basic Shares")
    set_units(ws_is, 29, "M")
    set_label(ws_is, 30, "Weighted-Average Diluted Shares")
    set_units(ws_is, 30, "M")
    set_label(ws_is, 31, "Basic EPS (GAAP)")
    set_units(ws_is, 31, "$/sh")
    set_label(ws_is, 32, "Diluted EPS (GAAP)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_units(ws_is, 32, "$/sh", fill=FILL_TOTAL, border=BDR_SUBTOTAL)

    # Projected share count retirement driven dynamically by annual buybacks (Scenarios!row 62) at conservative rising repurchase price
    repurch_px = [165.0, 215.0, 235.0, 255.0, 275.0]  # FY26E avg ~$152 9M actual + $187 Q4E -> ~$165; rises gradually
    for j in range(5):
        set_cell(ws_is, 29, 3 + j, hist_is["sh_basic"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SH, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q (LTM shows 9M 2026 avg)")
        set_cell(ws_is, 30, 3 + j, hist_is["sh_dil"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SH, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
    # For FY26E (col H = 8): Q3 2026 10-Q 9M avg = 66.683M basic / 66.841M dil, Q4 avg ~62.7M -> FY26E full-year avg ~65.70M basic / 65.90M dil (matches Q3 guidance ~66M diluted!)
    set_cell(ws_is, 29, 8, 65.700, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SH, border=BDR_DATA, comment="FY26E weighted-avg basic shares (9M26 66.68M + Q4E ~62.7M) matching Q3 guidance ~66M diluted [ASSUMPTION]")
    set_cell(ws_is, 30, 8, 65.900, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_SH, border=BDR_DATA, comment="FY26E weighted-avg diluted shares matching Nov 3, 2026 guidance (~66M) [ASSUMPTION]")
    for j in range(1, 5):
        col_i = 8 + j
        prev_l = get_column_letter(col_i - 1)
        sl = get_column_letter(3 + j)
        px_r = repurch_px[j]
        # FY27E starts from ending Q4 2026E (~62.3M) less half-year FY27 buybacks + 0.35M RSU issuance; subsequent years retire buybacks / avg price + 0.35M dilution
        if j == 1:
            set_cell(ws_is, 29, col_i, f"=62.300-0.5*(Scenarios!{sl}62/{px_r})+0.35", font=F_LINK, num_format=FMT_SH, border=BDR_DATA, comment=f"FY27E avg shares from 62.3M YE26 base net of buybacks at ${px_r}/sh + 0.35M RSU vest [ASSUMPTION]")
        else:
            set_cell(ws_is, 29, col_i, f"={prev_l}29-0.5*(Scenarios!{get_column_letter(2+j)}62/{repurch_px[j-1]})-0.5*(Scenarios!{sl}62/{px_r})+0.35", font=F_LINK, num_format=FMT_SH, border=BDR_DATA, comment=f"Retires buybacks at ${px_r}/sh net of 0.35M annual RSU vest [ASSUMPTION]")
        set_cell(ws_is, 30, col_i, f"={get_column_letter(col_i)}29+0.40", font=F_FORMULA, num_format=FMT_SH, border=BDR_DATA)

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 31, col_i, f"={cl}26/{cl}29", font=F_FORMULA, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_is, 32, col_i, f"={cl}26/{cl}30", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_SUBTOTAL)

    # Rows 34-41: GAAP EBITDA & Non-GAAP Memo Reconciliation (Explicitly Separated!)
    style_section(ws_is, 34, "MEMO: GAAP EBITDA & NON-GAAP ADJUSTED EBITDA RECONCILIATION (EXPLICITLY SEPARATED)", 12)
    set_label(ws_is, 35, "Total Depreciation & Amortization (D&A)")
    set_units(ws_is, 35, "$M")
    set_label(ws_is, 36, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_units(ws_is, 36, "$M", fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_label(ws_is, 37, "GAAP EBITDA Margin %", italic=True)
    set_units(ws_is, 37, "%")
    set_label(ws_is, 38, "Memo: Stock-Based Compensation (Embedded in COS/SG&A)")
    set_units(ws_is, 38, "$M")
    set_label(ws_is, 39, "Memo: Non-Recurring Op Items (Goodwill Imp. / Acq. / Divestiture Gain)")
    set_units(ws_is, 39, "$M")
    set_label(ws_is, 40, "Non-GAAP Adjusted EBITDA (Ex-SBC & One-Time Items)", bold=True)
    set_units(ws_is, 40, "$M")
    set_label(ws_is, 41, "Non-GAAP Adjusted EBITDA Margin %", italic=True)
    set_units(ws_is, 41, "%")

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_is, 35, col_i, f"={cl}12+{cl}13", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_is, 36, col_i, f"={cl}18+{cl}35", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_is, 37, col_i, f"={cl}36/{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        if j < 5:
            set_cell(ws_is, 38, col_i, hist_is["sbc"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q CFS (real expense retained in GAAP EBIT/UFCF)")
        else:
            sl = get_column_letter(3 + (j - 5))
            set_cell(ws_is, 38, col_i, f"={cl}6*Scenarios!{sl}60", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_is, 39, col_i, f"=SUM({cl}14:{cl}16)", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_is, 40, col_i, f"={cl}36+{cl}38+{cl}39", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_is, 41, col_i, f"={cl}40/{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before CFS!)
    # =========================================================================
    style_banner(
        ws_bs, 1,
        "GARTNER, INC. (NYSE: IT) — CONSOLIDATED BALANCE SHEET",
        12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Column G = Actual Sept 30, 2026 (Q3 2026 10-Q); FY2026E rolls forward from FY2025A (Col F)"
    )
    bs_periods = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item", "Units"] + bs_periods)

    # Exact audited BS data ($M)
    hist_bs = {
        "cash":       [ 697.999, 1318.999, 1933.147, 1722.521, 1633.137],
        "ar":         [1556.786, 1601.228, 1696.225, 1684.522, 1032.727],
        "def_comm":   [ 363.079,  380.479,  413.914,  400.728,  323.318],
        "prepaid":    [ 119.207,  127.180,  153.245,  152.205,  215.344],
        "ahfs":       [  49.036,    0.000,    0.000,  106.361,    0.000],
        "ppe":        [ 264.581,  262.718,  242.968,  214.183,  194.716],
        "rou":        [ 436.592,  366.809,  257.419,  213.997,  199.398],
        "gw":         [2930.211, 2937.260, 2930.205, 2740.802, 2738.892],
        "intang":     [ 584.714,  501.958,  409.689,  336.303,  274.938],
        "oth_nca":    [ 297.531,  339.288,  497.859,  513.778,  539.205],
        "ap_accr":    [1115.198, 1127.604, 1206.089, 1236.533,  939.397],
        "def_rev":    [2443.762, 2640.515, 2762.927, 2810.056, 2576.041],
        "st_debt":    [   7.800,    9.600,    0.000,    5.000,    0.000],
        "lhfs":       [  30.840,    0.000,    0.000,   20.503,    0.000],
        "lt_debt":    [2453.607, 2448.696, 2459.915, 2976.674, 2980.601],
        "lease_liab": [ 597.267,  513.406,  339.779,  270.200,  235.637],
        "oth_ncl":    [ 423.464,  415.464,  406.792,  446.526,  454.664],
        "cs":         [   0.082,    0.082,    0.082,    0.082,    0.082],
        "apic":       [2179.604, 2320.289, 2497.130, 2679.101, 2816.835],
        "aoci":       [-101.610,  -76.331,  -88.333,  -41.015,  -49.806],
        "re":         [3856.826, 4739.292, 5993.007, 6722.238, 7434.499],
        "treas":      [-5707.104,-6302.698,-7042.717,-9040.498,-10236.275],
    }

    # BS Row Map:
    # 5: Section CURRENT ASSETS
    # 6: Cash and Cash Equivalents (proj links to CFS Ending Cash row 28)
    # 7: Fees Receivable, Net (DSO ~94 days of Revenue in proj)
    # 8: Deferred Commissions (~7.9% of Insights Rev in proj)
    # 9: Prepaid Expenses & Other Current Assets (~2.5% of Rev)
    # 10: Assets Held-for-Sale ($0 in proj after Feb 2026 Digital Markets divestiture)
    # 11: Total Current Assets
    # 12: Section NON-CURRENT ASSETS
    # 13: Property, Equipment & Leasehold Improvements, Net (=Prior + CapEx - Depr)
    # 14: Operating Lease Right-of-Use Assets (held steady at Q3 2026 level ~$199.4M in proj)
    # 15: Goodwill (held at Q3 2026 $2,738.9M)
    # 16: Intangible Assets, Net (=Prior - Amortization)
    # 17: Other Non-Current Assets (held at Q3 2026 $539.2M)
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # 20: Section CURRENT LIABILITIES
    # 21: Accounts Payable & Accrued Liabilities (~18.5% of Rev in proj)
    # 22: Current Portion of Long-Term Debt ($0 in proj)
    # 23: Deferred Revenues (= Insights Rev * Scenarios!def_rev_pct — core negative-NWC float!)
    # 24: Liabilities Held-for-Sale ($0 in proj)
    # 25: Long-Term Debt, Net of Deferred Financing Fees (NOTE: wait - put Total Current Liab at 25, LT Debt at 27!)
    # Let's keep clean sequential rows!
    # 21: Accounts Payable & Accrued Liabilities
    # 22: Current Portion of Long-Term Debt
    # 23: Deferred Revenues (Current)
    # 24: Liabilities Held-for-Sale
    # 25: Total Current Liabilities
    # 26: Section NON-CURRENT LIABILITIES
    # 27: Long-Term Debt, Net of Deferred Financing Fees
    # 28: Operating Lease Liabilities (Non-Current)
    # 29: Other Non-Current Liabilities
    # 30: Total Non-Current Liabilities
    # 31: TOTAL LIABILITIES
    # 32: Section STOCKHOLDERS' EQUITY
    # 33: Preferred Stock ($0)
    # 34: Common Stock ($0.082M)
    # 35: Additional Paid-In Capital (=Prior + SBC + ESPP Issuance)
    # 36: Accumulated Other Comprehensive Loss, Net
    # 37: Retained Earnings / Accumulated Earnings (=Prior + Net Income)
    # 38: Treasury Stock, at Cost (=Prior - Share Repurchases)
    # 39: TOTAL STOCKHOLDERS' EQUITY / (DEFICIT)
    # 40: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 41: BALANCE CHECK (Assets - Liabilities - Equity = 0.00)
    # 43-49: Credit & Working Capital Ratios Memo

    # Wait: Fix IS row 21 reference! Earlier we wrote `'Balance Sheet'!{prev}25` for LT Debt — let's update IS row 21 right now to reference BS row 27!
    for j in range(5):
        col_i = 8 + j
        prev_bs_col = "F" if j == 0 else get_column_letter(col_i - 1)
        ws_is.cell(row=21, column=col_i).value = f"=-('Balance Sheet'!{prev_bs_col}22+'Balance Sheet'!{prev_bs_col}27)*0.0445"

    style_section(ws_bs, 5, "ASSETS — CURRENT ASSETS", 12)
    bs_ca_spec = [
        (6, "Cash and Cash Equivalents", "cash"),
        (7, "Fees Receivable, Net", "ar"),
        (8, "Deferred Commissions", "def_comm"),
        (9, "Prepaid Expenses and Other Current Assets", "prepaid"),
        (10, "Assets Held-for-Sale (Digital Markets)", "ahfs"),
    ]
    for r, lbl, key in bs_ca_spec:
        set_label(ws_bs, r, lbl)
        set_units(ws_bs, r, "$M")
        for j, v in enumerate(hist_bs[key]):
            set_cell(ws_bs, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")

    # Projected Current Assets (cols H..L = 8..12)
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        # Row 6 Cash links directly to Cash Flow Statement Ending Cash (row 29)
        set_cell(ws_bs, 6, col_i, f"='Cash Flow Statement'!{cl}29", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 7 Fees Receivable: 92.5 days DSO (~25.3% of Total Revenue; FY25A = 94.6 days, FY24A = 98.8 days)
        set_cell(ws_bs, 7, col_i, f"='Income Statement'!{cl}6*(92.5/365)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Projected at 92.5 days DSO (vs 94.6 days FY25A) [ASSUMPTION]")
        # Row 8 Deferred Commissions: 7.9% of Insights Revenue (FY25A = 7.90%)
        set_cell(ws_bs, 8, col_i, f"='Revenue Model'!{cl}6*0.079", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Projected at 7.9% of Insights revenue (matches FY25A 7.90%) [ASSUMPTION]")
        # Row 9 Prepaids: 2.4% of Total Revenue (FY25A = 2.34%)
        set_cell(ws_bs, 9, col_i, f"='Income Statement'!{cl}6*0.024", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Projected at 2.4% of revenue (matches FY25A 2.34%) [ASSUMPTION]")
        # Row 10 Assets HFS: $0 post-Digital Markets sale (Feb 5, 2026)
        set_cell(ws_bs, 10, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Digital Markets sold Feb 5, 2026; $0 HFS thereafter")

    set_label(ws_bs, 11, "Total Current Assets", bold=True)
    set_units(ws_bs, 11, "$M")
    for j in range(10):
        cl = get_column_letter(3 + j)
        set_cell(ws_bs, 11, 3 + j, f"=SUM({cl}6:{cl}10)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)

    style_section(ws_bs, 12, "ASSETS — NON-CURRENT ASSETS", 12)
    bs_nca_spec = [
        (13, "Property, Equipment & Leasehold Improvements, Net", "ppe"),
        (14, "Operating Lease Right-of-Use Assets", "rou"),
        (15, "Goodwill", "gw"),
        (16, "Intangible Assets, Net", "intang"),
        (17, "Other Non-Current Assets (incl. Deferred Tax Assets)", "oth_nca"),
    ]
    for r, lbl, key in bs_nca_spec:
        set_label(ws_bs, r, lbl)
        set_units(ws_bs, r, "$M")
        for j, v in enumerate(hist_bs[key]):
            set_cell(ws_bs, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")

    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_l = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 13 PP&E = Prior PP&E - CFS CapEx (negative in CFI row 18) - IS Depreciation (row 12)
        set_cell(ws_bs, 13, col_i, f"={prev_l}13-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}12", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 14 ROU Assets: FY26E = Q3 2026 actual $199.398M, stable thereafter
        set_cell(ws_bs, 14, col_i, f"={('G' if j == 0 else prev_l)}14", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        # Row 15 Goodwill: FY26E = Q3 2026 actual $2,738.892M (reflecting FX), stable thereafter
        set_cell(ws_bs, 15, col_i, f"={('G' if j == 0 else prev_l)}15", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        # Row 16 Intangibles = Prior Intangibles - IS Amortization (row 13) [FY26E also deducts $4.519M 9M26 FX translation so FY30E ends cleanly at $0!]
        if j == 0:
            set_cell(ws_bs, 16, col_i, f"=F16-'Income Statement'!H13-1.220", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="FY26E = FY25A $336.303M - $80.106M amort - $1.220M net 9M26 FX translation per Q3 10-Q Note 3")
        else:
            set_cell(ws_bs, 16, col_i, f"=MAX(0,{prev_l}16-'Income Statement'!{cl}13)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 17 Other NCA: FY26E = Q3 2026 actual $539.205M, stable thereafter
        set_cell(ws_bs, 17, col_i, f"={('G' if j == 0 else prev_l)}17", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)

    set_label(ws_bs, 18, "Total Non-Current Assets", bold=True)
    set_units(ws_bs, 18, "$M")
    set_label(ws_bs, 19, "TOTAL ASSETS", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_bs, 19, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    for j in range(10):
        cl = get_column_letter(3 + j)
        set_cell(ws_bs, 18, 3 + j, f"=SUM({cl}13:{cl}17)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 19, 3 + j, f"={cl}11+{cl}18", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)

    style_section(ws_bs, 20, "LIABILITIES — CURRENT LIABILITIES", 12)
    bs_cl_spec = [
        (21, "Accounts Payable and Accrued Liabilities", "ap_accr"),
        (22, "Current Portion of Long-Term Debt", "st_debt"),
        (23, "Deferred Revenues (Prepaid Subscriptions)", "def_rev"),
        (24, "Liabilities Held-for-Sale (Digital Markets)", "lhfs"),
    ]
    for r, lbl, key in bs_cl_spec:
        set_label(ws_bs, r, lbl)
        set_units(ws_bs, r, "$M")
        for j, v in enumerate(hist_bs[key]):
            set_cell(ws_bs, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")

    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        sl = get_column_letter(3 + j)
        # Row 21 AP & Accrued: 18.8% of Total Revenue (FY25A = 19.0%, FY24A = 19.2%)
        set_cell(ws_bs, 21, col_i, f"='Income Statement'!{cl}6*0.188", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Projected at 18.8% of revenue (vs 19.0% FY25A) [ASSUMPTION]")
        # Row 22 Current Debt: $0 ($5M CT loan repaid April 2026 per Q3 10-Q Note 8; next maturity is $800M 2028 Notes refinanced at maturity)
        set_cell(ws_bs, 22, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="CT $5M loan repaid Apr 2026; senior notes assumed refinanced cleanly at maturity [ASSUMPTION]")
        # Row 23 Deferred Revenue: Insights Revenue * Scenarios!def_rev_pct (row 63)
        set_cell(ws_bs, 23, col_i, f"='Revenue Model'!{cl}6*Scenarios!{sl}63", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 24 Liab HFS: $0 post-divestiture
        set_cell(ws_bs, 24, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)

    set_label(ws_bs, 25, "Total Current Liabilities", bold=True)
    set_units(ws_bs, 25, "$M")
    for j in range(10):
        cl = get_column_letter(3 + j)
        set_cell(ws_bs, 25, 3 + j, f"=SUM({cl}21:{cl}24)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)

    style_section(ws_bs, 26, "LIABILITIES — NON-CURRENT LIABILITIES", 12)
    bs_ncl_spec = [
        (27, "Long-Term Debt, Net of Deferred Financing Fees", "lt_debt"),
        (28, "Operating Lease Liabilities (Non-Current)", "lease_liab"),
        (29, "Other Non-Current Liabilities", "oth_ncl"),
    ]
    for r, lbl, key in bs_ncl_spec:
        set_label(ws_bs, r, lbl)
        set_units(ws_bs, r, "$M")
        for j, v in enumerate(hist_bs[key]):
            set_cell(ws_bs, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")

    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_l = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 27 LT Debt: Prior LT Debt + Debt Issuance/Repayment (CFS row 23) + Deferred Financing Fee Amortization (CFS row 10)
        # Note: in FY26E, $5M current debt repaid in Apr 2026 flows through CFS row 23 (-$5.0M) and offsets BS row 22 (-$5.0M);
        # let's tie Total Debt change cleanly: LT Debt_t = Prior Total Debt + CFS Net Debt Issuance/Repay (row 23) + Non-Cash Fee Amort (row 10) - Current Debt_t!
        set_cell(ws_bs, 27, col_i, f"={prev_l}22+{prev_l}27+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}10-{cl}22", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 28 Lease Liab: Q3 2026 actual $235.637M, held steady
        set_cell(ws_bs, 28, col_i, f"={('G' if j == 0 else prev_l)}28", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        # Row 29 Other NCL: Q3 2026 actual $454.664M, held steady
        set_cell(ws_bs, 29, col_i, f"={('G' if j == 0 else prev_l)}29", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)

    set_label(ws_bs, 30, "Total Non-Current Liabilities", bold=True)
    set_units(ws_bs, 30, "$M")
    set_label(ws_bs, 31, "TOTAL LIABILITIES", bold=True)
    set_units(ws_bs, 31, "$M")
    for j in range(10):
        cl = get_column_letter(3 + j)
        set_cell(ws_bs, 30, 3 + j, f"=SUM({cl}27:{cl}29)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 31, 3 + j, f"={cl}25+{cl}30", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)

    style_section(ws_bs, 32, "STOCKHOLDERS' EQUITY / (DEFICIT)", 12)
    set_label(ws_bs, 33, "Preferred Stock")
    set_units(ws_bs, 33, "$M")
    for j in range(10):
        set_cell(ws_bs, 33, 3 + j, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="No preferred stock issued or outstanding (FY25 10-K / Q3 2026 10-Q)")

    bs_eq_spec = [
        (34, "Common Stock ($0.0005 par value)", "cs"),
        (35, "Additional Paid-In Capital (APIC)", "apic"),
        (36, "Accumulated Other Comprehensive Loss, Net (AOCI)", "aoci"),
        (37, "Retained Earnings / Accumulated Earnings", "re"),
        (38, "Treasury Stock, at Cost", "treas"),
    ]
    for r, lbl, key in bs_eq_spec:
        set_label(ws_bs, r, lbl)
        set_units(ws_bs, r, "$M")
        for j, v in enumerate(hist_bs[key]):
            set_cell(ws_bs, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")

    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_l = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 34 Common Stock unchanged ($0.082M)
        set_cell(ws_bs, 34, col_i, f"={prev_l}34", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        # Row 35 APIC = Prior APIC + SBC (IS row 38) + ESPP Proceeds (CFS row 22)
        set_cell(ws_bs, 35, col_i, f"={prev_l}35+'Income Statement'!{cl}38+'Cash Flow Statement'!{cl}22", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 36 AOCI = Prior AOCI (Q3 2026 actual -$49.806M in FY26E, steady thereafter)
        set_cell(ws_bs, 36, col_i, f"={('G' if j == 0 else prev_l)}36", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
        # Row 37 Retained Earnings = Prior RE + Net Income (IS row 26) (Gartner pays $0 dividends)
        set_cell(ws_bs, 37, col_i, f"={prev_l}37+'Income Statement'!{cl}26", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Row 38 Treasury Stock = Prior Treasury + Share Repurchases (negative in CFS row 24)
        set_cell(ws_bs, 38, col_i, f"={prev_l}38+'Cash Flow Statement'!{cl}24", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

    set_label(ws_bs, 39, "TOTAL STOCKHOLDERS' EQUITY / (DEFICIT)", bold=True)
    set_units(ws_bs, 39, "$M")
    set_label(ws_bs, 40, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_bs, 40, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_label(ws_bs, 41, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", bold=True, fill=FILL_TOTAL, border=BDR_BOX)
    set_units(ws_bs, 41, "$M", fill=FILL_TOTAL, border=BDR_BOX)

    for j in range(10):
        cl = get_column_letter(3 + j)
        set_cell(ws_bs, 39, 3 + j, f"=SUM({cl}33:{cl}38)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 40, 3 + j, f"={cl}31+{cl}39", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)
        set_cell(ws_bs, 41, 3 + j, f"=ROUND({cl}19-{cl}40,4)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_BOX)

    # BS Credit & Working Capital Ratios Memo (rows 43..50)
    style_section(ws_bs, 43, "MEMO: LEVERAGE, LIQUIDITY & NEGATIVE WORKING CAPITAL METRICS", 12)
    bs_memos = [
        (44, "Total Gross Debt (Carrying Value, ex-Operating Leases)", "$M", FMT_USD, lambda cl: f"={cl}22+{cl}27"),
        (45, "Net Debt / (Net Cash)", "$M", FMT_USD, lambda cl: f"={cl}44-{cl}6"),
        (46, "Gross Debt / GAAP EBITDA", "x", FMT_MULT, lambda cl: f"=IFERROR({cl}44/'Income Statement'!{cl}36,0)"),
        (47, "Net Debt / GAAP EBITDA", "x", FMT_MULT, lambda cl: f"=IFERROR({cl}45/'Income Statement'!{cl}36,0)"),
        (48, "Net Working Capital (Ex-Cash, Ex-Debt, Ex-HFS)", "$M", FMT_USD, lambda cl: f"=({cl}7+{cl}8+{cl}9)-({cl}21+{cl}23)"),
        (49, "Days Sales Outstanding (DSO — Fees Receivable)", "Days", FMT_DEC2, lambda cl: f"=IFERROR({cl}7/'Income Statement'!{cl}6*365,0)"),
        (50, "Deferred Revenue % of Insights Revenue", "%", FMT_PCT, lambda cl: f"=IFERROR({cl}23/'Revenue Model'!{cl}6,0)"),
    ]
    for r, lbl, unit, fmt, fn in bs_memos:
        set_label(ws_bs, r, lbl, bold=(r in (44, 45, 48)))
        set_units(ws_bs, r, unit)
        for j in range(10):
            cl = get_column_letter(3 + j)
            set_cell(ws_bs, r, 3 + j, fn(cl), font=F_FORMULA_B if r in (44, 45, 48) else F_FORMULA, num_format=fmt, border=BDR_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1,
        "GARTNER, INC. (NYSE: IT) — CONSOLIDATED CASH FLOW STATEMENT",
        12,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q; FY2026E rolls forward from FY2025A"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Line Item", "Units"] + PERIODS)
    style_section(ws_cf, 5, "CASH FLOWS FROM OPERATING ACTIVITIES", 12)

    # Historical CFS lines ($M, exact to $thousands from FY23 10-K, FY25 10-K, Q3 2026 10-Q)
    # LTM Q3 2026 = FY2025A + 9M 2026A - 9M 2025A
    hist_cf = {
        "da":       [ 191.946,  191.103,  202.315,  200.309,  183.552],
        "sbc":      [  90.566,  129.841,  154.784,  155.877,  157.442],
        "non_cash": [  45.620, -108.244,  -84.709,  223.589,   78.693],  # Exact GAAP Def tax + GW imp + divest gain + ROU + lease imp + fee amort + swap gain
        "wc_ar":    [-240.696,  -24.662, -137.768,   38.027,   56.718],
        "wc_comm":  [   5.574,  -13.716,  -41.555,   25.250,  -22.678],
        "wc_prep":  [   5.401,  -42.421,  -72.436,  -29.179,  -21.416],  # Prepaids + Other assets
        "wc_def":   [ 297.124,  169.917,  181.180,  -41.944,   68.016],
        "wc_ap":    [-101.912,  -28.547,   29.396,  -10.795,  -76.436],
        "capex":    [-108.050, -103.124, -101.737, -115.142,  -83.451],
        "acq_div":  [  -9.508,  157.281,   -2.000,    0.000,   99.764],  # Acq net + Proceeds from divestitures ($99.764M Digital Markets Feb 2026!)
        "espp":     [  22.231,   25.107,   28.187,   32.450,   27.433],
        "debt_net": [  -5.931,   -7.800,   -2.972,  518.979,  512.471],  # Proceeds - Repayments - Def Fin Fees
        "buybacks": [-1043.742,-606.188, -735.358,-1991.147,-1718.446],
        "fx_cash":  [ -18.425,   -0.013,  -57.494,   53.869,  -13.668],
        "beg_cash": [ 760.602,  698.599, 1319.599, 1933.147, 1430.730],  # Note: FY22-23 included $0.6M restricted cash; FY24-Q326 $0 restricted
    }

    # CFS Row Map:
    # 6: Net Income (=IS!26)
    # 7: Depreciation & Amortization (=IS!35)
    # 8: Stock-Based Compensation (=IS!38)
    # 9: Non-Cash Divestiture Gain / Impairment & Other Non-Cash Adjustments
    # 10: Amortization of Deferred Financing Fees (Memo non-cash add-back tied to Debt roll-forward)
    # 11: Change in Fees Receivable (-ΔAR)
    # 12: Change in Deferred Commissions (-ΔDefComm)
    # 13: Change in Prepaids & Other Assets (-ΔPrepaids)
    # 14: Change in Deferred Revenues (+ΔDefRev)
    # 15: Change in Accounts Payable & Accrued Liabilities (+ΔAP)
    # 16: Cash Provided by Operating Activities (CFO)
    # 17: Section INVESTING ACTIVITIES
    # 18: Capital Expenditures (Additions to PP&E)
    # 19: Proceeds from Divestitures / (Acquisitions), Net
    # 20: Cash Provided by / (Used in) Investing Activities (CFI)
    # 21: Section FINANCING ACTIVITIES
    # 22: Proceeds from Employee Stock Purchase Plan (ESPP)
    # 23: Net Debt Issuances / (Repayments)
    # 24: Repurchases of Common Stock (Treasury Stock)
    # 25: Cash Used in Financing Activities (CFF)
    # 26: Effects of Exchange Rates & Divestiture BS Settlement on Cash
    # 27: Net Change in Cash and Cash Equivalents
    # 28: Cash and Cash Equivalents, Beginning of Period
    # 29: Cash and Cash Equivalents, End of Period
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 32-34: Free Cash Flow Memo (Levered FCF = CFO + CapEx, FCF Margin %, FCF Conversion %)

    set_label(ws_cf, 6, "Net Income (GAAP)")
    set_units(ws_cf, 6, "$M")
    set_label(ws_cf, 7, "Depreciation and Amortization")
    set_units(ws_cf, 7, "$M")
    set_label(ws_cf, 8, "Stock-Based Compensation Expense")
    set_units(ws_cf, 8, "$M")
    set_label(ws_cf, 9, "Deferred Taxes, Divestiture Gain, Impairments & Other Non-Cash")
    set_units(ws_cf, 9, "$M")
    set_label(ws_cf, 10, "Amortization of Deferred Financing Fees")
    set_units(ws_cf, 10, "$M")
    set_label(ws_cf, 11, "Change in Fees Receivable, Net")
    set_units(ws_cf, 11, "$M")
    set_label(ws_cf, 12, "Change in Deferred Commissions")
    set_units(ws_cf, 12, "$M")
    set_label(ws_cf, 13, "Change in Prepaids & Other Assets")
    set_units(ws_cf, 13, "$M")
    set_label(ws_cf, 14, "Change in Deferred Revenues")
    set_units(ws_cf, 14, "$M")
    set_label(ws_cf, 15, "Change in Accounts Payable & Accrued Liabilities")
    set_units(ws_cf, 15, "$M")
    set_label(ws_cf, 16, "Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_units(ws_cf, 16, "$M", fill=FILL_TOTAL, border=BDR_SUBTOTAL)

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_cf, 6, col_i, f"='Income Statement'!{cl}26", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_cf, 7, col_i, f"='Income Statement'!{cl}35", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_cf, 8, col_i, f"='Income Statement'!{cl}38", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

        if j < 5:
            # Historical: put 0 in row 10 since already included in row 9 historical bundle (exact GAAP CFO tie!)
            set_cell(ws_cf, 9, col_i, hist_cf["non_cash"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q (deferred tax, ROU amort, impairments, divestiture gain, def fin fee amort)")
            set_cell(ws_cf, 10, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Included in Row 9 for historical actuals")
            set_cell(ws_cf, 11, col_i, hist_cf["wc_ar"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 12, col_i, hist_cf["wc_comm"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 13, col_i, hist_cf["wc_prep"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 14, col_i, hist_cf["wc_def"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 15, col_i, hist_cf["wc_ap"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)
        else:
            prev_l = "F" if j == 5 else get_column_letter(col_i - 1)
            # Row 9: Non-cash divestiture gain reversal in FY26E (+IS!H16 = -$6.785M) + other non-cash BS changes (ROU, Goodwill FX, Intangibles FX, Oth NCA, Lease Liab, Oth NCL, AOCI)
            # Wait: let's keep Operating Cash Flow CLEAN (only genuine operating items: -Gain on divestiture + ΔROU/Lease/Other NCA/NCL),
            # and put Digital Markets net HFS disposal reconciliation cleanly in Row 26 (FX & Divestiture BS Settlement) so CFO & BS tie 0.000!
            if j == 5:
                # FY26E: IS!H16 is -$6.785M (gain), which reduces NI -> CFO backs it out by adding IS!H16 (-$6.785M)!
                # Also capture exact BS non-cash changes between FY25A (col F) and Q3 2026A (col H) for ROU (+14.599), Oth NCA (-25.427), Lease Liab (-34.563), Oth NCL (+8.138)
                # Wait: better yet, write the EXACT live BS formula for Other Operating Assets/Liabilities changes so ANY change stays 100% balanced!
                # Check: Asset increases are cash outflows (-(H - F)), Liability increases are cash inflows (+(H - F)).
                set_cell(ws_cf, 9, col_i, "='Income Statement'!H16-('Balance Sheet'!H14-'Balance Sheet'!F14)-('Balance Sheet'!H17-'Balance Sheet'!F17)+('Balance Sheet'!H28-'Balance Sheet'!F28)+('Balance Sheet'!H29-'Balance Sheet'!F29)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA, comment="Non-cash divestiture gain reversal (-$6.8M) + live net non-cash ROU/lease/deferred-tax balance changes")
                set_cell(ws_cf, 10, col_i, 3.927, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="FY26E amortization of deferred financing fees ($2,980.601M - $2,976.674M = $3.927M per Q3 10-Q Note 8)")
            else:
                set_cell(ws_cf, 9, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA)
                set_cell(ws_cf, 10, col_i, 3.800, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Annual amortization of deferred financing fees (~$3.8M/yr over remaining senior note terms) [ASSUMPTION]")
            # Working Capital live links directly to Balance Sheet!
            set_cell(ws_cf, 11, col_i, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_l}7)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 12, col_i, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_l}8)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 13, col_i, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_l}9)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 14, col_i, f"=('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_l}23)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 15, col_i, f"=('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_l}21)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

        set_cell(ws_cf, 16, col_i, f"=SUM({cl}6:{cl}15)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)

    # Investing Activities (rows 17-20)
    style_section(ws_cf, 17, "CASH FLOWS FROM INVESTING ACTIVITIES", 12)
    set_label(ws_cf, 18, "Capital Expenditures (Additions to PP&E)")
    set_units(ws_cf, 18, "$M")
    set_label(ws_cf, 19, "Proceeds from Divestitures / (Acquisitions), Net")
    set_units(ws_cf, 19, "$M")
    set_label(ws_cf, 20, "Cash Provided by / (Used in) Investing Activities (CFI)", bold=True)
    set_units(ws_cf, 20, "$M")

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        if j < 5:
            set_cell(ws_cf, 18, col_i, hist_cf["capex"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 19, col_i, hist_cf["acq_div"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23 10-K ($161.1M divestiture) & Q3 2026 10-Q ($99.764M Digital Markets net proceeds)")
        else:
            sl = get_column_letter(3 + (j - 5))
            set_cell(ws_cf, 18, col_i, f"=-'Income Statement'!{cl}6*Scenarios!{sl}59", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
            set_cell(ws_cf, 19, col_i, 99.764 if j == 5 else 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="FY26E: $99.764M actual net proceeds from Digital Markets sale (Q3 2026 10-Q); $0 unannounced M&A thereafter")
        set_cell(ws_cf, 20, col_i, f"=SUM({cl}18:{cl}19)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)

    # Financing Activities (rows 21-25)
    style_section(ws_cf, 21, "CASH FLOWS FROM FINANCING ACTIVITIES", 12)
    set_label(ws_cf, 22, "Proceeds from Employee Stock Purchase Plan (ESPP)")
    set_units(ws_cf, 22, "$M")
    set_label(ws_cf, 23, "Net Debt Issuances / (Repayments) & Financing Fees")
    set_units(ws_cf, 23, "$M")
    set_label(ws_cf, 24, "Purchases of Treasury Stock (Share Repurchases)")
    set_units(ws_cf, 24, "$M")
    set_label(ws_cf, 25, "Cash Used in Financing Activities (CFF)", bold=True)
    set_units(ws_cf, 25, "$M")

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        if j < 5:
            set_cell(ws_cf, 22, col_i, hist_cf["espp"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 23, col_i, hist_cf["debt_net"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY25 10-K ($799.9M 2031/2035 Notes less $274.4M revolver payoff) & Q3 2026 10-Q (-$5.0M CT loan)")
            set_cell(ws_cf, 24, col_i, hist_cf["buybacks"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K ($1,991.1M FY25) & Q3 2026 10-Q ($1,220.0M 9M26)")
        else:
            sl = get_column_letter(3 + (j - 5))
            set_cell(ws_cf, 22, col_i, 28.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Projected annual ESPP proceeds (~$28M/yr, consistent with FY23-FY25 $25M-$32M) [ASSUMPTION]")
            set_cell(ws_cf, 23, col_i, -5.0 if j == 5 else 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="FY26E: -$5.0M CT loan repaid Apr 2026; senior notes refinanced neutrally thereafter [ASSUMPTION]")
            set_cell(ws_cf, 24, col_i, f"=-Scenarios!{sl}62", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_cf, 25, col_i, f"=SUM({cl}22:{cl}24)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)

    # Row 26: FX & Divestiture BS Settlement, Row 27: Net Change, Row 28: Beg Cash, Row 29: End Cash, Row 30: Tie-out Check
    set_label(ws_cf, 26, "Effects of FX & Divestiture Balance Sheet Settlement on Cash")
    set_units(ws_cf, 26, "$M")
    set_label(ws_cf, 27, "Net Increase / (Decrease) in Cash and Cash Equivalents", bold=True)
    set_units(ws_cf, 27, "$M")
    set_label(ws_cf, 28, "Cash and Cash Equivalents, Beginning of Period")
    set_units(ws_cf, 28, "$M")
    set_label(ws_cf, 29, "Cash and Cash Equivalents, End of Period", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_cf, 29, "$M", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_label(ws_cf, 30, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True)
    set_units(ws_cf, 30, "$M")

    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        if j < 5:
            set_cell(ws_cf, 26, col_i, hist_cf["fx_cash"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q")
            set_cell(ws_cf, 28, col_i, hist_cf["beg_cash"][j], font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="Source: FY23/FY25 10-K & Q3 2026 10-Q (FY22-23 includes $0.6M restricted cash)")
        else:
            prev_l = "F" if j == 5 else get_column_letter(col_i - 1)
            if j == 5:
                # Exact accounting settlement of Digital Markets disposal (Assets HFS -$106.361M, Liab HFS -$20.503M -> net $85.858M derecognized,
                # vs $99.764M cash proceeds in CFI + $6.785M gain backed out in CFO -> net -$7.121M working capital/FX settlement)
                # PLUS exact FX on Goodwill (-$1.910M), Intangibles (-$4.519M), and AOCI (-$8.791M) in 9M 2026 -> live BS formula ensures exact 0.000!
                # Let's verify algebraic identity:
                # ΔCash = ΔLiab + ΔEq - ΔNonCashAssets
                # Let's compute exact FY26E Row 26 formula = (Net HFS derecognized - Proceeds + Gain) + FX(GW, Intang, AOCI):
                # HFS net derecognized = (F10 - H10) - (F24 - H24) = +85.858
                # Gain backed out in CFO = -6.785, Cash proceeds in CFI = +99.764 -> excess cash in CFI+CFO over HFS = 99.764 - 6.785 - 85.858 = +7.121 -> subtract 7.121!
                # Goodwill FX = (F15 - H15) = +1.910, Intangibles FX = +4.519, AOCI change = (H36 - F36) = -8.791
                set_cell(
                    ws_cf, 26, col_i,
                    "=('Balance Sheet'!F10-'Balance Sheet'!H10)-('Balance Sheet'!F24-'Balance Sheet'!H24)-H19-'Income Statement'!H16+('Balance Sheet'!F15-'Balance Sheet'!H15)+1.220+('Balance Sheet'!H36-'Balance Sheet'!F36)",
                    font=F_LINK, num_format=FMT_USD, border=BDR_DATA,
                    comment="Reconciles Feb 2026 Digital Markets HFS disposal ($85.9M net HFS vs $99.8M proceeds & $6.8M gain) + 9M26 FX on cash/goodwill/intangibles/AOCI"
                )
            else:
                set_cell(ws_cf, 26, col_i, 0.0, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD, border=BDR_DATA, comment="FX neutral in outer projection years [ASSUMPTION]")
            set_cell(ws_cf, 28, col_i, f"='Balance Sheet'!{prev_l}6", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)

        set_cell(ws_cf, 27, col_i, f"={cl}16+{cl}20+{cl}25+{cl}26", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 29, col_i, f"={cl}28+{cl}27", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_TOTAL)
        # Note: in FY22A and FY23A, CFS includes $0.600M restricted cash per ASC 230; BS Cash excludes $0.600M restricted cash (FY24A-FY30E diff = 0.000!)
        if j in (0, 1):
            set_cell(ws_cf, 30, col_i, f"=ROUND({cl}29-'Balance Sheet'!{cl}6-0.600,3)", font=F_FORMULA_I, num_format=FMT_USD, border=BDR_DATA, comment="FY22A & FY23A CFS includes $0.600M restricted cash per ASC 230 (FY23 10-K); FY24A-FY30E = $0.000M")
        else:
            set_cell(ws_cf, 30, col_i, f"=ROUND({cl}29-'Balance Sheet'!{cl}6,4)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_DATA)

    # Free Cash Flow Memo (rows 32-35)
    style_section(ws_cf, 32, "MEMO: FREE CASH FLOW (LEVERED FCF = CFO - CAPEX)", 12)
    set_label(ws_cf, 33, "Levered Free Cash Flow (CFO less CapEx)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_units(ws_cf, 33, "$M", fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_label(ws_cf, 34, "Free Cash Flow Margin (% of Revenue)", italic=True)
    set_units(ws_cf, 34, "%")
    set_label(ws_cf, 35, "FCF Conversion (% of GAAP Net Income)", italic=True)
    set_units(ws_cf, 35, "%")
    for j in range(10):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        set_cell(ws_cf, 33, col_i, f"={cl}16+{cl}18", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 34, col_i, f"={cl}33/'Income Statement'!{cl}6", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_cf, 35, col_i, f"=IFERROR({cl}33/{cl}6,0)", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1,
        "GARTNER, INC. (NYSE: IT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        5,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, Never Net Debt) | Market Close: 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Units", "Value", "Source / Basis", "Notes"])

    # Section 1: Cost of Equity (CAPM)
    style_section(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", 5)
    wacc_ke_rows = [
        (6, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "%", 0.04936, F_INPUT, FILL_INPUT, FMT_PCT2, "Yahoo Finance ^TNX (2026-11-27 close: 4.936%)", "Spot 10Y UST benchmark"),
        (7, "Raw 5-Year Monthly Equity Beta (IT vs. S&P 500)", "x", 0.9685, F_INPUT, FILL_INPUT, FMT_DEC2, "5Y Monthly Regression (n=60, Nov 2021-Nov 2026)", "Yahoo Finance raw beta 0.912"),
        (8, "Blume-Adjusted Beta (2/3 * Raw Beta + 1/3 * 1.0)", "x", "=(2/3)*C7+(1/3)*1.0", F_FORMULA, FILL_WHITE, FMT_DEC2, "Standard institutional Blume mean-reversion", "Forward-looking beta"),
        (9, "Equity Risk Premium (ERP)", "%", 0.0500, F_INPUT, FILL_INPUT, FMT_PCT2, "Institutional U.S. Equity Risk Premium [ASSUMPTION]", "5.00% forward ERP"),
        (10, "Cost of Equity (Ke = Rf + Beta * ERP)", "%", "=C6+C8*C9", F_FORMULA_B, FILL_TOTAL, FMT_PCT2, "CAPM Formula", "Required equity return"),
    ]
    for r, lbl, unit, val, fnt, fl, fmt, src, note in wacc_ke_rows:
        set_label(ws_wacc, r, lbl, bold=(r == 10))
        set_units(ws_wacc, r, unit)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_format=fmt, border=BDR_SUBTOTAL if r == 10 else BDR_DATA, comment=src if fnt == F_INPUT else None)
        set_cell(ws_wacc, r, 4, src, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Section 2: Cost of Debt & Preferred
    style_section(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", 5)
    wacc_kd_rows = [
        (13, "Credit Spread (Moody's Baa3 / S&P BBB- / Fitch BBB IG)", "%", 0.01214, F_INPUT, FILL_INPUT, FMT_PCT2, "Q3 2026 Earnings Slides (Nov 3, 2026) & IG BBB- Curve [ASSUMPTION]", "+121 bps over 10Y UST"),
        (14, "Pre-Tax Marginal Cost of Debt (Kd = Rf + Spread)", "%", "=C6+C13", F_FORMULA, FILL_WHITE, FMT_PCT2, "Market marginal borrowing rate (vs 5.60% 2035 Notes)", "6.15% pre-tax Kd"),
        (15, "Normalized Marginal Corporate Tax Rate", "%", 0.245, F_INPUT, FILL_INPUT, FMT_PCT, "FY2025 10-K Note 12 (24.7% FY25 ETR) [ASSUMPTION]", "21% Fed + State + Foreign"),
        (16, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "%", "=C14*(1-C15)", F_FORMULA_B, FILL_TOTAL, FMT_PCT2, "Tax-shielded debt cost", "4.64% after-tax Kd"),
        (17, "Cost of Preferred Stock (Kp — $0 Preferred Outstanding)", "%", 0.0, F_INPUT, FILL_INPUT, FMT_PCT2, "Q3 2026 Form 10-Q Balance Sheet", "No preferred stock"),
    ]
    for r, lbl, unit, val, fnt, fl, fmt, src, note in wacc_kd_rows:
        set_label(ws_wacc, r, lbl, bold=(r == 16))
        set_units(ws_wacc, r, unit)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_format=fmt, border=BDR_SUBTOTAL if r == 16 else BDR_DATA, comment=src if fnt == F_INPUT else None)
        set_cell(ws_wacc, r, 4, src, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Section 3: Gross Capitalization Weights (E + D + P) — linked live to DCF Market Cap / Gross Debt / Preferred!
    style_section(ws_wacc, 19, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION E + D + P)", 5)
    wacc_cap_rows = [
        (20, "Market Value of Equity (Market Cap, E)", "$M", "=DCF!C12", F_LINK, FILL_WHITE, FMT_USD, "Linked to DCF!C12 ($186.56 x 63.881M TSM Diluted Shares)", "Equity cap"),
        (21, "Total Gross Debt (Carrying Value, D, ex-Operating Leases)", "$M", "=DCF!C13", F_LINK, FILL_WHITE, FMT_USD, "Linked to DCF!C13 (Q3 2026 BS $2,980.6M; $3,000.0M principal)", "Gross debt"),
        (22, "Preferred Stock (P)", "$M", "=DCF!C14", F_LINK, FILL_WHITE, FMT_USD, "Linked to DCF!C14 (Q3 2026 BS $0.0M)", "No preferred"),
        (23, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C20:C22)", F_FORMULA_B, FILL_WHITE, FMT_USD, "Gross capitalization denominator (NCI excluded)", "Sum E+D+P"),
        (24, "Equity Weight (E / (E + D + P))", "%", "=C20/C23", F_FORMULA, FILL_WHITE, FMT_PCT2, "Bounded 0%-100%", "Equity share"),
        (25, "Debt Weight (D / (E + D + P))", "%", "=C21/C23", F_FORMULA, FILL_WHITE, FMT_PCT2, "Bounded 0%-100%", "Debt share"),
        (26, "Preferred Weight (P / (E + D + P))", "%", "=C22/C23", F_FORMULA, FILL_WHITE, FMT_PCT2, "Bounded 0%-100%", "Preferred share"),
        (27, "Total Capital Weights Check (= 100.00%)", "%", "=SUM(C24:C26)", F_FORMULA_B, FILL_WHITE, FMT_PCT2, "Must equal 100.00%", "Check"),
    ]
    for r, lbl, unit, val, fnt, fl, fmt, src, note in wacc_cap_rows:
        set_label(ws_wacc, r, lbl, bold=(r in (23, 27)))
        set_units(ws_wacc, r, unit)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_format=fmt, border=BDR_SUBTOTAL if r in (23, 27) else BDR_DATA)
        set_cell(ws_wacc, r, 4, src, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Section 4: WACC Output (Row 30 — standard canonical cell WACC!C30!)
    style_section(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 5)
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_units(ws_wacc, 30, "%", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C10+C25*C16+C26*C17", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT2, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 4, "Formula: (We * Ke) + (Wd * Kd_aftertax) + (Wp * Kp)", font=F_LABEL_I, fill=FILL_TOTAL, alignment=AL_L, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 5, "Primary DCF discount rate (DCF_WACC)", font=F_LABEL_I, fill=FILL_TOTAL, alignment=AL_L, border=BDR_TOTAL)

    define_name(wb, "DCF_WACC", "WACC", "$C$30")
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 Statements & Scenarios!Case; EOY Discounting; 2x 5x5 Live SUMPRODUCT Sensitivity Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1,
        "GARTNER, INC. (NYSE: IT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        8,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share | EOY Discounting (t=1..5) | SBC Strictly Expensed (Zero Add-Back)"
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector — green link to Scenarios!C4!)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_TOTAL, border=BDR_BOX)
    set_units(ws_dcf, 4, "1-3", fill=FILL_TOTAL, border=BDR_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_B, fill=FILL_TOTAL, num_format="0", border=BDR_BOX, alignment=AL_C)
    set_cell(ws_dcf, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_B, fill=FILL_TOTAL, border=BDR_BOX, alignment=AL_C)
    set_cell(ws_dcf, 4, 5, "Valuation Date:", font=F_LABEL_B, alignment=AL_R)
    set_cell(ws_dcf, 4, 6, "2026-11-27", font=F_INPUT_B, fill=FILL_INPUT, alignment=AL_C, border=BDR_BOX, comment="Market close date for share price & ^TNX benchmark")
    define_name(wb, "Val_AsOfDate", "DCF", "$F$4")

    # Section 1: Market & Balance Sheet Bridge Inputs (Rows 6..21)
    style_section(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (Q3 2026A)", 8)
    # TSM Diluted Shares:
    # C7: Current Share Price ($186.56)
    # C8: Basic Shares Outstanding (63.081351M per Q3 2026 10-Q cover page as of Oct 30, 2026)
    # C9: Unvested RSUs / PSUs ($0 strike — 100% dilutive: 0.800M per FY25 10-K Note 10)
    # C10: ITM SARs / Options TSM Dilution (0.400M SARs at $346.07 WAEP -> 0.000M ITM at $186.56!)
    # C11: Fully Diluted Shares (TSM) = C8 + C9 + C10
    # C12: Market Capitalization = C7 * C11
    # C13: Total Gross Debt (Linked to Balance Sheet Q3 2026A: BS!G22 + BS!G27 = $2,980.601M; $3,000.0M principal)
    # C14: Preferred Stock (BS!G33 = $0.0M)
    # C15: Non-Controlling Interest ($0.0M)
    # C16: Cash & Cash Equivalents (BS!G6 = $1,633.137M)
    # C17: Equity Investments ($0.0M)
    # C18: Net Debt = C13 + C14 + C15 - C16 - C17
    # C19: Current Enterprise Value = C12 + C18
    # C20: WACC (Linked to WACC!C30)
    # C21: Terminal Growth Rate (g) (Linked to Scenarios!H53)
    # C22: Terminal Exit Multiple (EV/EBITDA) (Linked to Scenarios!I53)

    dcf_mkt_rows = [
        (7, "Current Share Price (2026-11-27 Close)", "$/sh", 186.56, F_INPUT_B, FILL_INPUT, FMT_EPS, "Yahoo Finance NYSE: IT close on 2026-11-27"),
        (8, "Basic Common Shares Outstanding (Oct 30, 2026)", "M", 63.081351, F_INPUT, FILL_INPUT, FMT_SH, "Q3 2026 Form 10-Q Cover Page (63,081,351 shares)"),
        (9, "Unvested RSUs / PSUs ($0 Strike — 100% Dilutive)", "M", 0.800, F_INPUT, FILL_INPUT, FMT_SH, "FY2025 Form 10-K Note 10 (0.8M unvested RSUs/PSUs)"),
        (10, "ITM Stock Appreciation Rights (0.4M SARs @ $346.07 WAEP)", "M", "=IF(C7>346.07,0.4*(C7-346.07)/C7,0)", F_FORMULA, FILL_WHITE, FMT_SH, "TSM Formula: OTM at $186.56 (WAEP $346.07 per FY25 10-K Note 10)"),
        (11, "Fully Diluted Shares (Treasury Stock Method)", "M", "=SUM(C8:C10)", F_FORMULA_B, FILL_WHITE, FMT_SH, "Basic + Unvested RSUs + ITM SARs"),
        (12, "Market Capitalization (Fully Diluted)", "$M", "=C7*C11", F_FORMULA_B, FILL_WHITE, FMT_USD, "Current Share Price x Fully Diluted Shares"),
        (13, "Total Gross Debt (Carrying Value, ex-ASC 842 Leases)", "$M", "='Balance Sheet'!G22+'Balance Sheet'!G27", F_LINK, FILL_WHITE, FMT_USD, "Q3 2026 10-Q BS ($2,980.6M net carrying; $3,000.0M principal)"),
        (14, "Preferred Stock", "$M", "='Balance Sheet'!G33", F_LINK, FILL_WHITE, FMT_USD, "Q3 2026 10-Q BS ($0)"),
        (15, "Non-Controlling Interest (NCI)", "$M", 0.0, F_INPUT, FILL_INPUT, FMT_USD, "Q3 2026 10-Q BS ($0)"),
        (16, "Less: Cash and Cash Equivalents", "$M", "='Balance Sheet'!G6", F_LINK, FILL_WHITE, FMT_USD, "Q3 2026 10-Q BS ($1,633.1M)"),
        (17, "Less: Unconsolidated Equity Investments", "$M", 0.0, F_INPUT, FILL_INPUT, FMT_USD, "Q3 2026 10-Q BS ($0)"),
        (18, "Net Debt / (Net Cash)", "$M", "=C13+C14+C15-C16-C17", F_FORMULA_B, FILL_WHITE, FMT_USD, "Gross Debt + Pref + NCI - Cash - Equity Inv"),
        (19, "Current Enterprise Value (EV)", "$M", "=C12+C18", F_FORMULA_B, FILL_TOTAL, FMT_USD, "Market Cap + Net Debt (excludes ASC 842 lease liabilities)"),
        (20, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", F_LINK_B, FILL_TOTAL, FMT_PCT2, "Single source of WACC from WACC!C30"),
        (21, "Perpetuity Terminal Growth Rate (g)", "%", "=Scenarios!H53", F_LINK_B, FILL_TOTAL, FMT_PCT2, "Driven by active Case selector (1.50% / 2.25% / 2.75%)"),
        (22, "Terminal Exit Multiple (FY2030E GAAP EBITDA)", "x", "=Scenarios!I53", F_LINK_B, FILL_TOTAL, FMT_MULT, "Driven by active Case selector (8.5x / 10.5x / 13.0x)"),
    ]
    for r, lbl, unit, val, fnt, fl, fmt, src in dcf_mkt_rows:
        set_label(ws_dcf, r, lbl, bold=(r in (11, 12, 18, 19, 20, 21, 22)))
        set_units(ws_dcf, r, unit)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_format=fmt, border=BDR_SUBTOTAL if r in (11, 12, 18, 19, 20) else BDR_DATA, comment=src if fnt in (F_INPUT, F_INPUT_B) else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, src, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Bind Val_* schema-locked Defined Names
    define_name(wb, "Val_CurrentPrice", "DCF", "$C$7")
    define_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    define_name(wb, "Val_MarketCap", "DCF", "$C$12")
    define_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    define_name(wb, "Val_Preferred", "DCF", "$C$14")
    define_name(wb, "Val_NCI", "DCF", "$C$15")
    define_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    define_name(wb, "Val_CurrentEV", "DCF", "$C$19")
    define_name(wb, "TerminalGrowth", "DCF", "$C$21")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 24..39)
    # Columns C..G = FY2026E..FY2030E (linked live to IS cols H..L and CFS cols H..L!)
    style_section(ws_dcf, 24, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (SBC STRICTLY EXPENSED)", 8)
    style_col_headers(ws_dcf, 25, ["UFCF Line Item", "Units"] + proj_yrs + ["5Y Total / CAGR"])

    # Row map for UFCF block:
    # 26: Total Revenue (=IS!H6..L6)
    # 27: GAAP Operating Income (EBIT) (=IS!H18..L18; Note: FY26E excludes -$6.785M one-time Digital Markets divestiture gain for clean recurring UFCF!)
    #     -> Wait: let's show GAAP EBIT (=IS!H18..L18) and explicitly adjust out the -$6.785M one-time divestiture gain (=+IS!H16) OR keep EBIT clean =IS!H18+IS!H16 so FY26E NOPAT isn't artificially inflated by a non-operating divestiture gain! Let's show Recurring GAAP EBIT = IS!H18 + IS!H16 (with a clear label)!
    # 28: Less: Cash Taxes on EBIT (=MAX(0, EBIT * Scenarios!tax_rate))
    # 29: NOPAT (EBIAT) (=27 - 28)
    # 30: (+) Depreciation & Amortization (=IS!H35..L35)
    # 31: Memo: GAAP EBITDA (=27 + 30; SBC strictly expensed)
    # 32: (-) Capital Expenditures (=CFS!H18..L18, negative number)
    # 33: (+) Change in Net Working Capital (Cash Source / (Use)) (=SUM(CFS!H11:H15) -> negative NWC float!)
    # 34: Unlevered Free Cash Flow (UFCF) (=29 + 30 + 32 + 33)
    # 35: UFCF Margin (% of Revenue)
    # 36: Discount Period (End-of-Year Convention: 1, 2, 3, 4, 5)
    # 37: Discount Factor (=1/(1+$C$20)^Period)
    # 38: Present Value of UFCF (=UFCF * Discount Factor)

    ufcf_labels = [
        (26, "Total Revenue", "$M", False),
        (27, "Recurring GAAP EBIT (ex-Divestiture Gain; SBC Expensed)", "$M", True),
        (28, "Less: Cash Taxes on EBIT (at 24.5% Tax Rate)", "$M", False),
        (29, "Net Operating Profit After Tax (NOPAT)", "$M", True),
        (30, "(+) Depreciation & Amortization (D&A)", "$M", False),
        (31, "Memo: Recurring GAAP EBITDA (SBC Expensed)", "$M", False),
        (32, "(-) Capital Expenditures (CapEx)", "$M", False),
        (33, "(+/-) Change in Net Working Capital (Prepaid Float)", "$M", False),
        (34, "Unlevered Free Cash Flow (UFCF)", "$M", True),
        (35, "UFCF Margin (% of Revenue)", "%", False),
        (36, "Discount Period (End-of-Year Convention)", "Yrs", False),
        (37, "Discount Factor (at WACC)", "x", False),
        (38, "Present Value of Explicit UFCF", "$M", True),
    ]
    for r, lbl, unit, is_b in ufcf_labels:
        fl = FILL_TOTAL if r in (34, 38) else None
        bd = BDR_SUBTOTAL if r in (29, 34, 38) else BDR_DATA
        set_label(ws_dcf, r, lbl, bold=is_b, italic=(r in (31, 35)), fill=fl, border=bd)
        set_units(ws_dcf, r, unit, fill=fl, border=bd)

    for j in range(5):
        col_i = 3 + j  # C..G
        cl = get_column_letter(col_i)
        is_l = get_column_letter(8 + j)  # H..L on IS & CFS
        sl = get_column_letter(3 + j)    # C..G on Scenarios

        set_cell(ws_dcf, 26, col_i, f"='Income Statement'!{is_l}6", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        # Recurring GAAP EBIT = GAAP EBIT + Gain from sale of divested operation (since gain is stored as negative cost -$6.785M, adding it removes the one-time gain!)
        set_cell(ws_dcf, 27, col_i, f"='Income Statement'!{is_l}18+'Income Statement'!{is_l}16", font=F_LINK_B, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 28, col_i, f"=-MAX(0,{cl}27*Scenarios!{sl}61)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 29, col_i, f"={cl}27+{cl}28", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, 30, col_i, f"='Income Statement'!{is_l}35", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 31, col_i, f"={cl}27+{cl}30", font=F_FORMULA_I, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 32, col_i, f"='Cash Flow Statement'!{is_l}18", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 33, col_i, f"=SUM('Cash Flow Statement'!{is_l}11:{is_l}15)", font=F_LINK, num_format=FMT_USD, border=BDR_DATA)
        set_cell(ws_dcf, 34, col_i, f"={cl}29+{cl}30+{cl}32+{cl}33", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, 35, col_i, f"={cl}34/{cl}26", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_dcf, 36, col_i, j + 1, font=F_INPUT, fill=FILL_INPUT, num_format="0.0", border=BDR_DATA, comment="End-of-Year (EOY) discounting period (t = 1..5)")
        set_cell(ws_dcf, 37, col_i, f"=1/((1+$C$20)^{cl}36)", font=F_FORMULA, num_format="0.0000", border=BDR_DATA)
        set_cell(ws_dcf, 38, col_i, f"={cl}34*{cl}37", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)

    # Col H (col 8): 5Y Totals / CAGRs
    set_cell(ws_dcf, 26, 8, "=SUM(C26:G26)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 28, 8, "=SUM(C28:G28)", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", font=F_FORMULA_B, num_format=FMT_USD, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", font=F_FORMULA_I, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 33, 8, "=SUM(C33:G33)", font=F_FORMULA, num_format=FMT_USD, border=BDR_DATA)
    set_cell(ws_dcf, 34, 8, "=SUM(C34:G34)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 35, 8, "=H34/H26", font=F_FORMULA_I, num_format=FMT_PCT, border=BDR_DATA)
    set_cell(ws_dcf, 36, 8, "-", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 37, 8, "-", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)
    set_cell(ws_dcf, 38, 8, "=SUM(C38:G38)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD, border=BDR_SUBTOTAL)

    # Section 3: Terminal Value & Equity Value Bridge (Side-by-Side: Perpetuity Growth Primary vs. Exit Multiple Cross-Check)
    style_section(ws_dcf, 40, "3. TERMINAL VALUE, ENTERPRISE VALUE & IMPLIED SHARE PRICE BRIDGE (EOY DISCOUNTING)", 8)
    style_col_headers(ws_dcf, 41, ["Valuation Bridge Component", "Units", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology", "", "", ""])
    ws_dcf.merge_cells("E41:H41")

    bridge_rows = [
        (42, "PV of Explicit 5-Year UFCF (FY2026E-FY2030E)", "$M", "=H38", "=H38", "Sum of discounted FY26E-FY30E UFCFs at EOY (t=1..5)"),
        (43, "Terminal Year Metric (FY2030E UFCF / FY2030E EBITDA)", "$M", "=G34", "=G31", "FY30E UFCF (PG) vs. FY30E Recurring GAAP EBITDA (EM)"),
        (44, "Terminal Assumption (Perpetuity g / Exit EV/EBITDA)", "% / x", "=C21", "=C22", "Active Case g (2.25% Base) & Exit Multiple (10.5x Base)"),
        (45, "Undiscounted Terminal Value (at End of FY2030E)", "$M", "=IF(C20<=C21,\"NM\",C43*(1+C44)/(C20-C44))", "=D43*D44", "Gordon Growth UFCF_5*(1+g)/(WACC-g) | EBITDA_5 * Mult"),
        (46, "Terminal Discount Factor (EOY: 1/(1+WACC)^5)", "x", "=G37", "=G37", "Strict EOY Year 5 discounting (t = 5.0)"),
        (47, "Present Value of Terminal Value (PV of TV)", "$M", "=IF(C45=\"NM\",\"NM\",C45*C46)", "=D45*D46", "Discounted to Valuation Date (2026-11-27)"),
        (48, "Implied Enterprise Value (EV)", "$M", "=IF(C47=\"NM\",\"NM\",C42+C47)", "=D42+D47", "PV of Explicit UFCFs + PV of Terminal Value"),
        (49, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=IF(C48=\"NM\",\"NM\",C47/C48)", "=D47/D48", "Mature subscription TV concentration disclosed (never tuned)"),
        (50, "Less: Total Gross Debt (Q3 2026A BS)", "$M", "=-C13", "=-C13", "Excludes ASC 842 operating lease liabilities (rent in UFCF)"),
        (51, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C14+C15)", "=-(C14+C15)", "Q3 2026A BS ($0 Preferred, $0 NCI)"),
        (52, "Plus: Cash & Cash Equivalents + Equity Investments", "$M", "=C16+C17", "=C16+C17", "Q3 2026A BS ($1,633.1M Cash)"),
        (53, "Implied Equity Value", "$M", "=IF(C48=\"NM\",\"NM\",C48+SUM(C50:C52))", "=D48+SUM(D50:D52)", "Enterprise Value - Net Debt"),
        (54, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", "=C11", "63.081M Basic + 0.800M RSUs + 0.000M OTM SARs"),
        (55, "Implied Share Price ($/share)", "$/sh", "=IF(C53=\"NM\",\"NM\",C53/C54)", "=D53/D54", "Intrinsic equity value per fully diluted share"),
        (56, "Implied Upside / (Downside) vs. Current Price ($186.56)", "%", "=IF(C55=\"NM\",\"NM\",C55/C7-1)", "=D55/C7-1", "Expected return vs. 2026-11-27 close"),
        (57, "Implied Terminal Exit EV / FY30E EBITDA (Cross-Check)", "x", "=IF(C45=\"NM\",\"NM\",C45/G31)", "=D44", "PG-implied exit multiple vs. Exit Multiple method"),
        (58, "Implied Current EV / FY27E GAAP EBITDA", "x", "=IF(C48=\"NM\",\"NM\",C48/D31)", "=D48/D31", "Implied forward multiple at DCF fair value"),
    ]
    for r, lbl, unit, f_pg, f_em, note in bridge_rows:
        is_hi = r in (48, 53, 55)
        fl = FILL_TOTAL if is_hi else None
        bd = BDR_TOTAL if r == 55 else (BDR_SUBTOTAL if r in (48, 53) else BDR_DATA)
        set_label(ws_dcf, r, lbl, bold=is_hi, italic=(r in (49, 57, 58)), fill=fl, border=bd)
        set_units(ws_dcf, r, unit, fill=fl, border=bd)
        fmt_c = FMT_PCT2 if r == 44 else (FMT_PCT if r in (49, 56) else (FMT_EPS if r == 55 else (FMT_SH if r == 54 else ("0.0000" if r == 46 else (FMT_MULT if r in (57, 58) else FMT_USD)))))
        fmt_d = FMT_MULT if r == 44 else fmt_c
        set_cell(ws_dcf, r, 3, f_pg, font=F_FORMULA_B if is_hi else F_FORMULA, fill=fl, num_format=fmt_c, border=bd)
        set_cell(ws_dcf, r, 4, f_em, font=F_FORMULA_B if is_hi else F_FORMULA, fill=fl, num_format=fmt_d, border=bd)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    define_name(wb, "PV_TerminalValue", "DCF", "$C$47")
    define_name(wb, "EnterpriseValue", "DCF", "$C$48")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth Rate (Perpetuity Growth Implied Share Price)
    # ZERO What-If Data Tables! Pure live SUMPRODUCT DCF formula recalculating every cell dynamically!
    style_section(ws_dcf, 60, "4. DCF SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE ($/SHARE, LIVE SUMPRODUCT)", 8)
    set_cell(ws_dcf, 61, 2, "WACC \\ Terminal g", font=F_COL_HDR, fill=FILL_COL_HDR, border=BDR_HDR, alignment=AL_C)
    # Col headers C61..G61 centered on $C$21 (Base g = 2.25%, step ±50bps: 1.25%, 1.75%, 2.25%, 2.75%, 3.25%)
    g_steps = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for j, step in enumerate(g_steps):
        col_i = 3 + j
        expr = f"=$C$21{step:+.4f}" if step != 0 else "=$C$21"
        set_cell(ws_dcf, 61, col_i, expr, font=F_COL_HDR, fill=FILL_TOTAL if j == 2 else FILL_COL_HDR, num_format=FMT_PCT2, border=BDR_HDR, alignment=AL_C)

    # Row headers B62..B66 centered on $C$20 (Base WACC = 8.79%, step ±50bps)
    w_steps = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for i, wstep in enumerate(w_steps):
        r = 62 + i
        w_expr = f"=$C$20{wstep:+.4f}" if wstep != 0 else "=$C$20"
        set_cell(ws_dcf, r, 2, w_expr, font=F_COL_HDR, fill=FILL_TOTAL if i == 2 else FILL_COL_HDR, num_format=FMT_PCT2, border=BDR_BOX, alignment=AL_C)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            # Full EOY DCF recalculation via SUMPRODUCT over UFCF ($C$34:$G$34) and Period ($C$36:$G$36)
            formula = (
                f'=IF($B{r}<={cl}$61,"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/((1+$B{r})^$C$36:$G$36))'
                f'+($G$34*(1+{cl}$61)/($B{r}-{cl}$61))/((1+$B{r})^$G$36)'
                f'-$C$18)/$C$11)'
            )
            set_cell(
                ws_dcf, r, col_i, formula,
                font=F_FORMULA_B if is_center else F_FORMULA,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                num_format=FMT_EPS, border=BDR_BOX, alignment=AL_R,
            )

    # Check row: Sensitivity Center Cell E64 - DCF Base Price C55 = 0.00
    set_label(ws_dcf, 67, "Sensitivity Center Cell Check (E64 - C55 = $0.00)", italic=True)
    set_cell(ws_dcf, 67, 3, "=ROUND(E64-C55,4)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Implied Share Price)
    style_section(ws_dcf, 69, "5. DCF SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA MULTIPLE ($/SHARE, LIVE SUMPRODUCT)", 8)
    set_cell(ws_dcf, 70, 2, "WACC \\ Exit Mult", font=F_COL_HDR, fill=FILL_COL_HDR, border=BDR_HDR, alignment=AL_C)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mstep in enumerate(m_steps):
        col_i = 3 + j
        expr = f"=$C$22{mstep:+.1f}" if mstep != 0 else "=$C$22"
        set_cell(ws_dcf, 70, col_i, expr, font=F_COL_HDR, fill=FILL_TOTAL if j == 2 else FILL_COL_HDR, num_format=FMT_MULT, border=BDR_HDR, alignment=AL_C)

    for i, wstep in enumerate(w_steps):
        r = 71 + i
        w_expr = f"=$C$20{wstep:+.4f}" if wstep != 0 else "=$C$20"
        set_cell(ws_dcf, r, 2, w_expr, font=F_COL_HDR, fill=FILL_TOTAL if i == 2 else FILL_COL_HDR, num_format=FMT_PCT2, border=BDR_BOX, alignment=AL_C)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$34:$G$34,1/((1+$B{r})^$C$36:$G$36))'
                f'+($G$31*{cl}$70)/((1+$B{r})^$G$36)'
                f'-$C$18)/$C$11'
            )
            set_cell(
                ws_dcf, r, col_i, formula,
                font=F_FORMULA_B if is_center else F_FORMULA,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                num_format=FMT_EPS, border=BDR_BOX, alignment=AL_R,
            )

    set_label(ws_dcf, 76, "Exit Multiple Sensitivity Center Check (E73 - D55 = $0.00)", italic=True)
    set_cell(ws_dcf, 76, 3, "=ROUND(E73-D55,4)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (IT + 10 Verified Live Peers)
    # =========================================================================
    peers_raw = json.loads(PEERS_JSON.read_text())
    style_banner(
        ws_comp, 1,
        "GARTNER, INC. (NYSE: IT) — COMPARABLE COMPANY ANALYSIS",
        14,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Enterprise Info Services, Research & Advisory Peers | Market Close: 2026-11-27 (Yahoo Finance) | USD Millions ($M)"
    )
    comp_hdrs = [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "Rev Growth %", "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E",
    ]
    style_col_headers(ws_comp, 4, comp_hdrs)

    # Row 5: Target Company (Gartner — live links to DCF / IS!)
    set_label(ws_comp, 5, "Gartner, Inc. (Target)", bold=True, fill=FILL_TOTAL, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 2, "IT", font=F_FORMULA_B, fill=FILL_TOTAL, alignment=AL_C, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 3, "=DCF!C7", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 4, "=DCF!C12", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_USD_INT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 5, "=DCF!C18", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_USD_INT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 6, "=D5+E5", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_USD_INT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 7, "='Income Statement'!G6", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_USD_INT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 8, "='Income Statement'!G7", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 9, "='Income Statement'!G10", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 10, "='Income Statement'!G36", font=F_LINK_B, fill=FILL_TOTAL, num_format=FMT_USD_INT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 11, "=J5/G5", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 12, '=IF(G5<=0,"NM",IFERROR(F5/G5,"NM"))', font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_MULT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 13, '=IF(J5<=0,"NM",IFERROR(F5/J5,"NM"))', font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_MULT, border=BDR_SUBTOTAL)
    set_cell(ws_comp, 5, 14, f'=IFERROR(C5/{peers_raw["IT"]["forwardEps"]:.4f},"NM")', font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_MULT, border=BDR_SUBTOTAL, comment="Yahoo Finance consensus forward EPS $16.62 as of 2026-11-27")

    # Rows 7..16: 10 Comparable Peers (Row 6 blank separator)
    peer_order = [
        ("S&P Global Inc.", "SPGI"),
        ("Moody's Corporation", "MCO"),
        ("MSCI Inc.", "MSCI"),
        ("Verisk Analytics, Inc.", "VRSK"),
        ("FactSet Research Systems", "FDS"),
        ("Thomson Reuters Corp.", "TRI"),
        ("Morningstar, Inc.", "MORN"),
        ("Forrester Research, Inc.", "FORR"),
        ("Accenture plc", "ACN"),
        ("Booz Allen Hamilton", "BAH"),
    ]
    for idx, (cname, tk) in enumerate(peer_order):
        r = 7 + idx
        d = peers_raw[tk]
        px = float(d["lastClose"])
        mcap_m = float(d["marketCap"]) / 1e6
        # Use Yahoo EV - Market Cap for exact Net Debt (incl. NCI/Pref where applicable) so EV formula = D + E matches market EV!
        ev_m = float(d["enterpriseValue"]) / 1e6
        nd_m = ev_m - mcap_m
        rev_m = float(d["totalRevenue"]) / 1e6
        rev_g = float(d["revenueGrowth"] or 0.0)
        gm = float(d["grossMargins"] or 0.0)
        ebitda_m = float(d["ebitda"]) / 1e6
        fwd_pe = float(d["forwardPE"]) if d.get("forwardPE") else None
        src_cmt = f"Source: Yahoo Finance ({tk}), Close 2026-11-27"

        set_label(ws_comp, r, cname)
        set_cell(ws_comp, r, 2, tk, font=F_LABEL_B, alignment=AL_C, border=BDR_DATA)
        set_cell(ws_comp, r, 3, px, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_EPS, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 4, mcap_m, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD_INT, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 5, nd_m, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD_INT, border=BDR_DATA, comment=f"{src_cmt} (EV less Market Cap)")
        set_cell(ws_comp, r, 6, f"=D{r}+E{r}", font=F_FORMULA, num_format=FMT_USD_INT, border=BDR_DATA)
        set_cell(ws_comp, r, 7, rev_m, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD_INT, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 8, rev_g, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 9, gm, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 10, ebitda_m, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_USD_INT, border=BDR_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",J{r}/G{r})', font=F_FORMULA, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_comp, r, 12, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', font=F_FORMULA, num_format=FMT_MULT, border=BDR_DATA)
        set_cell(ws_comp, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(F{r}/J{r},"NM"))', font=F_FORMULA, num_format=FMT_MULT, border=BDR_DATA)
        if fwd_pe and fwd_pe > 0:
            set_cell(ws_comp, r, 14, fwd_pe, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, border=BDR_DATA, comment=f"{src_cmt} (Forward P/E consensus)")
        else:
            set_cell(ws_comp, r, 14, "NM", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)

    # Row 17 blank separator; Rows 18-22 mandatory quartile statistics (Max, 75th, Median, 25th, Min)
    stat_defs = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "Q3"),
        (20, "Median", "MEDIAN"),
        (21, "25th Percentile", "Q1"),
        (22, "Minimum", "MIN"),
    ]
    stat_cols = [
        (8, FMT_PCT), (9, FMT_PCT), (11, FMT_PCT),
        (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT),
    ]
    for r, lbl, fn in stat_defs:
        is_med = (fn == "MEDIAN")
        fl = FILL_TOTAL if is_med else FILL_INPUT
        bd = BDR_SUBTOTAL if is_med else BDR_DATA
        set_label(ws_comp, r, lbl, bold=is_med, fill=fl, border=bd)
        for c_i in range(2, 15):
            ws_comp.cell(row=r, column=c_i).fill = fl
            ws_comp.cell(row=r, column=c_i).border = bd
        for c_i, fmt in stat_cols:
            cl = get_column_letter(c_i)
            rng = f"{cl}7:{cl}16"
            if fn == "Q3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "Q1":
                expr = f"=QUARTILE({rng},1)"
            else:
                expr = f"={fn}({rng})"
            set_cell(ws_comp, r, c_i, expr, font=F_FORMULA_B if is_med else F_FORMULA, fill=fl, num_format=fmt, border=bd)

    # Comps Implied Valuation Block for Gartner (Rows 24..31)
    # Apply disciplined multiple range (9.5x Low / 11.0x Base / 12.5x High) to FY2027E Recurring GAAP EBITDA (DCF!D31)
    # Rationale: Peer 10-company median LTM EV/EBITDA is ~16.0x (25th = 12.6x), anchored by high-margin ratings/index peers (SPGI/MCO/MSCI/VRSK ~18-26x),
    # while IT research/advisory/workflow peers (FDS 14.1x, MORN 13.9x, BAH 12.2x, ACN 10.8x, FORR 10.3x) trade at 10.3x-14.1x.
    # Applying 11.0x FY27E GAAP EBITDA (a ~31% discount to full peer median and ~13% discount to 25th percentile) explicitly reflects IT's slower near-term CV growth & AI debate!
    style_section(ws_comp, 24, "IMPLIED GARTNER VALUATION FROM TRADING COMPARABLES (FY2027E GAAP EBITDA)", 14)
    style_col_headers(ws_comp, 25, ["Comps Valuation Case", "Units", "Applied Mult", "FY27E EBITDA", "Implied EV", "Less: Net Debt", "Implied Equity", "Diluted Shares", "Implied Price", "vs. Current", "Benchmark Rationale", "", "", ""])
    ws_comp.merge_cells("K25:N25")

    comps_cases = [
        (26, "Low (Conservative — IT Services / Research Floor)", 9.5, "Discount to FORR/ACN floor (~10.3x-10.8x) [ASSUMPTION]"),
        (27, "Base (Target — Research & Advisory Peer Discount)", 11.0, "~31% discount to 10-peer median (16.0x); aligned w/ ACN/BAH/MORN/FDS [ASSUMPTION]"),
        (28, "High (Re-Rating Toward 25th Percentile)", 12.5, "Converging toward 10-peer 25th percentile (~12.6x) [ASSUMPTION]"),
    ]
    for r, lbl, mult, note in comps_cases:
        is_b = (r == 27)
        fl = FILL_TOTAL if is_b else FILL_WHITE
        bd = BDR_SUBTOTAL if is_b else BDR_DATA
        set_label(ws_comp, r, lbl, bold=is_b, fill=fl, border=bd)
        set_units(ws_comp, r, "$M / $/sh", fill=fl, border=bd)
        set_cell(ws_comp, r, 3, mult, font=F_INPUT_B if is_b else F_INPUT, fill=FILL_INPUT, num_format=FMT_MULT, border=bd, comment=note)
        set_cell(ws_comp, r, 4, "=DCF!D31", font=F_LINK, fill=fl, num_format=FMT_USD, border=bd)
        set_cell(ws_comp, r, 5, f"=C{r}*D{r}", font=F_FORMULA, fill=fl, num_format=FMT_USD, border=bd)
        set_cell(ws_comp, r, 6, "=-DCF!C18", font=F_LINK, fill=fl, num_format=FMT_USD, border=bd)
        set_cell(ws_comp, r, 7, f"=E{r}+F{r}", font=F_FORMULA, fill=fl, num_format=FMT_USD, border=bd)
        set_cell(ws_comp, r, 8, "=DCF!C11", font=F_LINK, fill=fl, num_format=FMT_SH, border=bd)
        set_cell(ws_comp, r, 9, f"=G{r}/H{r}", font=F_FORMULA_B if is_b else F_FORMULA, fill=fl, num_format=FMT_EPS, border=bd)
        set_cell(ws_comp, r, 10, f"=I{r}/DCF!C7-1", font=F_FORMULA_B if is_b else F_FORMULA, fill=fl, num_format=FMT_PCT, border=bd)
        ws_comp.merge_cells(start_row=r, start_column=11, end_row=r, end_column=14)
        set_cell(ws_comp, r, 11, note, font=F_LABEL_I, alignment=AL_L, border=bd)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF PG / 25% DCF Exit Mult / 25% Comps)
    # =========================================================================
    style_banner(
        ws_val, 1,
        "GARTNER, INC. (NYSE: IT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        8,
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Close: 2026-11-27 | Standardized Rating Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"
    )

    # Section 1: Blended Valuation Reconciliation & Football Field Table
    style_section(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (50% DCF PG / 25% DCF EXIT / 25% COMPS)", 8)
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Key Basis / Range"])

    # Row 6: DCF Perpetuity Growth (Low = +50bps WACC / -50bps g -> D65; Base = C55; High = -50bps WACC / +50bps g -> F63)
    # Row 7: DCF Exit Multiple (Low = +50bps WACC / -1.0x -> D74; Base = D55; High = -50bps WACC / +1.0x -> F72)
    # Row 8: Trading Comparables (Low = Comps!I26 9.5x; Base = Comps!I27 11.0x; High = Comps!I28 12.5x)
    # Row 9: 52-Week Trading Range (Cross-Check Only, 0% weight: $124.25 - $256.90)
    # Row 10: Blended 12-Month Target Price (Raw)
    # Row 11: Blended 12-Month Target Price (Rounded to Nearest $1.00)
    val_rows = [
        (6, "DCF — Perpetuity Growth (WACC 8.79%, g 2.25%)", "=DCF!D65", "=DCF!C55", "=DCF!F63", 0.50, "±50 bps WACC & ±50 bps Terminal g"),
        (7, "DCF — Exit Multiple (WACC 8.79%, 10.5x FY30E EBITDA)", "=DCF!D74", "=DCF!D55", "=DCF!F72", 0.25, "±50 bps WACC & ±1.0x Exit Multiple"),
        (8, "Trading Comparables (9.5x / 11.0x / 12.5x FY27E EBITDA)", "='Comparable Companies'!I26", "='Comparable Companies'!I27", "='Comparable Companies'!I28", 0.25, "10 Info Services/Research Peers (16.0x Med)"),
        (9, "52-Week Trading Range (Cross-Check Only)", 124.25, "=DCF!C7", 256.90, 0.00, "2026-06-22 Low ($124.25) to 2025-12-17 High ($256.90)"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_rows:
        set_label(ws_val, r, lbl, italic=(wt == 0))
        set_cell(ws_val, r, 2, lo, font=F_INPUT if isinstance(lo, float) else F_LINK, fill=FILL_INPUT if isinstance(lo, float) else FILL_WHITE, num_format=FMT_EPS, border=BDR_DATA, comment="Yahoo Finance 52W Low (2026-06-22)" if isinstance(lo, float) else None)
        set_cell(ws_val, r, 3, ba, font=F_LINK_B if wt > 0 else F_LINK, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_val, r, 4, hi, font=F_INPUT if isinstance(hi, float) else F_LINK, fill=FILL_INPUT if isinstance(hi, float) else FILL_WHITE, num_format=FMT_EPS, border=BDR_DATA, comment="Yahoo Finance 52W High (2025-12-17)" if isinstance(hi, float) else None)
        set_cell(ws_val, r, 5, wt, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment="Target weighting [ASSUMPTION]")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORMULA, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!C7-1", font=F_FORMULA, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_val, r, 8, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Row 10: Blended Target Raw
    set_label(ws_val, 10, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=FILL_WHITE, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 2, "=SUMPRODUCT(B6:B9,E6:E9)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 3, "=SUM(F6:F9)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 4, "=SUMPRODUCT(D6:D9,E6:E9)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 5, "=SUM(E6:E9)", font=F_FORMULA_B, num_format=FMT_PCT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 6, "=SUM(F6:F9)", font=F_FORMULA_B, num_format=FMT_EPS, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 7, "=C10/DCF!C7-1", font=F_FORMULA_B, num_format=FMT_PCT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 10, 8, "Weights sum = 100.0%", font=F_LABEL_I, alignment=AL_L, border=BDR_SUBTOTAL)

    # Row 11: Blended Target Rounded
    set_label(ws_val, 11, "12-Month Price Target (Rounded)", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_val, 11, 2, "=ROUND(B10,0)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_TOTAL)
    set_cell(ws_val, 11, 3, "=ROUND(C10,0)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_TOTAL)
    set_cell(ws_val, 11, 4, "=ROUND(D10,0)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_TOTAL)
    set_cell(ws_val, 11, 5, "=E10", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_TOTAL)
    set_cell(ws_val, 11, 6, "=C11", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_TOTAL)
    set_cell(ws_val, 11, 7, "=C11/DCF!C7-1", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_TOTAL)
    set_cell(ws_val, 11, 8, '=IF(G11>=0.15,"BUY",IF(G11<=-0.10,"SELL","HOLD"))', font=F_FORMULA_B, fill=FILL_TOTAL, alignment=AL_C, border=BDR_TOTAL)

    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$10")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$11")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$11")

    # Section 2: Headline Investment Rating Box (Rows 13..20)
    style_section(ws_val, 13, "2. HEADLINE INVESTMENT RATING & VALUATION SNAPSHOT", 8)
    snap_rows = [
        (14, "Investment Rating (Standardized Buy / Hold / Sell)", '=IF(G11>=0.15,"Buy",IF(G11<=-0.10,"Sell","Hold"))', None, "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%"),
        (15, "Current Share Price (Market Close 2026-11-27)", "=DCF!C7", FMT_EPS, "NYSE: IT close (down -68.1% from $584.01 Feb 2025 peak)"),
        (16, "12-Month Target Price (Rounded)", "=C11", FMT_EPS, "Blended 50% DCF PG / 25% DCF Exit / 25% Comps"),
        (17, "Implied 12-Month Total Return (0.0% Div Yield)", "=G11", FMT_PCT, "Capital appreciation only (Gartner returns capital via buybacks)"),
        (18, "Current Market Capitalization (Diluted)", "=DCF!C12", FMT_USD, "63.881M TSM diluted shares x $186.56"),
        (19, "Current Enterprise Value (EV)", "=DCF!C19", FMT_USD, "Market Cap + $2,980.6M Gross Debt - $1,633.1M Cash"),
        (20, "Current Implied Valuation Multiples (LTM EV/EBITDA | FY27E EV/EBITDA)", '=TEXT(DCF!C19/\'Income Statement\'!G36,"0.0")&"x LTM | "&TEXT(DCF!C19/DCF!D31,"0.0")&"x FY27E"', None, "vs. 10-Peer Median LTM EV/EBITDA of 16.0x"),
    ]
    for r, lbl, fml, fmt, note in snap_rows:
        is_b = r in (14, 16, 17)
        fl = FILL_TOTAL if is_b else FILL_WHITE
        set_label(ws_val, r, lbl, bold=is_b, fill=fl, border=BDR_DATA)
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_cell(ws_val, r, 3, fml, font=F_FORMULA_B if is_b else F_FORMULA, fill=fl, num_format=fmt, border=BDR_DATA, alignment=AL_C if fmt is None else AL_R)
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_val, r, 4, note, font=F_LABEL_I, alignment=AL_L, border=BDR_DATA)

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value (Rows 22..28)
    # Note: Bear & Bull DCF values will be populated dynamically after verifying Case 1 and Case 3 runs so they match the model to the penny!
    # We'll place clean placeholders here first and update via exact recalc pass OR compute analytically — better: let's populate exact verified Bear/Bull model outputs right after testing Cases 1 & 3!
    style_section(ws_val, 22, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 8)
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "FY25A-30E Rev CAGR", "FY30E GAAP EBITDA %", "DCF PG ($/sh)", "DCF Exit ($/sh)", "Blended Scenario ($/sh)", "Weighted Contrib."])

    # Place exact links for Base Case (row 25); Bear (row 24) & Bull (row 26) updated cleanly from Case 1 & Case 3 exact recalc outputs!
    # Wait: we can compute Bear/Bull right here after running Case 1/3, or put initial placeholders and patch after first test run.
    scen_summary_placeholders = [
        (24, "Bear Case (Case = 1: GenAI Erosion)", 0.25, -0.0156, 0.175, 133.40, 122.56, "=0.50*E24+0.25*F24+0.25*'Comparable Companies'!I26"),
        (25, "Base Case (Case = 2: Gradual CV Recovery)", 0.55, "=(('Income Statement'!L6/'Income Statement'!F6)^(1/5))-1", "='Income Statement'!L37", "=DCF!C55", "=DCF!D55", "=C10"),
        (26, "Bull Case (Case = 3: AI Governance Tailwind)", 0.20, 0.0616, 0.292, 411.61, 413.48, "=0.50*E26+0.25*F26+0.25*'Comparable Companies'!I28"),
    ]
    for r, lbl, prob, cagr, ebm, pg, em, bl in scen_summary_placeholders:
        is_b = (r == 25)
        fl = FILL_TOTAL if is_b else FILL_WHITE
        set_label(ws_val, r, lbl, bold=is_b, fill=fl, border=BDR_DATA)
        set_cell(ws_val, r, 2, prob, font=F_INPUT, fill=FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA, comment="Scenario probability weight [ASSUMPTION]")
        set_cell(ws_val, r, 3, cagr, font=F_FORMULA if isinstance(cagr, str) else F_INPUT, fill=fl if isinstance(cagr, str) else FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_val, r, 4, ebm, font=F_FORMULA if isinstance(ebm, str) else F_INPUT, fill=fl if isinstance(ebm, str) else FILL_INPUT, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_val, r, 5, pg, font=F_LINK if isinstance(pg, str) else F_INPUT, fill=fl if isinstance(pg, str) else FILL_INPUT, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_val, r, 6, em, font=F_LINK if isinstance(em, str) else F_INPUT, fill=fl if isinstance(em, str) else FILL_INPUT, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_val, r, 7, bl, font=F_FORMULA_B if is_b else F_FORMULA, fill=fl, num_format=FMT_EPS, border=BDR_DATA)
        set_cell(ws_val, r, 8, f"=B{r}*G{r}", font=F_FORMULA_B if is_b else F_FORMULA, fill=fl, num_format=FMT_EPS, border=BDR_DATA)

    set_label(ws_val, 27, "Probability-Weighted Expected Value", bold=True, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_TOTAL)
    for c_i in range(3, 7):
        set_cell(ws_val, 27, c_i, "-", font=F_LABEL_I, fill=FILL_TOTAL, alignment=AL_C, border=BDR_TOTAL)
    set_cell(ws_val, 27, 7, "=SUM(H24:H26)", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_EPS, border=BDR_TOTAL)
    set_cell(ws_val, 27, 8, "=G27/DCF!C7-1", font=F_FORMULA_B, fill=FILL_TOTAL, num_format=FMT_PCT, border=BDR_TOTAL)

    # Now wire Scenarios Tab Active Case Output Summary Table (rows 68..77) live to IS/CF/DCF!
    scen_out_rows = [
        (68, "Total Consolidated Revenue", "$M", FMT_USD, "Income Statement", 6, True),
        (69, "Gross Profit (GAAP)", "$M", FMT_USD, "Income Statement", 9, False),
        (70, "Gross Margin %", "%", FMT_PCT, "Income Statement", 10, False),
        (71, "Operating Income (GAAP EBIT)", "$M", FMT_USD, "Income Statement", 18, False),
        (72, "GAAP EBITDA (SBC Expensed)", "$M", FMT_USD, "Income Statement", 36, True),
        (73, "GAAP EBITDA Margin %", "%", FMT_PCT, "Income Statement", 37, False),
        (74, "Non-GAAP Adjusted EBITDA (Ex-SBC)", "$M", FMT_USD, "Income Statement", 40, False),
        (75, "GAAP Net Income", "$M", FMT_USD, "Income Statement", 26, False),
        (76, "GAAP Diluted EPS", "$/sh", FMT_EPS, "Income Statement", 32, True),
        (77, "Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_USD, "Cash Flow Statement", 33, True),
    ]
    for r, lbl, unit, fmt, sh, src_r, is_b in scen_out_rows:
        set_label(ws_scen, r, lbl, bold=is_b)
        set_units(ws_scen, r, unit)
        # Col C = FY25A (col F on IS/CF), Col D..H = FY26E..FY30E (cols H..L on IS/CF)
        src_cols = ["F", "H", "I", "J", "K", "L"]
        for j, sc in enumerate(src_cols):
            set_cell(ws_scen, r, 3 + j, f"='{sh}'!{sc}{src_r}", font=F_LINK_B if is_b else F_LINK, num_format=fmt, border=BDR_DATA)
        # Col I = 5Y CAGR (for dollar/EPS lines) or 5Y bps/pts change (for % lines)
        if unit == "%":
            set_cell(ws_scen, r, 9, f"=H{r}-C{r}", font=F_FORMULA_B, num_format="+0.0%;(0.0%);0.0%", border=BDR_DATA)
        else:
            set_cell(ws_scen, r, 9, f"=IFERROR((H{r}/C{r})^(1/5)-1,0)", font=F_FORMULA_B, num_format=FMT_PCT, border=BDR_DATA)
        set_cell(ws_scen, r, 10, "=D4", font=F_LABEL_I, alignment=AL_C, border=BDR_DATA)

    # Set clean, generous column widths across all 9 tabs (zero ### truncation!)
    col_widths = {
        ws_rev:  {1: 44, 2: 8, **{i: 13 for i in range(3, 13)}},
        ws_is:   {1: 48, 2: 8, **{i: 13 for i in range(3, 13)}},
        ws_cf:   {1: 48, 2: 8, **{i: 13 for i in range(3, 13)}},
        ws_bs:   {1: 48, 2: 8, **{i: 13 for i in range(3, 13)}},
        ws_scen: {1: 46, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 15, 10: 26},
        ws_wacc: {1: 48, 2: 8, 3: 15, 4: 46, 5: 28},
        ws_dcf:  {1: 48, 2: 14, 3: 16, 4: 16, 5: 15, 6: 15, 7: 15, 8: 16},
        ws_comp: {1: 36, 2: 9, 3: 11, 4: 15, 5: 13, 6: 16, 7: 13, 8: 12, 9: 13, 10: 14, 11: 14, 12: 12, 13: 14, 14: 12},
        ws_val:  {1: 48, 2: 13, 3: 15, 4: 15, 5: 14, 6: 15, 7: 15, 8: 44},
    }
    for ws, wmap in col_widths.items():
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "C5"

    return wb


def update_scenario_snapshots_and_save():
    """Run Bear (Case 1) and Bull (Case 3) via LibreOffice to stamp exact model-computed Bear/Bull values on Valuation Summary, then save Base (Case 2) canonical workbook."""
    import subprocess
    import tempfile
    from openpyxl import load_workbook

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    snap = {}
    with tempfile.TemporaryDirectory() as td:
        for case_num, cname in [(1, "Bear"), (3, "Bull")]:
            wb_c = build_workbook(case_default=case_num)
            tmp_p = Path(td) / f"case_{case_num}.xlsx"
            wb_c.save(tmp_p)
            subprocess.run(
                ["python3", str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(tmp_p), "60", "--in-place"],
                check=True, capture_output=True, text=True,
            )
            wb_val = load_workbook(tmp_p, data_only=True)
            # Verify BS check = 0.00 across ALL 10 periods in Bear & Bull!
            bs_ws = wb_val["Balance Sheet"]
            bs_diffs = [round(float(bs_ws.cell(41, c).value or 0.0), 4) for c in range(3, 13)]
            assert all(abs(x) < 1e-3 for x in bs_diffs), f"{cname} BS check failed: {bs_diffs}"
            dcf_ws = wb_val["DCF"]
            is_ws = wb_val["Income Statement"]
            snap[cname] = {
                "rev_cagr": (float(is_ws["L6"].value) / float(is_ws["F6"].value)) ** 0.2 - 1.0,
                "ebitda_m": float(is_ws["L37"].value),
                "pg_px": float(dcf_ws["C55"].value),
                "em_px": float(dcf_ws["D55"].value),
                "bs_diffs": bs_diffs,
            }
            print(f"[Verified {cname} Case] BS Check max abs={max(abs(x) for x in bs_diffs):.4f} | Rev CAGR={snap[cname]['rev_cagr']*100:+.2f}% | FY30E EBITDA%={snap[cname]['ebitda_m']*100:.1f}% | DCF PG=${snap[cname]['pg_px']:.2f} | DCF EM=${snap[cname]['em_px']:.2f}")

    # Build final Base Case (Case = 2) canonical workbook with exact Bear & Bull values stamped in Valuation Summary rows 24 & 26
    wb = build_workbook(case_default=2)
    ws_val = wb["Valuation Summary"]
    ws_val["C24"] = snap["Bear"]["rev_cagr"]
    ws_val["D24"] = snap["Bear"]["ebitda_m"]
    ws_val["E24"] = snap["Bear"]["pg_px"]
    ws_val["F24"] = snap["Bear"]["em_px"]
    ws_val["C26"] = snap["Bull"]["rev_cagr"]
    ws_val["D26"] = snap["Bull"]["ebitda_m"]
    ws_val["E26"] = snap["Bull"]["pg_px"]
    ws_val["F26"] = snap["Bull"]["em_px"]
    wb.save(OUT_PATH)
    print(f"Saved canonical workbook -> {OUT_PATH}")


if __name__ == "__main__":
    update_scenario_snapshots_and_save()

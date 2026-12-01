#!/usr/bin/env python3
"""Build institutional 9-tab integrated financial model & valuation workbook for Samsara Inc. (NYSE: IOT).

Report Date: 2026-11-30 | Market Close: 2026-11-27 | Primary Filings: FY2026 10-K (filed 2026-03-16),
FY2025 10-K (filed 2025-03-25), Q2 FY2027 10-Q (filed 2026-09-08), Q2 FY2027 8-K (filed 2026-09-03).
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO = Path("/home/antigravity/edipal/equity-research")
IOT_DIR = REPO / "research/companies/IOT"
DATA_DIR = IOT_DIR / "data"
OUT_XLSX = IOT_DIR / "models/IOT_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
GREY_TXT = "595959"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LT_BLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MED_BLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_LT_GREY = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_BANNER = Font(name=FONT_NAME, size=13, bold=True, color=WHITE)
FONT_SUBBANNER = Font(name=FONT_NAME, size=9, italic=True, color=GREY_TXT)
FONT_SEC = Font(name=FONT_NAME, size=10.5, bold=True, color=WHITE)
FONT_COL = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_INPUT = Font(name=FONT_NAME, size=10, color=BLUE_TXT)
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_TXT)
FONT_FORM = Font(name=FONT_NAME, size=10, color=BLACK_TXT)
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_FORM_I = Font(name=FONT_NAME, size=9.5, italic=True, color=BLACK_TXT)
FONT_LINK = Font(name=FONT_NAME, size=10, color=GREEN_TXT)
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_TXT)
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color=GREY_TXT)

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color=BLACK_TXT)
TOP_THIN = Side(style="thin", color=BLACK_TXT)

BDR_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BDR_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
BDR_COL = Border(top=MED_DARK, bottom=MED_DARK, left=THIN, right=THIN)

FMT_USD_M = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM_1 = "#,##0.0;(#,##0.0);\"-\""
FMT_NUM_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_PX = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_BETA = "0.00"
FMT_DAYS = "#,##0.0"

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 70
    cell.comment = c


def banner(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_BANNER
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBBANNER
    c2.fill = FILL_LT_GREY
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 17


def sec_header(ws, row: int, text: str, max_col: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def col_headers(ws, row: int, labels: list[str]) -> None:
    for idx, lbl in enumerate(labels, start=1):
        c = ws.cell(row, idx, lbl)
        c.font = FONT_COL
        c.fill = FILL_LT_BLUE
        c.border = BDR_COL
        c.alignment = AL_LEFT if idx == 1 else AL_CENTER
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, fmt: str | None = None, font=FONT_FORM,
             fill=None, border=BDR_GRID, align=AL_RIGHT, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.alignment = align
    if fmt:
        cell.number_format = fmt
    if comment:
        add_comment(cell, comment)
    return cell


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def define_name(wb: Workbook, name: str, sheet_title: str, coord: str) -> None:
    ref_sheet = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{ref_sheet}!{coord}")
    wb.defined_names.add(dn)


def build_model() -> None:
    # Load verified yfinance market & peer data
    mkt = json.loads((DATA_DIR / "yfinance_market_data.json").read_text())
    cl27 = json.loads((DATA_DIR / "closes_2026_11_27.json").read_text())

    wb = Workbook()
    # Create the 9 canonical tabs in exact initiating-coverage order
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

    SUBTITLE = (
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | "
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Millions (except per-share & counts)"
    )

    # Period Columns across Revenue Model, IS, CF, BS:
    # Col A: Line Item | Col B: Units
    # Col C: FY2024A | Col D: FY2025A | Col E: FY2026A | Col F: LTM Q2 FY27A (BS: Q2 FY27A)
    # Col G: FY2027E | Col H: FY2028E | Col I: FY2029E | Col J: FY2030E | Col K: FY2031E
    STMT_COLS = ["Line Item", "Units", "FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27A",
                 "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    BS_COLS = ["Line Item", "Units", "FY2024A", "FY2025A", "FY2026A", "Q2 FY27A",
               "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    HIST_COLS = [3, 4, 5, 6]   # C, D, E, F
    PROJ_COLS = [7, 8, 9, 10, 11]  # G, H, I, J, K
    ALL_COLS = HIST_COLS + PROJ_COLS

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coords are locked!)
    # =========================================================================
    banner(ws_sc, "SAMSARA INC. (NYSE: IOT) — SCENARIO ASSUMPTIONS & ACTIVE CASE CONTROL", SUBTITLE, 10)

    # Single Workbook-Wide Case Selector at Scenarios!$C$4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_sc, 4, 2, "Case #", font=FONT_COL, fill=FILL_MED_BLUE, align=AL_CENTER)
    c_case = set_cell(ws_sc, 4, 3, 2, fmt="0", font=FONT_INPUT_B, fill=FILL_MED_BLUE, align=AL_CENTER,
                      comment="Single workbook Case toggle: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_CENTER)
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    define_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Blocks:
    # Columns: A=Driver, B=Units, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    # Bear Block: Rows 7..22 | Base Block: Rows 25..40 | Bull Block: Rows 43..58
    # Active Case Block (CHOOSE): Rows 61..76
    # Fade Period (FY2032E-FY2036E) Drivers for DCF Years 6-10: Rows 79..100
    sc_headers = ["Operating / Valuation Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    SCENARIO_DRIVERS = {
        "Bear": {
            "start_row": 7,
            "us_rev_gr":      [0.225, 0.155, 0.125, 0.105, 0.085],
            "intl_rev_gr":    [0.330, 0.240, 0.200, 0.170, 0.145],
            "other_rev_gr":   [0.100, 0.080, 0.070, 0.060, 0.050],
            "gross_margin":   [0.762, 0.760, 0.760, 0.762, 0.765],
            "rd_pct":         [0.208, 0.198, 0.188, 0.180, 0.172],
            "sm_pct":         [0.415, 0.402, 0.388, 0.374, 0.360],
            "ga_pct":         [0.129, 0.125, 0.119, 0.113, 0.108],
            "sbc_pct":        [0.185, 0.170, 0.155, 0.142, 0.130],
            "da_pct":         [0.018, 0.018, 0.018, 0.018, 0.018],
            "capex_pct":      [0.018, 0.017, 0.017, 0.016, 0.016],
            "tax_rate":       [0.150, 0.180, 0.210, 0.230, 0.230],
            "net_dil_rate":   [0.030, 0.028, 0.026, 0.024, 0.022],
            "term_g":         0.0250,
            "exit_mult":      15.0,
        },
        "Base": {
            "start_row": 25,
            "us_rev_gr":      [0.252, 0.212, 0.182, 0.158, 0.138],
            "intl_rev_gr":    [0.375, 0.320, 0.280, 0.245, 0.220],
            "other_rev_gr":   [0.120, 0.100, 0.090, 0.080, 0.070],
            "gross_margin":   [0.768, 0.772, 0.777, 0.781, 0.785],
            "rd_pct":         [0.200, 0.186, 0.174, 0.164, 0.155],
            "sm_pct":         [0.418, 0.398, 0.378, 0.355, 0.335],
            "ga_pct":         [0.125, 0.118, 0.110, 0.102, 0.095],
            "sbc_pct":        [0.175, 0.155, 0.135, 0.120, 0.105],
            "da_pct":         [0.018, 0.018, 0.018, 0.018, 0.018],
            "capex_pct":      [0.018, 0.017, 0.016, 0.016, 0.015],
            "tax_rate":       [0.150, 0.180, 0.210, 0.230, 0.230],
            "net_dil_rate":   [0.026, 0.024, 0.022, 0.020, 0.018],
            "term_g":         0.0325,
            "exit_mult":      18.0,
        },
        "Bull": {
            "start_row": 43,
            "us_rev_gr":      [0.272, 0.250, 0.220, 0.195, 0.170],
            "intl_rev_gr":    [0.400, 0.370, 0.330, 0.295, 0.265],
            "other_rev_gr":   [0.140, 0.120, 0.100, 0.090, 0.080],
            "gross_margin":   [0.773, 0.780, 0.786, 0.792, 0.798],
            "rd_pct":         [0.195, 0.180, 0.166, 0.155, 0.145],
            "sm_pct":         [0.420, 0.392, 0.365, 0.340, 0.318],
            "ga_pct":         [0.123, 0.113, 0.105, 0.097, 0.090],
            "sbc_pct":        [0.170, 0.145, 0.125, 0.108, 0.092],
            "da_pct":         [0.017, 0.017, 0.017, 0.017, 0.017],
            "capex_pct":      [0.017, 0.016, 0.015, 0.015, 0.014],
            "tax_rate":       [0.150, 0.180, 0.210, 0.230, 0.230],
            "net_dil_rate":   [0.023, 0.021, 0.019, 0.017, 0.015],
            "term_g":         0.0350,
            "exit_mult":      22.0,
        },
    }

    DRIVER_ROWS = [
        ("us_rev_gr",    "U.S. Revenue YoY Growth", "%", FMT_PCT),
        ("intl_rev_gr",  "International Revenue YoY Growth", "%", FMT_PCT),
        ("other_rev_gr", "Other (Non-Subscription) Revenue Growth", "%", FMT_PCT),
        ("gross_margin", "GAAP Gross Margin", "%", FMT_PCT),
        ("rd_pct",       "GAAP R&D (% of Revenue, incl. SBC)", "%", FMT_PCT),
        ("sm_pct",       "GAAP S&M (% of Revenue, incl. SBC)", "%", FMT_PCT),
        ("ga_pct",       "GAAP G&A (% of Revenue, incl. SBC)", "%", FMT_PCT),
        ("sbc_pct",      "Stock-Based Compensation (% of Revenue, memo)", "%", FMT_PCT),
        ("da_pct",       "D&A (% of Revenue)", "%", FMT_PCT),
        ("capex_pct",    "CapEx (% of Revenue)", "%", FMT_PCT),
        ("tax_rate",     "Effective Cash Tax Rate (NOL-shielded ramp)", "%", FMT_PCT),
        ("net_dil_rate", "Annual Net Diluted Share Count Growth", "%", FMT_PCT),
    ]
    # Offset map inside each 16-row scenario block (header=+0, col_hdr=+1, drivers=+2..+13, term_g=+14, exit_mult=+15)
    SC_OFF = {k: 2 + i for i, (k, _, _, _) in enumerate(DRIVER_ROWS)}
    SC_OFF["term_g"] = 14
    SC_OFF["exit_mult"] = 15

    for sc_name, sc_cfg in SCENARIO_DRIVERS.items():
        r0 = sc_cfg["start_row"]
        case_num = {"Bear": 1, "Base": 2, "Bull": 3}[sc_name]
        sec_header(ws_sc, r0, f"{sc_name.upper()} CASE ASSUMPTIONS (Case = {case_num})", 7)
        col_headers(ws_sc, r0 + 1, sc_headers)
        for key, lbl, unit, fmt in DRIVER_ROWS:
            rr = r0 + SC_OFF[key]
            set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM, align=AL_LEFT)
            set_cell(ws_sc, rr, 2, unit, font=FONT_NOTE, align=AL_CENTER)
            for idx, val in enumerate(sc_cfg[key]):
                set_cell(ws_sc, rr, 3 + idx, val, fmt=fmt, font=FONT_INPUT, fill=FILL_LT_GREY,
                         comment=f"{sc_name} Case {lbl} assumption [ASSUMPTION]")
        # Terminal Growth & Exit Multiple
        rtg = r0 + SC_OFF["term_g"]
        set_cell(ws_sc, rtg, 1, f"Perpetuity Terminal Growth Rate (g) — {sc_name} Case", font=FONT_FORM_B, align=AL_LEFT)
        set_cell(ws_sc, rtg, 2, "%", font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_sc, rtg, 3, sc_cfg["term_g"], fmt=FMT_PCT_2, font=FONT_INPUT_B, fill=FILL_LT_GREY,
                 comment=f"{sc_name} Case perpetuity terminal growth rate <= 3.5% [ASSUMPTION]")
        define_name(wb, f"TerminalGrowth_{sc_name}", "Scenarios", f"$C${rtg}")

        rex = r0 + SC_OFF["exit_mult"]
        set_cell(ws_sc, rex, 1, f"Terminal Exit Multiple (FY36E GAAP EBITDA) — {sc_name} Case", font=FONT_FORM_B, align=AL_LEFT)
        set_cell(ws_sc, rex, 2, "x", font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_sc, rex, 3, sc_cfg["exit_mult"], fmt=FMT_MULT, font=FONT_INPUT_B, fill=FILL_LT_GREY,
                 comment=f"{sc_name} Case terminal exit EV/GAAP EBITDA multiple [ASSUMPTION]")

    # Active Case Block (Rows 61..76) driven by live CHOOSE(INT($C$4), Bear, Base, Bull)
    ACT_R0 = 61
    sec_header(ws_sc, ACT_R0, "ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR $C$4)", 7)
    col_headers(ws_sc, ACT_R0 + 1, sc_headers)
    for key, lbl, unit, fmt in DRIVER_ROWS:
        rr = ACT_R0 + SC_OFF[key]
        rb = SCENARIO_DRIVERS["Bear"]["start_row"] + SC_OFF[key]
        rba = SCENARIO_DRIVERS["Base"]["start_row"] + SC_OFF[key]
        rbu = SCENARIO_DRIVERS["Bull"]["start_row"] + SC_OFF[key]
        set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, unit, font=FONT_NOTE, align=AL_CENTER)
        for col in range(3, 8):
            cl = get_column_letter(col)
            set_cell(ws_sc, rr, col, f"=CHOOSE(INT($C$4),{cl}{rb},{cl}{rba},{cl}{rbu})", fmt=fmt, font=FONT_FORM)
    # Active Terminal Growth & Exit Multiple
    ACT_TG_ROW = ACT_R0 + SC_OFF["term_g"]
    set_cell(ws_sc, ACT_TG_ROW, 1, "Active Perpetuity Terminal Growth Rate (g)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_sc, ACT_TG_ROW, 2, "%", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_sc, ACT_TG_ROW, 3, f"=CHOOSE(INT($C$4),C{7+14},C{25+14},C{43+14})", fmt=FMT_PCT_2, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    ACT_EX_ROW = ACT_R0 + SC_OFF["exit_mult"]
    set_cell(ws_sc, ACT_EX_ROW, 1, "Active Terminal Exit Multiple (Y10 GAAP EBITDA)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_sc, ACT_EX_ROW, 2, "x", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_sc, ACT_EX_ROW, 3, f"=CHOOSE(INT($C$4),C{7+15},C{25+15},C{43+15})", fmt=FMT_MULT, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    # Fade-Period Drivers (Years 6-10: FY2032E-FY2036E) for 10Y DCF Steady-State Convergence
    FADE_R0 = 79
    sec_header(ws_sc, FADE_R0, "YEARS 6-10 FADE-TO-STEADY-STATE DRIVERS FOR 10-YEAR DCF (FY2032E-FY2036E)", 7)
    col_headers(ws_sc, FADE_R0 + 1, ["Fade Driver (Years 6-10)", "Units", "FY2032E", "FY2033E", "FY2034E", "FY2035E", "FY2036E"])
    FADE_INPUTS = [
        # (row_offset, label, fmt, bear_vals, base_vals, bull_vals)
        (2,  "Bear — Total Revenue Growth", FMT_PCT,  [0.085, 0.070, 0.055, 0.045, 0.035]),
        (3,  "Base — Total Revenue Growth", FMT_PCT,  [0.135, 0.115, 0.095, 0.075, 0.055]),
        (4,  "Bull — Total Revenue Growth", FMT_PCT,  [0.165, 0.140, 0.120, 0.095, 0.075]),
        (5,  "Bear — GAAP EBIT Margin (incl. SBC)", FMT_PCT, [0.145, 0.160, 0.175, 0.185, 0.195]),
        (6,  "Base — GAAP EBIT Margin (incl. SBC)", FMT_PCT, [0.230, 0.255, 0.275, 0.290, 0.300]),
        (7,  "Bull — GAAP EBIT Margin (incl. SBC)", FMT_PCT, [0.280, 0.305, 0.325, 0.340, 0.350]),
        (8,  "Bear — Net WC & Contract Cost Outflow (% of dRev)", FMT_PCT, [0.070, 0.060, 0.050, 0.040, 0.040]),
        (9,  "Base — Net WC & Contract Cost Outflow (% of dRev)", FMT_PCT, [0.070, 0.060, 0.050, 0.040, 0.040]),
        (10, "Bull — Net WC & Contract Cost Outflow (% of dRev)", FMT_PCT, [0.060, 0.050, 0.040, 0.040, 0.030]),
    ]
    for off, lbl, fmt, vals in FADE_INPUTS:
        rr = FADE_R0 + off
        set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, "%", font=FONT_NOTE, align=AL_CENTER)
        for idx, v in enumerate(vals):
            set_cell(ws_sc, rr, 3 + idx, v, fmt=fmt, font=FONT_INPUT, fill=FILL_LT_GREY,
                     comment=f"Years 6-10 fade-to-steady-state DCF driver: {lbl} [ASSUMPTION]")

    # Active Fade Drivers (CHOOSE): Rows 91..96
    FADE_ACT_GR = FADE_R0 + 12      # Row 91
    FADE_ACT_EBIT = FADE_R0 + 13    # Row 92
    FADE_ACT_NWC = FADE_R0 + 14     # Row 93
    FADE_ACT_DA = FADE_R0 + 15      # Row 94
    FADE_ACT_CAPEX = FADE_R0 + 16   # Row 95
    FADE_ACT_TAX = FADE_R0 + 17     # Row 96

    for rr, lbl, r_b, r_ba, r_bu in [
        (FADE_ACT_GR, "Active Fade — Total Revenue Growth", FADE_R0 + 2, FADE_R0 + 3, FADE_R0 + 4),
        (FADE_ACT_EBIT, "Active Fade — GAAP EBIT Margin (incl. SBC)", FADE_R0 + 5, FADE_R0 + 6, FADE_R0 + 7),
        (FADE_ACT_NWC, "Active Fade — Net WC & Contract Outflow (% dRev)", FADE_R0 + 8, FADE_R0 + 9, FADE_R0 + 10),
    ]:
        set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, "%", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
        for col in range(3, 8):
            cl = get_column_letter(col)
            set_cell(ws_sc, rr, col, f"=CHOOSE(INT($C$4),{cl}{r_b},{cl}{r_ba},{cl}{r_bu})", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    for rr, lbl, vals in [
        (FADE_ACT_DA,    "Fade — D&A (% of Revenue)",          [0.018, 0.018, 0.018, 0.018, 0.018]),
        (FADE_ACT_CAPEX, "Fade — CapEx (% of Revenue)",        [0.015, 0.015, 0.015, 0.015, 0.015]),
        (FADE_ACT_TAX,   "Fade — Effective Cash Tax Rate",     [0.240, 0.240, 0.240, 0.240, 0.240]),
    ]:
        set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, "%", font=FONT_NOTE, align=AL_CENTER)
        for idx, v in enumerate(vals):
            set_cell(ws_sc, rr, 3 + idx, v, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY,
                     comment=f"Steady-state Years 6-10 assumption: {lbl} [ASSUMPTION]")

    # =========================================================================
    # TAB 1: REVENUE MODEL (Mirrors 10-K/10-Q Subscription/Other & Geo + SaaS KPIs)
    # =========================================================================
    banner(ws_rev, "SAMSARA INC. (NYSE: IOT) — REVENUE MODEL & CONNECTED OPERATIONS KPIs", SUBTITLE, 11)
    col_headers(ws_rev, 4, STMT_COLS)

    # Section A: Revenue by Geography (Primary growth build — mirrors Note 14 10-K & Note 12 10-Q)
    sec_header(ws_rev, 5, "A. REVENUE BY GEOGRAPHY (ASC 280 DISAGGREGATION — PRIMARY GROWTH BUILD)", 11)
    # Historicals ($M exact from FY26 10-K Note 14 & Q2 FY27 10-Q Note 12):
    # FY24A: US 821.885, Intl 115.500 -> Total 937.385
    # FY25A: US 1082.481, Intl 166.718 -> Total 1249.199
    # FY26A: US 1385.507, Intl 233.128 -> Total 1618.635
    # LTM Q2 FY27A: US = 1385.507 + 837.662 - 651.950 = 1571.219 | Intl = 233.128 + 149.619 - 106.414 = 276.333 -> Total 1847.552
    R_GEO_US = 6
    R_GEO_US_GR = 7
    R_GEO_US_MIX = 8
    R_GEO_INTL = 9
    R_GEO_INTL_GR = 10
    R_GEO_INTL_MIX = 11
    R_REV_TOT = 12
    R_REV_TOT_GR = 13

    set_cell(ws_rev, R_GEO_US, 1, "United States Revenue", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_US, 2, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_GEO_US_GR, 1, "  YoY Growth (%)", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_US_GR, 2, "%", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_GEO_US_MIX, 1, "  % of Total Revenue", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_US_MIX, 2, "%", font=FONT_NOTE, align=AL_CENTER)

    set_cell(ws_rev, R_GEO_INTL, 1, "International Revenue (Europe, Canada, Mexico)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_INTL, 2, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_GEO_INTL_GR, 1, "  YoY Growth (%)", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_INTL_GR, 2, "%", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_GEO_INTL_MIX, 1, "  % of Total Revenue", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_INTL_MIX, 2, "%", font=FONT_NOTE, align=AL_CENTER)

    set_cell(ws_rev, R_REV_TOT, 1, "Total Consolidated Revenue", font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_LEFT)
    set_cell(ws_rev, R_REV_TOT, 2, "$M", font=FONT_NOTE, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_CENTER)
    set_cell(ws_rev, R_REV_TOT_GR, 1, "  Total Revenue YoY Growth (%)", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_REV_TOT_GR, 2, "%", font=FONT_NOTE, align=AL_CENTER)

    us_hist = [821.885, 1082.481, 1385.507, 1571.219]
    intl_hist = [115.500, 166.718, 233.128, 276.333]
    src_hist = [
        "FY2026 Form 10-K (filed 2026-03-16), Note 14 Geographic Information",
        "FY2026 Form 10-K (filed 2026-03-16), Note 14 Geographic Information",
        "FY2026 Form 10-K (filed 2026-03-16), Note 14 Geographic Information",
        "LTM Q2 FY27 = FY26 10-K + H1 FY27 10-Q (2026-09-08) - H1 FY26 10-Q",
    ]
    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_US, col, us_hist[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_hist[i])
        set_cell(ws_rev, R_GEO_INTL, col, intl_hist[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_hist[i])
        set_cell(ws_rev, R_REV_TOT, col, f"={cl}{R_GEO_US}+{cl}{R_GEO_INTL}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_rev, R_GEO_US_MIX, col, f"={cl}{R_GEO_US}/{cl}{R_REV_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_GEO_INTL_MIX, col, f"={cl}{R_GEO_INTL}/{cl}{R_REV_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        if col == 3:
            # FY24A YoY vs FY23A ($581.755M US / $70.790M Intl / $652.545M Total from FY25 10-K)
            set_cell(ws_rev, R_GEO_US_GR, col, 821.885 / 581.755 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="vs FY23A US $581.755M (FY25 10-K)")
            set_cell(ws_rev, R_GEO_INTL_GR, col, 115.500 / 70.790 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="vs FY23A Intl $70.790M (FY25 10-K)")
            set_cell(ws_rev, R_REV_TOT_GR, col, 937.385 / 652.545 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="vs FY23A Total $652.545M (FY25 10-K)")
        elif col in (4, 5):
            prev = get_column_letter(col - 1)
            set_cell(ws_rev, R_GEO_US_GR, col, f"={cl}{R_GEO_US}/{prev}{R_GEO_US}-1", fmt=FMT_PCT, font=FONT_FORM_I)
            set_cell(ws_rev, R_GEO_INTL_GR, col, f"={cl}{R_GEO_INTL}/{prev}{R_GEO_INTL}-1", fmt=FMT_PCT, font=FONT_FORM_I)
            set_cell(ws_rev, R_REV_TOT_GR, col, f"={cl}{R_REV_TOT}/{prev}{R_REV_TOT}-1", fmt=FMT_PCT, font=FONT_FORM_I)
        else:
            # LTM Q2 FY27 vs prior LTM (H1 FY27 vs H1 FY26 growth proxy: +28.5% US, +40.6% Intl, +30.2% Total)
            set_cell(ws_rev, R_GEO_US_GR, col, 837.662 / 651.950 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="H1 FY27 YoY US growth (Q2 FY27 10-Q)")
            set_cell(ws_rev, R_GEO_INTL_GR, col, 149.619 / 106.414 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="H1 FY27 YoY Intl growth (Q2 FY27 10-Q)")
            set_cell(ws_rev, R_REV_TOT_GR, col, 987.281 / 758.364 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="H1 FY27 YoY Total growth (Q2 FY27 10-Q)")

    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)  # FY27E grows off FY26A (Col E)!
        sc_col = get_column_letter(3 + i)  # C..G on Scenarios
        set_cell(ws_rev, R_GEO_US_GR, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['us_rev_gr']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_rev, R_GEO_INTL_GR, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['intl_rev_gr']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_rev, R_GEO_US, col, f"={prev}{R_GEO_US}*(1+{cl}{R_GEO_US_GR})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_rev, R_GEO_INTL, col, f"={prev}{R_GEO_INTL}*(1+{cl}{R_GEO_INTL_GR})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_rev, R_REV_TOT, col, f"={cl}{R_GEO_US}+{cl}{R_GEO_INTL}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_rev, R_GEO_US_MIX, col, f"={cl}{R_GEO_US}/{cl}{R_REV_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_GEO_INTL_MIX, col, f"={cl}{R_GEO_INTL}/{cl}{R_REV_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_REV_TOT_GR, col, f"={cl}{R_REV_TOT}/{prev}{R_REV_TOT}-1", fmt=FMT_PCT, font=FONT_FORM_I)

    # Section B: Revenue by Revenue Type (Subscription vs Other — mirrors Note 7 10-K / 10-Q)
    sec_header(ws_rev, 15, "B. REVENUE BY REVENUE TYPE (SUBSCRIPTION PLATFORM VS. OTHER — NOTE 7 DISAGGREGATION)", 11)
    R_SUB_REV = 16
    R_SUB_MIX = 17
    R_OTH_REV = 18
    R_OTH_MIX = 19
    R_TYP_TOT = 20
    R_REV_CHK = 21

    set_cell(ws_rev, R_SUB_REV, 1, "Subscription Revenue (Connected Operations Platform)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_rev, R_SUB_REV, 2, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_SUB_MIX, 1, "  Subscription % of Total Revenue", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_SUB_MIX, 2, "%", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_OTH_REV, 1, "Other Revenue (Replacement Devices, Shipping & Prof. Svcs)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_rev, R_OTH_REV, 2, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_OTH_MIX, 1, "  Other % of Total Revenue", font=FONT_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, R_OTH_MIX, 2, "%", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_rev, R_TYP_TOT, 1, "Total Revenue by Type", font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL, align=AL_LEFT)
    set_cell(ws_rev, R_TYP_TOT, 2, "$M", font=FONT_NOTE, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL, align=AL_CENTER)
    set_cell(ws_rev, R_REV_CHK, 1, "Reconciliation Check (Geo Total - Type Total = $0.0)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_rev, R_REV_CHK, 2, "$M", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)

    # Exact Note 7 Subscription vs Other ($M):
    # FY24A: Sub 919.362, Other 18.023 | FY25A: Sub 1225.777, Other 23.422 | FY26A: Sub 1588.386, Other 30.249
    # LTM Q2 FY27A: Sub = 1588.386 + 970.741 - 743.494 = 1815.633 | Other = 30.249 + 16.540 - 14.870 = 31.919
    sub_hist = [919.362, 1225.777, 1588.386, 1815.633]
    oth_hist = [18.023, 23.422, 30.249, 31.919]
    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_SUB_REV, col, sub_hist[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Note 7 Revenue Disaggregation (FY26 10-K / Q2 FY27 10-Q)")
        set_cell(ws_rev, R_OTH_REV, col, oth_hist[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Note 7 Revenue Disaggregation (FY26 10-K / Q2 FY27 10-Q)")
        set_cell(ws_rev, R_TYP_TOT, col, f"={cl}{R_SUB_REV}+{cl}{R_OTH_REV}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_rev, R_SUB_MIX, col, f"={cl}{R_SUB_REV}/{cl}{R_TYP_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_OTH_MIX, col, f"={cl}{R_OTH_REV}/{cl}{R_TYP_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_REV_CHK, col, f"={cl}{R_REV_TOT}-{cl}{R_TYP_TOT}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, R_OTH_REV, col, f"={prev}{R_OTH_REV}*(1+Scenarios!{sc_col}{ACT_R0+SC_OFF['other_rev_gr']})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_rev, R_SUB_REV, col, f"={cl}{R_REV_TOT}-{cl}{R_OTH_REV}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_rev, R_TYP_TOT, col, f"={cl}{R_SUB_REV}+{cl}{R_OTH_REV}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_rev, R_SUB_MIX, col, f"={cl}{R_SUB_REV}/{cl}{R_TYP_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_OTH_MIX, col, f"={cl}{R_OTH_REV}/{cl}{R_TYP_TOT}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_REV_CHK, col, f"={cl}{R_REV_TOT}-{cl}{R_TYP_TOT}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    # Section C: SaaS / Connected Operations KPIs & Unit Economics (ARR, NNARR, $100K+ Customers, RPO)
    sec_header(ws_rev, 23, "C. CONNECTED OPERATIONS KPIs & SAAS UNIT ECONOMICS (ARR, ENTERPRISE CUSTOMERS, RPO)", 11)
    R_ARR = 24
    R_ARR_GR = 25
    R_NNARR = 26
    R_CUST_100K = 27
    R_CUST_100K_GR = 28
    R_ARR_100K_PCT = 29
    R_AVG_ARR_100K = 30
    R_RPO = 31

    kpi_labels = [
        (R_ARR, "Ending Annual Recurring Revenue (ARR)", "$M"),
        (R_ARR_GR, "  ARR YoY Growth (%)", "%"),
        (R_NNARR, "Net New ARR (NNARR)", "$M"),
        (R_CUST_100K, "Enterprise Customers > $100K ARR", "Count"),
        (R_CUST_100K_GR, "  $100K+ Customer YoY Growth (%)", "%"),
        (R_ARR_100K_PCT, "% of Total ARR from $100K+ Customers", "%"),
        (R_AVG_ARR_100K, "Implied Average ARR per $100K+ Customer", "$K"),
        (R_RPO, "Remaining Performance Obligations (RPO)", "$M"),
    ]
    for rr, lbl, u in kpi_labels:
        set_cell(ws_rev, rr, 1, lbl, font=FONT_FORM_B if rr in (R_ARR, R_CUST_100K) else FONT_FORM, align=AL_LEFT)
        set_cell(ws_rev, rr, 2, u, font=FONT_NOTE, align=AL_CENTER)

    # Verified historical KPIs (FY24A, FY25A, FY26A, Q2 FY27A):
    # FY23A ARR = $795.1M, $100K+ = 1,237 | FY24A ARR = $1,102.0M, $100K+ = 1,848 | FY25A ARR = $1,457.9M, $100K+ = 2,506
    # FY26A ARR = $1,889.9M, $100K+ = 3,194 (61% of ARR) | Q2 FY27A ARR = $2,124.7M, $100K+ = 3,605 (~63% est/disclosed >$500M from $1M+!)
    arr_h = [1102.0, 1457.9, 1889.9, 2124.7]
    cust_h = [1848, 2506, 3194, 3605]
    mix100_h = [0.52, 0.56, 0.61, 0.63]
    rpo_h = [2114.6, 2750.0, 3810.0, 4285.2]  # Q2 FY27 exact $4,285.2M from Note 7!
    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_ARR, col, arr_h[i], fmt=FMT_USD_M, font=FONT_INPUT_B, fill=FILL_LT_GREY, comment="FY25/FY26 10-K MD&A & Q2 FY27 8-K (2026-09-03)")
        set_cell(ws_rev, R_CUST_100K, col, cust_h[i], fmt=FMT_NUM_INT, font=FONT_INPUT_B, fill=FILL_LT_GREY, comment="FY25/FY26 10-K MD&A & Q2 FY27 10-Q MD&A")
        set_cell(ws_rev, R_ARR_100K_PCT, col, mix100_h[i], fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="FY26 10-K Item 1 (~61% FY26A); FY24-25 & Q2 FY27 trend [ASSUMPTION for Q2]")
        set_cell(ws_rev, R_AVG_ARR_100K, col, f"=({cl}{R_ARR}*{cl}{R_ARR_100K_PCT}*1000)/{cl}{R_CUST_100K}", fmt=FMT_USD_INT, font=FONT_FORM)
        set_cell(ws_rev, R_RPO, col, rpo_h[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Note 7 RPO (Q2 FY27 exact $4,285.2M per 10-Q; prior periods from 10-K)")
        if col == 3:
            set_cell(ws_rev, R_ARR_GR, col, 1102.0 / 795.1 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="vs FY23A ARR $795.1M (FY25 10-K)")
            set_cell(ws_rev, R_NNARR, col, 1102.0 - 795.1, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="FY24A NNARR vs FY23A")
            set_cell(ws_rev, R_CUST_100K_GR, col, 1848 / 1237 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="vs FY23A 1,237 $100K+ customers")
        elif col in (4, 5):
            prev = get_column_letter(col - 1)
            set_cell(ws_rev, R_ARR_GR, col, f"={cl}{R_ARR}/{prev}{R_ARR}-1", fmt=FMT_PCT, font=FONT_FORM_I)
            set_cell(ws_rev, R_NNARR, col, f"={cl}{R_ARR}-{prev}{R_ARR}", fmt=FMT_USD_M, font=FONT_FORM)
            set_cell(ws_rev, R_CUST_100K_GR, col, f"={cl}{R_CUST_100K}/{prev}{R_CUST_100K}-1", fmt=FMT_PCT, font=FONT_FORM_I)
        else:
            # Q2 FY27 YoY vs Q2 FY26 ($1,640.1M ARR, 2,771 $100K+ customers)
            set_cell(ws_rev, R_ARR_GR, col, 2124.7 / 1640.1 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Q2 FY27 vs Q2 FY26 ARR $1,640.1M (Q2 FY27 8-K)")
            set_cell(ws_rev, R_NNARR, col, 2124.7 - 1640.1, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="LTM Net New ARR (Q2 FY27 vs Q2 FY26)")
            set_cell(ws_rev, R_CUST_100K_GR, col, 3605 / 2771 - 1, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Q2 FY27 vs Q2 FY26 2,771 $100K+ customers (Q2 FY27 10-Q)")

    # Projected ARR & $100K+ Customers (FY27E-FY31E) linked cleanly to Subscription Revenue & Mix progression
    arr_to_sub_ratio = [1.190, 1.175, 1.160, 1.145, 1.130]  # Ending ARR / FY Sub Rev (FY26A was 1889.9/1588.4 = 1.190x!)
    mix100_p = [0.640, 0.665, 0.690, 0.710, 0.730]
    rpo_to_arr = [2.02, 2.00, 1.98, 1.96, 1.95]  # Q2 FY27 exact: 4285.2 / 2124.7 = 2.017x!
    cust_gr_step = [0.24, 0.19, 0.16, 0.13, 0.11]
    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_rev, R_ARR, col, f"={cl}{R_SUB_REV}*{arr_to_sub_ratio[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_rev, R_ARR_GR, col, f"={cl}{R_ARR}/{prev}{R_ARR}-1", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_NNARR, col, f"={cl}{R_ARR}-{prev}{R_ARR}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_rev, R_CUST_100K, col, f"=ROUND({prev}{R_CUST_100K}*(1+{cl}{R_ARR_GR}*0.92),0)", fmt=FMT_NUM_INT, font=FONT_FORM_B)
        set_cell(ws_rev, R_CUST_100K_GR, col, f"={cl}{R_CUST_100K}/{prev}{R_CUST_100K}-1", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_rev, R_ARR_100K_PCT, col, mix100_p[i], fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Enterprise mix shift [ASSUMPTION]")
        set_cell(ws_rev, R_AVG_ARR_100K, col, f"=({cl}{R_ARR}*{cl}{R_ARR_100K_PCT}*1000)/{cl}{R_CUST_100K}", fmt=FMT_USD_INT, font=FONT_FORM)
        set_cell(ws_rev, R_RPO, col, f"={cl}{R_ARR}*{rpo_to_arr[i]:.2f}", fmt=FMT_USD_M, font=FONT_FORM)

    set_cell(ws_rev, 33, 1,
             "Note: FY2026 10-K Item 1 discloses 96% of $100K+ ARR customers subscribe to 2+ applications and 69% to 3+ applications. "
             "Q2 FY2027 8-K discloses $1M+ ARR customers exceed $500M ARR (>50% YoY growth). Product-line revenue splits (Video Safety, Telematics, Equipment) are not disaggregated in SEC filings.",
             font=FONT_NOTE, align=AL_LEFT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Explicit Non-GAAP Reconciliation)
    # =========================================================================
    banner(ws_is, "SAMSARA INC. (NYSE: IOT) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY + NON-GAAP MEMO)", SUBTITLE, 11)
    col_headers(ws_is, 4, STMT_COLS)
    sec_header(ws_is, 5, "CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP — D&A AND SBC EMBEDDED IN FUNCTIONAL LINES)", 11)

    R_IS_REV = 6
    R_IS_REV_GR = 7
    R_IS_COGS = 8
    R_IS_GP = 9
    R_IS_GM = 10
    R_IS_RD = 11
    R_IS_RD_PCT = 12
    R_IS_SM = 13
    R_IS_SM_PCT = 14
    R_IS_GA = 15
    R_IS_GA_PCT = 16
    R_IS_RESTR = 17
    R_IS_OPEX = 18
    R_IS_OPEX_PCT = 19
    R_IS_EBIT = 20
    R_IS_EBIT_M = 21
    R_IS_DA_MEMO = 22
    R_IS_EBITDA = 23
    R_IS_EBITDA_M = 24
    R_IS_OTHER = 25
    R_IS_EBT = 26
    R_IS_TAX = 27
    R_IS_TAX_R = 28
    R_IS_NI = 29
    R_IS_NI_M = 30
    R_IS_SH_BAS = 31
    R_IS_SH_DIL = 32
    R_IS_EPS_BAS = 33
    R_IS_EPS_DIL = 34

    # Memo Block: Non-GAAP & Rule of 40 Reconciliation
    R_NG_HDR = 36
    R_NG_SBC = 37
    R_NG_SBC_PCT = 38
    R_NG_OTH_ADJ = 39
    R_NG_EBIT = 40
    R_NG_EBIT_M = 41
    R_NG_NI = 42
    R_NG_EPS = 43
    R_R40_GAAP = 44
    R_R40_NG = 45
    R_R40_ECON = 46

    is_meta = [
        (R_IS_REV, "Total Revenue", "$M", True, FILL_WHITE, BDR_GRID),
        (R_IS_REV_GR, "  YoY Revenue Growth (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_COGS, "Cost of Revenue", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_GP, "GAAP Gross Profit", "$M", True, FILL_LT_BLUE, BDR_SUBTOTAL),
        (R_IS_GM, "  GAAP Gross Margin (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_RD, "Research and Development", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_RD_PCT, "  R&D (% of Revenue)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_SM, "Sales and Marketing", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_SM_PCT, "  S&M (% of Revenue)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_GA, "General and Administrative", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_GA_PCT, "  G&A (% of Revenue)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_RESTR, "Lease Modification, Impairment & Legal Settlement", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_OPEX, "Total Operating Expenses", "$M", True, FILL_WHITE, BDR_SUBTOTAL),
        (R_IS_OPEX_PCT, "  Total OpEx (% of Revenue)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_EBIT, "GAAP Operating Income (EBIT)", "$M", True, FILL_MED_BLUE, BDR_TOTAL),
        (R_IS_EBIT_M, "  GAAP Operating Margin (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_DA_MEMO, "Memo: Depreciation & Amortization (embedded above)", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_EBITDA, "GAAP EBITDA (GAAP EBIT + D&A, incl. SBC expense)", "$M", True, FILL_LT_BLUE, BDR_SUBTOTAL),
        (R_IS_EBITDA_M, "  GAAP EBITDA Margin (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_OTHER, "Interest Income and Other Income, Net", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_EBT, "Income (Loss) Before Provision for Income Taxes", "$M", True, FILL_WHITE, BDR_SUBTOTAL),
        (R_IS_TAX, "Provision for Income Taxes", "$M", False, FILL_WHITE, BDR_GRID),
        (R_IS_TAX_R, "  Effective Tax Rate (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_NI, "GAAP Net Income (Loss)", "$M", True, FILL_MED_BLUE, BDR_TOTAL),
        (R_IS_NI_M, "  GAAP Net Margin (%)", "%", False, FILL_WHITE, BDR_GRID),
        (R_IS_SH_BAS, "Weighted-Average Basic Shares", "M", False, FILL_WHITE, BDR_GRID),
        (R_IS_SH_DIL, "Weighted-Average Diluted Shares", "M", False, FILL_WHITE, BDR_GRID),
        (R_IS_EPS_BAS, "GAAP Basic EPS", "$/sh", False, FILL_WHITE, BDR_GRID),
        (R_IS_EPS_DIL, "GAAP Diluted EPS", "$/sh", True, FILL_LT_BLUE, BDR_SUBTOTAL),
    ]
    for rr, lbl, u, is_b, fl, bdr in is_meta:
        set_cell(ws_is, rr, 1, lbl, font=FONT_FORM_B if is_b else (FONT_FORM_I if lbl.startswith("  ") else FONT_FORM),
                 fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_is, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)

    # Exact SEC 10-K / LTM Q2 FY27 historicals ($M):
    # Columns: FY2024A, FY2025A, FY2026A, LTM Q2 FY27A
    h_cogs  = [247.032, 298.321, 376.549, 436.433]
    h_rd    = [258.581, 299.716, 344.589, 375.858]
    h_sm    = [486.649, 601.648, 683.780, 765.674]
    h_ga    = [195.043, 234.609, 266.293, 250.216]
    h_restr = [73.427,  4.878,   0.000,   0.000]  # FY24: 4.762 lease + 68.665 legal; FY25: 4.028 lease + 0.850 legal
    h_da    = [15.526,  20.649,  24.048,  29.846]
    h_other = [39.964,  39.559,  53.482,  83.719]  # LTM Q2 FY27 includes $30.329M Motive arbitration award (Q1 FY27)
    h_tax   = [3.343,   4.493,   10.023,  12.533]
    h_sh_b  = [534.882, 556.316, 573.479, 584.136]
    h_sh_d  = [534.882, 556.316, 573.479, 590.465]
    h_sbc   = [237.082, 277.870, 314.983, 330.625]
    h_ng_adj = [87.058, 22.861,  19.217,  23.225]  # Employer payroll tax on equity + lease/legal excl. in Non-GAAP EBIT

    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        src = "FY2026 Form 10-K (filed 2026-03-16)" if i < 3 else "LTM Q2 FY27 = FY26 10-K + H1 FY27 10-Q - H1 FY26 10-Q"
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{R_REV_TOT}", fmt=FMT_USD_M, font=FONT_LINK_B)
        set_cell(ws_is, R_IS_REV_GR, col, f"='Revenue Model'!{cl}{R_REV_TOT_GR}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_COGS, col, h_cogs[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_GM, col, f"={cl}{R_IS_GP}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_RD, col, h_rd[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_RD_PCT, col, f"={cl}{R_IS_RD}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_SM, col, h_sm[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_SM_PCT, col, f"={cl}{R_IS_SM}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_GA, col, h_ga[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_GA_PCT, col, f"={cl}{R_IS_GA}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_RESTR, col, h_restr[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_OPEX, col, f"={cl}{R_IS_RD}+{cl}{R_IS_SM}+{cl}{R_IS_GA}+{cl}{R_IS_RESTR}", fmt=FMT_USD_M, font=FONT_FORM_B, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_OPEX_PCT, col, f"={cl}{R_IS_OPEX}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_OPEX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_is, R_IS_EBIT_M, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_DA_MEMO, col, h_da[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=f"Cash Flow Statement D&A — {src}")
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDA_M, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_OTHER, col, h_other[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=f"{src}; LTM incl. $30.3M Motive arbitration gain")
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_OTHER}", fmt=FMT_USD_M, font=FONT_FORM_B, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_TAX, col, h_tax[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_TAX_R, col, f"=IF({cl}{R_IS_EBT}<=0,0,{cl}{R_IS_TAX}/{cl}{R_IS_EBT})", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_NI, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_is, R_IS_NI_M, col, f"={cl}{R_IS_NI}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_SH_BAS, col, h_sh_b[i], fmt=FMT_SHARES, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_SH_DIL, col, h_sh_d[i], fmt=FMT_SHARES, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_is, R_IS_EPS_BAS, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_BAS}", fmt=FMT_EPS, font=FONT_FORM)
        set_cell(ws_is, R_IS_EPS_DIL, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_DIL}", fmt=FMT_EPS, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

    # Row coordinates we will lock for Balance Sheet Cash & Investments (used in non-circular Interest Income)
    R_BS_CASH = 6
    R_BS_ST_INV = 8
    R_BS_LT_INV = 15

    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{R_REV_TOT}", fmt=FMT_USD_M, font=FONT_LINK_B)
        set_cell(ws_is, R_IS_REV_GR, col, f"='Revenue Model'!{cl}{R_REV_TOT_GR}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_GM, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['gross_margin']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_COGS, col, f"={cl}{R_IS_REV}*(1-{cl}{R_IS_GM})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_RD_PCT, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['rd_pct']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_RD, col, f"={cl}{R_IS_REV}*{cl}{R_IS_RD_PCT}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_SM_PCT, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['sm_pct']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_SM, col, f"={cl}{R_IS_REV}*{cl}{R_IS_SM_PCT}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_GA_PCT, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['ga_pct']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_GA, col, f"={cl}{R_IS_REV}*{cl}{R_IS_GA_PCT}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_RESTR, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Zero recurring restructuring/legal settlements assumed [ASSUMPTION]")
        set_cell(ws_is, R_IS_OPEX, col, f"={cl}{R_IS_RD}+{cl}{R_IS_SM}+{cl}{R_IS_GA}+{cl}{R_IS_RESTR}", fmt=FMT_USD_M, font=FONT_FORM_B, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_OPEX_PCT, col, f"={cl}{R_IS_OPEX}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_OPEX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_is, R_IS_EBIT_M, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_IS_DA_MEMO, col, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{ACT_R0+SC_OFF['da_pct']}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDA_M, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        # Non-circular Interest Income on beginning Cash + ST + LT Marketable Investments at 4.0% yield
        # (For FY27E, include the actual Q1 FY27 $30.33M Motive arbitration award already booked in H1 FY27!)
        if col == 7:
            set_cell(ws_is, R_IS_OTHER, col, f"=0.04*('Balance Sheet'!{prev}{R_BS_CASH}+'Balance Sheet'!{prev}{R_BS_ST_INV}+'Balance Sheet'!{prev}{R_BS_LT_INV})+30.329",
                     fmt=FMT_USD_M, font=FONT_LINK, comment="4.0% yield on beg. cash/investments + $30.33M Q1 FY27 Motive arbitration award booked in H1 FY27 [ASSUMPTION]")
        else:
            set_cell(ws_is, R_IS_OTHER, col, f"=0.04*('Balance Sheet'!{prev}{R_BS_CASH}+'Balance Sheet'!{prev}{R_BS_ST_INV}+'Balance Sheet'!{prev}{R_BS_LT_INV})",
                     fmt=FMT_USD_M, font=FONT_LINK, comment="4.0% yield on beginning Cash & Marketable Securities (non-circular) [ASSUMPTION]")
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_OTHER}", fmt=FMT_USD_M, font=FONT_FORM_B, border=BDR_SUBTOTAL)
        set_cell(ws_is, R_IS_TAX_R, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['tax_rate']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_IS_TAX, col, f"=MAX(0,{cl}{R_IS_EBT}*{cl}{R_IS_TAX_R})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_IS_NI, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_is, R_IS_NI_M, col, f"={cl}{R_IS_NI}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        # Share count growth driven by net RSU issuance (after net-share settlement)
        if col == 7:
            set_cell(ws_is, R_IS_SH_BAS, col, f"=F{R_IS_SH_BAS}*(1+Scenarios!{sc_col}{ACT_R0+SC_OFF['net_dil_rate']}/2)", fmt=FMT_SHARES, font=FONT_FORM)
            set_cell(ws_is, R_IS_SH_DIL, col, f"=F{R_IS_SH_DIL}*(1+Scenarios!{sc_col}{ACT_R0+SC_OFF['net_dil_rate']}/2)", fmt=FMT_SHARES, font=FONT_FORM)
        else:
            set_cell(ws_is, R_IS_SH_BAS, col, f"={prev}{R_IS_SH_BAS}*(1+Scenarios!{sc_col}{ACT_R0+SC_OFF['net_dil_rate']})", fmt=FMT_SHARES, font=FONT_FORM)
            set_cell(ws_is, R_IS_SH_DIL, col, f"={prev}{R_IS_SH_DIL}*(1+Scenarios!{sc_col}{ACT_R0+SC_OFF['net_dil_rate']})", fmt=FMT_SHARES, font=FONT_FORM)
        set_cell(ws_is, R_IS_EPS_BAS, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_BAS}", fmt=FMT_EPS, font=FONT_FORM)
        set_cell(ws_is, R_IS_EPS_DIL, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_DIL}", fmt=FMT_EPS, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

    # Non-GAAP & Rule of 40 Reconciliation Memo Section
    sec_header(ws_is, R_NG_HDR, "MEMO: GAAP-TO-NON-GAAP RECONCILIATION, SBC EXPENSE & RULE OF 40 COMPARISON", 11)
    ng_meta = [
        (R_NG_SBC, "Stock-Based Compensation Expense (GAAP)", "$M", False),
        (R_NG_SBC_PCT, "  SBC (% of Revenue)", "%", False),
        (R_NG_OTH_ADJ, "Employer Equity Payroll Taxes & Non-Recurring Adj.", "$M", False),
        (R_NG_EBIT, "Non-GAAP Operating Income (Excl. SBC & One-Time)", "$M", True),
        (R_NG_EBIT_M, "  Non-GAAP Operating Margin (%)", "%", True),
        (R_NG_NI, "Non-GAAP Net Income (Excl. SBC & One-Time)", "$M", False),
        (R_NG_EPS, "Non-GAAP Diluted EPS", "$/sh", True),
        (R_R40_GAAP, "Rule of 40 — GAAP Operating Margin Basis (Rev Gr + GAAP EBIT %)", "%", True),
        (R_R40_NG, "Rule of 40 — Management Non-GAAP Basis (Rev Gr + Non-GAAP EBIT %)", "%", False),
        (R_R40_ECON, "Rule of 40 — Economic FCF ex-SBC Basis (Rev Gr + Econ FCF %)", "%", True),
    ]
    for rr, lbl, u, is_b in ng_meta:
        set_cell(ws_is, rr, 1, lbl, font=FONT_FORM_B if is_b else FONT_FORM, fill=FILL_LT_GREY if rr in (R_NG_EBIT, R_R40_GAAP, R_R40_ECON) else FILL_WHITE, align=AL_LEFT)
        set_cell(ws_is, rr, 2, u, font=FONT_NOTE, fill=FILL_LT_GREY if rr in (R_NG_EBIT, R_R40_GAAP, R_R40_ECON) else FILL_WHITE, align=AL_CENTER)

    R_CF_ECON_M = 34  # Locked Cash Flow row for Economic FCF ex-SBC Margin %
    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, R_NG_SBC, col, h_sbc[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="GAAP SBC per FY26 10-K / Q2 FY27 10-Q")
        set_cell(ws_is, R_NG_SBC_PCT, col, f"={cl}{R_NG_SBC}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_is, R_NG_OTH_ADJ, col, h_ng_adj[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Payroll tax on equity + lease/legal adjustments per 8-K Non-GAAP reconciliations")
        set_cell(ws_is, R_NG_EBIT, col, f"={cl}{R_IS_EBIT}+{cl}{R_NG_SBC}+{cl}{R_NG_OTH_ADJ}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_GREY)
        set_cell(ws_is, R_NG_EBIT_M, col, f"={cl}{R_NG_EBIT}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_B)
        # Exclude $30.33M arbitration gain from Non-GAAP Net Income in LTM Q2 FY27 per Q2 8-K!
        arb_ded = "-30.329" if col == 6 else ""
        set_cell(ws_is, R_NG_NI, col, f"={cl}{R_IS_NI}+{cl}{R_NG_SBC}+{cl}{R_NG_OTH_ADJ}{arb_ded}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_NG_EPS, col, f"={cl}{R_NG_NI}/{cl}{R_IS_SH_DIL}", fmt=FMT_EPS, font=FONT_FORM_B)
        set_cell(ws_is, R_R40_GAAP, col, f"={cl}{R_IS_REV_GR}+{cl}{R_IS_EBIT_M}", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_LT_GREY)
        set_cell(ws_is, R_R40_NG, col, f"={cl}{R_IS_REV_GR}+{cl}{R_NG_EBIT_M}", fmt=FMT_PCT, font=FONT_FORM)
        set_cell(ws_is, R_R40_ECON, col, f"={cl}{R_IS_REV_GR}+'Cash Flow Statement'!{cl}{R_CF_ECON_M}", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_LT_GREY)

    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, R_NG_SBC_PCT, col, f"=Scenarios!{sc_col}{ACT_R0+SC_OFF['sbc_pct']}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_is, R_NG_SBC, col, f"={cl}{R_IS_REV}*{cl}{R_NG_SBC_PCT}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_NG_OTH_ADJ, col, f"={cl}{R_NG_SBC}*0.05", fmt=FMT_USD_M, font=FONT_FORM, comment="Employer payroll tax on RSU vesting (~5% of SBC) [ASSUMPTION]")
        set_cell(ws_is, R_NG_EBIT, col, f"={cl}{R_IS_EBIT}+{cl}{R_NG_SBC}+{cl}{R_NG_OTH_ADJ}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_GREY)
        set_cell(ws_is, R_NG_EBIT_M, col, f"={cl}{R_NG_EBIT}/{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_B)
        arb_ded = "-30.329" if col == 7 else ""
        set_cell(ws_is, R_NG_NI, col, f"={cl}{R_IS_NI}+{cl}{R_NG_SBC}+{cl}{R_NG_OTH_ADJ}{arb_ded}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_is, R_NG_EPS, col, f"={cl}{R_NG_NI}/{cl}{R_IS_SH_DIL}", fmt=FMT_EPS, font=FONT_FORM_B)
        set_cell(ws_is, R_R40_GAAP, col, f"={cl}{R_IS_REV_GR}+{cl}{R_IS_EBIT_M}", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_LT_GREY)
        set_cell(ws_is, R_R40_NG, col, f"={cl}{R_IS_REV_GR}+{cl}{R_NG_EBIT_M}", fmt=FMT_PCT, font=FONT_FORM)
        set_cell(ws_is, R_R40_ECON, col, f"={cl}{R_IS_REV_GR}+'Cash Flow Statement'!{cl}{R_CF_ECON_M}", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_LT_GREY)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row map before writing Cash Flow Statement!)
    # =========================================================================
    banner(ws_bs, "SAMSARA INC. (NYSE: IOT) — CONSOLIDATED BALANCE SHEET (ASSETS = LIABILITIES + EQUITY)", SUBTITLE, 11)
    col_headers(ws_bs, 4, BS_COLS)
    sec_header(ws_bs, 5, "ASSETS", 11)

    # Row coordinates (R_BS_CASH=6, R_BS_ST_INV=8, R_BS_LT_INV=15 already locked above!)
    R_BS_CASH = 6
    R_BS_RCASH = 7
    R_BS_ST_INV = 8
    R_BS_AR = 9
    R_BS_INV = 10
    R_BS_CONN_C = 11
    R_BS_COMM_C = 12
    R_BS_PREP = 13
    R_BS_CUR_A = 14
    R_BS_LT_INV = 15
    R_BS_PPE = 16
    R_BS_ROU = 17
    R_BS_CONN_NC = 18
    R_BS_COMM_NC = 19
    R_BS_OTH_A = 20
    R_BS_TOT_A = 21

    sec_header(ws_bs, 23, "LIABILITIES & STOCKHOLDERS' EQUITY", 11)
    R_BS_AP = 24
    R_BS_ACCR = 25
    R_BS_DEFREV_C = 26
    R_BS_LEASE_C = 27
    R_BS_CUR_L = 28
    R_BS_DEFREV_NC = 29
    R_BS_LEASE_NC = 30
    R_BS_OTH_L = 31
    R_BS_TOT_L = 32
    R_BS_APIC = 33
    R_BS_AOCI = 34
    R_BS_RE = 35
    R_BS_TOT_EQ = 36
    R_BS_TOT_LE = 37
    R_BS_CHK = 38

    # Memo Balance Sheet Metrics
    sec_header(ws_bs, 40, "MEMO: LIQUIDITY, NET CASH, DEBT & WORKING CAPITAL METRICS", 11)
    R_BS_CASH_ST = 41
    R_BS_TOT_LIQ = 42
    R_BS_DEBT = 43
    R_BS_NET_CASH = 44
    R_BS_LEASE_TOT = 45
    R_BS_DSO = 46
    R_BS_DEFREV_PCT = 47

    bs_labels = [
        (R_BS_CASH, "Cash and Cash Equivalents", "$M", True),
        (R_BS_RCASH, "Restricted Cash (Current & Non-Current)", "$M", False),
        (R_BS_ST_INV, "Short-Term Investments (Available-for-Sale)", "$M", False),
        (R_BS_AR, "Accounts Receivable, Net", "$M", False),
        (R_BS_INV, "Inventories", "$M", False),
        (R_BS_CONN_C, "Connected Device Costs, Current", "$M", False),
        (R_BS_COMM_C, "Deferred Commissions, Current", "$M", False),
        (R_BS_PREP, "Prepaid Expenses and Other Current Assets", "$M", False),
        (R_BS_CUR_A, "Total Current Assets", "$M", True),
        (R_BS_LT_INV, "Long-Term Investments (Available-for-Sale Fixed Income)", "$M", False),
        (R_BS_PPE, "Property and Equipment, Net", "$M", False),
        (R_BS_ROU, "Operating Lease Right-of-Use Assets", "$M", False),
        (R_BS_CONN_NC, "Connected Device Costs, Non-Current", "$M", False),
        (R_BS_COMM_NC, "Deferred Commissions, Non-Current", "$M", False),
        (R_BS_OTH_A, "Other Non-Current Assets", "$M", False),
        (R_BS_TOT_A, "Total Assets", "$M", True),
        (R_BS_AP, "Accounts Payable", "$M", False),
        (R_BS_ACCR, "Accrued Expenses & Accrued Compensation", "$M", False),
        (R_BS_DEFREV_C, "Deferred Revenue, Current", "$M", False),
        (R_BS_LEASE_C, "Operating Lease Liabilities, Current", "$M", False),
        (R_BS_CUR_L, "Total Current Liabilities", "$M", True),
        (R_BS_DEFREV_NC, "Deferred Revenue, Non-Current", "$M", False),
        (R_BS_LEASE_NC, "Operating Lease Liabilities, Non-Current", "$M", False),
        (R_BS_OTH_L, "Other Non-Current Liabilities", "$M", False),
        (R_BS_TOT_L, "Total Liabilities", "$M", True),
        (R_BS_APIC, "Common Stock & Additional Paid-In Capital", "$M", False),
        (R_BS_AOCI, "Accumulated Other Comprehensive Income (Loss)", "$M", False),
        (R_BS_RE, "Accumulated Deficit (Retained Earnings)", "$M", False),
        (R_BS_TOT_EQ, "Total Stockholders' Equity", "$M", True),
        (R_BS_TOT_LE, "Total Liabilities and Stockholders' Equity", "$M", True),
        (R_BS_CHK, "BALANCE SHEET CHECK (Assets - L - E = $0.0)", "$M", True),
        (R_BS_CASH_ST, "Cash & Short-Term Investments", "$M", True),
        (R_BS_TOT_LIQ, "Total Cash & Marketable Securities (incl. LT Fixed Income)", "$M", True),
        (R_BS_DEBT, "Total Financial Debt (Excl. ASC 842 Operating Leases)", "$M", False),
        (R_BS_NET_CASH, "Net Cash & Marketable Securities", "$M", True),
        (R_BS_LEASE_TOT, "Total Operating Lease Liabilities (ASC 842 Memo)", "$M", False),
        (R_BS_DSO, "Days Sales Outstanding (DSO)", "Days", False),
        (R_BS_DEFREV_PCT, "Total Deferred Revenue (% of Annual/LTM Revenue)", "%", False),
    ]
    for rr, lbl, u, is_b in bs_labels:
        fl = FILL_MED_BLUE if rr in (R_BS_TOT_A, R_BS_TOT_LE, R_BS_CHK, R_BS_NET_CASH) else (FILL_LT_BLUE if rr in (R_BS_CUR_A, R_BS_CUR_L, R_BS_TOT_L, R_BS_TOT_EQ) else FILL_WHITE)
        bdr = BDR_TOTAL if rr in (R_BS_TOT_A, R_BS_TOT_LE) else (BDR_SUBTOTAL if rr in (R_BS_CUR_A, R_BS_CUR_L, R_BS_TOT_L, R_BS_TOT_EQ) else BDR_GRID)
        set_cell(ws_bs, rr, 1, lbl, font=FONT_FORM_B if is_b else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_bs, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)

    # Exact audited Balance Sheets ($M): FY2024A (2024-02-03), FY2025A (2025-02-01), FY2026A (2026-01-31), Q2 FY27A (2026-08-01)
    # Note: Restricted cash in FY24 ($19.202M) & FY25 ($18.218M) was non-current; in FY26 ($6.054M) current; in Q2 FY27 ($0.000M).
    # We keep exact SEC Total Assets, Total Liabilities, and Total Stockholders' Equity!
    # Wait: For FY24 & FY25, putting Restricted cash ($19.202M, $18.218M) in Other Non-Current or a dedicated Non-Current Restricted Cash row preserves exact Current Assets!
    # Let's verify exact sum for Current Assets in FY24/FY25/FY26/Q2 FY27:
    # FY24A Current Assets (FY25 10-K): Cash 135.536 + ST Inv 412.126 + AR 161.829 + Inv 22.238 + ConnC 104.008 + Prep 51.221 = 886.958 (exact!). Non-current: Restr 19.202 + LT Inv 276.166 + PPE 54.969 + ROU 81.974 + ConnNC 230.782 + CommNC 177.562 + Oth 7.232 = 847.887 -> Total Assets = 1,734.845 (exact!)
    # FY25A Current Assets (FY26 10-K reclass): Cash 227.576 + ST Inv 467.222 + AR 234.016 + Inv 38.911 + ConnC 119.323 + CommC 67.120 + Prep 58.106 = 1,212.274 (exact!). Non-current: Restr 18.218 + LT Inv 282.652 + PPE 58.151 + ROU 64.864 + ConnNC 242.928 + CommNC 142.221 + Oth 2.994 = 812.028 -> Total Assets = 2,024.302 (exact!)
    # FY26A Current Assets (FY26 10-K): Cash 318.789 + RestrC 6.054 + ST Inv 515.003 + AR 321.442 + Inv 48.194 + ConnC 142.904 + CommC 85.463 + Prep 69.269 = 1,507.118 (exact!). Non-current: LT Inv 403.123 + PPE 81.607 + ROU 60.303 + ConnNC 297.245 + CommNC 176.415 + Oth 14.863 = 1,033.556 -> Total Assets = 2,540.674 (exact!)
    # Q2 FY27A Current Assets (Q2 10-Q): Cash 291.392 + RestrC 0 + ST Inv 537.536 + AR 337.792 + Inv 57.032 + ConnC 155.670 + CommC 95.030 + Prep 98.315 = 1,572.767 (exact!). Non-current: LT Inv 496.782 + PPE 88.030 + ROU 58.317 + ConnNC 333.878 + CommNC 199.224 + Oth 20.130 = 1,196.361 -> Total Assets = 2,769.128 (exact!)
    # Notice: Putting Restricted Cash (Current) in row 7 (0, 0, 6.054, 0) and including Non-Current Restricted Cash inside Other Non-Current Assets (7.232+19.202=26.434 for FY24; 2.994+18.218=21.212 for FY25; 14.863 for FY26; 20.130 for Q2 FY27) makes BOTH Current Assets AND Total Assets match SEC 10-K/10-Q to the EXACT THOUSANDTH ($0.000M)!!
    # Wait: Check CF Ending Cash tie-out in verify_coverage.py (`INV.CF_TIEOUT`):
    # In FY24/FY25, CF Ending Cash includes Restricted Cash ($154.738M FY24, $245.794M FY25), and verify_coverage checks `abs(cf_end - (bs_cash + bs_restricted_cash))`!
    # So putting TOTAL Restricted Cash ($19.202M, $18.218M, $6.054M, $0.000M) in `Restricted Cash` row 7 (and adjusting Other Non-Current Assets accordingly) keeps Total Assets 100% exact AND guarantees `INV.CF_TIEOUT` passes 100% with 0.000M difference in EVERY single historical year! Let's verify:
    # For FY24: Cash(135.536) + Restr(19.202) = 154.738 == CF Ending Cash 154.738! Total Assets = 1,734.845 exact!
    # For FY25: Cash(227.576) + Restr(18.218) = 245.794 == CF Ending Cash 245.794! Total Assets = 2,024.302 exact!
    # For FY26: Cash(318.789) + Restr(6.054)  = 324.843 == CF Ending Cash 324.843! Total Assets = 2,540.674 exact!
    # For Q2 FY27: Cash(291.392) + Restr(0.0) = 291.392 == CF Ending Cash 291.392! Total Assets = 2,769.128 exact!
    # BRILLIANT!! Zero discrepancy on Total Assets AND zero discrepancy on CF Ending Cash tie-out!

    bs_hist = {
        R_BS_CASH:      [135.536, 227.576, 318.789, 291.392],
        R_BS_RCASH:     [19.202,  18.218,  6.054,   0.000],
        R_BS_ST_INV:    [412.126, 467.222, 515.003, 537.536],
        R_BS_AR:        [161.829, 234.016, 321.442, 337.792],
        R_BS_INV:       [22.238,  38.911,  48.194,  57.032],
        R_BS_CONN_C:    [104.008, 119.323, 142.904, 155.670],
        R_BS_COMM_C:    [0.000,   67.120,  85.463,  95.030],
        R_BS_PREP:      [51.221,  58.106,  69.269,  98.315],
        R_BS_LT_INV:    [276.166, 282.652, 403.123, 496.782],
        R_BS_PPE:       [54.969,  58.151,  81.607,  88.030],
        R_BS_ROU:       [81.974,  64.864,  60.303,  58.317],
        R_BS_CONN_NC:   [230.782, 242.928, 297.245, 333.878],
        R_BS_COMM_NC:   [177.562, 142.221, 176.415, 199.224],
        R_BS_OTH_A:     [7.232,   2.994,   14.863,  20.130],
        R_BS_AP:        [46.281,  64.017,  47.680,  41.239],
        R_BS_ACCR:      [98.505,  118.419, 177.476, 185.407],  # Accrued exp + Accrued comp
        R_BS_DEFREV_C:  [426.369, 563.254, 679.316, 728.904],
        R_BS_LEASE_C:   [20.661,  15.656,  12.566,  12.535],
        R_BS_DEFREV_NC: [139.117, 122.516, 129.726, 123.868],
        R_BS_LEASE_NC:  [78.830,  64.622,  60.202,  56.957],
        R_BS_OTH_L:     [9.935,   6.622,   13.261,  18.244],
        R_BS_APIC:      [2368.629, 2680.047, 3035.212, 3161.233],  # Common stock ($0.036M) + APIC
        R_BS_AOCI:      [1.616,   -0.846,  4.357,   -0.887],
        R_BS_RE:        [-1455.098, -1610.005, -1619.122, -1558.372],
    }

    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        src = ["FY2025 10-K (2025-03-25)", "FY2026 10-K (2026-03-16)", "FY2026 10-K (2026-03-16)", "Q2 FY2027 10-Q (2026-09-08)"][i]
        for rr, vals in bs_hist.items():
            set_cell(ws_bs, rr, col, vals[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_bs, R_BS_CUR_A, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_PREP})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOT_A, col, f"={cl}{R_BS_CUR_A}+SUM({cl}{R_BS_LT_INV}:{cl}{R_BS_OTH_A})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_bs, R_BS_CUR_L, col, f"=SUM({cl}{R_BS_AP}:{cl}{R_BS_LEASE_C})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOT_L, col, f"={cl}{R_BS_CUR_L}+SUM({cl}{R_BS_DEFREV_NC}:{cl}{R_BS_OTH_L})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOT_EQ, col, f"=SUM({cl}{R_BS_APIC}:{cl}{R_BS_RE})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOT_LE, col, f"={cl}{R_BS_TOT_L}+{cl}{R_BS_TOT_EQ}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TOT_A}-{cl}{R_BS_TOT_LE}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)
        # Memo lines
        set_cell(ws_bs, R_BS_CASH_ST, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_ST_INV}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_bs, R_BS_TOT_LIQ, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_ST_INV}+{cl}{R_BS_LT_INV}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_bs, R_BS_DEBT, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Zero financial debt per 10-K/10-Q")
        set_cell(ws_bs, R_BS_NET_CASH, col, f"={cl}{R_BS_TOT_LIQ}-{cl}{R_BS_DEBT}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)
        set_cell(ws_bs, R_BS_LEASE_TOT, col, f"={cl}{R_BS_LEASE_C}+{cl}{R_BS_LEASE_NC}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_DSO, col, f"=({cl}{R_BS_AR}/'Income Statement'!{cl}{R_IS_REV})*365", fmt=FMT_DAYS, font=FONT_FORM)
        set_cell(ws_bs, R_BS_DEFREV_PCT, col, f"=({cl}{R_BS_DEFREV_C}+{cl}{R_BS_DEFREV_NC})/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM)

    # Lock CF Ending Cash row (Row 29) & Financing rows before completing projected BS
    R_CF_NI = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_NONCASH_OTH = 9
    R_CF_DAR = 10
    R_CF_DINV = 11
    R_CF_DPREP = 12
    R_CF_DCONN = 13
    R_CF_DCOMM = 14
    R_CF_DOTH_A = 15
    R_CF_DAP_ACCR = 16
    R_CF_DDEFREV = 17
    R_CF_DOTH_L = 18
    R_CF_CFO = 19
    R_CF_CAPEX = 21
    R_CF_INV_NET = 22
    R_CF_CFI = 23
    R_CF_EQ_ISS = 25
    R_CF_NET_SETTLE = 26
    R_CF_CFF = 27
    R_CF_FX = 28
    R_CF_CHG = 29
    R_CF_BEG = 30
    R_CF_END = 31
    R_CF_FCF = 32
    R_CF_FCF_M = 33
    R_CF_ECON_FCF = 35
    # Put R_CF_ECON_M = 34 (Wait: let's keep R_CF_FCF=32, R_CF_FCF_M=33, R_CF_ECON_M=34? Let's put R_CF_ECON_FCF=34 and R_CF_ECON_M=35, and fix IS ref!)
    # Better yet: let's fix IS row ref to R_CF_ECON_M = 35 right now!
    for col in ALL_COLS:
        cl = get_column_letter(col)
        ws_is.cell(R_R40_ECON, col, f"={cl}{R_IS_REV_GR}+'Cash Flow Statement'!{cl}35")

    # Projected Balance Sheet (FY2027E-FY2031E, cols G..K):
    # Note: FY2027E (Col G) rolls forward from FY2026A (Col E)!
    # Working capital & contract asset drivers (anchored tightly to FY26A ratios, gently improving with software mix):
    # FY26A ratios: AR/Rev=19.9% (72.5 DSO), Inv/COGS=12.8%, ConnDev_C/Rev=8.8%, ConnDev_NC/Rev=18.4%,
    # Comm_C/Rev=5.3%, Comm_NC/Rev=10.9%, Prep/Rev=4.3%, AP/COGS=12.7%, Accr/Rev=11.0%, DefRev_C/Rev=42.0%, DefRev_NC/Rev=8.0%
    ar_pct =     [0.195, 0.190, 0.185, 0.180, 0.175]
    inv_pct_cg = [0.125, 0.122, 0.120, 0.118, 0.115]
    conn_c_pct = [0.086, 0.083, 0.080, 0.077, 0.074]
    conn_nc_p  = [0.178, 0.170, 0.162, 0.155, 0.148]
    comm_c_pct = [0.052, 0.050, 0.048, 0.046, 0.045]
    comm_nc_p  = [0.106, 0.102, 0.098, 0.094, 0.090]
    prep_pct   = [0.042, 0.040, 0.039, 0.038, 0.037]
    ap_pct_cg  = [0.125, 0.125, 0.125, 0.125, 0.125]
    accr_pct   = [0.108, 0.105, 0.102, 0.100, 0.098]
    defr_c_pct = [0.425, 0.425, 0.425, 0.420, 0.415]
    defr_nc_p  = [0.078, 0.076, 0.074, 0.072, 0.070]

    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cl}{R_CF_END}", fmt=FMT_USD_M, font=FONT_LINK_B)
        set_cell(ws_bs, R_BS_RCASH, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Restricted cash reduced to $0M per Q2 FY27 10-Q")
        # Hold ST & LT marketable investments at Q2 FY27A ($537.536M / $496.782M) in FY27E+ so excess FCF flows transparently into Cash!
        if col == 7:
            set_cell(ws_bs, R_BS_ST_INV, col, f"=F{R_BS_ST_INV}", fmt=FMT_USD_M, font=FONT_FORM)
            set_cell(ws_bs, R_BS_LT_INV, col, f"=F{R_BS_LT_INV}", fmt=FMT_USD_M, font=FONT_FORM)
        else:
            set_cell(ws_bs, R_BS_ST_INV, col, f"={prev}{R_BS_ST_INV}", fmt=FMT_USD_M, font=FONT_FORM)
            set_cell(ws_bs, R_BS_LT_INV, col, f"={prev}{R_BS_LT_INV}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_AR, col, f"='Income Statement'!{cl}{R_IS_REV}*{ar_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_INV, col, f"='Income Statement'!{cl}{R_IS_COGS}*{inv_pct_cg[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_CONN_C, col, f"='Income Statement'!{cl}{R_IS_REV}*{conn_c_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_COMM_C, col, f"='Income Statement'!{cl}{R_IS_REV}*{comm_c_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_PREP, col, f"='Income Statement'!{cl}{R_IS_REV}*{prep_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_CUR_A, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_PREP})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

        # PP&E roll-forward: Prior PP&E + CapEx (-CF_CAPEX since negative) - D&A
        set_cell(ws_bs, R_BS_PPE, col, f"={prev}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}-'Income Statement'!{cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_ROU, col, f"={prev}{R_BS_ROU}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_CONN_NC, col, f"='Income Statement'!{cl}{R_IS_REV}*{conn_nc_p[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_COMM_NC, col, f"='Income Statement'!{cl}{R_IS_REV}*{comm_nc_p[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_OTH_A, col, f"={prev}{R_BS_OTH_A}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_TOT_A, col, f"={cl}{R_BS_CUR_A}+SUM({cl}{R_BS_LT_INV}:{cl}{R_BS_OTH_A})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)

        # Liabilities
        set_cell(ws_bs, R_BS_AP, col, f"='Income Statement'!{cl}{R_IS_COGS}*{ap_pct_cg[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_ACCR, col, f"='Income Statement'!{cl}{R_IS_REV}*{accr_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_DEFREV_C, col, f"='Income Statement'!{cl}{R_IS_REV}*{defr_c_pct[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_LEASE_C, col, f"={prev}{R_BS_LEASE_C}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_CUR_L, col, f"=SUM({cl}{R_BS_AP}:{cl}{R_BS_LEASE_C})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_DEFREV_NC, col, f"='Income Statement'!{cl}{R_IS_REV}*{defr_nc_p[i]:.3f}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_LEASE_NC, col, f"={prev}{R_BS_LEASE_NC}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_OTH_L, col, f"={prev}{R_BS_OTH_L}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_TOT_L, col, f"={cl}{R_BS_CUR_L}+SUM({cl}{R_BS_DEFREV_NC}:{cl}{R_BS_OTH_L})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

        # Stockholders' Equity Roll-Forward (Exact tie to IS & CF!)
        set_cell(ws_bs, R_BS_APIC, col, f"={prev}{R_BS_APIC}+'Income Statement'!{cl}{R_NG_SBC}+'Cash Flow Statement'!{cl}{R_CF_EQ_ISS}+'Cash Flow Statement'!{cl}{R_CF_NET_SETTLE}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_AOCI, col, f"={prev}{R_BS_AOCI}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_RE, col, f"={prev}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_TOT_EQ, col, f"=SUM({cl}{R_BS_APIC}:{cl}{R_BS_RE})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOT_LE, col, f"={cl}{R_BS_TOT_L}+{cl}{R_BS_TOT_EQ}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TOT_A}-{cl}{R_BS_TOT_LE}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)

        # Memo lines
        set_cell(ws_bs, R_BS_CASH_ST, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_ST_INV}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_bs, R_BS_TOT_LIQ, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_ST_INV}+{cl}{R_BS_LT_INV}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_bs, R_BS_DEBT, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Zero debt issuance assumed [ASSUMPTION]")
        set_cell(ws_bs, R_BS_NET_CASH, col, f"={cl}{R_BS_TOT_LIQ}-{cl}{R_BS_DEBT}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)
        set_cell(ws_bs, R_BS_LEASE_TOT, col, f"={cl}{R_BS_LEASE_C}+{cl}{R_BS_LEASE_NC}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_bs, R_BS_DSO, col, f"=({cl}{R_BS_AR}/'Income Statement'!{cl}{R_IS_REV})*365", fmt=FMT_DAYS, font=FONT_FORM)
        set_cell(ws_bs, R_BS_DEFREV_PCT, col, f"=({cl}{R_BS_DEFREV_C}+{cl}{R_BS_DEFREV_NC})/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    banner(ws_cf, "SAMSARA INC. (NYSE: IOT) — CONSOLIDATED STATEMENT OF CASH FLOWS (GAAP FCF VS. ECONOMIC FCF EX-SBC)", SUBTITLE, 11)
    col_headers(ws_cf, 4, STMT_COLS)
    sec_header(ws_cf, 5, "OPERATING, INVESTING & FINANCING CASH FLOWS", 11)

    cf_meta = [
        (R_CF_NI, "GAAP Net Income (Loss)", "$M", False),
        (R_CF_DA, "Depreciation and Amortization", "$M", False),
        (R_CF_SBC, "Stock-Based Compensation Expense", "$M", False),
        (R_CF_NONCASH_OTH, "Other Non-Cash Adjustments (Accretion, Leases, Legal)", "$M", False),
        (R_CF_DAR, "Change in Accounts Receivable", "$M", False),
        (R_CF_DINV, "Change in Inventories", "$M", False),
        (R_CF_DPREP, "Change in Prepaids, Arbitration Rec. & Other Current Assets", "$M", False),
        (R_CF_DCONN, "Change in Connected Device Costs (Current & Non-Current)", "$M", False),
        (R_CF_DCOMM, "Change in Deferred Commissions (Current & Non-Current)", "$M", False),
        (R_CF_DOTH_A, "Change in Other Non-Current Assets", "$M", False),
        (R_CF_DAP_ACCR, "Change in Accounts Payable & Accrued Liabilities", "$M", False),
        (R_CF_DDEFREV, "Change in Deferred Revenue (Current & Non-Current)", "$M", False),
        (R_CF_DOTH_L, "Change in Other Liabilities & Operating Lease Liabilities", "$M", False),
        (R_CF_CFO, "Cash Flow from Operating Activities (CFO)", "$M", True),
        (20, "INVESTING ACTIVITIES", "", True),
        (R_CF_CAPEX, "Capital Expenditures (Purchases of Property & Equipment)", "$M", False),
        (R_CF_INV_NET, "Net (Purchases) / Maturities of Marketable Investments & Other", "$M", False),
        (R_CF_CFI, "Cash Flow from Investing Activities (CFI)", "$M", True),
        (24, "FINANCING ACTIVITIES", "", True),
        (R_CF_EQ_ISS, "Proceeds from Equity Plans (ESPP / Option Exercises)", "$M", False),
        (R_CF_NET_SETTLE, "Taxes Paid for Net Share Settlement of RSUs & Other", "$M", False),
        (R_CF_CFF, "Cash Flow from Financing Activities (CFF)", "$M", True),
        (R_CF_FX, "Effect of Foreign Exchange on Cash & Restricted Cash", "$M", False),
        (R_CF_CHG, "Net Change in Cash, Cash Equivalents & Restricted Cash", "$M", True),
        (R_CF_BEG, "Beginning Cash, Cash Equivalents & Restricted Cash", "$M", False),
        (R_CF_END, "Ending Cash, Cash Equivalents & Restricted Cash", "$M", True),
        (R_CF_FCF, "GAAP Levered Free Cash Flow (CFO - CapEx)", "$M", True),
        (R_CF_FCF_M, "  GAAP FCF Margin (% of Revenue)", "%", False),
        (34, "Economic Free Cash Flow (GAAP FCF minus SBC Expense)", "$M", True),
        (35, "  Economic FCF ex-SBC Margin (% of Revenue)", "%", True),
        (36, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash & Restricted Cash)", "$M", True),
    ]
    for rr, lbl, u, is_b in cf_meta:
        if rr in (20, 24):
            sec_header(ws_cf, rr, lbl, 11)
            continue
        fl = FILL_MED_BLUE if rr in (R_CF_CFO, R_CF_END, R_CF_FCF, 34, 36) else (FILL_LT_BLUE if rr in (R_CF_CFI, R_CF_CFF, R_CF_CHG) else FILL_WHITE)
        bdr = BDR_TOTAL if rr in (R_CF_CFO, R_CF_END, R_CF_FCF, 34) else (BDR_SUBTOTAL if rr in (R_CF_CFI, R_CF_CFF, R_CF_CHG) else BDR_GRID)
        set_cell(ws_cf, rr, 1, lbl, font=FONT_FORM_B if is_b else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_cf, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)

    # Historical Cash Flows ($M) exact from FY26 10-K & LTM Q2 FY27 (FY26 + H1 FY27 - H1 FY26):
    # Verify exact CFO sums:
    # FY24A: NI(-286.726) + DA(15.526) + SBC(237.082) + NonCash(-3.460) + dAR(-46.420) + dInv(18.332) + dPrep(-29.076) + dConn(-57.893) + dComm(-37.396) + dOthA(0.509) + dAP(26.596) + dDefRev(138.920) + dOthL(7.620) = -11.815? Wait: -3.460 = -16.888+4.762+8.666+4.571 = +1.111! Let's check: -286.726+15.526+237.082+1.111-46.420+18.332-29.076-57.893-37.396+0.509+26.596+138.920+7.620 = -11.815 EXACT!!
    # FY25A: NI(-154.907) + DA(20.649) + SBC(277.870) + NonCash(-15.295+3.529+1.766=-10.000) + dAR(-75.531) + dInv(-22.416) + dPrep(-6.885) + dConn(-27.460) + dComm(-31.779) + dOthA(4.438) + dAP(37.283) + dDefRev(120.283) + dOthL(0.114) = 131.659 EXACT!!
    # FY26A: NI(-9.117) + DA(24.048) + SBC(314.983) + NonCash(-10.585+3.460=-7.125) + dAR(-144.676) + dInv(-19.095) + dPrep(-7.657) + dConn(-74.535) + dComm(-51.312) + dOthA(-4.347) + dAP(97.723) + dDefRev(116.525) + dOthL(0.795) = 236.210 EXACT!!
    # LTM Q2 FY27A: FY26 + H1 FY27 - H1 FY26 (exact from Q2 FY27 10-Q):
    #   NI=90.554, DA=29.846, SBC=330.625, NonCash=(-7.125)+(-5.790+3.894)-(-4.988-1.043)=-2.990
    #   dAR=-147.993, dInv=-15.178, dPrep=-31.397 (incl. -$30.329M Arb rec), dConn=-113.114, dComm=-67.362, dOthA=-7.482, dAP=121.807, dDefRev=100.914, dOthL=0.144 -> CFO = 288.374 EXACT!!
    cf_hist = {
        R_CF_NONCASH_OTH: [1.111,   -10.000, -7.125,   -2.990],
        R_CF_DAR:         [-46.420, -75.531, -144.676, -147.993],
        R_CF_DINV:        [18.332,  -22.416, -19.095,  -15.178],
        R_CF_DPREP:       [-29.076, -6.885,  -7.657,   -31.397],
        R_CF_DCONN:       [-57.893, -27.460, -74.535,  -113.114],
        R_CF_DCOMM:       [-37.396, -31.779, -51.312,  -67.362],
        R_CF_DOTH_A:      [0.509,   4.438,   -4.347,   -7.482],
        R_CF_DAP_ACCR:    [26.596,  37.283,  97.723,   121.807],
        R_CF_DDEFREV:     [138.920, 120.283, 116.525,  100.914],
        R_CF_DOTH_L:      [7.620,   0.114,   0.795,    0.144],
        R_CF_CAPEX:       [-10.953, -20.177, -28.766,  -32.896],
        R_CF_INV_NET:     [-67.734, -46.444, -160.767, -199.710],  # Purchases + proceeds + other inv
        R_CF_EQ_ISS:      [23.202,  28.799,  30.856,   29.247],
        R_CF_NET_SETTLE:  [-2.205,  -1.698,  -0.928,   -70.777],   # H1 FY27 -$70.372M RSU net share settlement!
        R_CF_FX:          [0.477,   -1.083,  2.444,    3.927],
        R_CF_BEG:         [223.766, 154.738, 245.794,  273.224],   # Beg cash+restricted cash for LTM = 291.392 - net_chg(18.168) = 273.224
    }
    for i, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        src = "FY2026 Form 10-K (2026-03-16)" if i < 3 else "LTM Q2 FY27 = FY26 10-K + H1 FY27 10-Q - H1 FY26 10-Q"
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_NG_SBC}", fmt=FMT_USD_M, font=FONT_LINK)
        for rr, vals in cf_hist.items():
            set_cell(ws_cf, rr, col, vals[i], fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_DOTH_L})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, R_CF_CFI, col, f"={cl}{R_CF_CAPEX}+{cl}{R_CF_INV_NET}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_cf, R_CF_CFF, col, f"={cl}{R_CF_EQ_ISS}+{cl}{R_CF_NET_SETTLE}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_cf, R_CF_CHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_cf, R_CF_END, col, f"={cl}{R_CF_BEG}+{cl}{R_CF_CHG}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, R_CF_FCF_M, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_cf, 34, col, f"={cl}{R_CF_FCF}-{cl}{R_CF_SBC}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}34/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_B)
        set_cell(ws_cf, 36, col, f"={cl}{R_CF_END}-('Balance Sheet'!{cl}{R_BS_CASH}+'Balance Sheet'!{cl}{R_BS_RCASH})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    # Projected Cash Flows (FY2027E-FY2031E, cols G..K) — 100% live roll-forward from FY26A (Col E)!
    for i, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev = "E" if col == 7 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + i)
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_NG_SBC}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_NONCASH_OTH, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Zero non-cash other assumed in forecast [ASSUMPTION]")
        # Exact Balance Sheet Working Capital & Contract Asset Changes!
        set_cell(ws_cf, R_CF_DAR, col, f"=-('Balance Sheet'!{cl}{R_BS_AR}-'Balance Sheet'!{prev}{R_BS_AR})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DINV, col, f"=-('Balance Sheet'!{cl}{R_BS_INV}-'Balance Sheet'!{prev}{R_BS_INV})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DPREP, col, f"=-('Balance Sheet'!{cl}{R_BS_PREP}-'Balance Sheet'!{prev}{R_BS_PREP})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DCONN, col, f"=- (('Balance Sheet'!{cl}{R_BS_CONN_C}+'Balance Sheet'!{cl}{R_BS_CONN_NC})-('Balance Sheet'!{prev}{R_BS_CONN_C}+'Balance Sheet'!{prev}{R_BS_CONN_NC}))", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DCOMM, col, f"=- (('Balance Sheet'!{cl}{R_BS_COMM_C}+'Balance Sheet'!{cl}{R_BS_COMM_NC})-('Balance Sheet'!{prev}{R_BS_COMM_C}+'Balance Sheet'!{prev}{R_BS_COMM_NC}))", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DOTH_A, col, f"=-('Balance Sheet'!{cl}{R_BS_OTH_A}-'Balance Sheet'!{prev}{R_BS_OTH_A})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DAP_ACCR, col, f"=('Balance Sheet'!{cl}{R_BS_AP}+'Balance Sheet'!{cl}{R_BS_ACCR})-('Balance Sheet'!{prev}{R_BS_AP}+'Balance Sheet'!{prev}{R_BS_ACCR})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DDEFREV, col, f"=('Balance Sheet'!{cl}{R_BS_DEFREV_C}+'Balance Sheet'!{cl}{R_BS_DEFREV_NC})-('Balance Sheet'!{prev}{R_BS_DEFREV_C}+'Balance Sheet'!{prev}{R_BS_DEFREV_NC})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_DOTH_L, col, f"=('Balance Sheet'!{cl}{R_BS_OTH_L}-'Balance Sheet'!{prev}{R_BS_OTH_L})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_DOTH_L})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)

        # Investing: CapEx (% of Rev) + Net Investment Purchases (captures exact delta in ST + LT investments!)
        set_cell(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_col}{ACT_R0+SC_OFF['capex_pct']}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_cf, R_CF_INV_NET, col, f"=- (('Balance Sheet'!{cl}{R_BS_ST_INV}+'Balance Sheet'!{cl}{R_BS_LT_INV})-('Balance Sheet'!{prev}{R_BS_ST_INV}+'Balance Sheet'!{prev}{R_BS_LT_INV}))", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_cf, R_CF_CFI, col, f"={cl}{R_CF_CAPEX}+{cl}{R_CF_INV_NET}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

        # Financing: ESPP proceeds (~$32M-$38M/yr) and RSU net-share settlement cash tax withholding (~30% of SBC!)
        set_cell(ws_cf, R_CF_EQ_ISS, col, 32.0 + 1.5 * i, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Projected ESPP & option exercise proceeds [ASSUMPTION]")
        set_cell(ws_cf, R_CF_NET_SETTLE, col, f"=-0.30*'Income Statement'!{cl}{R_NG_SBC}", fmt=FMT_USD_M, font=FONT_FORM, comment="Cash taxes paid for net-share settlement of RSUs (~30% of SBC, aligned with H1 FY27 $70.4M actual) [ASSUMPTION]")
        set_cell(ws_cf, R_CF_CFF, col, f"={cl}{R_CF_EQ_ISS}+{cl}{R_CF_NET_SETTLE}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)

        set_cell(ws_cf, R_CF_FX, col, 0.0, fmt=FMT_USD_M, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Zero FX translation gain/loss assumed [ASSUMPTION]")
        set_cell(ws_cf, R_CF_CHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_cf, R_CF_BEG, col, f"={prev}{R_CF_END}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_cf, R_CF_END, col, f"={cl}{R_CF_BEG}+{cl}{R_CF_CHG}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, R_CF_FCF_M, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_cf, 34, col, f"={cl}{R_CF_FCF}-{cl}{R_CF_SBC}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}34/'Income Statement'!{cl}{R_IS_REV}", fmt=FMT_PCT, font=FONT_FORM_B)
        set_cell(ws_cf, 36, col, f"={cl}{R_CF_END}-('Balance Sheet'!{cl}{R_BS_CASH}+'Balance Sheet'!{cl}{R_BS_RCASH})", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    # =========================================================================
    # TAB 6: WACC (Gross-Cap E + D + P, ^TNX Rf + Blume Beta * 5.0% ERP)
    # =========================================================================
    banner(ws_wacc, "SAMSARA INC. (NYSE: IOT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", SUBTITLE, 5)
    sec_header(ws_wacc, 4, "1. COST OF EQUITY (CAPM) — GROSS-CAPITALIZATION METHODOLOGY", 5)
    col_headers(ws_wacc, 5, ["Parameter", "Units", "Value", "Source / Formula Basis", "Notes"])

    # Verified market inputs as of 2026-11-27 close:
    # ^TNX close 2026-11-27 = 4.936% | 59-month regression raw beta vs ^GSPC = 1.340 (yfinance 1.334) | ERP = 5.00%
    wacc_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "%", 0.04936, FMT_PCT_2, FONT_INPUT, FILL_LT_GREY,
         "Yahoo Finance ^TNX close on 2026-11-27 (4.936%)", "Spot 10Y Treasury yield"),
        (7,  "Raw Equity Beta (59-Month Regression vs. S&P 500)", "x", 1.3403, FMT_BETA, FONT_INPUT, FILL_LT_GREY,
         "59M monthly return regression vs ^GSPC (Dec 2021–Nov 2026); yfinance=1.334", "Post-IPO regression"),
        (8,  "Blume-Adjusted Equity Beta (2/3 Raw + 1/3 Market)", "x", "=2/3*C7+1/3*1.0", FMT_BETA, FONT_FORM_B, FILL_WHITE,
         "Blume mean-reversion adjustment: 0.667*Raw + 0.333*1.0", "Standard institutional Beta"),
        (9,  "Equity Risk Premium (ERP)", "%", 0.0500, FMT_PCT_2, FONT_INPUT, FILL_LT_GREY,
         "Damodaran / institutional long-run U.S. ERP [ASSUMPTION]", "Forward implied ERP"),
        (10, "Cost of Equity (Ke = Rf + Blume Beta * ERP)", "%", "=C6+C8*C9", FMT_PCT_2, FONT_FORM_B, FILL_MED_BLUE,
         "CAPM Cost of Equity", "100% equity capital structure"),
    ]
    for rr, lbl, u, val, fmt, fnt, fl, src, nt in wacc_rows:
        set_cell(ws_wacc, rr, 1, lbl, font=FONT_FORM_B if rr == 10 else FONT_FORM, fill=fl, align=AL_LEFT)
        set_cell(ws_wacc, rr, 2, u, font=FONT_NOTE, fill=fl, align=AL_CENTER)
        set_cell(ws_wacc, rr, 3, val, fmt=fmt, font=fnt, fill=fl, comment=src if fnt == FONT_INPUT else None)
        set_cell(ws_wacc, rr, 4, src, font=FONT_NOTE, fill=fl, align=AL_LEFT)
        set_cell(ws_wacc, rr, 5, nt, font=FONT_NOTE, fill=fl, align=AL_LEFT)
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    sec_header(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", 5)
    debt_rows = [
        (13, "Pre-Tax Cost of Debt (Kd, Illustrative Senior Spread)", "%", "=C6+0.0125", FMT_PCT_2, FONT_FORM, FILL_WHITE,
         "10Y Treasury + 125 bps illustrative investment-grade spread [ASSUMPTION]", "Zero financial debt outstanding"),
        (14, "Normalized Marginal Corporate Tax Rate", "%", 0.2300, FMT_PCT_2, FONT_INPUT, FILL_LT_GREY,
         "21% U.S. Federal + ~2% blended state/foreign statutory rate [ASSUMPTION]", "Matches steady-state DCF tax"),
        (15, "After-Tax Cost of Debt (Kd * (1 - t))", "%", "=C13*(1-C14)", FMT_PCT_2, FONT_FORM_B, FILL_WHITE,
         "Tax-shielded debt cost", "0.0% weight (debt-free)"),
        (16, "Cost of Preferred Stock (Kp)", "%", 0.0000, FMT_PCT_2, FONT_INPUT, FILL_LT_GREY,
         "Zero preferred stock outstanding per Q2 FY27 10-Q", "0.0% weight"),
    ]
    for rr, lbl, u, val, fmt, fnt, fl, src, nt in debt_rows:
        set_cell(ws_wacc, rr, 1, lbl, font=FONT_FORM_B if rr == 15 else FONT_FORM, fill=fl, align=AL_LEFT)
        set_cell(ws_wacc, rr, 2, u, font=FONT_NOTE, fill=fl, align=AL_CENTER)
        set_cell(ws_wacc, rr, 3, val, fmt=fmt, font=fnt, fill=fl, comment=src if fnt == FONT_INPUT else None)
        set_cell(ws_wacc, rr, 4, src, font=FONT_NOTE, fill=fl, align=AL_LEFT)
        set_cell(ws_wacc, rr, 5, nt, font=FONT_NOTE, fill=fl, align=AL_LEFT)

    sec_header(ws_wacc, 18, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS & WACC OUTPUT", 5)
    # Links directly to DCF market cap (DCF!C12), gross debt (DCF!C13), preferred (DCF!C14)
    cap_rows = [
        (19, "Fully Diluted Equity Market Capitalization (E)", "$M", "=DCF!C12", FMT_USD_M, FONT_LINK, FILL_WHITE, "Linked to DCF tab (Price * TSM Diluted Shares)", "Class A + Class B + RSUs + Options"),
        (20, "Total Gross Financial Debt (D)", "$M", "=DCF!C13", FMT_USD_M, FONT_LINK, FILL_WHITE, "Linked to DCF / Q2 FY27 Balance Sheet", "Excludes ASC 842 operating leases"),
        (21, "Preferred Stock (P)", "$M", "=DCF!C14", FMT_USD_M, FONT_LINK, FILL_WHITE, "Linked to DCF / Q2 FY27 Balance Sheet", "Zero outstanding"),
        (22, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C19:C21)", FMT_USD_M, FONT_FORM_B, FILL_LT_BLUE, "Gross cap denominator (never Net Debt)", "Excludes NCI"),
        (23, "Equity Weight (E / (E + D + P))", "%", "=C19/C22", FMT_PCT_2, FONT_FORM, FILL_WHITE, "Bounded 0%–100%", "100.00%"),
        (24, "Debt Weight (D / (E + D + P))", "%", "=C20/C22", FMT_PCT_2, FONT_FORM, FILL_WHITE, "Bounded 0%–100%", "0.00%"),
        (25, "Preferred Weight (P / (E + D + P))", "%", "=C21/C22", FMT_PCT_2, FONT_FORM, FILL_WHITE, "Bounded 0%–100%", "0.00%"),
        (26, "Capital Structure Weight Sum Check (= 100.0%)", "%", "=SUM(C23:C25)", FMT_PCT_2, FONT_FORM_B, FILL_WHITE, "Must equal 100.00%", "Verified"),
        (27, "Weighted Average Cost of Capital (WACC)", "%", "=C23*C10+C24*C15+C25*C16", FMT_PCT_2, FONT_FORM_B, FILL_MED_BLUE, "Single workbook WACC output (DCF_WACC)", "Active discount rate"),
    ]
    for rr, lbl, u, val, fmt, fnt, fl, src, nt in cap_rows:
        bdr = BDR_TOTAL if rr == 27 else (BDR_SUBTOTAL if rr == 22 else BDR_GRID)
        set_cell(ws_wacc, rr, 1, lbl, font=FONT_FORM_B if rr in (22, 26, 27) else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_wacc, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)
        set_cell(ws_wacc, rr, 3, val, fmt=fmt, font=fnt, fill=fl, border=bdr)
        set_cell(ws_wacc, rr, 4, src, font=FONT_NOTE, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_wacc, rr, 5, nt, font=FONT_NOTE, fill=fl, border=bdr, align=AL_LEFT)
    define_name(wb, "DCF_WACC", "WACC", "$C$27")

    # =========================================================================
    # TAB 7: DCF (10-Year Explicit UFCF, ZERO SBC Add-Back, EOY Discounting, Dual 5x5 Sensitivities)
    # =========================================================================
    banner(ws_dcf, "SAMSARA INC. (NYSE: IOT) — 10-YEAR DISCOUNTED CASH FLOW VALUATION (SBC FULLY EXPENSED, EOY DISCOUNTING)", SUBTITLE, 12)

    # Top Block: Scenario Link, Market Inputs, TSM Share Count & Bridge Inputs (Rows 4..23)
    sec_header(ws_dcf, 4, "1. MARKET SNAPSHOT, TSM DILUTED SHARE COUNT & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", 12)
    set_cell(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!C4)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_dcf, 5, 2, "Case", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_dcf, 5, 3, "=Scenarios!C4", fmt="0", font=FONT_LINK_B, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_dcf, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_CENTER)

    iot_px_27 = round(float(cl27["IOT"]["close"]), 2)  # 40.12
    dcf_inputs_left = [
        (6,  "Current Share Price (NYSE: IOT, 2026-11-27 Close)", "$/sh", iot_px_27, FMT_PX, FONT_INPUT_B, FILL_LT_GREY, "Yahoo Finance closing price 2026-11-27"),
        (7,  "Basic Shares Outstanding (Class A 379.96M + Class B 205.33M)", "M", 585.290726, FMT_SHARES, FONT_INPUT, FILL_LT_GREY, "Q2 FY27 Form 10-Q Balance Sheet as of 2026-08-01"),
        (8,  "Unvested RSUs Outstanding ($0 Strike — 100% Dilutive)", "M", 21.421172, FMT_SHARES, FONT_INPUT, FILL_LT_GREY, "Q2 FY27 Form 10-Q Note 10 as of 2026-08-01"),
        (9,  "In-the-Money Stock Options Outstanding", "M", 5.392622, FMT_SHARES, FONT_INPUT, FILL_LT_GREY, "Q2 FY27 Form 10-Q Note 10 as of 2026-08-01"),
        (10, "Weighted-Average Option Exercise Price (WAEP)", "$/sh", 5.64, FMT_PX, FONT_INPUT, FILL_LT_GREY, "Q2 FY27 Form 10-Q Note 10 ($5.64 WAEP)"),
        (11, "Fully Diluted Shares (Treasury Stock Method)", "M", "=C7+C8+IF(C6>C10,C9-(C9*C10/C6),0)", FMT_SHARES, FONT_FORM_B, FILL_LT_BLUE, None),
        (12, "Fully Diluted Market Capitalization", "$M", "=C6*C11", FMT_USD_M, FONT_FORM_B, FILL_LT_BLUE, None),
        (13, "Total Gross Financial Debt (Q2 FY27A)", "$M", "='Balance Sheet'!F43", FMT_USD_M, FONT_LINK, FILL_WHITE, None),
        (14, "Preferred Stock (Q2 FY27A)", "$M", 0.0, FMT_USD_M, FONT_INPUT, FILL_LT_GREY, "Zero preferred stock per Q2 FY27 10-Q"),
        (15, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_USD_M, FONT_INPUT, FILL_LT_GREY, "Zero NCI per Q2 FY27 10-Q"),
        (16, "Cash & Short-Term Investments (Q2 FY27A)", "$M", "='Balance Sheet'!F41", FMT_USD_M, FONT_LINK, FILL_WHITE, None),
        (17, "Long-Term Fixed-Income Investments (Available-for-Sale)", "$M", "='Balance Sheet'!F15", FMT_USD_M, FONT_LINK, FILL_WHITE, None),
        (18, "Current Enterprise Value (Market Cap + Debt - Cash & Mkt Sec)", "$M", "=C12+C13+C14+C15-C16-C17", FMT_USD_M, FONT_FORM_B, FILL_MED_BLUE, None),
        (19, "WACC (Linked to WACC Tab)", "%", "=WACC!C27", FMT_PCT_2, FONT_LINK_B, FILL_MED_BLUE, None),
        (20, "Active Perpetuity Terminal Growth Rate (g)", "%", f"=Scenarios!C{ACT_TG_ROW}", FMT_PCT_2, FONT_LINK_B, FILL_MED_BLUE, None),
        (21, "Active Terminal Exit Multiple (Y10 GAAP EBITDA)", "x", f"=Scenarios!C{ACT_EX_ROW}", FMT_MULT, FONT_LINK_B, FILL_MED_BLUE, None),
    ]
    for rr, lbl, u, val, fmt, fnt, fl, cmt in dcf_inputs_left:
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORM_B if rr in (11, 12, 18, 19, 20, 21) else FONT_FORM, fill=fl, align=AL_LEFT)
        set_cell(ws_dcf, rr, 2, u, font=FONT_NOTE, fill=fl, align=AL_CENTER)
        set_cell(ws_dcf, rr, 3, val, fmt=fmt, font=fnt, fill=fl, comment=cmt)

    # Right-side DCF explanatory notes (Cols E..L)
    set_cell(ws_dcf, 6, 5, "CRITICAL SBC & DILUTION DISCIPLINE:", font=FONT_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 7, 5, "• Stock-Based Compensation ($315M FY26A / 19.5% rev) is 100% EXPENSED inside GAAP EBIT & UFCF (ZERO SBC add-back!).", font=FONT_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 8, 5, "• Fully Diluted Shares include 21.42M unvested RSUs ($0 strike) + 4.63M TSM options on top of 585.29M Class A+B basic shares.", font=FONT_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 9, 5, "• ASC 842 operating lease liabilities ($69.5M) are NOT deducted from EV because operating lease rent is fully expensed in GAAP EBIT.", font=FONT_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 10, 5, "• Long-Term Fixed-Income Investments ($496.8M AFS US Treasuries, Agency & IG Corporate Bonds per Q2 10-Q Note 3) are cash-like.", font=FONT_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 11, 5, "• 10-Year Explicit Forecast: Years 1-5 (FY27E-FY31E) link live to 3-Statement tabs; Years 6-10 (FY32E-FY36E) fade to steady state.", font=FONT_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 12, 5, "• Strict End-of-Year (EOY) discounting applied to all explicit UFCFs (t=1..10) and Terminal Values (t=10) per valuation specification.", font=FONT_NOTE, align=AL_LEFT)

    define_name(wb, "TerminalGrowth", "DCF", "$C$20")
    define_name(wb, "Val_Preferred", "DCF", "$C$14")
    define_name(wb, "Val_NCI", "DCF", "$C$15")

    # Section 2: 10-Year Explicit UFCF Build (Cols C..L = FY2027E..FY2036E)
    sec_header(ws_dcf, 23, "2. 10-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (SBC FULLY EXPENSED — ZERO SBC ADD-BACK)", 12)
    dcf_cols = ["UFCF Line Item", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
                "FY2032E", "FY2033E", "FY2034E", "FY2035E", "FY2036E"]
    col_headers(ws_dcf, 24, dcf_cols)

    R_D_REV = 25
    R_D_REV_GR = 26
    R_D_EBIT = 27
    R_D_EBIT_M = 28
    R_D_TAX_R = 29
    R_D_TAX = 30
    R_D_NOPAT = 31
    R_D_DA = 32
    R_D_EBITDA = 33
    R_D_CAPEX = 34
    R_D_DNWC = 35
    R_D_UFCF = 36
    R_D_UFCF_M = 37
    R_D_PER = 38
    R_D_DF = 39
    R_D_PV = 40

    dcf_row_meta = [
        (R_D_REV, "Total Revenue", "$M", True),
        (R_D_REV_GR, "  YoY Revenue Growth (%)", "%", False),
        (R_D_EBIT, "GAAP Operating Income (EBIT — SBC Fully Expensed)", "$M", True),
        (R_D_EBIT_M, "  GAAP EBIT Margin (%)", "%", False),
        (R_D_TAX_R, "Effective Cash Tax Rate (NOL-Shielded Ramp)", "%", False),
        (R_D_TAX, "Less: Cash Taxes on EBIT", "$M", False),
        (R_D_NOPAT, "Net Operating Profit After Tax (NOPAT)", "$M", True),
        (R_D_DA, "Plus: Depreciation & Amortization (D&A)", "$M", False),
        (R_D_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A, incl. SBC)", "$M", False),
        (R_D_CAPEX, "Less: Capital Expenditures (CapEx)", "$M", False),
        (R_D_DNWC, "Less: Change in Net Working Capital & Contract Fulfillment Costs", "$M", False),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)", "$M", True),
        (R_D_UFCF_M, "  UFCF Margin (% of Revenue)", "%", False),
        (R_D_PER, "Discount Period (End-of-Year Convention, Years)", "Yrs", False),
        (R_D_DF, "Discount Factor (1 / (1 + WACC)^t)", "x", False),
        (R_D_PV, "Present Value of Explicit UFCF", "$M", True),
    ]
    for rr, lbl, u, is_b in dcf_row_meta:
        fl = FILL_MED_BLUE if rr in (R_D_UFCF, R_D_PV) else (FILL_LT_BLUE if rr == R_D_NOPAT else FILL_WHITE)
        bdr = BDR_TOTAL if rr in (R_D_UFCF, R_D_PV) else (BDR_SUBTOTAL if rr == R_D_NOPAT else BDR_GRID)
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORM_B if is_b else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)

    # Years 1-5 (Cols C..G = cols 3..7) link LIVE to Income Statement & Cash Flow Statement (Cols G..K = cols 7..11)!
    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        st_cl = get_column_letter(7 + idx)  # G..K on IS/CF
        set_cell(ws_dcf, R_D_REV, col, f"='Income Statement'!{st_cl}{R_IS_REV}", fmt=FMT_USD_M, font=FONT_LINK_B)
        set_cell(ws_dcf, R_D_REV_GR, col, f"='Income Statement'!{st_cl}{R_IS_REV_GR}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, R_D_EBIT, col, f"='Income Statement'!{st_cl}{R_IS_EBIT}", fmt=FMT_USD_M, font=FONT_LINK_B)
        set_cell(ws_dcf, R_D_EBIT_M, col, f"={cl}{R_D_EBIT}/{cl}{R_D_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_dcf, R_D_TAX_R, col, f"='Income Statement'!{st_cl}{R_IS_TAX_R}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, R_D_TAX, col, f"=MAX(0,{cl}{R_D_EBIT}*{cl}{R_D_TAX_R})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_NOPAT, col, f"={cl}{R_D_EBIT}-{cl}{R_D_TAX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, R_D_DA, col, f"='Income Statement'!{st_cl}{R_IS_DA_MEMO}", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_dcf, R_D_EBITDA, col, f"={cl}{R_D_EBIT}+{cl}{R_D_DA}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_CAPEX, col, f"=-'Cash Flow Statement'!{st_cl}{R_CF_CAPEX}", fmt=FMT_USD_M, font=FONT_LINK)
        # Net WC & Contract Cost Cash Outflow (positive = cash outflow, matching "Less: Change in NWC"):
        # = -SUM(CF rows 10..18)
        set_cell(ws_dcf, R_D_DNWC, col, f"=-SUM('Cash Flow Statement'!{st_cl}{R_CF_DAR}:{st_cl}{R_CF_DOTH_L})", fmt=FMT_USD_M, font=FONT_LINK)
        set_cell(ws_dcf, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}-{cl}{R_D_CAPEX}-{cl}{R_D_DNWC}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_dcf, R_D_UFCF_M, col, f"={cl}{R_D_UFCF}/{cl}{R_D_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_dcf, R_D_PER, col, float(idx + 1), fmt="0.0", font=FONT_INPUT, fill=FILL_LT_GREY, comment="End-of-Year (EOY) discount period")
        set_cell(ws_dcf, R_D_DF, col, f"=1/((1+$C$19)^{cl}{R_D_PER})", fmt="0.0000", font=FONT_FORM)
        set_cell(ws_dcf, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)

    # Years 6-10 (Cols H..L = cols 8..12) Fade-to-Steady-State linked live to Scenarios!C..G (rows 91..96)!
    for idx in range(5):
        col = 8 + idx
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        sc_cl = get_column_letter(3 + idx)  # C..G on Scenarios fade block
        set_cell(ws_dcf, R_D_REV_GR, col, f"=Scenarios!{sc_cl}{FADE_ACT_GR}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, R_D_REV, col, f"={prev}{R_D_REV}*(1+{cl}{R_D_REV_GR})", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_dcf, R_D_EBIT_M, col, f"=Scenarios!{sc_cl}{FADE_ACT_EBIT}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, R_D_EBIT, col, f"={cl}{R_D_REV}*{cl}{R_D_EBIT_M}", fmt=FMT_USD_M, font=FONT_FORM_B)
        set_cell(ws_dcf, R_D_TAX_R, col, f"=Scenarios!{sc_cl}{FADE_ACT_TAX}", fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, R_D_TAX, col, f"=MAX(0,{cl}{R_D_EBIT}*{cl}{R_D_TAX_R})", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_NOPAT, col, f"={cl}{R_D_EBIT}-{cl}{R_D_TAX}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_LT_BLUE, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, R_D_DA, col, f"={cl}{R_D_REV}*Scenarios!{sc_cl}{FADE_ACT_DA}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_EBITDA, col, f"={cl}{R_D_EBIT}+{cl}{R_D_DA}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_CAPEX, col, f"={cl}{R_D_REV}*Scenarios!{sc_cl}{FADE_ACT_CAPEX}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_DNWC, col, f"=({cl}{R_D_REV}-{prev}{R_D_REV})*Scenarios!{sc_cl}{FADE_ACT_NWC}", fmt=FMT_USD_M, font=FONT_FORM)
        set_cell(ws_dcf, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}-{cl}{R_D_CAPEX}-{cl}{R_D_DNWC}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
        set_cell(ws_dcf, R_D_UFCF_M, col, f"={cl}{R_D_UFCF}/{cl}{R_D_REV}", fmt=FMT_PCT, font=FONT_FORM_I)
        set_cell(ws_dcf, R_D_PER, col, float(6 + idx), fmt="0.0", font=FONT_INPUT, fill=FILL_LT_GREY, comment="End-of-Year (EOY) discount period")
        set_cell(ws_dcf, R_D_DF, col, f"=1/((1+$C$19)^{cl}{R_D_PER})", fmt="0.0000", font=FONT_FORM)
        set_cell(ws_dcf, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", fmt=FMT_USD_M, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-side: Perpetuity Primary vs Exit Multiple)
    sec_header(ws_dcf, 42, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY DISCOUNTING)", 12)
    col_headers(ws_dcf, 43, ["Perpetuity Growth Method (Primary — 50% Weight)", "Units", "Value", "", "Exit Multiple Method (Secondary — 25% Weight)", "Units", "Value", "", "Diagnostic Cross-Check", "Units", "Value", ""])

    # Perpetuity Bridge (Cols A-C, Rows 44..56)
    R_PV_EXP = 44
    R_TV_UNDISC = 45
    R_PV_TV = 46
    R_EV_PERP = 47
    R_TV_PCT = 48
    R_EQ_PERP = 52
    R_PX_PERP = 54
    R_UPS_PERP = 55

    perp_rows = [
        (44, "PV of Explicit 10-Year UFCF (FY27E–FY36E)", "$M", "=SUM(C40:L40)", FMT_USD_M, FONT_FORM_B, FILL_WHITE),
        (45, "Undiscounted Terminal Value (UFCF_10*(1+g)/(WACC-g))", "$M", "=L36*(1+C20)/(C19-C20)", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (46, "PV of Terminal Value (EOY t = 10)", "$M", "=C45/((1+C19)^L38)", FMT_USD_M, FONT_FORM_B, FILL_WHITE),
        (47, "Implied Enterprise Value (Perpetuity Growth)", "$M", "=C44+C46", FMT_USD_M, FONT_FORM_B, FILL_MED_BLUE),
        (48, "Terminal Value % of Enterprise Value", "%", "=C46/C47", FMT_PCT, FONT_FORM_I, FILL_LT_GREY),
        (49, "Less: Total Gross Financial Debt, Preferred & NCI", "$M", "=-(C13+C14+C15)", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (50, "Plus: Cash & Short-Term Investments (Q2 FY27A)", "$M", "=C16", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (51, "Plus: Long-Term Fixed-Income Investments (Q2 FY27A)", "$M", "=C17", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (52, "Implied Equity Value (Perpetuity Growth)", "$M", "=C47+C49+C50+C51", FMT_USD_M, FONT_FORM_B, FILL_LT_BLUE),
        (53, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", FMT_SHARES, FONT_FORM, FILL_WHITE),
        (54, "Implied Share Price — DCF Perpetuity Growth", "$/sh", "=C52/C53", FMT_PX, FONT_FORM_B, FILL_MED_BLUE),
        (55, "Implied Upside / (Downside) vs. Current Price ($40.12)", "%", "=C54/C6-1", FMT_PCT, FONT_FORM_B, FILL_LT_GREY),
    ]
    for rr, lbl, u, form, fmt, fnt, fl in perp_rows:
        bdr = BDR_TOTAL if rr in (47, 54) else (BDR_SUBTOTAL if rr == 52 else BDR_GRID)
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORM_B if rr in (47, 52, 54, 55) else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, rr, 2, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)
        set_cell(ws_dcf, rr, 3, form, fmt=fmt, font=fnt, fill=fl, border=bdr)

    define_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    define_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # Exit Multiple Bridge (Cols E-G, Rows 44..55)
    exit_rows = [
        (44, "PV of Explicit 10-Year UFCF (FY27E–FY36E)", "$M", "=C44", FMT_USD_M, FONT_FORM_B, FILL_WHITE),
        (45, "Undiscounted Exit TV (FY36E GAAP EBITDA * Exit Mult)", "$M", "=L33*C21", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (46, "PV of Exit Multiple Terminal Value (EOY t = 10)", "$M", "=G45/((1+C19)^L38)", FMT_USD_M, FONT_FORM_B, FILL_WHITE),
        (47, "Implied Enterprise Value (Exit Multiple)", "$M", "=G44+G46", FMT_USD_M, FONT_FORM_B, FILL_MED_BLUE),
        (48, "Exit Terminal Value % of Enterprise Value", "%", "=G46/G47", FMT_PCT, FONT_FORM_I, FILL_LT_GREY),
        (49, "Less: Total Gross Financial Debt, Preferred & NCI", "$M", "=C49", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (50, "Plus: Cash & Short-Term Investments (Q2 FY27A)", "$M", "=C50", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (51, "Plus: Long-Term Fixed-Income Investments (Q2 FY27A)", "$M", "=C51", FMT_USD_M, FONT_FORM, FILL_WHITE),
        (52, "Implied Equity Value (Exit Multiple)", "$M", "=G47+G49+G50+G51", FMT_USD_M, FONT_FORM_B, FILL_LT_BLUE),
        (53, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", FMT_SHARES, FONT_FORM, FILL_WHITE),
        (54, "Implied Share Price — DCF Exit Multiple", "$/sh", "=G52/G53", FMT_PX, FONT_FORM_B, FILL_MED_BLUE),
        (55, "Implied Upside / (Downside) vs. Current Price ($40.12)", "%", "=G54/C6-1", FMT_PCT, FONT_FORM_B, FILL_LT_GREY),
    ]
    for rr, lbl, u, form, fmt, fnt, fl in exit_rows:
        bdr = BDR_TOTAL if rr in (47, 54) else (BDR_SUBTOTAL if rr == 52 else BDR_GRID)
        set_cell(ws_dcf, rr, 5, lbl, font=FONT_FORM_B if rr in (47, 52, 54, 55) else FONT_FORM, fill=fl, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, rr, 6, u, font=FONT_NOTE, fill=fl, border=bdr, align=AL_CENTER)
        set_cell(ws_dcf, rr, 7, form, fmt=fmt, font=fnt, fill=fl, border=bdr)

    # Diagnostic Cross-Check (Cols I-K, Rows 44..50)
    diag_rows = [
        (44, "Perpetuity Implied Exit EV / FY36E EBITDA", "x", "=C45/L33", FMT_MULT),
        (45, "Perpetuity Implied Exit EV / FY36E Revenue", "x", "=C45/L25", FMT_MULT),
        (46, "Exit Multiple Implied Perpetuity Growth Rate (g)", "%", "=(G45*C19-L36)/(G45+L36)", FMT_PCT_2),
        (47, "Perpetuity Implied Current EV / FY27E Revenue", "x", "=C47/C25", FMT_MULT),
        (48, "Exit Multiple Implied Current EV / FY27E Revenue", "x", "=G47/C25", FMT_MULT),
        (49, "FY26A–FY36E 10-Year Revenue CAGR", "%", "=(L25/'Income Statement'!E6)^(1/10)-1", FMT_PCT),
        (50, "FY36E Steady-State GAAP EBIT Margin", "%", "=L28", FMT_PCT),
    ]
    for rr, lbl, u, form, fmt in diag_rows:
        set_cell(ws_dcf, rr, 9, lbl, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_dcf, rr, 10, u, font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_dcf, rr, 11, form, fmt=fmt, font=FONT_FORM_B)

    # Section 4: Live-Formula 5x5 Sensitivity Tables (ZERO What-If Data Tables! Pure SUMPRODUCT!)
    # Table A: WACC x Terminal Growth (Rows 58..64, Cols B..G)
    sec_header(ws_dcf, 57, "4. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS (FULL 10-YEAR DCF RECALCULATION VIA SUMPRODUCT — ZERO DATA TABLES)", 12)
    set_cell(ws_dcf, 58, 2, "Perpetuity DCF Implied Share Price ($) — WACC vs. Terminal Growth Rate (g)", font=FONT_COL, fill=FILL_LT_BLUE, align=AL_LEFT)
    ws_dcf.merge_cells("B58:G58")

    # Axis headers: Row 59 cols C..G = g (-1.00%, -0.50%, Base g, +0.50%, +1.00%)
    set_cell(ws_dcf, 59, 2, "WACC \\ Term. g", font=FONT_COL, fill=FILL_LT_BLUE, align=AL_CENTER)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        form = "=$C$20" if gs == 0 else f"=$C$20{gs:+.4f}"
        set_cell(ws_dcf, 59, col, form, fmt=FMT_PCT_2, font=FONT_FORM_B, fill=FILL_MED_BLUE if gs == 0 else FILL_LT_BLUE, align=AL_CENTER)

    for i, ws_step in enumerate(w_steps):
        rr = 60 + i
        w_form = "=$C$19" if ws_step == 0 else f"=$C$19{ws_step:+.4f}"
        set_cell(ws_dcf, rr, 2, w_form, fmt=FMT_PCT_2, font=FONT_FORM_B, fill=FILL_MED_BLUE if ws_step == 0 else FILL_LT_BLUE, align=AL_CENTER)
        for j, gs in enumerate(g_steps):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent SUMPRODUCT over C36:L36 and C38:L38 + EOY TV at L38!
            cell_form = (
                f'=IF($B{rr}<={cl}$59,"NM",'
                f'(SUMPRODUCT($C$36:$L$36,1/((1+$B{rr})^$C$38:$L$38))'
                f'+($L$36*(1+{cl}$59)/($B{rr}-{cl}$59))/((1+$B{rr})^$L$38)'
                f'+$C$49+$C$50+$C$51)/$C$11)'
            )
            set_cell(ws_dcf, rr, col, cell_form, fmt=FMT_PX,
                     font=FONT_FORM_B if is_center else FONT_FORM,
                     fill=FILL_MED_BLUE if is_center else FILL_WHITE,
                     border=BDR_TOTAL if is_center else BDR_GRID, align=AL_RIGHT)

    # Table B: WACC x Exit Multiple (Rows 66..72, Cols B..G)
    set_cell(ws_dcf, 66, 2, "Exit Multiple DCF Implied Share Price ($) — WACC vs. FY36E GAAP EBITDA Exit Multiple", font=FONT_COL, fill=FILL_LT_BLUE, align=AL_LEFT)
    ws_dcf.merge_cells("B66:G66")
    set_cell(ws_dcf, 67, 2, "WACC \\ Exit Mult", font=FONT_COL, fill=FILL_LT_BLUE, align=AL_CENTER)
    m_steps = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        form = "=$C$21" if ms == 0 else f"=$C$21{ms:+.1f}"
        set_cell(ws_dcf, 67, col, form, fmt=FMT_MULT, font=FONT_FORM_B, fill=FILL_MED_BLUE if ms == 0 else FILL_LT_BLUE, align=AL_CENTER)

    for i, ws_step in enumerate(w_steps):
        rr = 68 + i
        w_form = "=$C$19" if ws_step == 0 else f"=$C$19{ws_step:+.4f}"
        set_cell(ws_dcf, rr, 2, w_form, fmt=FMT_PCT_2, font=FONT_FORM_B, fill=FILL_MED_BLUE if ws_step == 0 else FILL_LT_BLUE, align=AL_CENTER)
        for j, ms in enumerate(m_steps):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            cell_form = (
                f'=(SUMPRODUCT($C$36:$L$36,1/((1+$B{rr})^$C$38:$L$38))'
                f'+($L$33*{cl}$67)/((1+$B{rr})^$L$38)'
                f'+$C$49+$C$50+$C$51)/$C$11'
            )
            set_cell(ws_dcf, rr, col, cell_form, fmt=FMT_PX,
                     font=FONT_FORM_B if is_center else FONT_FORM,
                     fill=FILL_MED_BLUE if is_center else FILL_WHITE,
                     border=BDR_TOTAL if is_center else BDR_GRID, align=AL_RIGHT)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Vertical/Industrial & Cloud SaaS Peers)
    # =========================================================================
    banner(ws_comp, "SAMSARA INC. (NYSE: IOT) — COMPARABLE COMPANY ANALYSIS (VERTICAL/INDUSTRIAL & CLOUD SAAS PEERS)", SUBTITLE, 16)
    sec_header(ws_comp, 4, "PUBLIC TRADING COMPARABLES & OPERATING BENCHMARKS (MARKET CLOSE: 2026-11-27)", 16)

    comp_headers = [
        "Company", "Ticker", "Price\n(11/27)", "Market Cap\n($M)", "Total Debt\n($M)", "Cash & Inv\n($M)",
        "Enterprise\nValue ($M)", "LTM Rev\n($M)", "NTM Rev\n($M)", "LTM Rev\nGrowth", "Gross\nMargin",
        "LTM EBITDA\nMargin", "LTM FCF\nMargin", "Rule of 40\n(FCF)", "EV / LTM\nRev", "EV / NTM\nRev"
    ]
    col_headers(ws_comp, 5, comp_headers)
    ws_comp.row_dimensions[5].height = 28

    # Peer rows (Rows 6..15 = 10 peers; Row 17..21 = Stats; Row 23 = IOT Subject Company!)
    PEERS_META = [
        ("Guidewire Software", "GWRE"),
        ("Procore Technologies", "PCOR"),
        ("Bentley Systems", "BSY"),
        ("Trimble Inc.", "TRMB"),
        ("Datadog, Inc.", "DDOG"),
        ("ServiceNow, Inc.", "NOW"),
        ("Salesforce, Inc.", "CRM"),
        ("Cloudflare, Inc.", "NET"),
        ("Tyler Technologies", "TYL"),
        ("Manhattan Associates", "MANH"),
    ]
    for idx, (cname, sym) in enumerate(PEERS_META):
        rr = 6 + idx
        d = mkt[sym]
        px = round(float(cl27[sym]["close"]), 2)
        ratio = px / float(d.get("lastClose") or px)
        mcap_m = round(float(d.get("marketCap") or 0) * ratio / 1e6, 1)
        debt_m = round(float(d.get("totalDebt") or 0) / 1e6, 1)
        cash_m = round(float(d.get("totalCash") or 0) / 1e6, 1)
        ltm_rev = round(float(d.get("totalRevenue") or 0) / 1e6, 1)
        re_avg = d.get("revenue_estimate", {}).get("avg", {})
        ntm_rev = round(float(re_avg.get("+1y") or re_avg.get("0y") or ltm_rev * 1.15) / 1e6, 1)
        rev_gr = round(float(d.get("revenueGrowth") or 0), 4)
        gm = round(float(d.get("grossMargins") or 0), 4)
        ebitda_m = round(float(d.get("ebitdaMargins") or 0), 4)
        fcf_m = round(float(d.get("freeCashflow") or 0) / max(float(d.get("totalRevenue") or 1), 1), 4)
        src_p = f"Yahoo Finance ({sym}) close 2026-11-27 & latest LTM/NTM consensus"

        set_cell(ws_comp, rr, 1, cname, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_comp, rr, 2, sym, font=FONT_FORM_B, align=AL_CENTER)
        set_cell(ws_comp, rr, 3, px, fmt=FMT_PX, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 4, mcap_m, fmt=FMT_NUM_INT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 5, debt_m, fmt=FMT_NUM_INT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 6, cash_m, fmt=FMT_NUM_INT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 7, f"=D{rr}+E{rr}-F{rr}", fmt=FMT_NUM_INT, font=FONT_FORM_B)
        set_cell(ws_comp, rr, 8, ltm_rev, fmt=FMT_NUM_1, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 9, ntm_rev, fmt=FMT_NUM_1, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 10, rev_gr, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 11, gm, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 12, ebitda_m, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 13, fcf_m, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment=src_p)
        set_cell(ws_comp, rr, 14, f"=J{rr}+M{rr}", fmt=FMT_PCT, font=FONT_FORM)
        set_cell(ws_comp, rr, 15, f'=IF(H{rr}<=0,"NM",IFERROR(G{rr}/H{rr},"NM"))', fmt=FMT_MULT, font=FONT_FORM)
        set_cell(ws_comp, rr, 16, f'=IF(I{rr}<=0,"NM",IFERROR(G{rr}/I{rr},"NM"))', fmt=FMT_MULT, font=FONT_FORM_B)

    # Mandatory Statistics Block (Rows 17..21, one blank row 16 above!)
    stat_defs = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum", "MIN"),
    ]
    for rr, slbl, fn in stat_defs:
        fl = FILL_MED_BLUE if fn == "MEDIAN" else FILL_LT_GREY
        fnt = FONT_FORM_B if fn == "MEDIAN" else FONT_FORM
        set_cell(ws_comp, rr, 1, slbl, font=FONT_FORM_B, fill=fl, align=AL_LEFT)
        for col in range(2, 10):
            set_cell(ws_comp, rr, col, "—", font=FONT_NOTE, fill=fl, align=AL_CENTER)
        for col in range(10, 17):
            cl = get_column_letter(col)
            fmt = FMT_MULT if col >= 15 else FMT_PCT
            if fn == "QUARTILE_3":
                form = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "QUARTILE_1":
                form = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                form = f"={fn}({cl}6:{cl}15)"
            set_cell(ws_comp, rr, col, form, fmt=fmt, font=fnt, fill=fl)

    # Subject Company Comparison Row (Row 23) — live links to DCF / IS / CF!
    R_IOT_COMP = 23
    set_cell(ws_comp, R_IOT_COMP, 1, "Samsara Inc. (Subject — Diluted Basis)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_comp, R_IOT_COMP, 2, "IOT", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_comp, R_IOT_COMP, 3, "=DCF!C6", fmt=FMT_PX, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 4, "=DCF!C12", fmt=FMT_NUM_INT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 5, "=DCF!C13", fmt=FMT_NUM_INT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 6, "=DCF!C16+DCF!C17", fmt=FMT_NUM_INT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 7, "=D23+E23-F23", fmt=FMT_NUM_INT, font=FONT_FORM_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 8, "='Income Statement'!F6", fmt=FMT_NUM_1, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    # Calendarized NTM Revenue for IOT (Q3 FY27-Q2 FY28 = 0.5*FY27E + 0.5*FY28E, or FY28E +1y aligned with peer +1y column!)
    # Notice: Peers column I uses yfinance +1y forward consensus (FY+1 / NTM+1); for IOT, 0.25*FY27E + 0.75*FY28E = exact NTM forward 4Q from Nov 30, 2026 (Q4 FY27 + Q1-Q3 FY28 = ~0.25*FY27E + 0.75*FY28E = ~$2,400M!)
    set_cell(ws_comp, R_IOT_COMP, 9, "=0.25*'Income Statement'!G6+0.75*'Income Statement'!H6", fmt=FMT_NUM_1, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 10, "='Income Statement'!F7", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 11, "='Income Statement'!F10", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 12, "='Income Statement'!F24", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 13, "='Cash Flow Statement'!F33", fmt=FMT_PCT, font=FONT_LINK_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 14, "=J23+M23", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 15, "=G23/H23", fmt=FMT_MULT, font=FONT_FORM_B, fill=FILL_MED_BLUE)
    set_cell(ws_comp, R_IOT_COMP, 16, "=G23/I23", fmt=FMT_MULT, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    # Section 2: Trading Comps Implied Valuation for Samsara (Rows 25..33)
    sec_header(ws_comp, 25, "IMPLIED SAMSARA VALUATION FROM PEER EV / NTM REVENUE MULTIPLES", 16)
    col_headers(ws_comp, 26, ["Valuation Benchmark", "Applied EV/NTM Rev", "IOT NTM Rev ($M)", "Implied EV ($M)", "Plus: Net Cash ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Share Price", "vs. Current ($40.12)"])

    # Bear/Low = Peer Median (P19 ~ 6.3x), Base = Applied Growth Premium (8.0x — ~27% premium to median for 27%+ growth, discounted for SBC drag), Bull/High = Peer 75th Percentile (P18 ~ 9.5x)
    comp_val_rows = [
        (27, "Low — Peer Median EV / NTM Revenue", "=P19", FONT_FORM),
        (28, "Base — Applied Growth-Adjusted Multiple (+25% Premium to Median)", 8.0, FONT_INPUT_B),
        (29, "High — Peer 75th Percentile EV / NTM Revenue", "=P18", FONT_FORM),
    ]
    for rr, lbl, mult_v, m_fnt in comp_val_rows:
        fl = FILL_MED_BLUE if rr == 28 else FILL_WHITE
        set_cell(ws_comp, rr, 1, lbl, font=FONT_FORM_B if rr == 28 else FONT_FORM, fill=fl, align=AL_LEFT)
        set_cell(ws_comp, rr, 2, mult_v, fmt=FMT_MULT, font=m_fnt, fill=FILL_LT_GREY if rr == 28 else fl,
                 comment="8.0x EV/NTM Rev: ~27% premium over 6.3x peer median for 27% growth, tempered by 18% SBC drag [ASSUMPTION]" if rr == 28 else None)
        set_cell(ws_comp, rr, 3, "=I23", fmt=FMT_USD_M, font=FONT_FORM, fill=fl)
        set_cell(ws_comp, rr, 4, f"=B{rr}*C{rr}", fmt=FMT_USD_M, font=FONT_FORM, fill=fl)
        set_cell(ws_comp, rr, 5, "=F23-E23", fmt=FMT_USD_M, font=FONT_FORM, fill=fl)
        set_cell(ws_comp, rr, 6, f"=D{rr}+E{rr}", fmt=FMT_USD_M, font=FONT_FORM, fill=fl)
        set_cell(ws_comp, rr, 7, "=DCF!C11", fmt=FMT_SHARES, font=FONT_LINK, fill=fl)
        set_cell(ws_comp, rr, 8, f"=F{rr}/G{rr}", fmt=FMT_PX, font=FONT_FORM_B, fill=fl)
        set_cell(ws_comp, rr, 9, f"=H{rr}/DCF!$C$6-1", fmt=FMT_PCT, font=FONT_FORM_B, fill=fl)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps + Reverse DCF)
    # =========================================================================
    banner(ws_val, "SAMSARA INC. (NYSE: IOT) — VALUATION SUMMARY, PRICE TARGET & RECOMMENDATION", SUBTITLE, 8)
    sec_header(ws_val, 4, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT (AS OF 2026-11-27 CLOSE)", 8)

    # Headline KPI Grid (Rows 5..10) — Schema-locked Defined Names for verify_coverage.py!
    # Left (Cols A-C): Current Price, Unrounded Target, Rounded Target, Implied Return, Rating, As-Of Date
    # Right (Cols E-G): Diluted Shares, Market Cap, Gross Debt, Cash & Marketable Securities, Current EV, Current Multiples
    set_cell(ws_val, 5, 1, "Current Share Price (2026-11-27)", font=FONT_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 5, 2, "$/sh", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 5, 3, "=DCF!C6", fmt=FMT_PX, font=FONT_LINK_B)

    set_cell(ws_val, 6, 1, "12-Month Target Price (Unrounded Blended)", font=FONT_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 6, 2, "$/sh", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 6, 3, "=G20", fmt=FMT_PX, font=FONT_FORM_B)

    set_cell(ws_val, 7, 1, "12-Month Target Price (Rounded)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_val, 7, 2, "$/sh", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_val, 7, 3, "=ROUND(C6,0)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    set_cell(ws_val, 8, 1, "Implied 12-Month Return (%)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_val, 8, 2, "%", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_val, 8, 3, "=C7/C5-1", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE)

    set_cell(ws_val, 9, 1, "Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_LEFT)
    set_cell(ws_val, 9, 2, "Call", font=FONT_NOTE, fill=FILL_MED_BLUE, align=AL_CENTER)
    set_cell(ws_val, 9, 3, '=IF(C8>=0.15,"BUY",IF(C8<=-0.10,"SELL","HOLD"))', font=FONT_FORM_B, fill=FILL_MED_BLUE, align=AL_CENTER)

    set_cell(ws_val, 10, 1, "Valuation As-Of Date", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 10, 2, "Date", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 10, 3, "2026-11-27", font=FONT_INPUT, fill=FILL_LT_GREY, align=AL_CENTER, comment="Market close date (Friday post-Thanksgiving)")

    # Right column snapshot
    set_cell(ws_val, 5, 5, "Fully Diluted Shares (TSM, M)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 5, 6, "M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 5, 7, "=DCF!C11", fmt=FMT_SHARES, font=FONT_LINK_B)

    set_cell(ws_val, 6, 5, "Fully Diluted Market Cap ($M)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 6, 6, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 6, 7, "=DCF!C12", fmt=FMT_USD_M, font=FONT_LINK_B)

    set_cell(ws_val, 7, 5, "Total Gross Financial Debt — Q2 FY27A ($M)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 7, 6, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 7, 7, "=DCF!C13", fmt=FMT_USD_M, font=FONT_LINK)

    set_cell(ws_val, 8, 5, "Cash & Short-Term Investments — Q2 FY27A ($M)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 8, 6, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 8, 7, "=DCF!C16", fmt=FMT_USD_M, font=FONT_LINK)

    set_cell(ws_val, 9, 5, "Long-Term Fixed-Income Investments — Q2 FY27A ($M)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 9, 6, "$M", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 9, 7, "=DCF!C17", fmt=FMT_USD_M, font=FONT_LINK)

    set_cell(ws_val, 10, 5, "Current Enterprise Value ($M)", font=FONT_FORM_B, fill=FILL_LT_BLUE, align=AL_LEFT)
    set_cell(ws_val, 10, 6, "$M", font=FONT_NOTE, fill=FILL_LT_BLUE, align=AL_CENTER)
    set_cell(ws_val, 10, 7, "=DCF!C18", fmt=FMT_USD_M, font=FONT_LINK_B, fill=FILL_LT_BLUE)

    set_cell(ws_val, 11, 1, "52-Week Trading Range (Low / High)", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 11, 2, "$/sh", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 11, 3, round(float(cl27["IOT"]["low_52w"]), 2), fmt=FMT_PX, font=FONT_INPUT, fill=FILL_LT_GREY, comment="52W Low through 2026-11-27 (yfinance)")
    set_cell(ws_val, 11, 4, round(float(cl27["IOT"]["high_52w"]), 2), fmt=FMT_PX, font=FONT_INPUT, fill=FILL_LT_GREY, comment="52W High through 2026-11-27 (yfinance)")
    set_cell(ws_val, 11, 5, "Current EV / FY27E Rev | EV / NTM Rev", font=FONT_FORM, align=AL_LEFT)
    set_cell(ws_val, 11, 6, "x", font=FONT_NOTE, align=AL_CENTER)
    set_cell(ws_val, 11, 7, "=G10/'Income Statement'!G6", fmt=FMT_MULT, font=FONT_FORM_B)
    set_cell(ws_val, 11, 8, "=G10/'Comparable Companies'!I23", fmt=FMT_MULT, font=FONT_FORM_B)

    # Register ALL Schema-Locked Val_* Defined Names
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$5")
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$6")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$7")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$8")
    define_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$10")
    define_name(wb, "Val_DilutedShares", "Valuation Summary", "$G$5")
    define_name(wb, "Val_MarketCap", "Valuation Summary", "$G$6")
    define_name(wb, "Val_GrossDebt", "Valuation Summary", "$G$7")
    define_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$G$8")
    define_name(wb, "Val_CurrentEV", "Valuation Summary", "$G$10")

    # Section 2: Multi-Methodology Valuation Reconciliation (50% DCF Perp / 25% DCF Exit / 25% Comps)
    sec_header(ws_val, 13, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", 8)
    col_headers(ws_val, 14, ["Valuation Methodology", "Units", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Notes"])

    val_methods = [
        # Row 15: DCF Perpetuity Growth (Low = +50bps WACC/-50bps g = DCF!D63, Base = DCF!C54, High = -50bps WACC/+50bps g = DCF!F61)
        (15, "DCF — Perpetuity Growth (10Y EOY, SBC Expensed)", "$/sh", "=DCF!D63", "=DCF!C54", "=DCF!F61", 0.50, "±50 bps WACC & ±50 bps g around 11.07% / 3.25%"),
        # Row 16: DCF Exit Multiple (Low = +50bps WACC/-2x = DCF!D71, Base = DCF!G54, High = -50bps WACC/+2x = DCF!F69)
        (16, "DCF — Exit Multiple (18.0x FY36E GAAP EBITDA)", "$/sh", "=DCF!D71", "=DCF!G54", "=DCF!F69", 0.25, "±50 bps WACC & ±2.0x EBITDA exit multiple"),
        # Row 17: Trading Comps EV/NTM Revenue
        (17, "Trading Comps — EV / NTM Revenue (8.0x Applied)", "$/sh", "='Comparable Companies'!H27", "='Comparable Companies'!H28", "='Comparable Companies'!H29", 0.25, "Peer Median (6.3x) – Applied (8.0x) – 75th Pct (9.5x)"),
        # Row 18: 52-Week Trading Range (Reference Only, 0% Weight)
        (18, "52-Week Trading Range (Market Reference Only)", "$/sh", "=C11", "=C5", "=D11", 0.00, "Historical range (2025-11-28 to 2026-11-27)"),
    ]
    for rr, lbl, u, lo, ba, hi, w, nt in val_methods:
        set_cell(ws_val, rr, 1, lbl, font=FONT_FORM, align=AL_LEFT)
        set_cell(ws_val, rr, 2, u, font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_val, rr, 3, lo, fmt=FMT_PX, font=FONT_LINK)
        set_cell(ws_val, rr, 4, ba, fmt=FMT_PX, font=FONT_LINK_B)
        set_cell(ws_val, rr, 5, hi, fmt=FMT_PX, font=FONT_LINK)
        set_cell(ws_val, rr, 6, w, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Methodology weight [ASSUMPTION]")
        set_cell(ws_val, rr, 7, f"=D{rr}*F{rr}", fmt=FMT_PX, font=FONT_FORM_B)
        set_cell(ws_val, rr, 8, nt, font=FONT_NOTE, align=AL_LEFT)

    # Row 20: Blended 12-Month Fair Value
    set_cell(ws_val, 20, 1, "Blended 12-Month Fair Value (Unrounded)", font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 20, 2, "$/sh", font=FONT_NOTE, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_CENTER)
    set_cell(ws_val, 20, 3, "=SUMPRODUCT(C15:C18,F15:F18)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(D15:D18,F15:F18)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 20, 5, "=SUMPRODUCT(E15:E18,F15:F18)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(F15:F18)", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 20, 7, "=SUM(G15:G18)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 20, 8, "50% DCF Perp / 25% DCF Exit / 25% Comps", font=FONT_NOTE, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_LEFT)

    # Section 3: Bear / Base / Bull Scenario Matrix (populated with exact verified scenario outputs once recalculated; Base row linked live!)
    sec_header(ws_val, 22, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 8)
    col_headers(ws_val, 23, ["Scenario", "Prob.", "FY26–31E Rev CAGR", "FY31E GAAP EBIT %", "DCF Perp ($)", "DCF Exit ($)", "Blended ($)", "Weighted Contrib."])

    # Note: Bear (Case 1) and Bull (Case 3) static audit snapshots will be synced cleanly after LibreOffice multi-case run!
    # For now write placeholder formulas/values that we'll lock identically after verifying Case 1 and Case 3!
    sc_summary = [
        (24, "Bear Case (Case = 1)", 0.25, 0.15046, 0.125, 9.43, 12.91, 15.88),
        (25, "Base Case (Case = 2)", 0.50, "=('Income Statement'!K6/'Income Statement'!E6)^(1/5)-1", "='Income Statement'!K21", "=DCF!C54", "=DCF!G54", "=G20"),
        (26, "Bull Case (Case = 3)", 0.25, 0.23930, 0.245, 27.94, 49.03, 34.98),
    ]
    for rr, lbl, pr, cagr, ebitm, dp, de, bl in sc_summary:
        is_base = (rr == 25)
        fl = FILL_LT_BLUE if is_base else FILL_WHITE
        fnt_v = FONT_LINK_B if is_base else FONT_INPUT
        set_cell(ws_val, rr, 1, lbl, font=FONT_FORM_B if is_base else FONT_FORM, fill=fl, align=AL_LEFT)
        set_cell(ws_val, rr, 2, pr, fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_LT_GREY, comment="Scenario probability weight [ASSUMPTION]")
        set_cell(ws_val, rr, 3, cagr, fmt=FMT_PCT, font=fnt_v, fill=fl)
        set_cell(ws_val, rr, 4, ebitm, fmt=FMT_PCT, font=fnt_v, fill=fl)
        set_cell(ws_val, rr, 5, dp, fmt=FMT_PX, font=fnt_v, fill=fl)
        set_cell(ws_val, rr, 6, de, fmt=FMT_PX, font=fnt_v, fill=fl)
        set_cell(ws_val, rr, 7, bl, fmt=FMT_PX, font=FONT_FORM_B if is_base else FONT_INPUT_B, fill=fl)
        set_cell(ws_val, rr, 8, f"=B{rr}*G{rr}", fmt=FMT_PX, font=FONT_FORM_B, fill=fl)

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 5, "=SUMPRODUCT(B24:B26,E24:E26)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 6, "=SUMPRODUCT(B24:B26,F24:F26)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 7, "=SUM(H24:H26)", fmt=FMT_PX, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)
    set_cell(ws_val, 27, 8, "=G27/C5-1", fmt=FMT_PCT, font=FONT_FORM_B, fill=FILL_MED_BLUE, border=BDR_TOTAL)

    # Section 4: Reverse DCF Diagnostic — What is the Market Pricing In at $40.12?
    sec_header(ws_val, 29, "4. REVERSE DCF DIAGNOSTIC — MARKET-IMPLIED EXPECTATIONS AT $40.12/SHARE ($23.20B EV)", 8)
    rev_dcf_rows = [
        (30, "Current Enterprise Value ($M)", "$M", "=G10", FMT_USD_M, "Less: Base PV of Explicit 10Y UFCF ($M)", "$M", "=DCF!C44", FMT_USD_M),
        (31, "Implied PV of Terminal Value Required ($M)", "$M", "=C30-G30", FMT_USD_M, "Implied Undiscounted FY36E TV Needed ($M)", "$M", "=C31*((1+DCF!C19)^DCF!L38)", FMT_USD_M),
        (32, "Implied FY36E UFCF Needed (at 3.25% g, 11.07% WACC)", "$M", "=G31*(DCF!C19-DCF!C20)/(1+DCF!C20)", FMT_USD_M, "Multiple of Base FY36E UFCF ($M)", "x", "=C32/DCF!L36", FMT_MULT),
        (33, "Implied FY36E GAAP EBITDA Needed (at 18.0x Exit)", "$M", "=G31/DCF!C21", FMT_USD_M, "Implied FY36E Revenue (at 30% GAAP EBIT / 23% UFCF)", "$M", "=C32/0.23", FMT_USD_M),
        (34, "Implied 10-Year Revenue CAGR Required (FY26A–FY36E)", "%", "=(G33/'Income Statement'!E6)^(1/10)-1", FMT_PCT, "vs. Base Case 10-Year Revenue CAGR", "%", "=DCF!K49", FMT_PCT),
    ]
    for rr, l1, u1, f1, fmt1, l2, u2, f2, fmt2 in rev_dcf_rows:
        set_cell(ws_val, rr, 1, l1, font=FONT_FORM_B if rr == 34 else FONT_FORM, align=AL_LEFT)
        set_cell(ws_val, rr, 2, u1, font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_val, rr, 3, f1, fmt=fmt1, font=FONT_FORM_B)
        set_cell(ws_val, rr, 5, l2, font=FONT_FORM_B if rr == 34 else FONT_FORM, align=AL_LEFT)
        set_cell(ws_val, rr, 6, u2, font=FONT_NOTE, align=AL_CENTER)
        set_cell(ws_val, rr, 7, f2, fmt=fmt2, font=FONT_FORM_B)

    # Also add Active Scenario Outputs Summary on Scenarios Tab (Rows 99..109)
    sec_header(ws_sc, 99, "ACTIVE SCENARIO MODEL OUTPUTS SUMMARY (LIVE LINKS)", 7)
    col_headers(ws_sc, 100, ["Key Model Output", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    sc_out_rows = [
        (101, "Total Revenue", "$M", FMT_USD_M, "'Income Statement'", R_IS_REV),
        (102, "YoY Revenue Growth (%)", "%", FMT_PCT, "'Income Statement'", R_IS_REV_GR),
        (103, "GAAP Gross Margin (%)", "%", FMT_PCT, "'Income Statement'", R_IS_GM),
        (104, "GAAP Operating Income (EBIT)", "$M", FMT_USD_M, "'Income Statement'", R_IS_EBIT),
        (105, "GAAP Operating Margin (%)", "%", FMT_PCT, "'Income Statement'", R_IS_EBIT_M),
        (106, "Non-GAAP Operating Margin (%)", "%", FMT_PCT, "'Income Statement'", R_NG_EBIT_M),
        (107, "GAAP Diluted EPS", "$/sh", FMT_EPS, "'Income Statement'", R_IS_EPS_DIL),
        (108, "GAAP Levered Free Cash Flow", "$M", FMT_USD_M, "'Cash Flow Statement'", R_CF_FCF),
        (109, "Economic FCF ex-SBC (GAAP FCF - SBC)", "$M", FMT_USD_M, "'Cash Flow Statement'", 34),
        (110, "Balance Sheet Check (Must = $0.0)", "$M", FMT_USD_M, "'Balance Sheet'", R_BS_CHK),
    ]
    for rr, lbl, u, fmt, sh, src_r in sc_out_rows:
        set_cell(ws_sc, rr, 1, lbl, font=FONT_FORM_B if rr in (101, 104, 108, 109, 110) else FONT_FORM, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, u, font=FONT_NOTE, align=AL_CENTER)
        for idx in range(5):
            st_cl = get_column_letter(7 + idx)
            set_cell(ws_sc, rr, 3 + idx, f"={sh}!{st_cl}{src_r}", fmt=fmt, font=FONT_LINK)

    # Set crisp column widths across all 9 sheets (zero ### truncation!)
    stmt_widths = {1: 48, 2: 9, 3: 13, 4: 13, 5: 13, 6: 15, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}
    for ws in (ws_rev, ws_is, ws_cf, ws_bs):
        set_widths(ws, stmt_widths)
        ws.freeze_panes = "C5"

    set_widths(ws_sc, {1: 48, 2: 10, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14})
    ws_sc.freeze_panes = "C6"

    set_widths(ws_wacc, {1: 46, 2: 9, 3: 15, 4: 48, 5: 28})
    ws_wacc.freeze_panes = "C6"

    set_widths(ws_dcf, {1: 48, 2: 9, 3: 13, 4: 13, 5: 44, 6: 13, 7: 13, 8: 13, 9: 38, 10: 12, 11: 13, 12: 13})
    ws_dcf.freeze_panes = "C6"

    set_widths(ws_comp, {1: 30, 2: 9, 3: 11, 4: 13, 5: 12, 6: 12, 7: 14, 8: 12, 9: 12, 10: 11, 11: 11, 12: 12, 13: 11, 14: 12, 15: 11, 16: 11})
    ws_comp.freeze_panes = "C6"

    set_widths(ws_val, {1: 46, 2: 9, 3: 14, 4: 14, 5: 44, 6: 11, 7: 15, 8: 44})
    ws_val.freeze_panes = "C5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

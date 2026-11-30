#!/usr/bin/env python3
"""
Institutional 9-Tab Financial & Valuation Model Generator for Safran SA (SAF.PA)
As of: 2026-11-28 | Reporting Currency: EUR Millions (except per-share data in EUR)
Basis: Adjusted Operating Data (primary management/analyst basis) with explicit IFRS Consolidated Reconciliation.

Canonical Tabs:
  Task 2: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios
  Task 3: WACC, DCF (inline 5x5 live SUMPRODUCT sensitivity tables), Comparable Companies, Valuation Summary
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

# Institutional Color Palette (.agents/rules/financial-modeling.md)
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"
COLOR_ALT_ROW = "F9FAFC"

FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_WHITE)
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=COLOR_WHITE)
FONT_COL_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=COLOR_SUBHEADER, end_color=COLOR_SUBHEADER, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT_BG, end_color=COLOR_INPUT_BG, fill_type="solid")
FILL_HIGHLIGHT = PatternFill(start_color=COLOR_HIGHLIGHT, end_color=COLOR_HIGHLIGHT, fill_type="solid")

THIN_SIDE = Side(style="thin", color=COLOR_BORDER)
TOP_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)

FMT_EUR_M = "€#,##0.0;(€#,##0.0);\"-\""
FMT_EUR_INT = "€#,##0;(€#,##0);\"-\""
FMT_PRICE = "€#,##0.00;(€#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_DEC_1 = "#,##0.0"
FMT_DEC_2 = "#,##0.00"
FMT_DEC_4 = "0.0000"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


def cmt(text: str) -> Comment:
    return Comment(text, "Equity Research Harness")


def style_banner(ws, row: int, max_col: int, title: str, font: Font = FONT_SECTION) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = font
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for c in range(1, max_col + 1):
        ws.cell(row=row, column=c).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def style_headers(ws, row: int, headers: list[str]) -> None:
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.font = FONT_COL_HEADER
        cell.fill = FILL_SUBHEADER
        cell.border = BORDER_CELL
        cell.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center")
    ws.row_dimensions[row].height = 19


def w_input(ws, r: int, c: int, val, fmt: str, note: str = "", bold: bool = False, highlight: bool = False):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.fill = FILL_HIGHLIGHT if highlight else FILL_INPUT
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if note:
        cell.comment = cmt(note)
    return cell


def w_formula(ws, r: int, c: int, formula: str, fmt: str, *, bold: bool = False, link: bool = False,
              highlight: bool = False, border: Border | None = None):
    cell = ws.cell(row=r, column=c, value=formula)
    if link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if highlight:
        cell.fill = FILL_HIGHLIGHT
    if border is not None:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    return cell


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# =============================================================================
# SHARED ROW CONSTANTS ACROSS WORKSHEETS (Locked before writing formulas)
# =============================================================================
# Columns on 3-Statement tabs:
# Col A (1): Line Item | Col B (2): Units | Col C (3): FY2022A | Col D (4): FY2023A | Col E (5): FY2024A |
# Col F (6): FY2025A | Col G (7): FY2026E | Col H (8): FY2027E | Col I (9): FY2028E | Col J (10): FY2029E | Col K (11): FY2030E | Col L (12): Notes
PROJ_COLS = [7, 8, 9, 10, 11]  # G..K
ALL_COLS = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # C..K
HIST_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A"]
PROJ_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

# Scenarios tab row map (Col C..G = FY2026E..FY2030E, except Case selector at C4)
SCEN_CASE_ROW = 4
SCEN_STRIDE = 14
SCEN_BEAR_HDR = 7    # Data rows 9..20 (12 rows)
SCEN_BASE_HDR = 21   # Data rows 23..34
SCEN_BULL_HDR = 35   # Data rows 37..48
SCEN_ACT_HDR = 49    # Active Case rows 51..62
# Offsets 0..11 inside each scenario block:
# 0: Propulsion Rev Growth
# 1: Equipment & Defense Rev Growth
# 2: Aircraft Interiors Rev Growth
# 3: Recurring Operating Margin (EBIT %)
# 4: D&A % of Revenue (excl. one-off impairments)
# 5: Effective Tax Rate (%)
# 6: CapEx (Tangible+Intangible+Cap R&D) % of Revenue
# 7: NWC Change (Cash Inflow + / Outflow -) % of Revenue (via Contract Liabilities & WC efficiency)
# 8: Share Buybacks (€M)
# 9: M&A / Bolt-on Acquisitions (€M)
# 10: Terminal Growth Rate (g) [scalar in col C]
# 11: Exit EV/EBITDA Multiple [scalar in col C]
SCEN_ACT_PROP_G = 51
SCEN_ACT_ED_G = 52
SCEN_ACT_INT_G = 53
SCEN_ACT_EBIT_M = 54
SCEN_ACT_DA_PCT = 55
SCEN_ACT_TAX_R = 56
SCEN_ACT_CAPEX_PCT = 57
SCEN_ACT_WC_PCT = 58
SCEN_ACT_BUYBACK = 59
SCEN_ACT_MA = 60
SCEN_ACT_TG = 61
SCEN_ACT_EXIT_M = 62

# Revenue Model row map
REV_PROP = 7
REV_ED = 8
REV_INT = 9
REV_HOLD = 10
REV_TOTAL = 11
REV_YOY = 12
REV_GEO_START = 26  # Americas, Europe ex-FR, France, Asia & Oceania, Africa & ME
REV_GEO_TOTAL = 31
REV_GEO_CHECK = 32

# Income Statement row map
IS_REV = 7
IS_YOY = 8
IS_OPEX_EX_DA = 9
IS_EBITDA = 10
IS_EBITDA_M = 11
IS_DA = 12
IS_JV = 13
IS_EBIT = 14
IS_EBIT_M = 15
IS_ONEOFF = 16
IS_PFO = 17
IS_FIN = 18
IS_EBT = 19
IS_TAX = 20
IS_TAX_R = 21
IS_PAT = 22
IS_NCI = 23
IS_NI = 24
IS_NI_M = 25
IS_SHARES = 26
IS_EPS = 27
IS_DPS = 28

# Balance Sheet row map
BS_GOODWILL = 7
BS_TANG_INTANG = 8
BS_JV_INV = 9
BS_ROU = 10
BS_OTHER_NCA = 11
BS_DERIV_A = 12
BS_NONCURR_A = 13
BS_INV = 15
BS_CONT_COST = 16
BS_AR = 17
BS_CONT_A = 18
BS_CASH = 19
BS_OTHER_CA = 20
BS_CURR_A = 21
BS_TOT_ASSETS = 22
BS_EQUITY = 25
BS_PROVISIONS = 27
BS_BORR_SP = 28
BS_DEBT = 29
BS_DERIV_L = 30
BS_OTHER_NCL = 31
BS_NONCURR_L = 32
BS_AP = 34
BS_CONT_L = 35
BS_OTHER_CL = 36
BS_CURR_L = 37
BS_TOT_LIAB = 38
BS_TOT_LE = 39
BS_CHECK = 40
BS_NET_CASH = 41

# Cash Flow Statement row map
CF_PAT = 7
CF_DA = 8
CF_NONCASH_OTHER = 9
CF_WC_AR = 10
CF_WC_INV = 11
CF_WC_AP = 12
CF_WC_CONTL = 13
CF_WC_TOT = 14
CF_CFO = 15
CF_CAPEX_TANG = 17
CF_CAPEX_INTANG = 18
CF_CAPEX_RD = 19
CF_CAPEX_TOT = 20
CF_FCF = 21
CF_FCF_M = 22
CF_FCF_CONV = 23
CF_MA = 24
CF_CFI = 25
CF_DIV = 27
CF_BUYBACK = 28
CF_DEBT_CHG = 29
CF_OTHER_FIN = 30
CF_CFF = 31
CF_NET_CHG = 33
CF_BEG_CASH = 34
CF_END_CASH = 35

# WACC row map
WACC_RF_ROW = 6
WACC_BETA_ROW = 7
WACC_ERP_ROW = 8
WACC_KE_ROW = 9
WACC_KD_ROW = 13
WACC_TAX_ROW = 14
WACC_AT_KD_ROW = 15
WACC_KP_ROW = 16
WACC_E_ROW = 20
WACC_D_ROW = 21
WACC_P_ROW = 22
WACC_TOT_CAP_ROW = 23
WACC_WE_ROW = 24
WACC_WD_ROW = 25
WACC_WP_ROW = 26
WACC_WSUM_ROW = 27
WACC_OUT_ROW = 30

# DCF row map
DCF_CASE_ROW = 4
DCF_PRICE_ROW = 8
DCF_BASIC_SH = 9
DCF_RSUS = 10
DCF_OPTS = 11
DCF_STRIKE = 12
DCF_DILUTED_SH = 13
DCF_MKTCAP = 14
DCF_DEBT = 15
DCF_PREF = 16
DCF_NCI = 17
DCF_CASH = 18
DCF_EQ_INV = 19
DCF_EV_CURR = 20
DCF_WACC_ROW = 21
DCF_TAX_ROW = 22
DCF_TG_BEAR_ROW = 26
DCF_TG_BASE_ROW = 27
DCF_TG_BULL_ROW = 28
DCF_TG_ACT_ROW = 29
DCF_EXIT_ACT_ROW = 30
# Explicit UFCF rows 34..47
DCF_REV_ROW = 35
DCF_EBIT_ROW = 36
DCF_TAX_EXP_ROW = 37
DCF_NOPAT_ROW = 38
DCF_DA_ROW = 39
DCF_EBITDA_ROW = 40
DCF_CAPEX_ROW = 41
DCF_DNWC_ROW = 42
DCF_UFCF_ROW = 43
DCF_PERIOD_ROW = 44
DCF_DF_ROW = 45
DCF_PV_UFCF_ROW = 46
# Perpetuity TV & Bridge rows 50..66
DCF_TERM_UFCF = 51
DCF_TERM_G = 52
DCF_UNDISC_TV = 53
DCF_TERM_DF = 54
DCF_PV_TV = 55
DCF_SUM_PV_UFCF = 56
DCF_IMP_EV = 57
DCF_TV_PCT = 58
DCF_BR_DEBT = 59
DCF_BR_PREF = 60
DCF_BR_NCI = 61
DCF_BR_CASH = 62
DCF_BR_EQINV = 63
DCF_IMP_EQ = 64
DCF_IMP_PRICE = 65
DCF_UPSIDE = 66
# Exit Multiple TV Cross-Check rows 69..79
DCF_EM_EBITDA = 70
DCF_EM_MULT = 71
DCF_EM_UNDISC_TV = 72
DCF_EM_DF = 73
DCF_EM_PV_TV = 74
DCF_EM_EV = 75
DCF_EM_EQ = 76
DCF_EM_PRICE = 77
DCF_EM_UPSIDE = 78
DCF_BLENDED_PRICE = 79


def build_scenarios_sheet(ws, wb: openpyxl.Workbook, default_case: int = 2) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 8, "SAFRAN SA (SAF.PA) — SCENARIO ASSUMPTIONS & WORKBOOK CONTROL", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All figures in € millions | Single workbook-wide Case selector").font = FONT_NOTE

    ws.cell(row=SCEN_CASE_ROW, column=1, value="Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = FONT_FORMULA_BOLD
    ws.cell(row=SCEN_CASE_ROW, column=2, value="Case #").font = FONT_NOTE
    w_input(ws, SCEN_CASE_ROW, 3, default_case, FMT_INT,
            "Single workbook-wide named cell `Case`: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True, highlight=True)
    wb.defined_names["Case"] = DefinedName("Case", attr_text=f"Scenarios!$C${SCEN_CASE_ROW}")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Case must be 1, 2, or 3."
    ws.add_data_validation(dv)
    dv.add(f"C{SCEN_CASE_ROW}")

    lbl = ws.cell(row=SCEN_CASE_ROW, column=4, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    lbl.font = FONT_FORMULA_BOLD
    lbl.fill = FILL_HIGHLIGHT
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    lbl.border = BORDER_CELL
    ws.cell(row=SCEN_CASE_ROW, column=5, value="Drives Revenue Model, IS, CF, BS & DCF live").font = FONT_NOTE

    metric_specs = [
        ("Propulsion Revenue Growth", "%", FMT_PCT, True),
        ("Equipment & Defense Revenue Growth", "%", FMT_PCT, True),
        ("Aircraft Interiors Revenue Growth", "%", FMT_PCT, True),
        ("Adjusted Recurring Operating Margin (EBIT %)", "%", FMT_PCT, True),
        ("D&A & Operating Provisions % of Revenue", "%", FMT_PCT, True),
        ("Adjusted Effective Tax Rate", "%", FMT_PCT, True),
        ("Total CapEx (Tang + Intang + Cap R&D) % of Rev", "%", FMT_PCT, True),
        ("Net Working Capital Cash Inflow/(Outflow) % of Rev", "%", FMT_PCT, True),
        ("Annual Share Buybacks (for Cancellation)", "€M", FMT_EUR_INT, True),
        ("Bolt-On M&A / Acquisitions", "€M", FMT_EUR_INT, True),
        ("Terminal Growth Rate (g)", "%", FMT_PCT_2, False),
        ("Exit EV/EBITDA Multiple (FY2030E)", "x", FMT_MULT, False),
    ]

    # Scenario values grounded in FY2026 raised guidance (mid-teens rev, €6.4-6.5B EBIT, €4.7-4.9B FCF, €500M surtax)
    # and raised 2028 ambitions (~10% 24-28E CAGR, €7.0-7.5B+ EBIT, ~€21B 24-28E cum FCF)
    blocks = [
        (SCEN_BEAR_HDR, "1. BEAR CASE ASSUMPTIONS (Case = 1) — Traffic Slowdown, Extended French Surtax & Slower LEAP Ramp", {
            "Propulsion Revenue Growth": [0.150, 0.060, 0.050, 0.045, 0.040],
            "Equipment & Defense Revenue Growth": [0.160, 0.060, 0.050, 0.045, 0.040],
            "Aircraft Interiors Revenue Growth": [-0.110, 0.040, 0.040, 0.035, 0.030],
            "Adjusted Recurring Operating Margin (EBIT %)": [0.172, 0.173, 0.175, 0.177, 0.178],
            "D&A & Operating Provisions % of Revenue": [0.047, 0.046, 0.046, 0.045, 0.045],
            "Adjusted Effective Tax Rate": [0.320, 0.285, 0.285, 0.265, 0.260],
            "Total CapEx (Tang + Intang + Cap R&D) % of Rev": [0.060, 0.058, 0.056, 0.054, 0.052],
            "Net Working Capital Cash Inflow/(Outflow) % of Rev": [0.014, 0.004, 0.002, 0.000, -0.002],
            "Annual Share Buybacks (for Cancellation)": [1250.0, 900.0, 900.0, 1000.0, 1000.0],
            "Bolt-On M&A / Acquisitions": [400.0, 400.0, 400.0, 400.0, 400.0],
            "Terminal Growth Rate (g)": [0.0250],
            "Exit EV/EBITDA Multiple (FY2030E)": [14.5],
        }),
        (SCEN_BASE_HDR, "2. BASE CASE ASSUMPTIONS (Case = 2) — Raised FY26 Guidance, LEAP Aftermarket Inflection & Defense Backlog", {
            "Propulsion Revenue Growth": [0.182, 0.110, 0.095, 0.085, 0.075],
            "Equipment & Defense Revenue Growth": [0.193, 0.095, 0.085, 0.075, 0.065],
            "Aircraft Interiors Revenue Growth": [-0.092, 0.075, 0.070, 0.060, 0.055],
            "Adjusted Recurring Operating Margin (EBIT %)": [0.179, 0.186, 0.192, 0.197, 0.201],
            "D&A & Operating Provisions % of Revenue": [0.046, 0.045, 0.044, 0.043, 0.042],
            "Adjusted Effective Tax Rate": [0.315, 0.258, 0.258, 0.258, 0.258],
            "Total CapEx (Tang + Intang + Cap R&D) % of Rev": [0.058, 0.055, 0.053, 0.050, 0.048],
            "Net Working Capital Cash Inflow/(Outflow) % of Rev": [0.026, 0.012, 0.008, 0.005, 0.003],
            "Annual Share Buybacks (for Cancellation)": [1500.0, 1300.0, 1300.0, 1500.0, 1500.0],
            "Bolt-On M&A / Acquisitions": [450.0, 500.0, 500.0, 500.0, 500.0],
            "Terminal Growth Rate (g)": [0.0300],
            "Exit EV/EBITDA Multiple (FY2030E)": [16.5],
        }),
        (SCEN_BULL_HDR, "3. BULL CASE ASSUMPTIONS (Case = 3) — Extended CFM56 Plateau, Faster LEAP RPFH Margin & India 114 Rafale", {
            "Propulsion Revenue Growth": [0.195, 0.135, 0.115, 0.100, 0.090],
            "Equipment & Defense Revenue Growth": [0.205, 0.120, 0.105, 0.090, 0.080],
            "Aircraft Interiors Revenue Growth": [-0.075, 0.100, 0.090, 0.080, 0.070],
            "Adjusted Recurring Operating Margin (EBIT %)": [0.182, 0.194, 0.203, 0.210, 0.215],
            "D&A & Operating Provisions % of Revenue": [0.045, 0.044, 0.043, 0.042, 0.041],
            "Adjusted Effective Tax Rate": [0.310, 0.255, 0.255, 0.255, 0.255],
            "Total CapEx (Tang + Intang + Cap R&D) % of Rev": [0.056, 0.053, 0.050, 0.048, 0.046],
            "Net Working Capital Cash Inflow/(Outflow) % of Rev": [0.030, 0.016, 0.012, 0.008, 0.005],
            "Annual Share Buybacks (for Cancellation)": [1600.0, 1600.0, 1600.0, 1800.0, 1800.0],
            "Bolt-On M&A / Acquisitions": [500.0, 500.0, 500.0, 500.0, 500.0],
            "Terminal Growth Rate (g)": [0.0325],
            "Exit EV/EBITDA Multiple (FY2030E)": [18.5],
        }),
    ]

    for start_row, title, val_map in blocks:
        style_banner(ws, start_row, 8, title)
        style_headers(ws, start_row + 1, ["Driver", "Units", *PROJ_YEARS, "Rationale / Source"])
        for offset, (label, unit, fmt, is_annual) in enumerate(metric_specs):
            r = start_row + 2 + offset
            ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
            ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
            vals = val_map[label]
            if is_annual:
                for i, v in enumerate(vals):
                    w_input(ws, r, 3 + i, v, fmt, f"{title[:15]}: {label} ({PROJ_YEARS[i]}) [ASSUMPTION]")
            else:
                w_input(ws, r, 3, vals[0], fmt, f"{title[:15]}: {label} [ASSUMPTION]", bold=True)
                ws.cell(row=r, column=8, value="Scalar terminal valuation assumption").font = FONT_NOTE

    # Section 4: Active Case Consolidation Block (Rows 49..62)
    style_banner(ws, SCEN_ACT_HDR, 8, "4. ACTIVE CASE DRIVERS (DYNAMIC INDEX OVER BEAR / BASE / BULL)")
    style_headers(ws, SCEN_ACT_HDR + 1, ["Active Driver", "Units", *PROJ_YEARS, "Formula Link"])
    first_metric_row = SCEN_BEAR_HDR + 2  # 9
    last_metric_row = SCEN_BULL_HDR + 2 + len(metric_specs) - 1  # 48
    for offset, (label, unit, fmt, is_annual) in enumerate(metric_specs):
        r = SCEN_ACT_HDR + 2 + offset
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if not is_annual else FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        if is_annual:
            for i in range(5):
                col = 3 + i
                cl = get_column_letter(col)
                w_formula(ws, r, col,
                          f"=INDEX({cl}${first_metric_row}:{cl}${last_metric_row},(INT(Case)-1)*{SCEN_STRIDE}+{offset+1})",
                          fmt)
            ws.cell(row=r, column=8, value="Linked to 3-Statement tabs").font = FONT_NOTE
        else:
            w_formula(ws, r, 3,
                      f"=INDEX(C${first_metric_row}:C${last_metric_row},(INT(Case)-1)*{SCEN_STRIDE}+{offset+1})",
                      fmt, bold=True)
            ws.cell(row=r, column=8, value="Linked to DCF tab").font = FONT_NOTE

    # Section 5: Active Case Financial Output Summary (Rows 64..73)
    style_banner(ws, 64, 8, "5. ACTIVE CASE KEY FINANCIAL OUTPUTS (€M, EXCEPT PER-SHARE)")
    style_headers(ws, 65, ["Metric", "Units", *PROJ_YEARS, "5Y CAGR / Notes"])
    out_rows = [
        ("Adjusted Revenue", "€M", FMT_EUR_INT, "'Income Statement'", IS_REV, "='Income Statement'!K7/'Income Statement'!F7"),
        ("Adjusted Recurring EBIT", "€M", FMT_EUR_INT, "'Income Statement'", IS_EBIT, ""),
        ("Recurring EBIT Margin", "%", FMT_PCT, "'Income Statement'", IS_EBIT_M, ""),
        ("Adjusted EBITDA (Operating)", "€M", FMT_EUR_INT, "'Income Statement'", IS_EBITDA, ""),
        ("Adjusted Net Income (Group Share)", "€M", FMT_EUR_INT, "'Income Statement'", IS_NI, ""),
        ("Adjusted Diluted EPS", "€", FMT_PRICE, "'Income Statement'", IS_EPS, ""),
        ("Free Cash Flow (Levered)", "€M", FMT_EUR_INT, "'Cash Flow Statement'", CF_FCF, ""),
        ("Ending Net Cash / (Net Debt)", "€M", FMT_EUR_INT, "'Balance Sheet'", BS_NET_CASH, ""),
    ]
    for idx, (label, unit, fmt, sht, src_r, _) in enumerate(out_rows):
        r = 66 + idx
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if idx in (0, 1, 5, 6) else FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i, src_col in enumerate(PROJ_COLS):
            sc = get_column_letter(src_col)
            w_formula(ws, r, 3 + i, f"={sht}!{sc}{src_r}", fmt, bold=(idx in (0, 1, 5, 6)), link=True)
        if idx in (0, 1, 4, 5, 6):
            w_formula(ws, r, 8, f"=({sht}!K{src_r}/{sht}!F{src_r})^(1/5)-1", FMT_PCT, link=True)
        elif idx == 2:
            ws.cell(row=r, column=8, value="FY25A: 16.6% -> FY30E").font = FONT_NOTE
        elif idx == 7:
            w_formula(ws, r, 8, f"=SUM('Cash Flow Statement'!G{CF_FCF}:K{CF_FCF})", FMT_EUR_INT, link=True)

    set_widths(ws, {1: 48, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 36})


def build_revenue_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 12, "SAFRAN SA (SAF.PA) — ADJUSTED REVENUE MODEL BY DIVISION & GEOGRAPHY (€M)", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Source: Safran FY2022–FY2025 Full-Year Results PRs, Q3 2026 PR (9M26A: €26,574M), Euronext/URD Geo Split; FY2026E–FY2030E [ASSUMPTION]").font = FONT_NOTE

    # Section A: Revenue by Operating Segment
    style_banner(ws, 4, 12, "A. ADJUSTED REVENUE BY OPERATING SEGMENT (€M)")
    style_headers(ws, 5, ["Division / Line Item", "Units", *HIST_YEARS, *PROJ_YEARS, "Notes / Source"])

    # Historicals verified verbatim from FY22, FY23, FY24, FY25 PRs
    seg_hist = {
        REV_PROP: ("Aerospace Propulsion", [9506.0, 11876.0, 13652.0, 15668.0], SCEN_ACT_PROP_G, "CFM56/LEAP, M88, Helicopter turbines"),
        REV_ED: ("Equipment & Defense", [7535.0, 8835.0, 10618.0, 12302.0], SCEN_ACT_ED_G, "Landing/brakes, Nacelles, Collins Actuation (Jul'25), Defense"),
        REV_INT: ("Aircraft Interiors", [1978.0, 2477.0, 3037.0, 3349.0], SCEN_ACT_INT_G, "Seats & Cabin (FY26E reflects SPI divestment & Vent. transfer)"),
        REV_HOLD: ("Holding Company & Others", [16.0, 11.0, 10.0, 10.0], None, "Corporate holding & eliminations"),
    }
    for r, (name, vals, scen_row, note) in seg_hist.items():
        ws.cell(row=r, column=1, value=name).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Results Press Release")
        for i, c in enumerate(PROJ_COLS):
            prev_c = get_column_letter(c - 1)
            if scen_row is not None:
                sc_col = get_column_letter(3 + i)
                w_formula(ws, r, c, f"={prev_c}{r}*(1+Scenarios!{sc_col}{scen_row})", FMT_EUR_INT, link=True)
            else:
                w_input(ws, r, c, 10.0, FMT_EUR_INT, "Holding constant [ASSUMPTION]")
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=REV_TOTAL, column=1, value="Total Adjusted Revenue").font = FONT_FORMULA_BOLD
    ws.cell(row=REV_TOTAL, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, REV_TOTAL, c, f"=SUM({cl}{REV_PROP}:{cl}{REV_HOLD})", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=REV_TOTAL, column=12, value="FY26E guidance: mid-teens (~€36.0–36.4B); 9M26A €26,574M (+17.5%)").font = FONT_NOTE

    ws.cell(row=REV_YOY, column=1, value="YoY Revenue Growth (%)").font = FONT_FORMULA_BOLD
    ws.cell(row=REV_YOY, column=2, value="%").font = FONT_NOTE
    w_input(ws, REV_YOY, 3, 0.248, FMT_PCT, "Source: FY2022 PR (+24.8% vs FY21 €15,257M)")
    for c in ALL_COLS[1:]:
        cl = get_column_letter(c)
        prev = get_column_letter(c - 1)
        w_formula(ws, REV_YOY, c, f"={cl}{REV_TOTAL}/{prev}{REV_TOTAL}-1", FMT_PCT, bold=True)

    # Division % Mix & YoY Growth Rows (Rows 14..21)
    ws.cell(row=14, column=1, value="Division Mix (% of Total Revenue)").font = FONT_COL_HEADER
    for idx, (r_src, label) in enumerate([(REV_PROP, "Propulsion % of Total"), (REV_ED, "Equipment & Defense % of Total"), (REV_INT, "Aircraft Interiors % of Total")]):
        r = 15 + idx
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="%").font = FONT_NOTE
        for c in ALL_COLS:
            cl = get_column_letter(c)
            w_formula(ws, r, c, f"={cl}{r_src}/{cl}{REV_TOTAL}", FMT_PCT)

    ws.cell(row=19, column=1, value="Division YoY Growth (%)").font = FONT_COL_HEADER
    for idx, (r_src, label, fy22_g) in enumerate([
        (REV_PROP, "Propulsion YoY Growth", 0.278),
        (REV_ED, "Equipment & Defense YoY Growth", 0.191),
        (REV_INT, "Aircraft Interiors YoY Growth", 0.341),
    ]):
        r = 20 + idx
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="%").font = FONT_NOTE
        w_input(ws, r, 3, fy22_g, FMT_PCT, "Source: FY2022 PR vs FY2021")
        for c in ALL_COLS[1:]:
            cl = get_column_letter(c)
            prev = get_column_letter(c - 1)
            w_formula(ws, r, c, f"={cl}{r_src}/{prev}{r_src}-1", FMT_PCT)

    # Section B: Revenue by Geography (Rows 24..33)
    style_banner(ws, 24, 12, "B. ADJUSTED REVENUE BY GEOGRAPHY (€M) — EURONEXT / URD REGIONAL MIX")
    style_headers(ws, 25, ["Geographic Region", "Mix %", *HIST_YEARS, *PROJ_YEARS, "Notes / Source"])
    # Regional mix per Euronext Markets FR0000073272-XPAR & Safran URD: Americas 29%, Europe ex-FR 23%, France 19%, Asia & Oceania 19%, Africa & ME 10%
    # Subtle shift in projections toward Asia/Middle East (IndiGo/Air India/Rafale exports) while reconciling 100.0% to Total Revenue
    geo_specs = [
        ("Americas", [0.29, 0.29, 0.29, 0.29, 0.290, 0.288, 0.286, 0.284, 0.282], "Boeing, US airlines, GE/CFM US, Collins Actuation"),
        ("Europe (excl. France)", [0.23, 0.23, 0.23, 0.23, 0.230, 0.230, 0.230, 0.230, 0.230], "Airbus EU, UK/Germany/Belgium, NATO defense"),
        ("France", [0.19, 0.19, 0.19, 0.19, 0.188, 0.186, 0.184, 0.182, 0.180], "Airbus Toulouse, Dassault, French DGA"),
        ("Asia & Oceania", [0.19, 0.19, 0.19, 0.19, 0.192, 0.196, 0.200, 0.204, 0.208], "India/China narrowbody growth, COMAC C919, India Rafale"),
        ("Africa & Middle East", [0.10, 0.10, 0.10, 0.10, 0.100, 0.100, 0.100, 0.100, 0.100], "Gulf carriers, UAE/Egypt Rafale, Morocco MRO"),
    ]
    for idx, (reg, shares, note) in enumerate(geo_specs):
        r = REV_GEO_START + idx
        ws.cell(row=r, column=1, value=reg).font = FONT_FORMULA
        w_input(ws, r, 2, shares[3], FMT_PCT, "Source: Euronext Markets FR0000073272-XPAR / Safran URD regional split")
        for i, c in enumerate(ALL_COLS):
            cl = get_column_letter(c)
            # Use formula multiplying Total Revenue by region share so geo sum == Total Revenue exactly
            if idx < 4:
                w_formula(ws, r, c, f"={cl}${REV_TOTAL}*{shares[i]:.4f}", FMT_EUR_INT)
            else:
                # Residual region formula ensures exact 100% reconciliation
                w_formula(ws, r, c, f"={cl}${REV_TOTAL}-SUM({cl}{REV_GEO_START}:{cl}{REV_GEO_START+3})", FMT_EUR_INT)
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=REV_GEO_TOTAL, column=1, value="Total Revenue by Geography").font = FONT_FORMULA_BOLD
    ws.cell(row=REV_GEO_TOTAL, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, REV_GEO_TOTAL, c, f"=SUM({cl}{REV_GEO_START}:{cl}{REV_GEO_START+4})", FMT_EUR_INT, bold=True, border=BORDER_TOTAL)

    ws.cell(row=REV_GEO_CHECK, column=1, value="Reconciliation Check (Geo - Segment Total)").font = FONT_NOTE
    ws.cell(row=REV_GEO_CHECK, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, REV_GEO_CHECK, c, f"={cl}{REV_GEO_TOTAL}-{cl}{REV_TOTAL}", FMT_EUR_M, highlight=True)
    ws.cell(row=REV_GEO_CHECK, column=12, value="Must equal 0.0 every period").font = FONT_NOTE

    # Section C: Physical Program Delivery KPIs & Services Mix (Rows 35..43)
    style_banner(ws, 35, 12, "C. KEY AEROSPACE DELIVERY KPIs & PROPULSION AFTERMARKET MIX (HISTORICAL ACTUALS + PROJECTIONS)")
    style_headers(ws, 36, ["Operating KPI", "Units", *HIST_YEARS, *PROJ_YEARS, "Source / Notes"])
    kpis = [
        ("LEAP Engine Deliveries", "units", FMT_INT, [1136, 1570, 1407, 1802], [2100, 2320, 2480, 2600, 2680], "9M26A: 1,565 (+26%); FY26 guidance high-teens [ASSUMPTION]"),
        ("M88 Rafale Engine Deliveries", "units", FMT_INT, [51, 42, 40, 34], [54, 62, 68, 72, 75], "H1 26A: 33 units (>3x YoY); strong export backlog [ASSUMPTION]"),
        ("Helicopter Turbine Deliveries", "units", FMT_INT, [508, 588, 682, 757], [800, 835, 865, 890, 910], "Civil & military turboshaft demand [ASSUMPTION]"),
        ("Propulsion Services Share of Division Rev", "%", FMT_PCT, [0.630, 0.616, 0.617, 0.646], [0.660, 0.670, 0.680, 0.690, 0.700], "Q3 26A: 66.2%; rising LEAP RPFH & CFM56 spares [ASSUMPTION]"),
        ("Consolidated IFRS Revenue (Memo)", "€M", FMT_EUR_INT, [19523.0, 23651.0, 27716.0, 31189.0], [None, None, None, None, None], "Audited IFRS rev before FX hedge remeasurement (9M26A: €26,135M)"),
    ]
    for idx, (label, unit, fmt, h_vals, p_vals, note) in enumerate(kpis):
        r = 37 + idx
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i, v in enumerate(h_vals):
            w_input(ws, r, 3 + i, v, fmt, f"Source: Safran {HIST_YEARS[i]} Results PR")
        for i, v in enumerate(p_vals):
            if v is not None:
                w_input(ws, r, 7 + i, v, fmt, f"Projected {PROJ_YEARS[i]} [ASSUMPTION]")
            else:
                ws.cell(row=r, column=7 + i, value="N/A").font = FONT_NOTE
                ws.cell(row=r, column=7 + i).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    set_widths(ws, {1: 42, 2: 8, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 44})


def build_income_statement(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 12, "SAFRAN SA (SAF.PA) — ADJUSTED INCOME STATEMENT & IFRS RECONCILIATION (€M)", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Primary Operating Basis: Safran Adjusted P&L (FY2022A–FY2025A actuals from Results PRs; H1 2026A Rev €17,571M / EBIT €3,237M; FY26E–30E [ASSUMPTION])").font = FONT_NOTE

    style_banner(ws, 4, 12, "1. ADJUSTED INCOME STATEMENT (€M, EXCEPT PER-SHARE)")
    style_headers(ws, 5, ["Line Item", "Units", *HIST_YEARS, *PROJ_YEARS, "Notes / Basis"])

    # Row 7: Revenue (green link from Revenue Model)
    ws.cell(row=IS_REV, column=1, value="Adjusted Revenue").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_REV, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_REV, c, f"='Revenue Model'!{cl}{REV_TOTAL}", FMT_EUR_INT, bold=True, link=True)
    ws.cell(row=IS_REV, column=12, value="Linked from Revenue Model").font = FONT_NOTE

    # Row 8: YoY Growth
    ws.cell(row=IS_YOY, column=1, value="YoY Growth (%)").font = FONT_NOTE
    ws.cell(row=IS_YOY, column=2, value="%").font = FONT_NOTE
    w_formula(ws, IS_YOY, 3, "='Revenue Model'!C12", FMT_PCT, link=True)
    for c in ALL_COLS[1:]:
        cl = get_column_letter(c)
        prev = get_column_letter(c - 1)
        w_formula(ws, IS_YOY, c, f"={cl}{IS_REV}/{prev}{IS_REV}-1", FMT_PCT)

    # Historical verified P&L inputs (FY22, FY23, FY24, FY25)
    # Note: Adjusted Recurring Operating Income = Revenue - Operating Costs (ex D&A) - D&A + Share in JV Profit
    # From Cash Flow Highlights: D&A + operating provisions = [1540, 1491, 1292, 1600]
    # Share in JV profit = [97, 122, 159, 222]
    # Recurring EBIT = [2408, 3166, 4119, 5197]
    # Therefore Operating Costs ex D&A = Revenue + JV - D&A - EBIT = [15184, 18664, 22065, 24754]
    hist_opex_ex_da = [15184.0, 18664.0, 22065.0, 24754.0]
    hist_da = [1540.0, 1491.0, 1292.0, 1600.0]
    hist_jv = [97.0, 122.0, 159.0, 222.0]
    hist_oneoff = [-450.0, -511.0, 6.0, -479.0]
    hist_fin = [-186.0, 174.0, 23.0, 139.0]
    hist_tax = [-557.0, -724.0, -987.0, -1571.0]
    hist_nci = [-37.0, -77.0, -93.0, -112.0]
    hist_shares = [440.16, 431.37, 420.72, 417.88]  # Weighted avg diluted shares (M) from PR footnotes
    hist_dps = [1.35, 2.20, 2.90, 3.35]

    # Row 12: D&A & Operating Provisions (write before OpEx so OpEx can back out cleanly in proj)
    ws.cell(row=IS_DA, column=1, value="Depreciation, Amortization & Operating Provisions").font = FONT_FORMULA
    ws.cell(row=IS_DA, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_da):
        w_input(ws, IS_DA, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Cash Flow Highlights")
    for i, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        sc = get_column_letter(3 + i)
        w_formula(ws, IS_DA, c, f"={cl}{IS_REV}*Scenarios!{sc}{SCEN_ACT_DA_PCT}", FMT_EUR_INT, link=True)
    ws.cell(row=IS_DA, column=12, value="Driven by Scenarios D&A % of Revenue").font = FONT_NOTE

    # Row 13: Share in Profit from Joint Ventures
    ws.cell(row=IS_JV, column=1, value="Share in Profit from Joint Ventures (incl. CFM/ArianeGroup)").font = FONT_FORMULA
    ws.cell(row=IS_JV, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_jv):
        w_input(ws, IS_JV, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Adjusted Income Statement")
    for i, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        w_formula(ws, IS_JV, c, f"={cl}{IS_REV}*0.0075", FMT_EUR_INT)
    ws.cell(row=IS_JV, column=12, value="0.75% of revenue (aligned with FY25A 0.71%) [ASSUMPTION]").font = FONT_NOTE

    # Row 14: Adjusted Recurring Operating Income (EBIT)
    ws.cell(row=IS_EBIT, column=1, value="Adjusted Recurring Operating Income (EBIT)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_EBIT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EBIT, c, f"={cl}{IS_EBITDA}-{cl}{IS_DA}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    ws.cell(row=IS_EBIT, column=12, value="FY26E Guidance: €6.4–6.5B; FY28E Ambition: €7.0–7.5B+").font = FONT_NOTE

    # Row 9: Operating Costs (excl. D&A) — in projection derived from Active EBIT Margin + D&A - JV so EBIT = Rev * Target Margin exactly!
    ws.cell(row=IS_OPEX_EX_DA, column=1, value="Less: Cost of Sales & Operating Expenses (excl. D&A)").font = FONT_FORMULA
    ws.cell(row=IS_OPEX_EX_DA, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_opex_ex_da):
        w_input(ws, IS_OPEX_EX_DA, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Adjusted IS (Other recurring opex ex-D&A)")
    for i, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        sc = get_column_letter(3 + i)
        # OpEx_ex_DA = Rev * (1 - EBIT_margin) - D&A + JV -> ensures EBITDA - D&A = Rev * EBIT_margin exactly!
        w_formula(ws, IS_OPEX_EX_DA, c, f"={cl}{IS_REV}*(1-Scenarios!{sc}{SCEN_ACT_EBIT_M})-{cl}{IS_DA}+{cl}{IS_JV}", FMT_EUR_INT, link=True)
    ws.cell(row=IS_OPEX_EX_DA, column=12, value="Includes R&D expensed (~3.5% rev) and SBC as real economic expense").font = FONT_NOTE

    # Row 10: Adjusted Operating EBITDA (before one-offs)
    ws.cell(row=IS_EBITDA, column=1, value="Adjusted Operating EBITDA (excl. One-Offs)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_EBITDA, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EBITDA, c, f"={cl}{IS_REV}-{cl}{IS_OPEX_EX_DA}+{cl}{IS_JV}", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=IS_EBITDA, column=12, value="Recurring EBIT + D&A & Operating Provisions (SBC expensed)").font = FONT_NOTE

    # Row 11: EBITDA Margin %
    ws.cell(row=IS_EBITDA_M, column=1, value="Adjusted Operating EBITDA Margin (%)").font = FONT_NOTE
    ws.cell(row=IS_EBITDA_M, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EBITDA_M, c, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT)

    # Row 15: EBIT Margin %
    ws.cell(row=IS_EBIT_M, column=1, value="Adjusted Recurring Operating Margin (%)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_EBIT_M, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EBIT_M, c, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, bold=True)

    # Row 16: One-off Items
    ws.cell(row=IS_ONEOFF, column=1, value="Other Non-Recurring Operating Income / (Expenses)").font = FONT_FORMULA
    ws.cell(row=IS_ONEOFF, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_oneoff):
        w_input(ws, IS_ONEOFF, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} PR One-off items")
    # FY26E includes H1 26A actual €(177)M one-offs + modest H2 allowance; FY27E-30E = €(100)M restructuring/M&A allowance
    proj_oneoff = [-220.0, -100.0, -100.0, -100.0, -100.0]
    for i, c in enumerate(PROJ_COLS):
        w_input(ws, IS_ONEOFF, c, proj_oneoff[i], FMT_EUR_INT, "H1 26A €(177)M; recurring M&A/restructuring allowance [ASSUMPTION]")
    ws.cell(row=IS_ONEOFF, column=12, value="H1 26A: €(177)M; FY25A: €(479)M incl. SPI disposal loss").font = FONT_NOTE

    # Row 17: Profit from Operations
    ws.cell(row=IS_PFO, column=1, value="Adjusted Profit from Operations").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_PFO, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_PFO, c, f"={cl}{IS_EBIT}+{cl}{IS_ONEOFF}", FMT_EUR_INT, bold=True)

    # Row 18: Net Financial Income / (Expense) — linked to beginning Cash & Debt (no circularity!)
    ws.cell(row=IS_FIN, column=1, value="Net Financial Income / (Expense)").font = FONT_FORMULA
    ws.cell(row=IS_FIN, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_fin):
        w_input(ws, IS_FIN, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Adjusted IS")
    for i, c in enumerate(PROJ_COLS):
        prev_c = get_column_letter(c - 1)
        # Interest income on prior Cash (2.8%) - Interest expense on prior Gross Debt (2.2%) - FX/other (~€100M in FY26, €20M thereafter)
        other_fx = -120.0 if i == 0 else -20.0
        w_formula(ws, IS_FIN, c, f"='Balance Sheet'!{prev_c}{BS_CASH}*0.028-'Balance Sheet'!{prev_c}{BS_DEBT}*0.022+{other_fx}", FMT_EUR_INT, link=True)
    ws.cell(row=IS_FIN, column=12, value="Cash yield (2.8%) > low-coupon debt cost (2.2%); FY26E incl. H1 FX reval").font = FONT_NOTE

    # Row 19: Pre-Tax Income (EBT)
    ws.cell(row=IS_EBT, column=1, value="Pre-Tax Income (EBT)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_EBT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EBT, c, f"={cl}{IS_PFO}+{cl}{IS_FIN}", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    # Row 20: Income Tax Expense
    ws.cell(row=IS_TAX, column=1, value="Income Tax Expense").font = FONT_FORMULA
    ws.cell(row=IS_TAX, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_tax):
        w_input(ws, IS_TAX, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Adjusted IS (FY25 incl. €377M French surtax)")
    for i, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        sc = get_column_letter(3 + i)
        w_formula(ws, IS_TAX, c, f"=-MAX(0,{cl}{IS_EBT}*Scenarios!{sc}{SCEN_ACT_TAX_R})", FMT_EUR_INT, link=True)
    ws.cell(row=IS_TAX, column=12, value="FY26E reflects ~€500M French corporate surtax (~31.5% ETR); normalizes FY27E").font = FONT_NOTE

    # Row 21: Effective Tax Rate
    ws.cell(row=IS_TAX_R, column=1, value="Effective Tax Rate (%)").font = FONT_NOTE
    ws.cell(row=IS_TAX_R, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_TAX_R, c, f"=IF({cl}{IS_EBT}>0,-{cl}{IS_TAX}/{cl}{IS_EBT},0)", FMT_PCT)

    # Row 22: Profit for the Period (Total incl. NCI)
    ws.cell(row=IS_PAT, column=1, value="Adjusted Profit for the Period (incl. NCI)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_PAT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_PAT, c, f"={cl}{IS_EBT}+{cl}{IS_TAX}", FMT_EUR_INT, bold=True)

    # Row 23: Non-Controlling Interests
    ws.cell(row=IS_NCI, column=1, value="Less: Attributable to Non-Controlling Interests").font = FONT_FORMULA
    ws.cell(row=IS_NCI, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_nci):
        w_input(ws, IS_NCI, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Adjusted IS")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_NCI, c, f"=-{cl}{IS_PAT}*0.028", FMT_EUR_INT)
    ws.cell(row=IS_NCI, column=12, value="2.8% of total profit (H1 26A: €52M / €1,976M = 2.6%) [ASSUMPTION]").font = FONT_NOTE

    # Row 24: Adjusted Net Income (Group Share)
    ws.cell(row=IS_NI, column=1, value="Adjusted Net Income (Attributable to Owners of Parent)").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_NI, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_NI, c, f"={cl}{IS_PAT}+{cl}{IS_NCI}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)

    # Row 25: Net Margin %
    ws.cell(row=IS_NI_M, column=1, value="Adjusted Net Margin (%)").font = FONT_NOTE
    ws.cell(row=IS_NI_M, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_NI_M, c, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT)

    # Row 26: Weighted Average Diluted Shares (M) — reduced by buybacks at rising assumed repurchase price
    ws.cell(row=IS_SHARES, column=1, value="Weighted Average Diluted Shares Outstanding").font = FONT_FORMULA
    ws.cell(row=IS_SHARES, column=2, value="M").font = FONT_NOTE
    for i, v in enumerate(hist_shares):
        w_input(ws, IS_SHARES, 3 + i, v, FMT_DEC_2, f"Source: Safran {HIST_YEARS[i]} PR EPS footnotes")
    # Assumed avg buyback execution prices rising gradually from €315 in FY26E to €390 in FY30E
    buyback_px = [315.0, 335.0, 355.0, 375.0, 395.0]
    for i, c in enumerate(PROJ_COLS):
        prev_c = get_column_letter(c - 1)
        sc = get_column_letter(3 + i)
        # Share count shrinks by ~half-year impact of annual buyback (for WA shares)
        if i == 0:
            w_formula(ws, IS_SHARES, c, f"=416.04-(Scenarios!{sc}{SCEN_ACT_BUYBACK}/({buyback_px[i]}))*0.25", FMT_DEC_2, link=True)
        else:
            w_formula(ws, IS_SHARES, c, f"={prev_c}{IS_SHARES}-(Scenarios!{sc}{SCEN_ACT_BUYBACK}/{buyback_px[i]})", FMT_DEC_2, link=True)
    ws.cell(row=IS_SHARES, column=12, value="Reflects €5B share buyback cancellation program (~4M shares in 2026)").font = FONT_NOTE

    # Row 27: Adjusted Diluted EPS (€)
    ws.cell(row=IS_EPS, column=1, value="Adjusted Diluted EPS").font = FONT_FORMULA_BOLD
    ws.cell(row=IS_EPS, column=2, value="€").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_EPS, c, f"={cl}{IS_NI}/{cl}{IS_SHARES}", FMT_PRICE, bold=True, highlight=True)

    # Row 28: Dividend Per Share (€) — 40% payout policy on Adjusted EPS
    ws.cell(row=IS_DPS, column=1, value="Dividend Per Share (40% Payout Policy)").font = FONT_FORMULA
    ws.cell(row=IS_DPS, column=2, value="€").font = FONT_NOTE
    for i, v in enumerate(hist_dps):
        w_input(ws, IS_DPS, 3 + i, v, FMT_PRICE, f"Source: Safran {HIST_YEARS[i]} PR (paid following May)")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        w_formula(ws, IS_DPS, c, f"=ROUND({cl}{IS_EPS}*0.40,2)", FMT_PRICE)
    ws.cell(row=IS_DPS, column=12, value="40% payout of Adjusted EPS (paid in May of following year)").font = FONT_NOTE

    # Section 2: Segment Recurring Operating Income & Margin Breakdown (Rows 31..39)
    style_banner(ws, 31, 12, "2. SEGMENT RECURRING OPERATING INCOME BREAKDOWN (HISTORICAL ACTUALS)")
    style_headers(ws, 32, ["Division", "Units", *HIST_YEARS, "H1 2026A", "2028E Ambition", "", "", "", "Notes"])
    seg_ebit = [
        ("Propulsion Recurring EBIT", "€M", [1710.0, 2390.0, 2819.0, 3600.0], 2253.0, "22%–24% margin"),
        ("Propulsion EBIT Margin", "%", [0.180, 0.201, 0.206, 0.230], 0.245, "Record 24.5% in H1 26"),
        ("Equipment & Defense Recurring EBIT", "€M", [874.0, 992.0, 1298.0, 1565.0], 907.0, "Mid-teens margin"),
        ("Equipment & Defense EBIT Margin", "%", [0.116, 0.112, 0.122, 0.127], 0.131, "+110bps ex-Collins in H1 26"),
        ("Aircraft Interiors Recurring EBIT", "€M", [-140.0, -116.0, 27.0, 108.0], 54.0, "HSD margin"),
        ("Aircraft Interiors EBIT Margin", "%", [-0.071, -0.047, 0.009, 0.032], 0.037, "Cash breakeven in FY25"),
    ]
    for idx, (label, unit, h_vals, h1_26, amb) in enumerate(seg_ebit):
        r = 33 + idx
        fmt = FMT_PCT if unit == "%" else FMT_EUR_INT
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i, v in enumerate(h_vals):
            w_input(ws, r, 3 + i, v, fmt, f"Source: Safran {HIST_YEARS[i]} PR")
        w_input(ws, r, 7, h1_26, fmt, "Source: Safran H1 2026 PR (Jul 28, 2026)")
        ws.cell(row=r, column=8, value=amb).font = FONT_NOTE

    # Section 3: Explicit Consolidated IFRS vs. Adjusted Reconciliation (Rows 41..47)
    style_banner(ws, 41, 12, "3. CONSOLIDATED IFRS VS. ADJUSTED RECONCILIATION (MANDATORY GAAP/NON-GAAP SEPARATION)")
    style_headers(ws, 42, ["Metric", "Units", *HIST_YEARS, "H1 2026A", "", "", "", "", "Reconciliation Explanation"])
    ifrs_rows = [
        ("Consolidated IFRS Revenue", "€M", [19523.0, 23651.0, 27716.0, 31189.0], 17245.0, "Differs by FX hedge remeasurement (+€140M in FY25)"),
        ("Consolidated IFRS Recurring Operating Income", "€M", [2493.0, 3309.0, 4186.0, 4787.0], 2636.0, "Includes non-cash PPA amortization (€304M in FY25)"),
        ("IFRS Financial Result (incl. FX Hedge MTM)", "€M", [-4898.0, 1958.0, -5051.0, 5961.0], 249.0, "Driven by IFRS 9 unrealized FX derivative MTM (+€5,701M FY25)"),
        ("Consolidated IFRS Net Income (Group Share)", "€M", [-2459.0, 3444.0, -667.0, 7177.0], 1750.0, "Non-economic MTM swings neutralized in Adjusted Net Income"),
        ("Consolidated IFRS Diluted EPS", "€", [-5.76, 8.07, -1.60, 17.17], 4.21, "Audited IFRS Diluted EPS (FY23 €8.07 vs €8.24 basic; FY24 €(1.60); FY25 €17.17); Adjusted Diluted EPS (€7.60 FY25; €4.63 H1 26) reflects core earnings"),
    ]
    for idx, (label, unit, h_vals, h1_26, note) in enumerate(ifrs_rows):
        r = 43 + idx
        fmt = FMT_PRICE if unit == "€" else FMT_EUR_INT
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i, v in enumerate(h_vals):
            w_input(ws, r, 3 + i, v, fmt, f"Source: Safran {HIST_YEARS[i]} Consolidated IFRS PR")
        w_input(ws, r, 7, h1_26, fmt, "Source: Safran H1 2026 Consolidated IFRS PR")
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    set_widths(ws, {1: 48, 2: 8, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 46})


def build_balance_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 12, "SAFRAN SA (SAF.PA) — INTEGRATED BALANCE SHEET (€M)", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Source: Safran FY2022–FY2025 Balance Sheets (Adjusted/Consolidated basis); FY2026E–FY2030E integrated roll-forward (Balance Check = 0.00 every period)").font = FONT_NOTE

    style_banner(ws, 4, 12, "ASSETS (€M)")
    style_headers(ws, 5, ["Line Item", "Units", *HIST_YEARS, *PROJ_YEARS, "Driver / Source"])

    # Exact historical Balance Sheet values from FY2023 PR (Dec 22 & Dec 23) and FY2025 PR (Dec 24 & Dec 25)
    hist_assets = {
        BS_GOODWILL: ("Goodwill", [4994.0, 4706.0, 4937.0, 5773.0], "Rolls forward with Bolt-on M&A from Cash Flow"),
        BS_TANG_INTANG: ("Tangible & Intangible Assets (Net)", [11943.0, 11951.0, 12576.0, 12902.0], "Prior + Total CapEx (Tang+Intang+Cap R&D) - D&A"),
        BS_JV_INV: ("Investments in Joint Ventures & Associates", [1974.0, 1928.0, 1894.0, 1892.0], "CFM International, ArianeGroup (operating JVs)"),
        BS_ROU: ("Right-of-Use Assets (IFRS 16)", [566.0, 582.0, 653.0, 838.0], "Leased facilities (held constant in forecast)"),
        BS_OTHER_NCA: ("Other Non-Current Assets", [2354.0, 1926.0, 3429.0, 2054.0], "Deferred tax assets & non-current receivables"),
        BS_DERIV_A: ("Derivative Assets", [540.0, 1577.0, 952.0, 1965.0], "FX hedge book MTM assets (held constant)"),
    }
    for r, (label, vals, note) in hist_assets.items():
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Balance Sheet")
        for c in PROJ_COLS:
            cl = get_column_letter(c)
            prev = get_column_letter(c - 1)
            if r == BS_GOODWILL:
                w_formula(ws, r, c, f"={prev}{r}-'Cash Flow Statement'!{cl}{CF_MA}", FMT_EUR_INT, link=True)
            elif r == BS_TANG_INTANG:
                # CapEx is negative on CF statement, D&A is positive on IS -> Prior - CapEx_neg - D&A
                w_formula(ws, r, c, f"={prev}{r}-'Cash Flow Statement'!{cl}{CF_CAPEX_TOT}-'Income Statement'!{cl}{IS_DA}", FMT_EUR_INT, link=True)
            else:
                w_formula(ws, r, c, f"={prev}{r}", FMT_EUR_INT)
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=BS_NONCURR_A, column=1, value="Total Non-Current Assets").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_NONCURR_A, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_NONCURR_A, c, f"=SUM({cl}{BS_GOODWILL}:{cl}{BS_DERIV_A})", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    hist_curr_a = {
        BS_INV: ("Inventories and Work-in-Progress", [6408.0, 7903.0, 9491.0, 10285.0], "Scales with revenue (~31%->28% on DSO/DIO improvement)"),
        BS_CONT_COST: ("Contract Costs", [664.0, 753.0, 884.0, 984.0], "Held constant / stable ratio"),
        BS_AR: ("Trade and Other Receivables", [7904.0, 9417.0, 10572.0, 14196.0], "Scales with revenue (~44% of sales)"),
        BS_CONT_A: ("Contract Assets", [1982.0, 2157.0, 2503.0, 2931.0], "Held constant / stable"),
        BS_CASH: ("Cash and Cash Equivalents", [6687.0, 6676.0, 6514.0, 6789.0], "Linked directly from Cash Flow Statement Ending Cash"),
        BS_OTHER_CA: ("Other Current Assets", [812.0, 892.0, 607.0, 1205.0], "Tax receivables & prepaids (held constant)"),
    }
    inv_pct = [0.315, 0.308, 0.302, 0.296, 0.290]
    ar_pct = [0.440, 0.435, 0.430, 0.425, 0.420]
    for r, (label, vals, note) in hist_curr_a.items():
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if r == BS_CASH else FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Balance Sheet")
        for i, c in enumerate(PROJ_COLS):
            cl = get_column_letter(c)
            prev = get_column_letter(c - 1)
            if r == BS_CASH:
                w_formula(ws, r, c, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_EUR_INT, bold=True, link=True)
            elif r == BS_INV:
                w_formula(ws, r, c, f"='Income Statement'!{cl}{IS_REV}*{inv_pct[i]:.3f}", FMT_EUR_INT, link=True)
            elif r == BS_AR:
                w_formula(ws, r, c, f"='Income Statement'!{cl}{IS_REV}*{ar_pct[i]:.3f}", FMT_EUR_INT, link=True)
            else:
                w_formula(ws, r, c, f"={prev}{r}", FMT_EUR_INT)
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=BS_CURR_A, column=1, value="Total Current Assets").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_CURR_A, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_CURR_A, c, f"=SUM({cl}{BS_INV}:{cl}{BS_OTHER_CA})", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    ws.cell(row=BS_TOT_ASSETS, column=1, value="TOTAL ASSETS").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_TOT_ASSETS, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_TOT_ASSETS, c, f"={cl}{BS_NONCURR_A}+{cl}{BS_CURR_A}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)

    # EQUITY & LIABILITIES
    style_banner(ws, 24, 12, "EQUITY & LIABILITIES (€M)")

    # Row 25: Total Equity (rolls forward with Total Profit + Dividends + Buybacks; exact accounting identity!)
    ws.cell(row=BS_EQUITY, column=1, value="Total Shareholders' Equity (incl. NCI)").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_EQUITY, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate([10866.0, 12088.0, 10725.0, 15461.0]):
        w_input(ws, BS_EQUITY, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Balance Sheet (FY25 incl. €400M est. NCI)")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        prev = get_column_letter(c - 1)
        # Dividends & Buybacks are negative on CF statement
        w_formula(ws, BS_EQUITY, c,
                  f"={prev}{BS_EQUITY}+'Income Statement'!{cl}{IS_PAT}+'Cash Flow Statement'!{cl}{CF_DIV}+'Cash Flow Statement'!{cl}{CF_BUYBACK}",
                  FMT_EUR_INT, bold=True, link=True, border=BORDER_SUBTOTAL)
    ws.cell(row=BS_EQUITY, column=12, value="Prior Equity + Total Net Profit - Dividends - Share Buybacks").font = FONT_NOTE

    hist_ncl = {
        BS_PROVISIONS: ("Provisions (Warranty, Pensions & Program)", [2567.0, 2611.0, 3008.0, 2899.0], "Held constant in projection"),
        BS_BORR_SP: ("Borrowings Subject to Specific Conditions", [302.0, 292.0, 287.0, 275.0], "Repayable government R&D advances"),
        BS_DEBT: ("Interest-Bearing Liabilities (Total Gross Debt)", [6673.0, 6302.0, 4776.0, 5051.0], "Prior Gross Debt + Net Debt Issuance/(Repayment) from CF"),
        BS_DERIV_L: ("Derivative Liabilities", [5848.0, 4740.0, 8818.0, 4246.0], "FX hedge book MTM liabilities (held constant)"),
        BS_OTHER_NCL: ("Other Non-Current Liabilities", [1239.0, 1055.0, 922.0, 664.0], "Deferred taxes & lease liabilities"),
    }
    for r, (label, vals, note) in hist_ncl.items():
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if r == BS_DEBT else FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Balance Sheet")
        for c in PROJ_COLS:
            cl = get_column_letter(c)
            prev = get_column_letter(c - 1)
            if r == BS_DEBT:
                w_formula(ws, r, c, f"={prev}{r}+'Cash Flow Statement'!{cl}{CF_DEBT_CHG}", FMT_EUR_INT, bold=True, link=True)
            else:
                w_formula(ws, r, c, f"={prev}{r}", FMT_EUR_INT)
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=BS_NONCURR_L, column=1, value="Total Non-Current Liabilities & Debt").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_NONCURR_L, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_NONCURR_L, c, f"=SUM({cl}{BS_PROVISIONS}:{cl}{BS_OTHER_NCL})", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    # Current Liabilities: AP scales with Rev; Contract Liabilities (RPFH deferred rev + Rafale advances) driven so total NWC change matches Scenarios WC % of Rev!
    hist_cl = {
        BS_AP: ("Trade and Other Payables", [6298.0, 8097.0, 9802.0, 13444.0], "Scales with revenue (~42.5% of sales)"),
        BS_CONT_L: ("Contract Liabilities (RPFH Deferred Rev & Advances)", [12756.0, 15029.0, 16421.0, 19235.0], "RPFH deferred income + Rafale customer advances"),
        BS_OTHER_CL: ("Other Current Liabilities", [279.0, 254.0, 253.0, 539.0], "Held constant"),
    }
    ap_pct = [0.425, 0.422, 0.420, 0.418, 0.415]
    for r, (label, vals, note) in hist_cl.items():
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Balance Sheet")
        for i, c in enumerate(PROJ_COLS):
            cl = get_column_letter(c)
            prev = get_column_letter(c - 1)
            sc = get_column_letter(3 + i)
            if r == BS_AP:
                w_formula(ws, r, c, f"='Income Statement'!{cl}{IS_REV}*{ap_pct[i]:.3f}", FMT_EUR_INT, link=True)
            elif r == BS_CONT_L:
                # Net WC cash inflow = (ΔAP + ΔContL) - (ΔAR + ΔInv) = Rev * Scenarios!WC_PCT
                # => ContL_t = ContL_{t-1} + Rev*WC_PCT + ΔAR + ΔInv - ΔAP
                w_formula(ws, r, c,
                          f"={prev}{BS_CONT_L}+'Income Statement'!{cl}{IS_REV}*Scenarios!{sc}{SCEN_ACT_WC_PCT}+({cl}{BS_AR}-{prev}{BS_AR})+({cl}{BS_INV}-{prev}{BS_INV})-({cl}{BS_AP}-{prev}{BS_AP})",
                          FMT_EUR_INT, link=True)
            else:
                w_formula(ws, r, c, f"={prev}{r}", FMT_EUR_INT)
        ws.cell(row=r, column=12, value=note).font = FONT_NOTE

    ws.cell(row=BS_CURR_L, column=1, value="Total Current Liabilities").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_CURR_L, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_CURR_L, c, f"=SUM({cl}{BS_AP}:{cl}{BS_OTHER_CL})", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    ws.cell(row=BS_TOT_LIAB, column=1, value="Total Liabilities").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_TOT_LIAB, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_TOT_LIAB, c, f"={cl}{BS_NONCURR_L}+{cl}{BS_CURR_L}", FMT_EUR_INT, bold=True)

    ws.cell(row=BS_TOT_LE, column=1, value="TOTAL EQUITY & LIABILITIES").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_TOT_LE, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_TOT_LE, c, f"={cl}{BS_EQUITY}+{cl}{BS_TOT_LIAB}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)

    # Mandatory Balance Check Row
    ws.cell(row=BS_CHECK, column=1, value="BALANCE SHEET CHECK (Assets - Equity & Liabilities)").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_CHECK, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_CHECK, c, f"={cl}{BS_TOT_ASSETS}-{cl}{BS_TOT_LE}", FMT_EUR_M, bold=True, highlight=True)
    ws.cell(row=BS_CHECK, column=12, value="MUST EQUAL 0.0 EVERY PERIOD").font = FONT_NOTE

    # Net Cash / (Net Debt) Memo
    ws.cell(row=BS_NET_CASH, column=1, value="Memo: Net Cash / (Net Debt) [Cash - Gross Debt]").font = FONT_FORMULA_BOLD
    ws.cell(row=BS_NET_CASH, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, BS_NET_CASH, c, f"={cl}{BS_CASH}-{cl}{BS_DEBT}", FMT_EUR_INT, bold=True)
    ws.cell(row=BS_NET_CASH, column=12, value="Matches Safran reported Net Cash: FY22 €14M, FY23 €374M, FY24 €1,738M, FY25 €1,738M (H1 26A €1,667M)").font = FONT_NOTE

    set_widths(ws, {1: 48, 2: 8, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 46})


def build_cash_flow_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 12, "SAFRAN SA (SAF.PA) — INTEGRATED CASH FLOW STATEMENT (€M)", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Source: Safran FY2022–FY2025 Cash Flow Highlights (FCF identical on Adjusted & IFRS bases; H1 2026A FCF €2,616M); FY2026E–FY2030E [ASSUMPTION]").font = FONT_NOTE

    style_banner(ws, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS (€M)")
    style_headers(ws, 5, ["Line Item", "Units", *HIST_YEARS, *PROJ_YEARS, "Notes / Source"])

    # Operating Activities
    # Historical Cash Flow Highlights verified from PRs:
    # CFO before WC = [2816, 3512, 4725, 4650]; WC = [729, 758, 7, 1070] => Total CFO = [3545, 4270, 4732, 5720]
    # CapEx Tang = [-498, -823, -1043, -1238], Intang = [-98, -179, -172, -214], Cap R&D = [-283, -323, -328, -348]
    # Total CapEx = [-879, -1325, -1543, -1800]; FCF = [2666, 2945, 3189, 3921] (note FY25 5720-1800=3920 vs 3921 rounding +1M)
    ws.cell(row=CF_PAT, column=1, value="Adjusted Profit for the Period (incl. NCI)").font = FONT_FORMULA
    ws.cell(row=CF_PAT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_PAT, c, f"='Income Statement'!{cl}{IS_PAT}", FMT_EUR_INT, link=True)

    ws.cell(row=CF_DA, column=1, value="Plus: Depreciation, Amortization & Operating Provisions").font = FONT_FORMULA
    ws.cell(row=CF_DA, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_DA, c, f"='Income Statement'!{cl}{IS_DA}", FMT_EUR_INT, link=True)

    # Non-cash adjustments & tax timing (for historicals reconciles PAT + D&A to reported Cash Flow from Operations ex-WC; 0 in proj for exact BS tie)
    hist_noncash = [2816.0 - 1215.0 - 1540.0, 3512.0 - 2105.0 - 1491.0, 4725.0 - 3161.0 - 1292.0, 4651.0 - 3286.0 - 1600.0]
    ws.cell(row=CF_NONCASH_OTHER, column=1, value="Non-Cash Items, Deferred Tax & JV Dividend Timing").font = FONT_FORMULA
    ws.cell(row=CF_NONCASH_OTHER, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_noncash):
        w_input(ws, CF_NONCASH_OTHER, 3 + i, v, FMT_EUR_INT, f"Reconciles to reported {HIST_YEARS[i]} Cash Flow from Operations")
    for c in PROJ_COLS:
        w_input(ws, CF_NONCASH_OTHER, c, 0.0, FMT_EUR_INT, "Normalized cash tax = book tax in forecast [ASSUMPTION]")

    # Working Capital Breakdown (linked directly to Balance Sheet changes in FY26E-30E!)
    ws.cell(row=CF_WC_AR, column=1, value="Change in Trade Receivables").font = FONT_FORMULA
    ws.cell(row=CF_WC_AR, column=2, value="€M").font = FONT_NOTE
    ws.cell(row=CF_WC_INV, column=1, value="Change in Inventories & WIP").font = FONT_FORMULA
    ws.cell(row=CF_WC_INV, column=2, value="€M").font = FONT_NOTE
    ws.cell(row=CF_WC_AP, column=1, value="Change in Trade Payables").font = FONT_FORMULA
    ws.cell(row=CF_WC_AP, column=2, value="€M").font = FONT_NOTE
    ws.cell(row=CF_WC_CONTL, column=1, value="Change in Contract Liabilities & Other WC").font = FONT_FORMULA
    ws.cell(row=CF_WC_CONTL, column=2, value="€M").font = FONT_NOTE

    # Historical WC totals directly from PRs ([729, 758, 7, 1070])
    hist_wc_tot = [729.0, 758.0, 7.0, 1070.0]
    for i, c in enumerate([3, 4, 5, 6]):
        for r in (CF_WC_AR, CF_WC_INV, CF_WC_AP):
            ws.cell(row=r, column=c, value=0.0).font = FONT_NOTE
            ws.cell(row=r, column=c).number_format = FMT_EUR_INT
        w_input(ws, CF_WC_CONTL, c, hist_wc_tot[i], FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} PR net Change in Working Capital")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        prev = get_column_letter(c - 1)
        w_formula(ws, CF_WC_AR, c, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev}{BS_AR})", FMT_EUR_INT, link=True)
        w_formula(ws, CF_WC_INV, c, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev}{BS_INV})", FMT_EUR_INT, link=True)
        w_formula(ws, CF_WC_AP, c, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev}{BS_AP}", FMT_EUR_INT, link=True)
        w_formula(ws, CF_WC_CONTL, c, f"='Balance Sheet'!{cl}{BS_CONT_L}-'Balance Sheet'!{prev}{BS_CONT_L}", FMT_EUR_INT, link=True)

    ws.cell(row=CF_WC_TOT, column=1, value="Total Change in Working Capital").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_WC_TOT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_WC_TOT, c, f"=SUM({cl}{CF_WC_AR}:{cl}{CF_WC_CONTL})", FMT_EUR_INT, bold=True)
    ws.cell(row=CF_WC_TOT, column=12, value="Structural inflow from RPFH deferred income & Rafale customer advances").font = FONT_NOTE

    ws.cell(row=CF_CFO, column=1, value="Cash Flow from Operating Activities (CFO)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_CFO, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_CFO, c, f"={cl}{CF_PAT}+{cl}{CF_DA}+{cl}{CF_NONCASH_OTHER}+{cl}{CF_WC_TOT}", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    # Investing Activities & FCF
    hist_capex = {
        CF_CAPEX_TANG: ("CapEx — Tangible Assets (PP&E / MRO / Forges)", [-498.0, -823.0, -1043.0, -1238.0], 0.70),
        CF_CAPEX_INTANG: ("CapEx — Intangible Assets", [-98.0, -179.0, -172.0, -214.0], 0.12),
        CF_CAPEX_RD: ("Capitalized R&D Expenditures", [-283.0, -323.0, -328.0, -348.0], 0.18),
    }
    for r, (label, vals, share) in hist_capex.items():
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        for i, v in enumerate(vals):
            w_input(ws, r, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Cash Flow Highlights")
        for i, c in enumerate(PROJ_COLS):
            cl = get_column_letter(c)
            sc = get_column_letter(3 + i)
            w_formula(ws, r, c, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc}{SCEN_ACT_CAPEX_PCT}*{share:.2f}", FMT_EUR_INT, link=True)

    ws.cell(row=CF_CAPEX_TOT, column=1, value="Total Capital Expenditures & Capitalized R&D").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_CAPEX_TOT, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_CAPEX_TOT, c, f"=SUM({cl}{CF_CAPEX_TANG}:{cl}{CF_CAPEX_RD})", FMT_EUR_INT, bold=True)

    ws.cell(row=CF_FCF, column=1, value="Free Cash Flow (Safran Definition = CFO - Total CapEx)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_FCF, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_FCF, c, f"={cl}{CF_CFO}+{cl}{CF_CAPEX_TOT}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=CF_FCF, column=12, value="FY26E Guidance: €4.7–4.9B (incl. €500M surtax); 2024–28E Ambition: ~€21B").font = FONT_NOTE

    ws.cell(row=CF_FCF_M, column=1, value="Free Cash Flow Margin (% of Revenue)").font = FONT_NOTE
    ws.cell(row=CF_FCF_M, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_FCF_M, c, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, link=True)

    ws.cell(row=CF_FCF_CONV, column=1, value="FCF / Recurring Operating Income (EBIT) Conversion").font = FONT_NOTE
    ws.cell(row=CF_FCF_CONV, column=2, value="%").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_FCF_CONV, c, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_EBIT}", FMT_PCT, link=True)
    ws.cell(row=CF_FCF_CONV, column=12, value="Management 2024–2028E ambition: ~70% EBIT-to-FCF conversion").font = FONT_NOTE

    ws.cell(row=CF_MA, column=1, value="Acquisitions, Divestments & Bolt-On M&A").font = FONT_FORMULA
    ws.cell(row=CF_MA, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate([-600.0, -467.0, -350.0, -1600.0]):
        w_input(ws, CF_MA, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} PR (FY25: Collins Actuation & CRT)")
    for i, c in enumerate(PROJ_COLS):
        sc = get_column_letter(3 + i)
        w_formula(ws, CF_MA, c, f"=-Scenarios!{sc}{SCEN_ACT_MA}", FMT_EUR_INT, link=True)
    ws.cell(row=CF_MA, column=12, value="Aligned with S&P 'A' assumption of ~€450–500M annual bolt-ons").font = FONT_NOTE

    ws.cell(row=CF_CFI, column=1, value="Cash Flow from Investing Activities (CFI)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_CFI, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_CFI, c, f"={cl}{CF_CAPEX_TOT}+{cl}{CF_MA}", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    # Financing Activities
    ws.cell(row=CF_DIV, column=1, value="Dividends Paid (Parent + Minority)").font = FONT_FORMULA
    ws.cell(row=CF_DIV, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate([-225.0, -583.0, -970.0, -1270.0]):
        w_input(ws, CF_DIV, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} Cash Flow Highlights")
    for i, c in enumerate(PROJ_COLS):
        prev = get_column_letter(c - 1)
        # Paid in May based on prior-year DPS * prior shares + modest NCI dividends (~€60M)
        w_formula(ws, CF_DIV, c, f"=-('Income Statement'!{prev}{IS_DPS}*'Income Statement'!{prev}{IS_SHARES}+60)", FMT_EUR_INT, link=True)
    ws.cell(row=CF_DIV, column=12, value="FY26E: €3.35/sh paid May 2026 (~€1,390M parent + NCI)").font = FONT_NOTE

    ws.cell(row=CF_BUYBACK, column=1, value="Share Repurchases (for Cancellation / Hedging)").font = FONT_FORMULA
    ws.cell(row=CF_BUYBACK, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate([-283.0, -1535.0, -750.0, -1345.0]):
        w_input(ws, CF_BUYBACK, 3 + i, v, FMT_EUR_INT, f"Source: Safran {HIST_YEARS[i]} PR Share Repurchase disclosure")
    for i, c in enumerate(PROJ_COLS):
        sc = get_column_letter(3 + i)
        w_formula(ws, CF_BUYBACK, c, f"=-Scenarios!{sc}{SCEN_ACT_BUYBACK}", FMT_EUR_INT, link=True)
    ws.cell(row=CF_BUYBACK, column=12, value="€5B 2024–2028 buyback program (€1.25B completed YTD Oct 2026)").font = FONT_NOTE

    ws.cell(row=CF_DEBT_CHG, column=1, value="Net Debt Issuance / (Repayment)").font = FONT_FORMULA
    ws.cell(row=CF_DEBT_CHG, column=2, value="€M").font = FONT_NOTE
    hist_debt_chg = [-115.0, -371.0, -1526.0, 275.0]
    proj_debt_chg = [-700.0, -300.0, -300.0, -200.0, -200.0]  # Mar 2026 €700M bond redemption + gradual deleveraging
    for i, v in enumerate(hist_debt_chg):
        w_input(ws, CF_DEBT_CHG, 3 + i, v, FMT_EUR_INT, "Change in Balance Sheet Interest-Bearing Liabilities")
    for i, v in enumerate(proj_debt_chg):
        w_input(ws, CF_DEBT_CHG, 7 + i, v, FMT_EUR_INT, "FY26E: €700M Mar 2026 bond maturity redeemed from cash [ASSUMPTION]")

    # Historical Other Financing / FX on cash reconciles exact ending cash on BS; 0 in projections
    hist_other_fin = [
        1558.0 - (2666.0 - 600.0 - 225.0 - 283.0 - 115.0),  # approx 2022 net cash change
        (6676.0 - 6687.0) - (2945.0 - 467.0 - 583.0 - 1535.0 - 371.0),
        (6514.0 - 6676.0) - (3189.0 - 350.0 - 970.0 - 750.0 - 1526.0),
        (6789.0 - 6514.0) - (3921.0 - 1600.0 - 1270.0 - 1345.0 + 275.0),
    ]
    ws.cell(row=CF_OTHER_FIN, column=1, value="Other Financing & FX Translation on Cash").font = FONT_FORMULA
    ws.cell(row=CF_OTHER_FIN, column=2, value="€M").font = FONT_NOTE
    for i, v in enumerate(hist_other_fin):
        w_input(ws, CF_OTHER_FIN, 3 + i, round(v, 1), FMT_EUR_INT, "Historical FX/other cash flow reconciling item")
    for c in PROJ_COLS:
        w_input(ws, CF_OTHER_FIN, c, 0.0, FMT_EUR_INT, "Zero FX translation plug in projections [ASSUMPTION]")

    ws.cell(row=CF_CFF, column=1, value="Cash Flow from Financing Activities (CFF)").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_CFF, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_CFF, c, f"=SUM({cl}{CF_DIV}:{cl}{CF_OTHER_FIN})", FMT_EUR_INT, bold=True, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward
    ws.cell(row=CF_NET_CHG, column=1, value="Net Change in Cash & Cash Equivalents").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_NET_CHG, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_NET_CHG, c, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}", FMT_EUR_INT, bold=True)

    ws.cell(row=CF_BEG_CASH, column=1, value="Beginning Cash & Cash Equivalents").font = FONT_FORMULA
    ws.cell(row=CF_BEG_CASH, column=2, value="€M").font = FONT_NOTE
    w_input(ws, CF_BEG_CASH, 3, 5129.0, FMT_EUR_INT, "Dec 31, 2021 Cash & Equivalents (FY22 PR)")
    for c in ALL_COLS[1:]:
        prev = get_column_letter(c - 1)
        w_formula(ws, CF_BEG_CASH, c, f"={prev}{CF_END_CASH}", FMT_EUR_INT)

    ws.cell(row=CF_END_CASH, column=1, value="Ending Cash & Cash Equivalents").font = FONT_FORMULA_BOLD
    ws.cell(row=CF_END_CASH, column=2, value="€M").font = FONT_NOTE
    for c in ALL_COLS:
        cl = get_column_letter(c)
        w_formula(ws, CF_END_CASH, c, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_EUR_INT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=CF_END_CASH, column=12, value="Ties identically to Balance Sheet Cash & Equivalents").font = FONT_NOTE

    set_widths(ws, {1: 48, 2: 8, 3: 11, 4: 11, 5: 11, 6: 11, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 46})


def build_wacc_sheet(ws, wb: openpyxl.Workbook) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 4, "SAFRAN SA (SAF.PA) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Eurozone Gross-Capitalization WACC (E + D + P) | As of November 28, 2026 | EUR Millions").font = FONT_NOTE

    # Section 1: Cost of Equity (CAPM)
    style_banner(ws, 4, 4, "1. COST OF EQUITY (CAPM)")
    style_headers(ws, 5, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=WACC_RF_ROW, column=1, value="Risk-Free Rate (10Y German Bund — AAA Eurozone)").font = FONT_FORMULA
    ws.cell(row=WACC_RF_ROW, column=2, value="%").font = FONT_NOTE
    w_input(ws, WACC_RF_ROW, 3, 0.0327, FMT_PCT_2, "Source: Trading Economics / Bundesbank 10Y German Bund yield, Nov 27, 2026 (3.27%)")
    ws.cell(row=WACC_RF_ROW, column=4, value="AAA Eurozone benchmark (France 10Y OAT 4.71%; sovereign spread captured in ERP)").font = FONT_NOTE

    ws.cell(row=WACC_BETA_ROW, column=1, value="Equity Beta (5Y Monthly Levered)").font = FONT_FORMULA
    ws.cell(row=WACC_BETA_ROW, column=2, value="x").font = FONT_NOTE
    w_input(ws, WACC_BETA_ROW, 3, 0.93, FMT_DEC_2, "Source: S&P Global Market Intelligence / StockAnalysis 5Y monthly beta, Nov 26, 2026 (0.93)")
    ws.cell(row=WACC_BETA_ROW, column=4, value="5-year monthly regression beta (SAF.PA)").font = FONT_NOTE

    ws.cell(row=WACC_ERP_ROW, column=1, value="Equity Risk Premium (Western Europe / France ERP)").font = FONT_FORMULA
    ws.cell(row=WACC_ERP_ROW, column=2, value="%").font = FONT_NOTE
    w_input(ws, WACC_ERP_ROW, 3, 0.0525, FMT_PCT_2, "Source: Damodaran mature Europe ERP (~4.5%) + France sovereign spread (~0.75%) [ASSUMPTION]")
    ws.cell(row=WACC_ERP_ROW, column=4, value="Institutional Eurozone ERP incorporating French sovereign risk premium").font = FONT_NOTE

    ws.cell(row=WACC_KE_ROW, column=1, value="Cost of Equity (Ke)").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_KE_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_KE_ROW, 3, f"=C{WACC_RF_ROW}+C{WACC_BETA_ROW}*C{WACC_ERP_ROW}", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_KE_ROW, column=4, value="CAPM: Rf + Beta * ERP").font = FONT_NOTE

    # Section 2: Cost of Debt & Preferred Stock
    style_banner(ws, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_headers(ws, 12, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=WACC_KD_ROW, column=1, value="Pre-Tax Cost of Debt (Kd)").font = FONT_FORMULA
    ws.cell(row=WACC_KD_ROW, column=2, value="%").font = FONT_NOTE
    w_input(ws, WACC_KD_ROW, 3, 0.0390, FMT_PCT_2, "Source: S&P 'A' Stable (upgraded Sep 14, 2026) 10Y EUR industrial yield (~Bund + 63bps) [ASSUMPTION]")
    ws.cell(row=WACC_KD_ROW, column=4, value="Market marginal EUR borrowing yield for S&P 'A' rated issuer").font = FONT_NOTE

    ws.cell(row=WACC_TAX_ROW, column=1, value="Normalized Marginal Corporate Tax Rate").font = FONT_FORMULA
    ws.cell(row=WACC_TAX_ROW, column=2, value="%").font = FONT_NOTE
    w_input(ws, WACC_TAX_ROW, 3, 0.258, FMT_PCT, "Source: French statutory CIT (25.0%) + 3.3% social contribution = 25.83% (post-2026 surtax)")
    ws.cell(row=WACC_TAX_ROW, column=4, value="French statutory corporate tax rate (FY26 temporary surtax modeled explicitly in UFCF)").font = FONT_NOTE

    ws.cell(row=WACC_AT_KD_ROW, column=1, value="After-Tax Cost of Debt").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_AT_KD_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_AT_KD_ROW, 3, f"=C{WACC_KD_ROW}*(1-C{WACC_TAX_ROW})", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_AT_KD_ROW, column=4, value="Pre-Tax Kd * (1 - Tax Rate)").font = FONT_NOTE

    ws.cell(row=WACC_KP_ROW, column=1, value="Cost of Preferred Stock (Kp)").font = FONT_FORMULA
    ws.cell(row=WACC_KP_ROW, column=2, value="%").font = FONT_NOTE
    w_input(ws, WACC_KP_ROW, 3, 0.0, FMT_PCT_2, "Safran has €0M preferred stock outstanding")
    ws.cell(row=WACC_KP_ROW, column=4, value="No preferred equity in capital structure (0.00%)").font = FONT_NOTE

    # Section 3: Gross Capitalization Weights (E + D + P)
    style_banner(ws, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)")
    style_headers(ws, 19, ["Component", "Units", "Value", "Source / Basis"])

    ws.cell(row=WACC_E_ROW, column=1, value="Market Value of Equity (E)").font = FONT_FORMULA
    ws.cell(row=WACC_E_ROW, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, WACC_E_ROW, 3, f"=DCF!C{DCF_MKTCAP}", FMT_EUR_M, link=True)
    ws.cell(row=WACC_E_ROW, column=4, value="Linked from DCF Market Capitalization (€305.10 * 416.04M diluted shares)").font = FONT_NOTE

    ws.cell(row=WACC_D_ROW, column=1, value="Total Gross Debt (D)").font = FONT_FORMULA
    ws.cell(row=WACC_D_ROW, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, WACC_D_ROW, 3, f"=DCF!C{DCF_DEBT}", FMT_EUR_M, link=True)
    ws.cell(row=WACC_D_ROW, column=4, value="Linked from DCF Gross Interest-Bearing Debt (H1 2026A €4,840M, gross >= 0)").font = FONT_NOTE

    ws.cell(row=WACC_P_ROW, column=1, value="Preferred Stock (P)").font = FONT_FORMULA
    ws.cell(row=WACC_P_ROW, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, WACC_P_ROW, 3, f"=DCF!C{DCF_PREF}", FMT_EUR_M, link=True)
    ws.cell(row=WACC_P_ROW, column=4, value="Linked from DCF Preferred Stock (€0M)").font = FONT_NOTE

    ws.cell(row=WACC_TOT_CAP_ROW, column=1, value="Total Capitalization (E + D + P)").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_TOT_CAP_ROW, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, WACC_TOT_CAP_ROW, 3, f"=SUM(C{WACC_E_ROW}:C{WACC_P_ROW})", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_TOT_CAP_ROW, column=4, value="Gross capitalization denominator (never net debt)").font = FONT_NOTE

    ws.cell(row=WACC_WE_ROW, column=1, value="Equity Weight in WACC (E / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_WE_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_WE_ROW, 3, f"=C{WACC_E_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_WE_ROW, column=4, value="Bounded 0%–100%").font = FONT_NOTE

    ws.cell(row=WACC_WD_ROW, column=1, value="Debt Weight in WACC (D / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_WD_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_WD_ROW, 3, f"=C{WACC_D_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_WD_ROW, column=4, value="Bounded 0%–100% (gross debt basis)").font = FONT_NOTE

    ws.cell(row=WACC_WP_ROW, column=1, value="Preferred Weight in WACC (P / (E + D + P))").font = FONT_FORMULA
    ws.cell(row=WACC_WP_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_WP_ROW, 3, f"=C{WACC_P_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_WP_ROW, column=4, value="0.00%").font = FONT_NOTE

    ws.cell(row=WACC_WSUM_ROW, column=1, value="Capital Weight Sum Check").font = FONT_NOTE
    ws.cell(row=WACC_WSUM_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_WSUM_ROW, 3, f"=SUM(C{WACC_WE_ROW}:C{WACC_WP_ROW})", FMT_PCT_2)
    ws.cell(row=WACC_WSUM_ROW, column=4, value="Must equal 100.00%").font = FONT_NOTE

    # Section 4: WACC Output
    style_banner(ws, 29, 4, "4. WACC OUTPUT")
    ws.cell(row=WACC_OUT_ROW, column=1, value="WEIGHTED AVERAGE COST OF CAPITAL (WACC)").font = FONT_FORMULA_BOLD
    ws.cell(row=WACC_OUT_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, WACC_OUT_ROW, 3,
              f"=C{WACC_KE_ROW}*C{WACC_WE_ROW}+C{WACC_AT_KD_ROW}*C{WACC_WD_ROW}+C{WACC_KP_ROW}*C{WACC_WP_ROW}",
              FMT_PCT_2, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=WACC_OUT_ROW, column=4, value="(Ke * We) + (After-Tax Kd * Wd) + (Kp * Wp)").font = FONT_NOTE
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text=f"WACC!$C${WACC_OUT_ROW}")

    ws.merge_cells(start_row=31, start_column=1, end_row=31, end_column=4)
    note_c = ws.cell(row=31, column=1,
                     value="NCI Convention: Non-Controlling Interest (€400M est. carrying value) is excluded from parent WACC (100% consolidated UFCFs discounted at consolidated WACC; NCI deducted in DCF Equity Bridge).")
    note_c.font = FONT_NOTE
    note_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[31].height = 28

    set_widths(ws, {1: 48, 2: 8, 3: 16, 4: 66})


def build_dcf_sheet(ws, wb: openpyxl.Workbook) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 8, "SAFRAN SA (SAF.PA) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Integrated with 3-Statement Tabs & Scenarios `Case` Selector | EUR Millions except per-share data | As of November 28, 2026").font = FONT_NOTE

    # Single Case Selector linked from Scenarios (NEVER duplicated)
    ws.cell(row=DCF_CASE_ROW, column=1, value="Active Scenario (Linked from Scenarios!C4)").font = FONT_FORMULA_BOLD
    w_formula(ws, DCF_CASE_ROW, 2, f"=Scenarios!C{SCEN_CASE_ROW}", FMT_INT, bold=True, link=True, highlight=True)
    lbl = ws.cell(row=DCF_CASE_ROW, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    lbl.font = FONT_FORMULA_BOLD
    lbl.fill = FILL_HIGHLIGHT
    lbl.alignment = Alignment(horizontal="center", vertical="center")
    lbl.border = BORDER_CELL
    ws.cell(row=DCF_CASE_ROW, column=4, value="Toggle Scenarios!C4 (1=Bear, 2=Base, 3=Bull) to switch all statements & DCF").font = FONT_NOTE

    # Section 1: Market Data & Valuation Bridge Inputs (Rows 6..22)
    style_banner(ws, 6, 8, "1. MARKET DATA & ENTERPRISE-TO-EQUITY BRIDGE INPUTS (AS OF NOV 27, 2026)")
    style_headers(ws, 7, ["Item", "Units", "Value", "Source / Basis", "", "", "", ""])

    ws.cell(row=DCF_PRICE_ROW, column=1, value="Current Share Price (Euronext Paris Close)").font = FONT_FORMULA
    ws.cell(row=DCF_PRICE_ROW, column=2, value="€").font = FONT_NOTE
    w_input(ws, DCF_PRICE_ROW, 3, 305.10, FMT_PRICE, "Source: Euronext Paris / Safran IR / Hedger closing price Nov 27, 2026 (€305.10)")
    ws.cell(row=DCF_PRICE_ROW, column=4, value="Closing price on November 27, 2026 (52W range €262.60–€366.50)").font = FONT_NOTE

    ws.cell(row=DCF_BASIC_SH, column=1, value="Basic Shares Outstanding (Net of YTD Buybacks)").font = FONT_FORMULA
    ws.cell(row=DCF_BASIC_SH, column=2, value="M").font = FONT_NOTE
    w_input(ws, DCF_BASIC_SH, 3, 414.54, FMT_DEC_2, "Source: S&P Global MI Nov 26, 2026 (414.54M; reflects FY25 418.34M less ~3.8–4.0M 2026 buybacks per Q3 2026 PR)")
    ws.cell(row=DCF_BASIC_SH, column=4, value="Net of ~4.0M shares repurchased YTD Oct 2026 for cancellation").font = FONT_NOTE

    ws.cell(row=DCF_RSUS, column=1, value="Unvested Performance / Free Shares (RSUs)").font = FONT_FORMULA
    ws.cell(row=DCF_RSUS, column=2, value="M").font = FONT_NOTE
    w_input(ws, DCF_RSUS, 3, 1.50, FMT_DEC_2, "Source: Safran LTIP performance share grants (€0 strike; conservative dilution allowance) [ASSUMPTION]")
    ws.cell(row=DCF_RSUS, column=4, value="€0 strike; 100% dilutive (note Safran historically hedges via treasury shares)").font = FONT_NOTE

    ws.cell(row=DCF_OPTS, column=1, value="Stock Options Outstanding").font = FONT_FORMULA
    ws.cell(row=DCF_OPTS, column=2, value="M").font = FONT_NOTE
    w_input(ws, DCF_OPTS, 3, 0.0, FMT_DEC_2, "Source: 2025 URD — Safran grants performance shares rather than stock options; 2028 OCEANEs redeemed Apr 2025")
    ws.cell(row=DCF_OPTS, column=4, value="Zero stock options; zero convertible bonds (2028 OCEANEs retired Apr 2025)").font = FONT_NOTE

    ws.cell(row=DCF_STRIKE, column=1, value="Weighted Average Option Strike Price").font = FONT_FORMULA
    ws.cell(row=DCF_STRIKE, column=2, value="€").font = FONT_NOTE
    w_input(ws, DCF_STRIKE, 3, 0.0, FMT_PRICE, "Not applicable (zero options outstanding)")
    ws.cell(row=DCF_STRIKE, column=4, value="N/A").font = FONT_NOTE

    ws.cell(row=DCF_DILUTED_SH, column=1, value="Fully Diluted Shares (Treasury Stock Method)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_DILUTED_SH, column=2, value="M").font = FONT_NOTE
    w_formula(ws, DCF_DILUTED_SH, 3,
              f"=C{DCF_BASIC_SH}+C{DCF_RSUS}+IF(C{DCF_PRICE_ROW}>C{DCF_STRIKE},C{DCF_OPTS}-(C{DCF_OPTS}*C{DCF_STRIKE}/C{DCF_PRICE_ROW}),0)",
              FMT_DEC_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=DCF_DILUTED_SH, column=4, value="Basic + Unvested Performance Shares + ITM Option TSM").font = FONT_NOTE

    ws.cell(row=DCF_MKTCAP, column=1, value="Current Market Capitalization").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_MKTCAP, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_MKTCAP, 3, f"=C{DCF_PRICE_ROW}*C{DCF_DILUTED_SH}", FMT_EUR_M, bold=True)
    ws.cell(row=DCF_MKTCAP, column=4, value="Share Price * Fully Diluted Shares").font = FONT_NOTE

    # H1 2026 Balance Sheet Bridge Items (latest reported balance sheet: June 30, 2026)
    ws.cell(row=DCF_DEBT, column=1, value="Total Gross Interest-Bearing Debt (H1 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_DEBT, column=2, value="€M").font = FONT_NOTE
    w_input(ws, DCF_DEBT, 3, 4840.0, FMT_EUR_M, "Source: H1 2026 PR (Cash €6,507M - Net Cash €1,667M = €4,840M gross debt; excl. IFRS 16 leases per ASC 842/IFRS 16 UFCF rule)")
    ws.cell(row=DCF_DEBT, column=4, value="June 30, 2026 actual (excl. operating leases already expensed in UFCF)").font = FONT_NOTE

    ws.cell(row=DCF_PREF, column=1, value="Preferred Stock").font = FONT_FORMULA
    ws.cell(row=DCF_PREF, column=2, value="€M").font = FONT_NOTE
    w_input(ws, DCF_PREF, 3, 0.0, FMT_EUR_M, "Source: Safran FY2025 / H1 2026 Balance Sheet (€0M preferred equity)")
    ws.cell(row=DCF_PREF, column=4, value="None").font = FONT_NOTE

    ws.cell(row=DCF_NCI, column=1, value="Non-Controlling Interest (Minority Interest)").font = FONT_FORMULA
    ws.cell(row=DCF_NCI, column=2, value="€M").font = FONT_NOTE
    w_input(ws, DCF_NCI, 3, 400.0, FMT_EUR_M, "Source: Estimated carrying value from FY25 Total Equity €15,461M vs Parent Equity ~€15,061M [ASSUMPTION]")
    ws.cell(row=DCF_NCI, column=4, value="Deducted in Equity Bridge (excluded from parent WACC)").font = FONT_NOTE

    ws.cell(row=DCF_CASH, column=1, value="Cash & Cash Equivalents (H1 2026A)").font = FONT_FORMULA
    ws.cell(row=DCF_CASH, column=2, value="€M").font = FONT_NOTE
    w_input(ws, DCF_CASH, 3, 6507.0, FMT_EUR_M, "Source: Safran H1 2026 Results PR (June 30, 2026 cash €6,507M; Net Cash €1,667M)")
    ws.cell(row=DCF_CASH, column=4, value="June 30, 2026 actual unrestricted cash & equivalents").font = FONT_NOTE

    ws.cell(row=DCF_EQ_INV, column=1, value="Non-Operating Equity Investments").font = FONT_FORMULA
    ws.cell(row=DCF_EQ_INV, column=2, value="€M").font = FONT_NOTE
    w_input(ws, DCF_EQ_INV, 3, 0.0, FMT_EUR_M, "Operating JVs (CFM/ArianeGroup €1,892M carrying value) already flow into Recurring EBIT/UFCF; €0 added to avoid double-counting")
    ws.cell(row=DCF_EQ_INV, column=4, value="€0M — Operating JVs (CFM/ArianeGroup) already captured in Recurring EBIT/UFCF").font = FONT_NOTE

    ws.cell(row=DCF_EV_CURR, column=1, value="Current Implied Enterprise Value").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EV_CURR, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EV_CURR, 3, f"=C{DCF_MKTCAP}+C{DCF_DEBT}+C{DCF_PREF}+C{DCF_NCI}-C{DCF_CASH}-C{DCF_EQ_INV}", FMT_EUR_M, bold=True)
    ws.cell(row=DCF_EV_CURR, column=4, value="Market Cap + Gross Debt + Pref + NCI - Cash - Non-Op Equity Inv").font = FONT_NOTE

    ws.cell(row=DCF_WACC_ROW, column=1, value="Discount Rate (WACC)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_WACC_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_WACC_ROW, 3, f"=WACC!C{WACC_OUT_ROW}", FMT_PCT_2, bold=True, link=True)
    ws.cell(row=DCF_WACC_ROW, column=4, value="Single-source link from WACC!C30").font = FONT_NOTE

    ws.cell(row=DCF_TAX_ROW, column=1, value="Normalized Marginal Tax Rate").font = FONT_FORMULA
    ws.cell(row=DCF_TAX_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TAX_ROW, 3, f"=WACC!C{WACC_TAX_ROW}", FMT_PCT, link=True)
    ws.cell(row=DCF_TAX_ROW, column=4, value="Linked from WACC!C14 (FY26E UFCF uses IS effective tax rate incl. surtax)").font = FONT_NOTE

    # Section 2: Terminal Valuation Parameters (Linked from Scenarios)
    style_banner(ws, 24, 8, "2. TERMINAL VALUATION PARAMETERS (LINKED FROM SCENARIOS)")
    style_headers(ws, 25, ["Parameter", "Units", "Value", "Notes / Validation Binding", "", "", "", ""])

    ws.cell(row=DCF_TG_BEAR_ROW, column=1, value="Terminal Growth Rate — Bear Case").font = FONT_FORMULA
    ws.cell(row=DCF_TG_BEAR_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TG_BEAR_ROW, 3, f"=Scenarios!C{SCEN_BEAR_HDR+2+10}", FMT_PCT_2, link=True)
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text=f"DCF!$C${DCF_TG_BEAR_ROW}")

    ws.cell(row=DCF_TG_BASE_ROW, column=1, value="Terminal Growth Rate — Base Case").font = FONT_FORMULA
    ws.cell(row=DCF_TG_BASE_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TG_BASE_ROW, 3, f"=Scenarios!C{SCEN_BASE_HDR+2+10}", FMT_PCT_2, link=True)
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text=f"DCF!$C${DCF_TG_BASE_ROW}")

    ws.cell(row=DCF_TG_BULL_ROW, column=1, value="Terminal Growth Rate — Bull Case").font = FONT_FORMULA
    ws.cell(row=DCF_TG_BULL_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TG_BULL_ROW, 3, f"=Scenarios!C{SCEN_BULL_HDR+2+10}", FMT_PCT_2, link=True)
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text=f"DCF!$C${DCF_TG_BULL_ROW}")

    ws.cell(row=DCF_TG_ACT_ROW, column=1, value="Active Terminal Growth Rate (g)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_TG_ACT_ROW, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TG_ACT_ROW, 3, f"=Scenarios!C{SCEN_ACT_TG}", FMT_PCT_2, bold=True, link=True, highlight=True)
    ws.cell(row=DCF_TG_ACT_ROW, column=4, value="Strictly < WACC and <= 3.5% nominal long-term global aviation growth").font = FONT_NOTE
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text=f"DCF!$C${DCF_TG_ACT_ROW}")

    ws.cell(row=DCF_EXIT_ACT_ROW, column=1, value="Active Exit EV/EBITDA Multiple (FY2030E)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EXIT_ACT_ROW, column=2, value="x").font = FONT_NOTE
    w_formula(ws, DCF_EXIT_ACT_ROW, 3, f"=Scenarios!C{SCEN_ACT_EXIT_M}", FMT_MULT, bold=True, link=True)
    ws.cell(row=DCF_EXIT_ACT_ROW, column=4, value="Cross-checked vs. 7-peer aerospace median LTM EV/EBITDA (17.8x)").font = FONT_NOTE

    # Section 3: 5-Year Unlevered Free Cash Flow Projections (Rows 33..46) — LIVE LINKS FROM 3-STATEMENT TABS
    style_banner(ws, 33, 8, "3. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (€M) — LIVE LINKS FROM STATEMENTS")
    style_headers(ws, 34, ["Line Item", "FY2025A", *PROJ_YEARS, "Source / Formula"])

    # Row 35: Revenue
    ws.cell(row=DCF_REV_ROW, column=1, value="Adjusted Revenue").font = FONT_FORMULA_BOLD
    w_formula(ws, DCF_REV_ROW, 2, f"='Income Statement'!F{IS_REV}", FMT_EUR_M, bold=True, link=True)
    for i, sc_idx in enumerate(PROJ_COLS):
        sc = get_column_letter(sc_idx)
        w_formula(ws, DCF_REV_ROW, 3 + i, f"='Income Statement'!{sc}{IS_REV}", FMT_EUR_M, bold=True, link=True)
    ws.cell(row=DCF_REV_ROW, column=8, value="Linked from Income Statement").font = FONT_NOTE

    # Row 36: Recurring Operating Income (EBIT)
    ws.cell(row=DCF_EBIT_ROW, column=1, value="Adjusted Recurring EBIT (SBC Expensed)").font = FONT_FORMULA_BOLD
    w_formula(ws, DCF_EBIT_ROW, 2, f"='Income Statement'!F{IS_EBIT}", FMT_EUR_M, bold=True, link=True)
    for i, sc_idx in enumerate(PROJ_COLS):
        sc = get_column_letter(sc_idx)
        w_formula(ws, DCF_EBIT_ROW, 3 + i, f"='Income Statement'!{sc}{IS_EBIT}", FMT_EUR_M, bold=True, link=True)
    ws.cell(row=DCF_EBIT_ROW, column=8, value="Linked from Income Statement (SBC retained as expense)").font = FONT_NOTE

    # Row 37: Cash Taxes on EBIT (uses Scenarios active ETR so FY26E captures €500M French surtax!)
    ws.cell(row=DCF_TAX_EXP_ROW, column=1, value="Less: Cash Taxes on EBIT").font = FONT_FORMULA
    w_formula(ws, DCF_TAX_EXP_ROW, 2, f"=B{DCF_EBIT_ROW}*'Income Statement'!F{IS_TAX_R}", FMT_EUR_M, link=True)
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        sc = get_column_letter(3 + i)
        w_formula(ws, DCF_TAX_EXP_ROW, col, f"={cl}{DCF_EBIT_ROW}*Scenarios!{sc}{SCEN_ACT_TAX_R}", FMT_EUR_M, link=True)
    ws.cell(row=DCF_TAX_EXP_ROW, column=8, value="Includes FY26E French surtax (31.5%), normalizes to 25.8%").font = FONT_NOTE

    # Row 38: NOPAT
    ws.cell(row=DCF_NOPAT_ROW, column=1, value="NOPAT (Net Operating Profit After Tax)").font = FONT_FORMULA_BOLD
    for col in range(2, 8):
        cl = get_column_letter(col)
        w_formula(ws, DCF_NOPAT_ROW, col, f"={cl}{DCF_EBIT_ROW}-{cl}{DCF_TAX_EXP_ROW}", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)

    # Row 39: D&A
    ws.cell(row=DCF_DA_ROW, column=1, value="Plus: Depreciation, Amortization & Provisions").font = FONT_FORMULA
    w_formula(ws, DCF_DA_ROW, 2, f"='Income Statement'!F{IS_DA}", FMT_EUR_M, link=True)
    for i, sc_idx in enumerate(PROJ_COLS):
        sc = get_column_letter(sc_idx)
        w_formula(ws, DCF_DA_ROW, 3 + i, f"='Income Statement'!{sc}{IS_DA}", FMT_EUR_M, link=True)

    # Row 40: Memo EBITDA
    ws.cell(row=DCF_EBITDA_ROW, column=1, value="Memo: Adjusted Operating EBITDA").font = FONT_NOTE
    for col in range(2, 8):
        cl = get_column_letter(col)
        w_formula(ws, DCF_EBITDA_ROW, col, f"={cl}{DCF_EBIT_ROW}+{cl}{DCF_DA_ROW}", FMT_EUR_M)

    # Row 41: CapEx (positive number deducted in UFCF formula; linked as negative of CF negative CapEx)
    ws.cell(row=DCF_CAPEX_ROW, column=1, value="Less: Total CapEx & Capitalized R&D").font = FONT_FORMULA
    w_formula(ws, DCF_CAPEX_ROW, 2, f"=-'Cash Flow Statement'!F{CF_CAPEX_TOT}", FMT_EUR_M, link=True)
    for i, sc_idx in enumerate(PROJ_COLS):
        sc = get_column_letter(sc_idx)
        w_formula(ws, DCF_CAPEX_ROW, 3 + i, f"=-'Cash Flow Statement'!{sc}{CF_CAPEX_TOT}", FMT_EUR_M, link=True)

    # Row 42: Change in NWC (positive = cash outflow; negative = cash inflow from advances/deferred rev)
    ws.cell(row=DCF_DNWC_ROW, column=1, value="Less: Increase / (Source) in Net Working Capital").font = FONT_FORMULA
    w_formula(ws, DCF_DNWC_ROW, 2, f"=-'Cash Flow Statement'!F{CF_WC_TOT}", FMT_EUR_M, link=True)
    for i, sc_idx in enumerate(PROJ_COLS):
        sc = get_column_letter(sc_idx)
        w_formula(ws, DCF_DNWC_ROW, 3 + i, f"=-'Cash Flow Statement'!{sc}{CF_WC_TOT}", FMT_EUR_M, link=True)
    ws.cell(row=DCF_DNWC_ROW, column=8, value="Negative = structural cash inflow from RPFH/Rafale advances").font = FONT_NOTE

    # Row 43: Unlevered Free Cash Flow (UFCF)
    ws.cell(row=DCF_UFCF_ROW, column=1, value="Unlevered Free Cash Flow (UFCF)").font = FONT_FORMULA_BOLD
    for col in range(2, 8):
        cl = get_column_letter(col)
        w_formula(ws, DCF_UFCF_ROW, col,
                  f"={cl}{DCF_NOPAT_ROW}+{cl}{DCF_DA_ROW}-{cl}{DCF_CAPEX_ROW}-{cl}{DCF_DNWC_ROW}",
                  FMT_EUR_M, bold=True, highlight=True, border=BORDER_TOTAL)

    # Row 44: Mid-Year Discount Period (t - 0.5)
    ws.cell(row=DCF_PERIOD_ROW, column=1, value="Discount Period (Mid-Year Convention, t - 0.5)").font = FONT_FORMULA
    for i in range(5):
        w_formula(ws, DCF_PERIOD_ROW, 3 + i, f"={i+1}-0.5", FMT_DEC_1)
    ws.cell(row=DCF_PERIOD_ROW, column=8, value="0.5, 1.5, 2.5, 3.5, 4.5").font = FONT_NOTE

    # Row 45: Mid-Year Discount Factor
    ws.cell(row=DCF_DF_ROW, column=1, value="Mid-Year Discount Factor").font = FONT_FORMULA
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        w_formula(ws, DCF_DF_ROW, col, f"=1/(1+$C${DCF_WACC_ROW})^{cl}{DCF_PERIOD_ROW}", FMT_DEC_4)

    # Row 46: PV of Explicit UFCF
    ws.cell(row=DCF_PV_UFCF_ROW, column=1, value="Present Value of Explicit UFCF").font = FONT_FORMULA_BOLD
    for i in range(5):
        col = 3 + i
        cl = get_column_letter(col)
        w_formula(ws, DCF_PV_UFCF_ROW, col, f"={cl}{DCF_UFCF_ROW}*{cl}{DCF_DF_ROW}", FMT_EUR_M, bold=True)

    # Section 4: Perpetuity Growth Terminal Value & Enterprise-to-Equity Bridge (Rows 49..66)
    style_banner(ws, 49, 8, "4. PERPETUITY GROWTH TERMINAL VALUE & EQUITY BRIDGE (PRIMARY DCF)")
    style_headers(ws, 50, ["Valuation Component", "Units", "Value", "Methodology / Formula Basis", "", "", "", ""])

    ws.cell(row=DCF_TERM_UFCF, column=1, value="Terminal Year (FY2030E) Unlevered FCF").font = FONT_FORMULA
    ws.cell(row=DCF_TERM_UFCF, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_TERM_UFCF, 3, f"=G{DCF_UFCF_ROW}", FMT_EUR_M)

    ws.cell(row=DCF_TERM_G, column=1, value="Active Terminal Growth Rate (g)").font = FONT_FORMULA
    ws.cell(row=DCF_TERM_G, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TERM_G, 3, f"=C{DCF_TG_ACT_ROW}", FMT_PCT_2)

    ws.cell(row=DCF_UNDISC_TV, column=1, value="Undiscounted Terminal Value (Gordon Growth)").font = FONT_FORMULA
    ws.cell(row=DCF_UNDISC_TV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_UNDISC_TV, 3, f"=C{DCF_TERM_UFCF}*(1+C{DCF_TERM_G})/($C${DCF_WACC_ROW}-C{DCF_TERM_G})", FMT_EUR_M)
    ws.cell(row=DCF_UNDISC_TV, column=4, value="UFCF_5 * (1 + g) / (WACC - g) valued at mid-year N - 0.5").font = FONT_NOTE

    ws.cell(row=DCF_TERM_DF, column=1, value="Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)").font = FONT_FORMULA
    ws.cell(row=DCF_TERM_DF, column=2, value="x").font = FONT_NOTE
    w_formula(ws, DCF_TERM_DF, 3, f"=1/(1+$C${DCF_WACC_ROW})^$G${DCF_PERIOD_ROW}", FMT_DEC_4)
    ws.cell(row=DCF_TERM_DF, column=4, value="1 / (1 + WACC)^4.5 — consistent with mid-year perpetuity stream").font = FONT_NOTE

    ws.cell(row=DCF_PV_TV, column=1, value="Present Value of Terminal Value (Perpetuity)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_PV_TV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_PV_TV, 3, f"=C{DCF_UNDISC_TV}*C{DCF_TERM_DF}", FMT_EUR_M, bold=True)
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text=f"DCF!$C${DCF_PV_TV}")

    ws.cell(row=DCF_SUM_PV_UFCF, column=1, value="Sum of PV of Explicit 5Y UFCFs (FY2026E–FY2030E)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_SUM_PV_UFCF, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_SUM_PV_UFCF, 3, f"=SUM(C{DCF_PV_UFCF_ROW}:G{DCF_PV_UFCF_ROW})", FMT_EUR_M, bold=True)

    ws.cell(row=DCF_IMP_EV, column=1, value="Implied Enterprise Value (Perpetuity Growth)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_IMP_EV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_IMP_EV, 3, f"=C{DCF_SUM_PV_UFCF}+C{DCF_PV_TV}", FMT_EUR_M, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text=f"DCF!$C${DCF_IMP_EV}")

    ws.cell(row=DCF_TV_PCT, column=1, value="Memo: PV of Terminal Value % of Enterprise Value").font = FONT_NOTE
    ws.cell(row=DCF_TV_PCT, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_TV_PCT, 3, f"=C{DCF_PV_TV}/C{DCF_IMP_EV}", FMT_PCT)
    ws.cell(row=DCF_TV_PCT, column=4, value="Long-duration aerospace cycle (~81% TV weight); cross-checked vs Exit Multiple & Comps").font = FONT_NOTE

    # Equity Bridge
    bridge_lines = [
        (DCF_BR_DEBT, "Less: Total Gross Debt", f"=-C{DCF_DEBT}"),
        (DCF_BR_PREF, "Less: Preferred Stock", f"=-C{DCF_PREF}"),
        (DCF_BR_NCI, "Less: Non-Controlling Interest", f"=-C{DCF_NCI}"),
        (DCF_BR_CASH, "Plus: Cash & Cash Equivalents", f"=C{DCF_CASH}"),
        (DCF_BR_EQINV, "Plus: Non-Operating Equity Investments", f"=C{DCF_EQ_INV}"),
    ]
    for r, label, form in bridge_lines:
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA
        ws.cell(row=r, column=2, value="€M").font = FONT_NOTE
        w_formula(ws, r, 3, form, FMT_EUR_M)

    ws.cell(row=DCF_IMP_EQ, column=1, value="Implied Equity Value (Perpetuity Growth)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_IMP_EQ, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_IMP_EQ, 3, f"=C{DCF_IMP_EV}+SUM(C{DCF_BR_DEBT}:C{DCF_BR_EQINV})", FMT_EUR_M, bold=True, border=BORDER_SUBTOTAL)

    ws.cell(row=DCF_IMP_PRICE, column=1, value="Implied Share Price — DCF Perpetuity Growth").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_IMP_PRICE, column=2, value="€").font = FONT_NOTE
    w_formula(ws, DCF_IMP_PRICE, 3, f"=C{DCF_IMP_EQ}/C{DCF_DILUTED_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=DCF_IMP_PRICE, column=4, value="Implied Equity Value / Fully Diluted Shares (416.04M)").font = FONT_NOTE

    ws.cell(row=DCF_UPSIDE, column=1, value="Implied Upside / (Downside) vs. Current Price").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_UPSIDE, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_UPSIDE, 3, f"=C{DCF_IMP_PRICE}/C{DCF_PRICE_ROW}-1", FMT_PCT, bold=True)

    # Section 5: Exit Multiple Terminal Value Cross-Check (Strict End-of-Year N=5.0 Discounting!)
    style_banner(ws, 69, 8, "5. EXIT MULTIPLE TERMINAL VALUE CROSS-CHECK (STRICT END-OF-YEAR N = 5.0 DISCOUNTING)")
    ws.cell(row=DCF_EM_EBITDA, column=1, value="Terminal Year (FY2030E) Adjusted Operating EBITDA").font = FONT_FORMULA
    ws.cell(row=DCF_EM_EBITDA, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EM_EBITDA, 3, f"=G{DCF_EBITDA_ROW}", FMT_EUR_M)

    ws.cell(row=DCF_EM_MULT, column=1, value="Applied Exit EV/EBITDA Multiple").font = FONT_FORMULA
    ws.cell(row=DCF_EM_MULT, column=2, value="x").font = FONT_NOTE
    w_formula(ws, DCF_EM_MULT, 3, f"=C{DCF_EXIT_ACT_ROW}", FMT_MULT)

    ws.cell(row=DCF_EM_UNDISC_TV, column=1, value="Undiscounted Terminal Value (Exit Multiple)").font = FONT_FORMULA
    ws.cell(row=DCF_EM_UNDISC_TV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EM_UNDISC_TV, 3, f"=C{DCF_EM_EBITDA}*C{DCF_EM_MULT}", FMT_EUR_M)

    ws.cell(row=DCF_EM_DF, column=1, value="Terminal Discount Factor (End-of-Year N = 5.0)").font = FONT_FORMULA
    ws.cell(row=DCF_EM_DF, column=2, value="x").font = FONT_NOTE
    w_formula(ws, DCF_EM_DF, 3, f"=1/(1+$C${DCF_WACC_ROW})^($G${DCF_PERIOD_ROW}+0.5)", FMT_DEC_4)
    ws.cell(row=DCF_EM_DF, column=4, value="Strictly (1 + WACC)^5.0 — NEVER N - 0.5 for exit multiple TV").font = FONT_NOTE

    ws.cell(row=DCF_EM_PV_TV, column=1, value="Present Value of Exit Multiple Terminal Value").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EM_PV_TV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EM_PV_TV, 3, f"=C{DCF_EM_UNDISC_TV}*C{DCF_EM_DF}", FMT_EUR_M, bold=True)

    ws.cell(row=DCF_EM_EV, column=1, value="Implied Enterprise Value (Exit Multiple Method)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EM_EV, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EM_EV, 3, f"=C{DCF_SUM_PV_UFCF}+C{DCF_EM_PV_TV}", FMT_EUR_M, bold=True)

    ws.cell(row=DCF_EM_EQ, column=1, value="Implied Equity Value (Exit Multiple Method)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EM_EQ, column=2, value="€M").font = FONT_NOTE
    w_formula(ws, DCF_EM_EQ, 3, f"=C{DCF_EM_EV}+SUM(C{DCF_BR_DEBT}:C{DCF_BR_EQINV})", FMT_EUR_M, bold=True)

    ws.cell(row=DCF_EM_PRICE, column=1, value="Implied Share Price — DCF Exit Multiple").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_EM_PRICE, column=2, value="€").font = FONT_NOTE
    w_formula(ws, DCF_EM_PRICE, 3, f"=C{DCF_EM_EQ}/C{DCF_DILUTED_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    ws.cell(row=DCF_EM_UPSIDE, column=1, value="Implied Upside / (Downside) — Exit Multiple").font = FONT_FORMULA
    ws.cell(row=DCF_EM_UPSIDE, column=2, value="%").font = FONT_NOTE
    w_formula(ws, DCF_EM_UPSIDE, 3, f"=C{DCF_EM_PRICE}/C{DCF_PRICE_ROW}-1", FMT_PCT)

    ws.cell(row=DCF_BLENDED_PRICE, column=1, value="Blended DCF Share Price (50% Perpetuity / 50% Exit Multiple)").font = FONT_FORMULA_BOLD
    ws.cell(row=DCF_BLENDED_PRICE, column=2, value="€").font = FONT_NOTE
    w_formula(ws, DCF_BLENDED_PRICE, 3, f"=0.5*C{DCF_IMP_PRICE}+0.5*C{DCF_EM_PRICE}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=DCF_BLENDED_PRICE, column=4, value="Balances conservative perpetuity floor with aerospace oligopoly exit multiple").font = FONT_NOTE

    # Section 6: Live-Formula 5x5 Sensitivity Tables (SUMPRODUCT — NO What-If Data Tables!)
    # 6A: WACC x Terminal Growth (Rows 82..88)
    S1_BANNER = 82
    S1_HDR = 83
    style_banner(ws, S1_BANNER, 8, "6A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (€) — WACC vs. TERMINAL GROWTH (PERPETUITY)")
    ws.cell(row=S1_HDR, column=2, value="WACC \\ Terminal g").font = FONT_COL_HEADER
    ws.cell(row=S1_HDR, column=2).fill = FILL_SUBHEADER
    ws.cell(row=S1_HDR, column=2).border = BORDER_CELL

    # Terminal growth axis steps: -0.50%, -0.25%, 0%, +0.25%, +0.50% centered on active C29
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        expr = f"=$C${DCF_TG_ACT_ROW}" if gs == 0 else f"=$C${DCF_TG_ACT_ROW}{gs:+.4f}"
        c = w_formula(ws, S1_HDR, col, expr, FMT_PCT_2, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    for i, ws_step in enumerate(w_steps):
        r = S1_HDR + 1 + i
        w_expr = f"=$C${DCF_WACC_ROW}" if ws_step == 0 else f"=$C${DCF_WACC_ROW}{ws_step:+.4f}"
        wc = w_formula(ws, r, 2, w_expr, FMT_PCT_2, bold=True, border=BORDER_CELL)
        wc.fill = FILL_SUBHEADER
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($B{r}<={cl}${S1_HDR},"NM",'
                f'(SUMPRODUCT($C${DCF_UFCF_ROW}:$G${DCF_UFCF_ROW},1/(1+$B{r})^$C${DCF_PERIOD_ROW}:$G${DCF_PERIOD_ROW})'
                f'+($G${DCF_UFCF_ROW}*(1+{cl}${S1_HDR})/($B{r}-{cl}${S1_HDR}))/(1+$B{r})^$G${DCF_PERIOD_ROW}'
                f'+SUM($C${DCF_BR_DEBT}:$C${DCF_BR_EQINV}))/$C${DCF_DILUTED_SH})'
            )
            is_center = (i == 2 and j == 2)
            w_formula(ws, r, col, formula, FMT_PRICE, bold=is_center, highlight=is_center, border=BORDER_CELL)
    ws.cell(row=S1_HDR + 3, column=8, value="<- Center cell (E86) matches C65 identically").font = FONT_NOTE

    # 6B: WACC x Exit EV/EBITDA Multiple (Rows 91..97)
    S2_BANNER = 91
    S2_HDR = 92
    style_banner(ws, S2_BANNER, 8, "6B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (€) — WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws.cell(row=S2_HDR, column=2, value="WACC \\ Exit Multiple").font = FONT_COL_HEADER
    ws.cell(row=S2_HDR, column=2).fill = FILL_SUBHEADER
    ws.cell(row=S2_HDR, column=2).border = BORDER_CELL

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        expr = f"=$C${DCF_EXIT_ACT_ROW}" if ms == 0 else f"=$C${DCF_EXIT_ACT_ROW}{ms:+.1f}"
        c = w_formula(ws, S2_HDR, col, expr, FMT_MULT, bold=True, border=BORDER_CELL)
        c.fill = FILL_SUBHEADER

    for i, ws_step in enumerate(w_steps):
        r = S2_HDR + 1 + i
        w_expr = f"=$C${DCF_WACC_ROW}" if ws_step == 0 else f"=$C${DCF_WACC_ROW}{ws_step:+.4f}"
        wc = w_formula(ws, r, 2, w_expr, FMT_PCT_2, bold=True, border=BORDER_CELL)
        wc.fill = FILL_SUBHEADER
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Strictly end-of-year N = 5.0 ($G$44 + 0.5) for exit multiple TV!
            formula = (
                f'=(SUMPRODUCT($C${DCF_UFCF_ROW}:$G${DCF_UFCF_ROW},1/(1+$B{r})^$C${DCF_PERIOD_ROW}:$G${DCF_PERIOD_ROW})'
                f'+($G${DCF_EBITDA_ROW}*{cl}${S2_HDR})/(1+$B{r})^($G${DCF_PERIOD_ROW}+0.5)'
                f'+SUM($C${DCF_BR_DEBT}:$C${DCF_BR_EQINV}))/$C${DCF_DILUTED_SH}'
            )
            is_center = (i == 2 and j == 2)
            w_formula(ws, r, col, formula, FMT_PRICE, bold=is_center, highlight=is_center, border=BORDER_CELL)
    ws.cell(row=S2_HDR + 3, column=8, value="<- Center cell (E95) matches C77 identically").font = FONT_NOTE

    set_widths(ws, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 42})


def build_comps_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 13, "SAFRAN SA (SAF.PA) — COMPARABLE COMPANY TRADING ANALYSIS (ALL FIGURES IN EUR)", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="Source: S&P Global Market Intelligence / StockAnalysis (as of Nov 25–27, 2026); FX: ECB Nov 27, 2026 (EUR/USD 1.0957)").font = FONT_NOTE

    # FX reference block (Row 4)
    ws.cell(row=4, column=1, value="ECB Reference FX Rate (Nov 27, 2026): EUR / USD").font = FONT_FORMULA_BOLD
    w_input(ws, 4, 2, 1.0957, FMT_DEC_4, "Source: ECB Euro Foreign Exchange Reference Rate, Nov 27, 2026 (1 EUR = 1.0957 USD)")

    style_banner(ws, 6, 13, "1. GLOBAL AEROSPACE, PROPULSION & DEFENSE PEER GROUP (€M)")
    headers = [
        "Company", "Ticker", "Market Cap (€M)", "Net Debt (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "LTM EBITDA (€M)", "EBITDA Margin", "3Y Rev CAGR (Cons.)",
        "LTM EV/Rev", "LTM EV/EBITDA", "Fwd P/E (NTM)", "EV/EBIT (LTM)"
    ]
    style_headers(ws, 7, headers)

    # Verified peer data from StockAnalysis / S&P Global Market Intelligence (Nov 25-27, 2026)
    # USD peers converted to EUR via formula dividing by $B$4! EUR peers entered directly in €M.
    # Tuple: (Name, Ticker, is_usd, MktCap_orig, NetDebt_orig, Rev_orig, EBITDA_orig, Rev3Y_CAGR, FwdPE, EBIT_orig)
    peers = [
        ("GE Aerospace", "GE (NYSE)", True, 328640.0, 10780.0, 52580.0, 11620.0, 0.1062, 35.82, 10350.0),
        ("RTX Corporation", "RTX (NYSE)", True, 264750.0, 29700.0, 95990.0, 16960.0, 0.0849, 25.27, 12580.0),
        ("Rolls-Royce Holdings", "RR.L / RYCEY", True, 131180.0, -2730.0, 30740.0, 6760.0, 0.1000, 26.49, 6370.0),
        ("MTU Aero Engines", "MTX.DE (XETRA)", False, 18820.0, 1100.0, 9520.0, 1430.0, 0.1024, 16.98, 1150.0),
        ("Howmet Aerospace", "HWM (NYSE)", True, 83930.0, 4120.0, 9730.0, 3060.0, 0.1656, 33.38, 2730.0),
        ("TransDigm Group", "TDG (NYSE)", True, 62820.0, 32560.0, 10560.0, 5360.0, 0.0990, 23.92, 4910.0),
        ("Thales SA", "HO.PA (EPA)", False, 48040.0, 530.0, 22820.0, 3070.0, 0.0860, 19.47, 2370.0),
    ]

    p_start = 8
    p_end = p_start + len(peers) - 1  # 14
    for idx, (name, tkr, is_usd, mc, nd, rev, ebitda, r_cagr, fpe, ebit) in enumerate(peers):
        r = p_start + idx
        ws.cell(row=r, column=1, value=name).font = FONT_FORMULA
        ws.cell(row=r, column=2, value=tkr).font = FONT_NOTE
        src_note = f"Source: S&P Global MI / StockAnalysis (Nov 25–27, 2026){' converted at ECB 1.0957' if is_usd else ''}"
        if is_usd:
            w_formula(ws, r, 3, f"={mc}/$B$4", FMT_EUR_INT)
            w_formula(ws, r, 4, f"={nd}/$B$4", FMT_EUR_INT)
            w_formula(ws, r, 6, f"={rev}/$B$4", FMT_EUR_INT)
            w_formula(ws, r, 7, f"={ebitda}/$B$4", FMT_EUR_INT)
            ebit_expr = f"({ebit}/$B$4)"
        else:
            w_input(ws, r, 3, mc, FMT_EUR_INT, src_note)
            w_input(ws, r, 4, nd, FMT_EUR_INT, src_note)
            w_input(ws, r, 6, rev, FMT_EUR_INT, src_note)
            w_input(ws, r, 7, ebitda, FMT_EUR_INT, src_note)
            ebit_expr = f"{ebit}"
        # EV = MktCap + Net Debt
        w_formula(ws, r, 5, f"=C{r}+D{r}", FMT_EUR_INT, bold=True)
        # EBITDA Margin
        w_formula(ws, r, 8, f"=IFERROR(G{r}/F{r},\"NM\")", FMT_PCT)
        # 3Y Rev CAGR
        w_input(ws, r, 9, r_cagr, FMT_PCT, src_note)
        # LTM EV/Rev
        w_formula(ws, r, 10, f"=IFERROR(E{r}/F{r},\"NM\")", FMT_MULT)
        # LTM EV/EBITDA
        w_formula(ws, r, 11, f"=IFERROR(E{r}/G{r},\"NM\")", FMT_MULT)
        # Fwd P/E
        w_input(ws, r, 12, fpe, FMT_MULT, src_note)
        # LTM EV/EBIT
        w_formula(ws, r, 13, f"=IFERROR(E{r}/{ebit_expr},\"NM\")", FMT_MULT)

    # Mandatory Statistical Summary (Rows 16..20: Max, 75th, Median, 25th, Min)
    stat_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE_75"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE_25"),
        (20, "Minimum", "MIN"),
    ]
    for r, label, func in stat_rows:
        is_med = (func == "MEDIAN")
        ws.cell(row=r, column=1, value=label).font = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        ws.cell(row=r, column=2, value="Peer Stat").font = FONT_NOTE
        for col, fmt in [(3, FMT_EUR_INT), (4, FMT_EUR_INT), (5, FMT_EUR_INT), (6, FMT_EUR_INT), (7, FMT_EUR_INT),
                         (8, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}${p_start}:{cl}${p_end}"
            if func == "PERCENTILE_75":
                form = f"=IFERROR(PERCENTILE({rng},0.75),\"NM\")"
            elif func == "PERCENTILE_25":
                form = f"=IFERROR(PERCENTILE({rng},0.25),\"NM\")"
            else:
                form = f"=IFERROR({func}({rng}),\"NM\")"
            w_formula(ws, r, col, form, fmt, bold=is_med, highlight=is_med, border=(BORDER_SUBTOTAL if is_med else None))

    # Safran Target Comparison Row (Row 22 — Live linked to FY2026E & DCF!)
    r_saf = 22
    ws.cell(row=r_saf, column=1, value="Safran SA (FY2026E Base — Current Price €305.10)").font = FONT_FORMULA_BOLD
    ws.cell(row=r_saf, column=2, value="SAF.PA").font = FONT_FORMULA_BOLD
    w_formula(ws, r_saf, 3, f"=DCF!C{DCF_MKTCAP}", FMT_EUR_INT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 4, f"=DCF!C{DCF_DEBT}+DCF!C{DCF_NCI}-DCF!C{DCF_CASH}", FMT_EUR_INT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 5, f"=DCF!C{DCF_EV_CURR}", FMT_EUR_INT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 6, f"='Income Statement'!G{IS_REV}", FMT_EUR_INT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 7, f"='Income Statement'!G{IS_EBITDA}", FMT_EUR_INT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 8, f"=G{r_saf}/F{r_saf}", FMT_PCT, bold=True, highlight=True)
    w_formula(ws, r_saf, 9, f"=('Income Statement'!J{IS_REV}/'Income Statement'!G{IS_REV})^(1/3)-1", FMT_PCT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 10, f"=E{r_saf}/F{r_saf}", FMT_MULT, bold=True, highlight=True)
    w_formula(ws, r_saf, 11, f"=E{r_saf}/G{r_saf}", FMT_MULT, bold=True, highlight=True)
    w_formula(ws, r_saf, 12, f"=DCF!C{DCF_PRICE_ROW}/'Income Statement'!H{IS_EPS}", FMT_MULT, bold=True, link=True, highlight=True)
    w_formula(ws, r_saf, 13, f"=E{r_saf}/'Income Statement'!G{IS_EBIT}", FMT_MULT, bold=True, link=True, highlight=True)

    # Section 2: Implied Valuation Range for Safran from Trading Comps (Rows 25..31)
    style_banner(ws, 25, 13, "2. IMPLIED SAFRAN VALUATION FROM PEER MULTIPLES (APPLIED TO FY2027E NTM METRICS)")
    style_headers(ws, 26, ["Methodology", "Safran FY27E Metric", "Applied Low", "Applied Base", "Applied High",
                           "Implied EV Low", "Implied EV Base", "Implied EV High",
                           "Price Low (€)", "Price Base (€)", "Price High (€)", "Basis / Justification", ""])

    # Row 27: NTM EV/EBITDA (Apply conservative 15.0x / 16.5x / 18.0x — anchored slightly below 17.6x LTM peer median to reflect NTM forward basis)
    ws.cell(row=27, column=1, value="Peer NTM EV/EBITDA (FY2027E EBITDA)").font = FONT_FORMULA_BOLD
    w_formula(ws, 27, 2, f"='Income Statement'!H{IS_EBITDA}", FMT_EUR_INT, link=True)
    w_formula(ws, 27, 3, "=K19-0.5", FMT_MULT)  # ~25th pctile (~15.1x)
    w_formula(ws, 27, 4, "=K18-1.0", FMT_MULT)  # Median less 1.0x NTM forward step (~16.6x)
    w_formula(ws, 27, 5, "=K18+0.5", FMT_MULT)  # Median + 0.5x (~18.1x; still well below GE 29.2x / HWM 28.8x)
    for idx, m_col in enumerate([3, 4, 5]):
        mc = get_column_letter(m_col)
        ev_col = 6 + idx
        px_col = 9 + idx
        ev_c = get_column_letter(ev_col)
        w_formula(ws, 27, ev_col, f"=$B27*{mc}27", FMT_EUR_INT)
        w_formula(ws, 27, px_col,
                  f"=({ev_c}27+SUM(DCF!$C${DCF_BR_DEBT}:DCF!$C${DCF_BR_EQINV}))/DCF!$C${DCF_DILUTED_SH}",
                  FMT_PRICE, bold=(idx == 1), highlight=(idx == 1))
    ws.cell(row=27, column=12, value="Anchored to Peer Median LTM (17.8x) less 1.0x NTM forward step").font = FONT_NOTE

    # Row 28: Forward P/E (FY2027E Adjusted Diluted EPS, post-French surtax normalization!)
    ws.cell(row=28, column=1, value="Peer Forward P/E (FY2027E Adjusted EPS)").font = FONT_FORMULA_BOLD
    w_formula(ws, 28, 2, f"='Income Statement'!H{IS_EPS}", FMT_PRICE, link=True)
    w_formula(ws, 28, 3, "=L19", FMT_MULT)  # 25th pctile (~21.7x)
    w_formula(ws, 28, 4, "=L18", FMT_MULT)  # Peer Median (~25.3x)
    w_formula(ws, 28, 5, "=L17", FMT_MULT)  # 75th pctile (~29.9x)
    for idx, m_col in enumerate([3, 4, 5]):
        mc = get_column_letter(m_col)
        ev_col = 6 + idx
        px_col = 9 + idx
        w_formula(ws, 28, ev_col, f"=$B28*{mc}28*DCF!$C${DCF_DILUTED_SH}-SUM(DCF!$C${DCF_BR_DEBT}:DCF!$C${DCF_BR_EQINV})", FMT_EUR_INT)
        w_formula(ws, 28, px_col, f"=$B28*{mc}28", FMT_PRICE, bold=(idx == 1), highlight=(idx == 1))
    ws.cell(row=28, column=12, value="Peer 25th / Median / 75th Forward P/E applied to normalized FY27E EPS").font = FONT_NOTE

    set_widths(ws, {1: 36, 2: 15, 3: 14, 4: 13, 5: 15, 6: 14, 7: 14, 8: 13, 9: 13, 10: 12, 11: 13, 12: 36, 13: 13})


def build_valuation_summary(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    style_banner(ws, 1, 8, "SAFRAN SA (SAF.PA) — VALUATION SUMMARY, 12-MONTH PRICE TARGET & FOOTBALL FIELD", font=FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%").font = FONT_NOTE

    # Section 1: Multi-Methodology Valuation Summary & Football Field Table (Rows 4..14)
    style_banner(ws, 4, 8, "1. VALUATION RECONCILIATION & 12-MONTH PRICE TARGET BUILD (€/SHARE)")
    style_headers(ws, 5, ["Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted Base (€)", "Implied Upside", "Basis / Notes"])

    # Rows 6..11
    # Row 6: DCF Perpetuity Growth (Low = WACC+50bps/g-25bps -> D87; Base = C65; High = WACC-50bps/g+25bps -> F85)
    ws.cell(row=6, column=1, value="DCF — Perpetuity Growth (5Y Mid-Year)").font = FONT_FORMULA
    w_formula(ws, 6, 2, "=DCF!D87", FMT_PRICE, link=True)
    w_formula(ws, 6, 3, f"=DCF!C{DCF_IMP_PRICE}", FMT_PRICE, link=True)
    w_formula(ws, 6, 4, "=DCF!F85", FMT_PRICE, link=True)
    w_input(ws, 6, 5, 0.30, FMT_PCT, "30% weight on conservative Perpetuity Growth DCF [ASSUMPTION]")
    w_formula(ws, 6, 6, "=C6*E6", FMT_PRICE)
    w_formula(ws, 6, 7, f"=C6/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=6, column=8, value="WACC 7.96% (±50bps), g 3.00% (±25bps)").font = FONT_NOTE

    # Row 7: DCF Exit Multiple (Low = WACC+50bps/Mult-1x -> D96; Base = C77; High = WACC-50bps/Mult+1x -> F94)
    ws.cell(row=7, column=1, value="DCF — Exit EV/EBITDA Multiple (EOY N=5.0)").font = FONT_FORMULA
    w_formula(ws, 7, 2, "=DCF!D96", FMT_PRICE, link=True)
    w_formula(ws, 7, 3, f"=DCF!C{DCF_EM_PRICE}", FMT_PRICE, link=True)
    w_formula(ws, 7, 4, "=DCF!F94", FMT_PRICE, link=True)
    w_input(ws, 7, 5, 0.30, FMT_PCT, "30% weight on Exit Multiple DCF capturing long-tail LEAP value [ASSUMPTION]")
    w_formula(ws, 7, 6, "=C7*E7", FMT_PRICE)
    w_formula(ws, 7, 7, f"=C7/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=7, column=8, value="FY30E EBITDA * 16.5x (±1.0x), discounted at (1+WACC)^5.0").font = FONT_NOTE

    # Row 8: Trading Comps — NTM EV/EBITDA
    ws.cell(row=8, column=1, value="Trading Comps — FY2027E EV/EBITDA").font = FONT_FORMULA
    w_formula(ws, 8, 2, "='Comparable Companies'!I27", FMT_PRICE, link=True)
    w_formula(ws, 8, 3, "='Comparable Companies'!J27", FMT_PRICE, link=True)
    w_formula(ws, 8, 4, "='Comparable Companies'!K27", FMT_PRICE, link=True)
    w_input(ws, 8, 5, 0.25, FMT_PCT, "25% weight on Aerospace Peer NTM EV/EBITDA [ASSUMPTION]")
    w_formula(ws, 8, 6, "=C8*E8", FMT_PRICE)
    w_formula(ws, 8, 7, f"=C8/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=8, column=8, value="16.1x – 16.8x – 18.3x FY27E EBITDA (7 global peers)").font = FONT_NOTE

    # Row 9: Trading Comps — Forward P/E
    ws.cell(row=9, column=1, value="Trading Comps — FY2027E Forward P/E").font = FONT_FORMULA
    w_formula(ws, 9, 2, "='Comparable Companies'!I28", FMT_PRICE, link=True)
    w_formula(ws, 9, 3, "='Comparable Companies'!J28", FMT_PRICE, link=True)
    w_formula(ws, 9, 4, "='Comparable Companies'!K28", FMT_PRICE, link=True)
    w_input(ws, 9, 5, 0.15, FMT_PCT, "15% weight on Aerospace Peer Forward P/E [ASSUMPTION]")
    w_formula(ws, 9, 6, "=C9*E9", FMT_PRICE)
    w_formula(ws, 9, 7, f"=C9/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=9, column=8, value="21.7x – 25.3x – 29.9x normalized FY27E Adj. EPS").font = FONT_NOTE

    # Row 10: 52-Week Trading Range (Reference only, 0% weight)
    ws.cell(row=10, column=1, value="Memo: 52-Week Trading Range (Reference Only)").font = FONT_NOTE
    w_input(ws, 10, 2, 262.60, FMT_PRICE, "Source: StockInvest / Coindataflow 52W low Nov 2026")
    w_formula(ws, 10, 3, f"=DCF!C{DCF_PRICE_ROW}", FMT_PRICE, link=True)
    w_input(ws, 10, 4, 366.50, FMT_PRICE, "Source: StockInvest / Coindataflow 52W high Aug 2026")
    w_input(ws, 10, 5, 0.00, FMT_PCT, "Reference only (0% weight)")
    w_formula(ws, 10, 6, "=C10*E10", FMT_PRICE)
    w_formula(ws, 10, 7, f"=C10/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=10, column=8, value="Market trading range (0% weight)").font = FONT_NOTE

    # Row 11: Street Consensus Target Range (Reference only, 0% weight)
    ws.cell(row=11, column=1, value="Memo: Street Consensus Targets (22 Analysts, Ref Only)").font = FONT_NOTE
    w_input(ws, 11, 2, 300.00, FMT_PRICE, "Source: NAGA / S&P Global MI Nov 2026 low target")
    w_input(ws, 11, 3, 357.59, FMT_PRICE, "Source: S&P Global MI / StockAnalysis Nov 26, 2026 avg target (€357.59)")
    w_input(ws, 11, 4, 410.00, FMT_PRICE, "Source: NAGA / S&P Global MI Nov 2026 high target")
    w_input(ws, 11, 5, 0.00, FMT_PCT, "Reference only (0% weight)")
    w_formula(ws, 11, 6, "=C11*E11", FMT_PRICE)
    w_formula(ws, 11, 7, f"=C11/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT)
    ws.cell(row=11, column=8, value="External Street benchmark (0% weight; M&A precedents 0% — M&A unlikely)").font = FONT_NOTE

    # Row 12: Blended 12-Month Price Target
    ws.cell(row=12, column=1, value="BLENDED 12-MONTH PRICE TARGET (UNROUNDED)").font = FONT_FORMULA_BOLD
    w_formula(ws, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", FMT_PRICE, bold=True, border=BORDER_TOTAL)
    w_formula(ws, 12, 3, "=SUM(F6:F11)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    w_formula(ws, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", FMT_PRICE, bold=True, border=BORDER_TOTAL)
    w_formula(ws, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    w_formula(ws, 12, 6, "=SUM(F6:F11)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    w_formula(ws, 12, 7, f"=C12/DCF!$C${DCF_PRICE_ROW}-1", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=12, column=8, value="60% DCF (30% Perp + 30% Exit Mult) / 40% Peer Comps").font = FONT_NOTE

    # Row 14-17: Headline Rating Box
    style_banner(ws, 14, 8, "2. INVESTMENT RECOMMENDATION SUMMARY (STANDARDIZED BUY / HOLD / SELL)")
    ws.cell(row=15, column=1, value="Current Share Price (Nov 27, 2026 Close)").font = FONT_FORMULA
    w_formula(ws, 15, 3, f"=DCF!C{DCF_PRICE_ROW}", FMT_PRICE, bold=True, link=True)

    ws.cell(row=16, column=1, value="12-Month Target Price (Rounded to Nearest €5)").font = FONT_FORMULA_BOLD
    w_formula(ws, 16, 3, "=ROUND(C12/5,0)*5", FMT_PRICE, bold=True, highlight=True)
    ws.cell(row=16, column=4, value="Implied Price Return:").font = FONT_FORMULA_BOLD
    w_formula(ws, 16, 5, f"=C16/C15-1", FMT_PCT, bold=True, highlight=True)

    ws.cell(row=17, column=1, value="Standardized Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)").font = FONT_FORMULA_BOLD
    rating_c = w_formula(ws, 17, 3, '=IF(E16>=0.15,"BUY",IF(E16<=-0.10,"SELL","HOLD"))', "@", bold=True, highlight=True, border=BORDER_TOTAL)
    rating_c.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=17, column=4, value="FY26E Div Yield:").font = FONT_NOTE
    w_formula(ws, 17, 5, f"='Income Statement'!G{IS_DPS}/C15", FMT_PCT, link=True)

    # Section 3: Probability-Weighted Bear / Base / Bull Scenario Cross-Check (Rows 20..26)
    style_banner(ws, 20, 8, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL)")
    style_headers(ws, 21, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "Implied Target (€)", "Weighted Contrib. (€)", "Upside vs. Current", "Key Drivers"])

    # Note: Bear/Base/Bull implied targets reflect exact model outputs when toggling Case=1/2/3 (verified post-recalc!)
    # Base links live to C12; Bear and Bull use documented scenario-toggle snapshots updated/verified against Case=1 and Case=3
    ws.cell(row=22, column=1, value="Bear Case (Case = 1)").font = FONT_FORMULA
    w_input(ws, 22, 2, 0.20, FMT_PCT, "20% downside probability [ASSUMPTION]")
    w_input(ws, 22, 3, 0.0629, FMT_PCT, "Bear Case 5Y Revenue CAGR (verified via Case=1 toggle) [ASSUMPTION]")
    w_input(ws, 22, 4, 0.178, FMT_PCT, "Bear Case FY30E EBIT margin [ASSUMPTION]")
    w_input(ws, 22, 5, 267.76, FMT_PRICE, "Bear Case blended implied value (verified via Case=1 toggle) [ASSUMPTION]")
    w_formula(ws, 22, 6, "=B22*E22", FMT_PRICE)
    w_formula(ws, 22, 7, "=E22/$C$15-1", FMT_PCT)
    ws.cell(row=22, column=8, value="Traffic slowdown, extended French surtax, 14.5x exit").font = FONT_NOTE

    ws.cell(row=23, column=1, value="Base Case (Case = 2)").font = FONT_FORMULA_BOLD
    w_input(ws, 23, 2, 0.60, FMT_PCT, "60% base probability [ASSUMPTION]")
    w_formula(ws, 23, 3, "=('Income Statement'!K7/'Income Statement'!F7)^(1/5)-1", FMT_PCT, link=True)
    w_formula(ws, 23, 4, "='Income Statement'!K15", FMT_PCT, link=True)
    w_formula(ws, 23, 5, "=C12", FMT_PRICE, bold=True)
    w_formula(ws, 23, 6, "=B23*E23", FMT_PRICE, bold=True)
    w_formula(ws, 23, 7, "=E23/$C$15-1", FMT_PCT, bold=True)
    ws.cell(row=23, column=8, value="Raised FY26 guidance, LEAP RPFH ramp, 16.5x exit").font = FONT_NOTE

    ws.cell(row=24, column=1, value="Bull Case (Case = 3)").font = FONT_FORMULA
    w_input(ws, 24, 2, 0.20, FMT_PCT, "20% upside probability [ASSUMPTION]")
    w_input(ws, 24, 3, 0.1163, FMT_PCT, "Bull Case 5Y Revenue CAGR (verified via Case=3 toggle) [ASSUMPTION]")
    w_input(ws, 24, 4, 0.215, FMT_PCT, "Bull Case FY30E EBIT margin [ASSUMPTION]")
    w_input(ws, 24, 5, 417.09, FMT_PRICE, "Bull Case blended implied value (verified via Case=3 toggle) [ASSUMPTION]")
    w_formula(ws, 24, 6, "=B24*E24", FMT_PRICE)
    w_formula(ws, 24, 7, "=E24/$C$15-1", FMT_PCT)
    ws.cell(row=24, column=8, value="Extended CFM56 plateau, India 114 Rafale, 18.5x exit").font = FONT_NOTE

    ws.cell(row=25, column=1, value="Probability-Weighted Expected Value").font = FONT_FORMULA_BOLD
    w_formula(ws, 25, 2, "=SUM(B22:B24)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    ws.cell(row=25, column=3, value="").border = BORDER_TOTAL
    ws.cell(row=25, column=4, value="").border = BORDER_TOTAL
    ws.cell(row=25, column=5, value="").border = BORDER_TOTAL
    w_formula(ws, 25, 6, "=SUM(F22:F24)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    w_formula(ws, 25, 7, "=F25/$C$15-1", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=25, column=8, value="Cross-check against Base Case Blended Price Target").font = FONT_NOTE

    set_widths(ws, {1: 48, 2: 12, 3: 15, 4: 15, 5: 14, 6: 17, 7: 15, 8: 44})


def generate_workbook(output_path: Path, default_case: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean institutional reading order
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

    build_scenarios_sheet(ws_scen, wb, default_case=default_case)
    build_revenue_sheet(ws_rev)
    build_income_statement(ws_is)
    build_balance_sheet(ws_bs)
    build_cash_flow_sheet(ws_cf)
    build_wacc_sheet(ws_wacc, wb)
    build_dcf_sheet(ws_dcf, wb)
    build_comps_sheet(ws_comps)
    build_valuation_summary(ws_val)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved 9-tab model to {output_path} (Case={default_case})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/SAF.PA/models/SAF_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    generate_workbook(Path(args.output), default_case=args.case)

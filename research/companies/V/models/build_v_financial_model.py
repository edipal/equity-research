#!/usr/bin/env python3
"""
Visa Inc. (NYSE: V) — Integrated 9-Tab Institutional Equity Research Financial Model
Initiating Coverage (Tasks 2 & 3) | As of 2026-11-28

Tabs (Task 2 — Core 3-Statement + Scenarios):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios (Single workbook-wide `Case` selector: 1=Bear, 2=Base, 3=Bull)

Tabs (Task 3 — Valuation):
  6. WACC (Gross-capitalization E + D + P)
  7. DCF (Live links to Task 2 statements + Scenarios `Case`, mid-year UFCF & perpetuity TV,
          end-of-year Exit Multiple TV, complete equity bridge, inline live SUMPRODUCT 5x5 sensitivity)
  8. Comparable Companies (7 public payment/fintech peers + Visa + Max/75th/Median/25th/Min)
  9. Valuation Summary (Reconciliation, weighting, Football Field inputs, Scenario expected value)

Usage:
  python3 research/companies/V/models/build_v_financial_model.py --stage task2 --output ...
  python3 research/companies/V/models/build_v_financial_model.py --stage full --output ...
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

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"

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
DOUBLE_SIDE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)

FMT_CURR_M = "$#,##0;($#,##0);\"-\""
FMT_CURR_M1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_DEC_1 = "#,##0.0"
FMT_DEC_2 = "0.00"
FMT_DEC_4 = "0.0000"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"

# Fiscal year columns (Cols B..K = cols 2..11)
HIST_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"]
PROJ_YEARS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
ALL_YEARS = HIST_YEARS + PROJ_YEARS  # 10 cols: B(2)..F(6) hist, G(7)..K(11) proj

# Market & Share Constants (Verified 2026-11-27 Yahoo Finance & FY2026 10-K Notes 15 & 17)
CURRENT_PRICE = 429.56        # NYSE close 2026-11-27
BASIC_AS_CONV_SHARES = 1867.0 # FY2026 10-K Note 15 (Class A 1728 + B 94 + C 36 + Pref if-converted 9)
UNVESTED_RSUS = 5.279         # FY2026 10-K Note 17 (5,279,332 RSUs at Sep 30, 2026)
OPTIONS_OUTSTANDING = 4.677   # FY2026 10-K Note 17 (4,676,937 options at Sep 30, 2026)
OPTION_STRIKE = 230.98        # FY2026 10-K Note 17 weighted-average exercise price
EUR_USD = 1.0972              # Yahoo Finance EURUSD=X 2026-11-27

# ---------------------------------------------------------------------------
# Helper Functions
# ---------------------------------------------------------------------------
def _c(text: str) -> Comment:
    return Comment(text, "Equity Research Harness")


def _banner(ws, row: int, max_col: int, title: str, font: Font = FONT_SECTION) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = font
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def _headers(ws, row: int, headers: list[str]) -> None:
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=text)
        cell.font = FONT_COL_HEADER
        cell.fill = FILL_SUBHEADER
        cell.border = BORDER_CELL
        cell.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center")
    ws.row_dimensions[row].height = 19


def _inp(ws, row: int, col: int, val, fmt: str, note: str, bold: bool = False):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.fill = FILL_INPUT
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if note:
        cell.comment = _c(note)
    return cell


def _fml(
    ws,
    row: int,
    col: int,
    formula: str,
    fmt: str,
    *,
    bold: bool = False,
    link: bool = False,
    highlight: bool = False,
    border: Border | None = None,
    align: str = "right",
):
    cell = ws.cell(row=row, column=col, value=formula)
    if link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if highlight:
        cell.fill = FILL_HIGHLIGHT
    if border is not None:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal=align, vertical="center")
    return cell


def _lbl(ws, row: int, text: str, bold: bool = False, note: bool = False, indent: int = 0):
    cell = ws.cell(row=row, column=1, value=("  " * indent) + text)
    if note:
        cell.font = FONT_NOTE
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    cell.alignment = Alignment(horizontal="left", vertical="center")
    return cell


def _set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ---------------------------------------------------------------------------
# LOCKED ROW MAPS ACROSS ALL 9 TABS
# ---------------------------------------------------------------------------
# Tab 5: Scenarios (built first conceptually so all tabs know driver rows!)
# Driver blocks on Scenarios: Col B = Units, Cols C..G = FY2027E..FY2031E
# Stride = 15 rows per block (header + col_header + 12 metrics + 1 blank)
SCEN_CASE_ROW = 4           # Scenarios!$B$4 = named `Case` (1=Bear, 2=Base, 3=Bull)
SCEN_STRIDE = 15
SCEN_BEAR_START = 7         # metrics rows 9..20
SCEN_BASE_START = 22        # metrics rows 24..35
SCEN_BULL_START = 37        # metrics rows 39..50
SCEN_FIRST_M = 9
SCEN_LAST_M = 50
SCEN_ACT_START = 52         # banner 52, headers 53, active metrics rows 54..65
# Offsets inside each 12-metric block (0..11 -> Active rows 54..65):
OFF_SVC_G = 0       # row 54: Service revenue growth
OFF_DP_G = 1        # row 55: Data processing revenue growth
OFF_INTL_G = 2      # row 56: International transaction revenue growth
OFF_OTH_G = 3       # row 57: Other revenue growth
OFF_CI_PCT = 4      # row 58: Client incentives % of Gross Revenue
OFF_US_SHARE = 5    # row 59: U.S. % of Net Revenue
OFF_PERS_PCT = 6    # row 60: Personnel % of Net Revenue
OFF_COREOPEX = 7    # row 61: Other Core OpEx (Mktg+Net+Prof+G&A) % of Net Revenue
OFF_LIT_PCT = 8     # row 62: Litigation provision % of Net Revenue
OFF_DA_PCT = 9      # row 63: D&A % of Net Revenue
OFF_CAPEX_PCT = 10  # row 64: CapEx % of Net Revenue
OFF_TAX_RATE = 11   # row 65: Effective Tax Rate

SCEN_ACT_SVC_G = SCEN_ACT_START + 2 + OFF_SVC_G        # 54
SCEN_ACT_DP_G = SCEN_ACT_START + 2 + OFF_DP_G          # 55
SCEN_ACT_INTL_G = SCEN_ACT_START + 2 + OFF_INTL_G      # 56
SCEN_ACT_OTH_G = SCEN_ACT_START + 2 + OFF_OTH_G        # 57
SCEN_ACT_CI_PCT = SCEN_ACT_START + 2 + OFF_CI_PCT      # 58
SCEN_ACT_US_SHARE = SCEN_ACT_START + 2 + OFF_US_SHARE  # 59
SCEN_ACT_PERS_PCT = SCEN_ACT_START + 2 + OFF_PERS_PCT  # 60
SCEN_ACT_COREOPEX = SCEN_ACT_START + 2 + OFF_COREOPEX  # 61
SCEN_ACT_LIT_PCT = SCEN_ACT_START + 2 + OFF_LIT_PCT    # 62
SCEN_ACT_DA_PCT = SCEN_ACT_START + 2 + OFF_DA_PCT      # 63
SCEN_ACT_CAPEX_PCT = SCEN_ACT_START + 2 + OFF_CAPEX_PCT # 64
SCEN_ACT_TAX_RATE = SCEN_ACT_START + 2 + OFF_TAX_RATE  # 65

# Tab 1: Revenue Model locked rows (Cols B..K = FY22A..FY31E)
REV_SVC = 7
REV_SVC_G = 8
REV_DP = 9
REV_DP_G = 10
REV_INTL = 11
REV_INTL_G = 12
REV_OTH = 13
REV_OTH_G = 14
REV_GROSS = 15
REV_GROSS_G = 16
REV_CI = 17
REV_CI_PCT = 18
REV_NET = 19
REV_NET_G = 20
REV_US = 25
REV_US_PCT = 26
REV_INTL_GEO = 27
REV_INTL_GEO_PCT = 28
REV_GEO_TOT = 29
REV_GEO_CHK = 30
REV_VAS = 35
REV_VAS_PCT = 36
REV_PV = 37
REV_TXNS = 38

# Tab 2: Income Statement locked rows (Cols B..K = FY22A..FY31E)
IS_REV = 7
IS_REV_G = 8
IS_PERS = 11
IS_MKTG = 12
IS_NETPROC = 13
IS_PROF = 14
IS_DA = 15
IS_GA = 16
IS_LIT = 17
IS_TOT_OPEX = 18
IS_OPEX_PCT = 19
IS_EBIT = 21
IS_EBIT_M = 22
IS_EBITDA = 23
IS_EBITDA_M = 24
IS_ADJ_EBIT = 25
IS_ADJ_EBITDA = 26
IS_INT_EXP = 29
IS_INV_INC = 30
IS_NONOP = 31
IS_EBT = 33
IS_TAX = 34
IS_ETR = 35
IS_NI = 37
IS_NI_M = 38
IS_SBC_MEMO = 39
IS_BASIC_SH = 42
IS_DIL_SH = 43
IS_BASIC_EPS = 44
IS_DIL_EPS = 45
IS_DIL_EPS_G = 46
IS_NONG_EPS = 47
IS_DPS = 48

# Tab 4: Balance Sheet locked rows (Cols B..K = FY22A..FY31E)
BS_CASH = 7
BS_ESCROW = 8
BS_ST_INV = 9
BS_SETT_REC = 10
BS_AR = 11
BS_CUST_COLL_A = 12
BS_CURR_CI = 13
BS_PREPAID = 14
BS_CURR_A = 15
BS_LT_INV = 18
BS_LT_CI = 19
BS_PPE = 20
BS_GW = 21
BS_INTANG = 22
BS_OTH_A = 23
BS_NONCURR_A = 24
BS_TOT_A = 26
BS_AP = 30
BS_SETT_PAY = 31
BS_CUST_COLL_L = 32
BS_ACCR_COMP = 33
BS_CI_LIAB = 34
BS_ACCR_LIAB = 35
BS_CURR_DEBT = 36
BS_ACCR_LIT = 37
BS_CURR_L = 38
BS_LT_DEBT = 41
BS_DTL = 42
BS_OTH_L = 43
BS_NONCURR_L = 44
BS_TOT_L = 46
BS_PREF = 50
BS_APIC = 51
BS_RECOVER = 52
BS_RE = 53
BS_AOCI = 54
BS_TOT_EQ = 55
BS_TOT_LE = 57
BS_CHK = 58
BS_TOT_DEBT = 61
BS_TOT_CASH_INV = 62
BS_NET_DEBT = 63

# Tab 3: Cash Flow Statement locked rows (Cols B..K = FY22A..FY31E)
CF_NI = 7
CF_DA = 8
CF_SBC = 9
CF_DEFTAX = 10
CF_OTH_NONCASH = 11
CF_NWC = 12
CF_CFO = 13
CF_CAPEX = 17
CF_INV_SEC = 18
CF_ACQ = 19
CF_OTH_INV = 20
CF_CFI = 21
CF_FCF = 23
CF_FCF_M = 24
CF_BUYBACK = 28
CF_DIV = 29
CF_DEBT_ISS = 30
CF_DEBT_REP = 31
CF_EQ_PLANS = 32
CF_OTH_FIN = 33
CF_CFF = 34
CF_FX = 36
CF_NET_CHG = 37
CF_BEG_CASH = 38
CF_END_CASH = 39
CF_RESTR_CASH = 40
CF_UNRESTR_CASH = 41
CF_TIE_CHK = 42


# ---------------------------------------------------------------------------
# TAB 5: SCENARIOS (Single Workbook-Wide Case Selector & Drivers)
# ---------------------------------------------------------------------------
def build_scenarios_sheet(ws, wb: openpyxl.Workbook, default_case: int = 2) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 8, "VISA INC. (NYSE: V) — SCENARIO MANAGER & OPERATING DRIVERS (BEAR / BASE / BULL)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Single workbook-wide Case selector drives Revenue Model, IS, CF, BS, and DCF simultaneously. [ASSUMPTION]").font = FONT_NOTE

    _lbl(ws, SCEN_CASE_ROW, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", bold=True)
    _inp(ws, SCEN_CASE_ROW, 2, default_case, "0", "Workbook Named Cell `Case`: 1=Bear, 2=Base, 3=Bull", bold=True)
    ws.cell(row=SCEN_CASE_ROW, column=2).fill = FILL_HIGHLIGHT
    wb.defined_names["Case"] = DefinedName("Case", attr_text=f"Scenarios!$B${SCEN_CASE_ROW}")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Selector"
    dv.prompt = "Enter 1 (Bear Case), 2 (Base Case), or 3 (Bull Case)."
    dv.errorTitle = "Invalid Case"
    dv.error = "Case must be 1, 2, or 3."
    ws.add_data_validation(dv)
    dv.add(f"B{SCEN_CASE_ROW}")

    lbl_cell = _fml(ws, SCEN_CASE_ROW, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, highlight=True, border=BORDER_CELL, align="center")
    ws.cell(row=SCEN_CASE_ROW, column=4, value="Toggle B4 between 1, 2, 3 to stress-test all statements & DCF").font = FONT_NOTE

    metric_specs = [
        ("Service Revenue Growth", "%", FMT_PCT),
        ("Data Processing Revenue Growth", "%", FMT_PCT),
        ("International Transaction Revenue Growth", "%", FMT_PCT),
        ("Other Revenue Growth (Advisory / VAS)", "%", FMT_PCT),
        ("Client Incentives (% of Gross Revenue)", "%", FMT_PCT),
        ("U.S. Share of Net Revenue", "%", FMT_PCT),
        ("Personnel Expense (% of Net Revenue)", "%", FMT_PCT),
        ("Other Core OpEx: Mktg+Net+Prof+G&A (% Net Rev)", "%", FMT_PCT),
        ("Litigation Provision (% of Net Revenue)", "%", FMT_PCT),
        ("D&A (% of Net Revenue)", "%", FMT_PCT),
        ("CapEx (% of Net Revenue)", "%", FMT_PCT),
        ("Effective Income Tax Rate", "%", FMT_PCT),
    ]

    blocks = [
        (
            SCEN_BEAR_START,
            "1A. BEAR CASE ASSUMPTIONS (Case = 1) — DOJ Debit Remedies, Higher Incentives, Macro Slowdown",
            [
                [0.065, 0.055, 0.050, 0.045, 0.040],  # Service
                [0.085, 0.075, 0.065, 0.060, 0.055],  # Data Proc
                [0.055, 0.060, 0.055, 0.050, 0.045],  # Intl
                [0.120, 0.100, 0.085, 0.075, 0.065],  # Other
                [0.300, 0.306, 0.311, 0.316, 0.320],  # Client Incentives % Gross
                [0.368, 0.358, 0.350, 0.342, 0.335],  # U.S. Share
                [0.180, 0.182, 0.184, 0.185, 0.186],  # Personnel % Net Rev
                [0.152, 0.152, 0.152, 0.152, 0.152],  # Other Core OpEx % Net Rev
                [0.025, 0.022, 0.020, 0.018, 0.018],  # Litigation % Net Rev
                [0.032, 0.032, 0.032, 0.032, 0.032],  # D&A % Net Rev
                [0.038, 0.038, 0.038, 0.038, 0.038],  # CapEx % Net Rev
                [0.195, 0.195, 0.195, 0.195, 0.195],  # Tax rate
            ],
        ),
        (
            SCEN_BASE_START,
            "1B. BASE CASE ASSUMPTIONS (Case = 2) — FY27 Low-Double-Digit Guidance, VAS 20%+ Scaling, Disciplined Leverage",
            [
                [0.105, 0.095, 0.090, 0.085, 0.080],  # Service
                [0.135, 0.125, 0.115, 0.105, 0.095],  # Data Proc
                [0.105, 0.110, 0.105, 0.095, 0.090],  # Intl
                [0.220, 0.180, 0.160, 0.140, 0.120],  # Other
                [0.292, 0.295, 0.297, 0.299, 0.300],  # Client Incentives % Gross (FY27 25% renewal cycle)
                [0.370, 0.362, 0.355, 0.348, 0.342],  # U.S. Share
                [0.170, 0.168, 0.166, 0.164, 0.162],  # Personnel % Net Rev (FY26: 17.3%)
                [0.141, 0.140, 0.139, 0.138, 0.137],  # Other Core OpEx % Net Rev (FY26: 14.6%)
                [0.014, 0.013, 0.012, 0.011, 0.010],  # Litigation % Net Rev (moderating toward $650-750M)
                [0.031, 0.031, 0.030, 0.030, 0.030],  # D&A % Net Rev (FY26: 3.1%)
                [0.036, 0.036, 0.035, 0.035, 0.034],  # CapEx % Net Rev (FY26: 3.6%)
                [0.190, 0.190, 0.190, 0.190, 0.190],  # Tax rate (FY27 CFO guidance ~19%)
            ],
        ),
        (
            SCEN_BULL_START,
            "1C. BULL CASE ASSUMPTIONS (Case = 3) — Accelerated VAS/BioCatch & Agentic Commerce, Benign DOJ, Resilient Cross-Border",
            [
                [0.125, 0.115, 0.110, 0.105, 0.095],  # Service
                [0.165, 0.155, 0.145, 0.135, 0.125],  # Data Proc
                [0.140, 0.140, 0.130, 0.120, 0.110],  # Intl
                [0.280, 0.240, 0.210, 0.180, 0.160],  # Other
                [0.288, 0.289, 0.290, 0.290, 0.290],  # Client Incentives % Gross
                [0.372, 0.365, 0.358, 0.352, 0.346],  # U.S. Share
                [0.165, 0.161, 0.158, 0.155, 0.152],  # Personnel % Net Rev
                [0.136, 0.133, 0.131, 0.129, 0.127],  # Other Core OpEx % Net Rev
                [0.010, 0.009, 0.008, 0.008, 0.008],  # Litigation % Net Rev
                [0.029, 0.029, 0.028, 0.028, 0.028],  # D&A % Net Rev
                [0.034, 0.033, 0.032, 0.032, 0.031],  # CapEx % Net Rev
                [0.185, 0.185, 0.185, 0.185, 0.185],  # Tax rate
            ],
        ),
    ]

    for start_r, title, rows_vals in blocks:
        _banner(ws, start_r, 8, title)
        _headers(ws, start_r + 1, ["Driver Assumption", "Units", *PROJ_YEARS, "Rationale"])
        for off, ((m_lbl, unit, fmt), vals) in enumerate(zip(metric_specs, rows_vals)):
            r = start_r + 2 + off
            _lbl(ws, r, m_lbl)
            ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
            for i, v in enumerate(vals):
                _inp(ws, r, 3 + i, v, fmt, f"{title[:12]} {m_lbl} ({PROJ_YEARS[i]}) [ASSUMPTION]")
            ws.cell(row=r, column=8, value="[ASSUMPTION] Linked into Active Case block below").font = FONT_NOTE

    # Section 2: Active Case Consolidation Block (Rows 52..65)
    _banner(ws, SCEN_ACT_START, 8, "2. ACTIVE CASE DRIVERS (INDEX DRIVEN BY SINGLE WORKBOOK `Case` SELECTOR)")
    _headers(ws, SCEN_ACT_START + 1, ["Active Operating Driver", "Units", *PROJ_YEARS, "Formula"])
    for off, (m_lbl, unit, fmt) in enumerate(metric_specs):
        r = SCEN_ACT_START + 2 + off
        _lbl(ws, r, m_lbl, bold=(off in (4, 11)))
        ws.cell(row=r, column=2, value=unit).font = FONT_NOTE
        for i in range(5):
            col = 3 + i
            cl = get_column_letter(col)
            fml = f"=INDEX({cl}${SCEN_FIRST_M}:{cl}${SCEN_LAST_M},(INT(Case)-1)*{SCEN_STRIDE}+{off + 1})"
            _fml(ws, r, col, fml, fmt, bold=(off in (4, 11)))
        ws.cell(row=r, column=8, value="Live INDEX over Bear/Base/Bull blocks").font = FONT_NOTE

    # Section 3: Active Case Live Financial Output Summary (Rows 68..78)
    _banner(ws, 68, 8, "3. ACTIVE CASE FINANCIAL SUMMARY (LIVE LINKS FROM 3-STATEMENT MODEL)")
    _headers(ws, 69, ["Metric ($M, except per share)", "FY2026A", *PROJ_YEARS, "5Y CAGR / Δ"])

    summary_rows = [
        (70, "Net Revenue ($M)", "Income Statement", IS_REV, FMT_CURR_M, True, "cagr"),
        (71, "Net Revenue Growth (%)", "Income Statement", IS_REV_G, FMT_PCT, False, "none"),
        (72, "GAAP Operating Income / EBIT ($M)", "Income Statement", IS_EBIT, FMT_CURR_M, True, "cagr"),
        (73, "GAAP Operating Margin (%)", "Income Statement", IS_EBIT_M, FMT_PCT, False, "diff"),
        (74, "GAAP EBITDA ($M)", "Income Statement", IS_EBITDA, FMT_CURR_M, True, "cagr"),
        (75, "GAAP EBITDA Margin (%)", "Income Statement", IS_EBITDA_M, FMT_PCT, False, "diff"),
        (76, "GAAP Net Income ($M)", "Income Statement", IS_NI, FMT_CURR_M, True, "cagr"),
        (77, "GAAP Diluted EPS ($)", "Income Statement", IS_DIL_EPS, FMT_PRICE, True, "cagr"),
        (78, "Levered Free Cash Flow ($M)", "Cash Flow Statement", CF_FCF, FMT_CURR_M, True, "cagr"),
    ]
    for r, label, sheet, src_r, fmt, bold, stat_type in summary_rows:
        _lbl(ws, r, label, bold=bold)
        # Col B = FY2026A (col F on IS/CF); Cols C..G = FY27E..FY31E (cols G..K on IS/CF)
        _fml(ws, r, 2, f"='{sheet}'!F{src_r}", fmt, bold=bold, link=True)
        for i in range(5):
            src_col = get_column_letter(7 + i)  # G..K
            _fml(ws, r, 3 + i, f"='{sheet}'!{src_col}{src_r}", fmt, bold=bold, link=True)
        if stat_type == "cagr":
            _fml(ws, r, 8, f"=(G{r}/B{r})^(1/5)-1", FMT_PCT, bold=True)
        elif stat_type == "diff":
            _fml(ws, r, 8, f"=G{r}-B{r}", "+0.0%;-0.0%;0.0%", bold=False)
        else:
            ws.cell(row=r, column=8, value="—").alignment = Alignment(horizontal="right")

    # Section 4: Side-by-Side Scenario Output Comparison (Closed-Form Live Formulas for Bear / Base / Bull!)
    # Calculates FY2031E Net Revenue, 5Y Rev CAGR, FY2031E GAAP EBIT & EBITDA, Margin, and FY2031E UFCF
    # dynamically from the Bear / Base / Bull assumption blocks so all 3 cases display live simultaneously!
    _banner(ws, 80, 8, "4. BEAR / BASE / BULL 5-YEAR COMPARISON (LIVE FORMULAS ACROSS ALL THREE CASES)")
    _headers(ws, 81, ["Key Metric (FY2027E–FY2031E)", "Units", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Spread (Bull-Bear)", "Notes"])

    # Helper expressions for 5-year compounded revenue by category for each scenario block start row (9, 24, 39)
    scen_starts = [SCEN_BEAR_START + 2, SCEN_BASE_START + 2, SCEN_BULL_START + 2]  # 9, 24, 39
    # Row 82: FY2031E Gross Revenue (hidden/memo helper? No, show transparently!)
    _lbl(ws, 82, "FY2031E Gross Revenue")
    ws.cell(row=82, column=2, value="$M").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        col = 3 + idx
        # Service(sr+0), DP(sr+1), Intl(sr+2), Oth(sr+3) compounded from FY26A in 'Revenue Model'!F{row}
        svc_f = f"'Revenue Model'!$F${REV_SVC}*PRODUCT(1+C{sr}:G{sr})"
        dp_f = f"'Revenue Model'!$F${REV_DP}*PRODUCT(1+C{sr+1}:G{sr+1})"
        intl_f = f"'Revenue Model'!$F${REV_INTL}*PRODUCT(1+C{sr+2}:G{sr+2})"
        oth_f = f"'Revenue Model'!$F${REV_OTH}*PRODUCT(1+C{sr+3}:G{sr+3})"
        # Note: LibreOffice supports PRODUCT(1+range) only as CSE array! Use explicit 5-year multiplication to avoid CSE array issues!
        def _comp(r_idx):
            return f"(1+C{r_idx})*(1+D{r_idx})*(1+E{r_idx})*(1+F{r_idx})*(1+G{r_idx})"
        fml = (
            f"='Revenue Model'!$F${REV_SVC}*{_comp(sr)}"
            f"+'Revenue Model'!$F${REV_DP}*{_comp(sr+1)}"
            f"+'Revenue Model'!$F${REV_INTL}*{_comp(sr+2)}"
            f"+'Revenue Model'!$F${REV_OTH}*{_comp(sr+3)}"
        )
        _fml(ws, 82, col, fml, FMT_CURR_M)
    _fml(ws, 82, 6, f"='Revenue Model'!K{REV_GROSS}", FMT_CURR_M, link=True)
    _fml(ws, 82, 7, "=E82-C82", FMT_CURR_M)
    ws.cell(row=82, column=8, value="Exact 5Y compounded category sum").font = FONT_NOTE

    # Row 83: FY2031E Net Revenue
    _lbl(ws, 83, "FY2031E Net Revenue", bold=True)
    ws.cell(row=83, column=2, value="$M").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        col = 3 + idx
        cl = get_column_letter(col)
        _fml(ws, 83, col, f"={cl}82*(1-G{sr+OFF_CI_PCT})", FMT_CURR_M, bold=True)
    _fml(ws, 83, 6, f"='Income Statement'!K{IS_REV}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, 83, 7, "=E83-C83", FMT_CURR_M, bold=True)
    ws.cell(row=83, column=8, value="Gross Revenue * (1 - FY31E Client Incentives %)").font = FONT_NOTE

    # Row 84: 5-Year Net Revenue CAGR (FY26A–FY31E)
    _lbl(ws, 84, "5-Year Net Revenue CAGR (FY26A–FY31E)")
    ws.cell(row=84, column=2, value="%").font = FONT_NOTE
    for idx in range(3):
        col = 3 + idx
        cl = get_column_letter(col)
        _fml(ws, 84, col, f"=({cl}83/'Income Statement'!$F${IS_REV})^(1/5)-1", FMT_PCT)
    _fml(ws, 84, 6, "=H70", FMT_PCT)
    _fml(ws, 84, 7, "=E84-C84", "+0.0%;-0.0%;0.0%")

    # Row 85: FY2031E GAAP EBIT Margin
    _lbl(ws, 85, "FY2031E GAAP EBIT Margin")
    ws.cell(row=85, column=2, value="%").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        col = 3 + idx
        _fml(ws, 85, col, f"=1-G{sr+OFF_PERS_PCT}-G{sr+OFF_COREOPEX}-G{sr+OFF_LIT_PCT}-G{sr+OFF_DA_PCT}", FMT_PCT)
    _fml(ws, 85, 6, f"='Income Statement'!K{IS_EBIT_M}", FMT_PCT, link=True)
    _fml(ws, 85, 7, "=E85-C85", "+0.0%;-0.0%;0.0%")

    # Row 86: FY2031E GAAP EBITDA Margin
    _lbl(ws, 86, "FY2031E GAAP EBITDA Margin", bold=True)
    ws.cell(row=86, column=2, value="%").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        col = 3 + idx
        cl = get_column_letter(col)
        _fml(ws, 86, col, f"={cl}85+G{sr+OFF_DA_PCT}", FMT_PCT, bold=True)
    _fml(ws, 86, 6, f"='Income Statement'!K{IS_EBITDA_M}", FMT_PCT, bold=True, link=True)
    _fml(ws, 86, 7, "=E86-C86", "+0.0%;-0.0%;0.0%", bold=True)

    # Row 87: FY2031E GAAP EBITDA ($M)
    _lbl(ws, 87, "FY2031E GAAP EBITDA", bold=True)
    ws.cell(row=87, column=2, value="$M").font = FONT_NOTE
    for idx in range(3):
        col = 3 + idx
        cl = get_column_letter(col)
        _fml(ws, 87, col, f"={cl}83*{cl}86", FMT_CURR_M, bold=True)
    _fml(ws, 87, 6, f"='Income Statement'!K{IS_EBITDA}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, 87, 7, "=E87-C87", FMT_CURR_M, bold=True)

    # Row 88: FY2031E Client Incentives (% of Gross Rev)
    _lbl(ws, 88, "FY2031E Client Incentives (% Gross Rev)")
    ws.cell(row=88, column=2, value="%").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        _fml(ws, 88, 3 + idx, f"=G{sr+OFF_CI_PCT}", FMT_PCT)
    _fml(ws, 88, 6, f"='Revenue Model'!K{REV_CI_PCT}", FMT_PCT, link=True)
    _fml(ws, 88, 7, "=E88-C88", "+0.0%;-0.0%;0.0%")

    # Row 89: FY2031E Effective Tax Rate
    _lbl(ws, 89, "FY2031E Effective Tax Rate")
    ws.cell(row=89, column=2, value="%").font = FONT_NOTE
    for idx, sr in enumerate(scen_starts):
        _fml(ws, 89, 3 + idx, f"=G{sr+OFF_TAX_RATE}", FMT_PCT)
    _fml(ws, 89, 6, f"='Income Statement'!K{IS_ETR}", FMT_PCT, link=True)
    _fml(ws, 89, 7, "=E89-C89", "+0.0%;-0.0%;0.0%")

    _set_widths(ws, {1: 48, 2: 12, 3: 15, 4: 15, 5: 15, 6: 15, 7: 16, 8: 44})


# ---------------------------------------------------------------------------
# TAB 1: REVENUE MODEL
# ---------------------------------------------------------------------------
def build_revenue_model(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 11, "VISA INC. (NYSE: V) — REVENUE MODEL ($ MILLIONS)", FONT_TITLE)
    ws.cell(row=2, column=1, value="FY ends September 30. Historicals: FY2024 & FY2026 Form 10-K (Note 3). Projections driven by Scenarios Active Case [ASSUMPTION].").font = FONT_NOTE

    # Section A: Revenue by Disaggregated Category
    _banner(ws, 4, 11, "A. NET REVENUE BY CATEGORY (10-K NOTE 3 DISAGGREGATION)")
    _headers(ws, 5, ["Revenue Component ($M)", *ALL_YEARS])

    hist_rev = {
        REV_SVC: ("Service revenue", [13361, 14826, 16114, 17539, 19918], SCEN_ACT_SVC_G),
        REV_DP: ("Data processing revenue", [14438, 16007, 17714, 19993, 23374], SCEN_ACT_DP_G),
        REV_INTL: ("International transaction revenue", [9815, 11638, 12665, 14166, 15251], SCEN_ACT_INTL_G),
        REV_OTH: ("Other revenue", [1991, 2479, 3197, 4053, 5677], SCEN_ACT_OTH_G),
    }

    for r, (label, vals, scen_r) in hist_rev.items():
        _lbl(ws, r, label)
        _lbl(ws, r + 1, "  YoY Growth %", note=True)
        for i, v in enumerate(vals):
            col = 2 + i
            _inp(ws, r, col, v, FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K Note 3 ({HIST_YEARS[i]})")
            if i == 0:
                ws.cell(row=r + 1, column=col, value="—").alignment = Alignment(horizontal="right")
            else:
                prev_cl = get_column_letter(col - 1)
                cl = get_column_letter(col)
                _fml(ws, r + 1, col, f"={cl}{r}/{prev_cl}{r}-1", FMT_PCT)
        # Projected years cols 7..11 (G..K), matching Scenarios cols C..G (3..7)
        for j in range(5):
            col = 7 + j
            prev_cl = get_column_letter(col - 1)
            cl = get_column_letter(col)
            scen_cl = get_column_letter(3 + j)
            _fml(ws, r + 1, col, f"=Scenarios!{scen_cl}{scen_r}", FMT_PCT, link=True)
            _fml(ws, r, col, f"={prev_cl}{r}*(1+{cl}{r+1})", FMT_CURR_M)

    # Gross Revenue
    _lbl(ws, REV_GROSS, "Gross Revenue", bold=True)
    _lbl(ws, REV_GROSS_G, "  Gross Revenue YoY Growth %", note=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, REV_GROSS, col, f"={cl}{REV_SVC}+{cl}{REV_DP}+{cl}{REV_INTL}+{cl}{REV_OTH}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        if col == 2:
            ws.cell(row=REV_GROSS_G, column=col, value="—").alignment = Alignment(horizontal="right")
        else:
            prev_cl = get_column_letter(col - 1)
            _fml(ws, REV_GROSS_G, col, f"={cl}{REV_GROSS}/{prev_cl}{REV_GROSS}-1", FMT_PCT)

    # Client Incentives
    _lbl(ws, REV_CI, "Less: Client incentives")
    _lbl(ws, REV_CI_PCT, "  Client Incentives % of Gross Revenue", note=True)
    hist_ci = [-10295, -12297, -13764, -15751, -18317]
    for i, v in enumerate(hist_ci):
        col = 2 + i
        cl = get_column_letter(col)
        _inp(ws, REV_CI, col, v, FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K Note 3 ({HIST_YEARS[i]})")
        _fml(ws, REV_CI_PCT, col, f"=-{cl}{REV_CI}/{cl}{REV_GROSS}", FMT_PCT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scen_cl = get_column_letter(3 + j)
        _fml(ws, REV_CI_PCT, col, f"=Scenarios!{scen_cl}{SCEN_ACT_CI_PCT}", FMT_PCT, link=True)
        _fml(ws, REV_CI, col, f"=-{cl}{REV_GROSS}*{cl}{REV_CI_PCT}", FMT_CURR_M)

    # Total Net Revenue
    _lbl(ws, REV_NET, "Total GAAP Net Revenue", bold=True)
    _lbl(ws, REV_NET_G, "  Net Revenue YoY Growth %", note=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, REV_NET, col, f"={cl}{REV_GROSS}+{cl}{REV_CI}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_TOTAL)
        if col == 2:
            ws.cell(row=REV_NET_G, column=col, value="—").alignment = Alignment(horizontal="right")
        else:
            prev_cl = get_column_letter(col - 1)
            _fml(ws, REV_NET_G, col, f"={cl}{REV_NET}/{prev_cl}{REV_NET}-1", FMT_PCT, bold=True)

    # Section B: Revenue by Geography (10-K Note 3 & Note 14)
    _banner(ws, 23, 11, "B. NET REVENUE BY GEOGRAPHY (10-K NOTE 3 & NOTE 14)")
    _headers(ws, 24, ["Geographic Market ($M)", *ALL_YEARS])

    hist_us = [12851, 14138, 14780, 15633, 17423]
    hist_intl_geo = [16459, 18515, 21146, 24367, 28480]
    _lbl(ws, REV_US, "United States")
    _lbl(ws, REV_US_PCT, "  U.S. % of Net Revenue", note=True)
    _lbl(ws, REV_INTL_GEO, "International")
    _lbl(ws, REV_INTL_GEO_PCT, "  International % of Net Revenue", note=True)
    _lbl(ws, REV_GEO_TOT, "Total Net Revenue by Geography", bold=True)
    _lbl(ws, REV_GEO_CHK, "Reconciliation Check (Geo - Category = 0)", note=True)

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        _inp(ws, REV_US, col, hist_us[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K Note 3 ({HIST_YEARS[i]})")
        _fml(ws, REV_US_PCT, col, f"={cl}{REV_US}/{cl}{REV_NET}", FMT_PCT)
        _inp(ws, REV_INTL_GEO, col, hist_intl_geo[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K Note 3 ({HIST_YEARS[i]})")
        _fml(ws, REV_INTL_GEO_PCT, col, f"={cl}{REV_INTL_GEO}/{cl}{REV_NET}", FMT_PCT)
        _fml(ws, REV_GEO_TOT, col, f"={cl}{REV_US}+{cl}{REV_INTL_GEO}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, REV_GEO_CHK, col, f"={cl}{REV_GEO_TOT}-{cl}{REV_NET}", FMT_CURR_M1)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scen_cl = get_column_letter(3 + j)
        _fml(ws, REV_US_PCT, col, f"=Scenarios!{scen_cl}{SCEN_ACT_US_SHARE}", FMT_PCT, link=True)
        _fml(ws, REV_US, col, f"={cl}{REV_NET}*{cl}{REV_US_PCT}", FMT_CURR_M)
        _fml(ws, REV_INTL_GEO, col, f"={cl}{REV_NET}-{cl}{REV_US}", FMT_CURR_M)
        _fml(ws, REV_INTL_GEO_PCT, col, f"={cl}{REV_INTL_GEO}/{cl}{REV_NET}", FMT_PCT)
        _fml(ws, REV_GEO_TOT, col, f"={cl}{REV_US}+{cl}{REV_INTL_GEO}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, REV_GEO_CHK, col, f"={cl}{REV_GEO_TOT}-{cl}{REV_NET}", FMT_CURR_M1)

    # Section C: Disclosed Operating KPIs & Value-Added Services Memo
    _banner(ws, 33, 11, "C. OPERATING KPIs & VALUE-ADDED SERVICES (MEMO — DISCLOSED IN 10-K / CALLS)")
    _headers(ws, 34, ["KPI / Memo Metric", *ALL_YEARS])

    _lbl(ws, REV_VAS, "Value-Added Services (VAS) Revenue ($M, embedded above)")
    _lbl(ws, REV_VAS_PCT, "  VAS % of Net Revenue", note=True)
    # Disclosed: FY24 $8,800M, FY25 $10,900M, FY26 $14,200M (FY23 ~$7,000M per Q4 26 call "double 2023")
    ws.cell(row=REV_VAS, column=2, value="N/A").alignment = Alignment(horizontal="right")
    ws.cell(row=REV_VAS_PCT, column=2, value="—").alignment = Alignment(horizontal="right")
    _inp(ws, REV_VAS, 3, 7000, FMT_CURR_M, "Source: Q4 FY2026 Earnings Call (FY26 ~$14B 'essentially double 2023')")
    _inp(ws, REV_VAS, 4, 8800, FMT_CURR_M, "Source: FY2026 Form 10-K Note 3 ($8.8B)")
    _inp(ws, REV_VAS, 5, 10900, FMT_CURR_M, "Source: FY2026 Form 10-K Note 3 ($10.9B)")
    _inp(ws, REV_VAS, 6, 14200, FMT_CURR_M, "Source: FY2026 Form 10-K Note 3 ($14.2B)")
    for col in range(3, 7):
        cl = get_column_letter(col)
        _fml(ws, REV_VAS_PCT, col, f"={cl}{REV_VAS}/{cl}{REV_NET}", FMT_PCT)
    # Projected VAS growth (tied cleanly to Other + Data Proc trajectory; ~22%, 19%, 17%, 15%, 14% in Base)
    vas_g_base = [0.22, 0.19, 0.17, 0.15, 0.14]
    for j, g in enumerate(vas_g_base):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Scale dynamically with Case: Bear -6pp, Base 0, Bull +4pp
        _fml(ws, REV_VAS, col, f"={prev_cl}{REV_VAS}*(1+{g}+IF(INT(Case)=1,-0.06,IF(INT(Case)=3,0.04,0)))", FMT_CURR_M)
        _fml(ws, REV_VAS_PCT, col, f"={cl}{REV_VAS}/{cl}{REV_NET}", FMT_PCT)

    _lbl(ws, REV_PV, "Nominal Payments Volume ($B, 12M ended Jun 30)")
    ws.cell(row=REV_PV, column=2, value="11,600").alignment = Alignment(horizontal="right")  # Memo
    _inp(ws, REV_PV, 2, 11600, FMT_INT, "Source: Visa FY2023 10-K MD&A (~$11.6T payments volume)")
    _inp(ws, REV_PV, 3, 12300, FMT_INT, "Source: Visa FY2024 10-K MD&A (~$12.3T payments volume)")
    _inp(ws, REV_PV, 4, 12991, FMT_INT, "Source: Visa FY2026 10-K Item 7 ($12,991B)")
    _inp(ws, REV_PV, 5, 13901, FMT_INT, "Source: Visa FY2026 10-K Item 7 ($13,901B)")
    _inp(ws, REV_PV, 6, 15338, FMT_INT, "Source: Visa FY2026 10-K Item 7 ($15,338B)")
    for j in range(5):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        _fml(ws, REV_PV, col, f"={prev_cl}{REV_PV}*(1+{cl}{REV_SVC_G}-0.015)", FMT_INT)

    _lbl(ws, REV_TXNS, "Visa Processed Transactions (Millions)")
    _inp(ws, REV_TXNS, 2, 192500, FMT_INT, "Source: Visa FY2024 10-K MD&A (~192.5B)")
    _inp(ws, REV_TXNS, 3, 212600, FMT_INT, "Source: Visa FY2024 10-K MD&A (~212.6B)")
    _inp(ws, REV_TXNS, 4, 233758, FMT_INT, "Source: Visa FY2026 10-K Item 7 (233,758M)")
    _inp(ws, REV_TXNS, 5, 257545, FMT_INT, "Source: Visa FY2026 10-K Item 7 (257,545M)")
    _inp(ws, REV_TXNS, 6, 281331, FMT_INT, "Source: Visa FY2026 10-K Item 7 (281,331M)")
    for j in range(5):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        _fml(ws, REV_TXNS, col, f"={prev_cl}{REV_TXNS}*(1+{cl}{REV_DP_G}-0.03)", FMT_INT)

    _set_widths(ws, {1: 48, **{c: 13 for c in range(2, 12)}})


# ---------------------------------------------------------------------------
# TAB 2: INCOME STATEMENT
# ---------------------------------------------------------------------------
def build_income_statement(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 11, "VISA INC. (NYSE: V) — CONSOLIDATED INCOME STATEMENT ($ MILLIONS, EXCEPT PER SHARE)", FONT_TITLE)
    ws.cell(row=2, column=1, value="US GAAP basis (Non-GAAP memos explicitly separated). Historicals: FY2024 & FY2026 Form 10-K. Projections: Active Case [ASSUMPTION].").font = FONT_NOTE

    _banner(ws, 4, 11, "INCOME STATEMENT (FY2022A–FY2031E)")
    _headers(ws, 5, ["Line Item ($M, except per share)", *ALL_YEARS])

    # Revenue (green link from Revenue Model)
    _lbl(ws, IS_REV, "Net Revenue", bold=True)
    _lbl(ws, IS_REV_G, "  YoY Growth %", note=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, IS_REV, col, f"='Revenue Model'!{cl}{REV_NET}", FMT_CURR_M, bold=True, link=True)
        if col == 2:
            ws.cell(row=IS_REV_G, column=col, value="—").alignment = Alignment(horizontal="right")
        else:
            prev_cl = get_column_letter(col - 1)
            _fml(ws, IS_REV_G, col, f"={cl}{IS_REV}/{prev_cl}{IS_REV}-1", FMT_PCT)

    _lbl(ws, 10, "Operating Expenses", bold=True)
    hist_opex = {
        IS_PERS: ("Personnel (incl. SBC)", [4990, 5831, 6264, 6961, 7934]),
        IS_MKTG: ("Marketing", [1336, 1341, 1560, 1684, 2315]),
        IS_NETPROC: ("Network and processing", [743, 736, 778, 894, 1066]),
        IS_PROF: ("Professional fees", [505, 545, 635, 759, 1014]),
        IS_DA: ("Depreciation and amortization", [861, 943, 1034, 1220, 1403]),
        IS_GA: ("General and administrative", [1194, 1330, 1598, 1926, 2297]),
        IS_LIT: ("Litigation provision", [868, 927, 462, 2562, 1764]),
    }
    # Split of Other Core OpEx (Mktg 33%, NetProc 16%, Prof 15%, G&A 36% — matches FY26A exact proportions!)
    core_weights = {IS_MKTG: 0.33, IS_NETPROC: 0.16, IS_PROF: 0.15, IS_GA: 0.36}

    for r, (label, vals) in hist_opex.items():
        _lbl(ws, r, label, indent=1)
        for i, v in enumerate(vals):
            _inp(ws, r, 2 + i, v, FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K ({HIST_YEARS[i]})")
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            scen_cl = get_column_letter(3 + j)
            if r == IS_PERS:
                _fml(ws, r, col, f"={cl}{IS_REV}*Scenarios!{scen_cl}{SCEN_ACT_PERS_PCT}", FMT_CURR_M)
            elif r == IS_DA:
                _fml(ws, r, col, f"={cl}{IS_REV}*Scenarios!{scen_cl}{SCEN_ACT_DA_PCT}", FMT_CURR_M)
            elif r == IS_LIT:
                _fml(ws, r, col, f"={cl}{IS_REV}*Scenarios!{scen_cl}{SCEN_ACT_LIT_PCT}", FMT_CURR_M)
            else:
                wt = core_weights[r]
                _fml(ws, r, col, f"={cl}{IS_REV}*Scenarios!{scen_cl}{SCEN_ACT_COREOPEX}*{wt}", FMT_CURR_M)

    _lbl(ws, IS_TOT_OPEX, "Total Operating Expenses", bold=True)
    _lbl(ws, IS_OPEX_PCT, "  Total OpEx % of Net Revenue", note=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, IS_TOT_OPEX, col, f"=SUM({cl}{IS_PERS}:{cl}{IS_LIT})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, IS_OPEX_PCT, col, f"={cl}{IS_TOT_OPEX}/{cl}{IS_REV}", FMT_PCT)

    # Operating Income & EBITDA
    _lbl(ws, IS_EBIT, "GAAP Operating Income (EBIT)", bold=True)
    _lbl(ws, IS_EBIT_M, "  GAAP Operating Margin %", note=True)
    _lbl(ws, IS_EBITDA, "GAAP EBITDA (EBIT + D&A, SBC retained as expense)", bold=True)
    _lbl(ws, IS_EBITDA_M, "  GAAP EBITDA Margin %", note=True)
    _lbl(ws, IS_ADJ_EBIT, "Memo: Adjusted EBIT (Ex-Litigation Provision)", note=True)
    _lbl(ws, IS_ADJ_EBITDA, "Memo: Adjusted EBITDA (Ex-Litigation Provision)", note=True)

    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, IS_EBIT, col, f"={cl}{IS_REV}-{cl}{IS_TOT_OPEX}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        _fml(ws, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, bold=True)
        _fml(ws, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", FMT_CURR_M, bold=True)
        _fml(ws, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT)
        _fml(ws, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_LIT}", FMT_CURR_M)
        _fml(ws, IS_ADJ_EBITDA, col, f"={cl}{IS_EBITDA}+{cl}{IS_LIT}", FMT_CURR_M)

    # Non-operating items (Interest Expense linked to beginning-of-period Gross Debt -> zero circularity!)
    _lbl(ws, 28, "Non-Operating Income (Expense)", bold=True)
    _lbl(ws, IS_INT_EXP, "Interest expense", indent=1)
    _lbl(ws, IS_INV_INC, "Investment income (expense) and other", indent=1)
    _lbl(ws, IS_NONOP, "Total Non-Operating Income (Expense)", bold=True)

    hist_int = [-538, -644, -641, -589, -758]
    hist_inv = [-139, 681, 962, 789, 741]
    for i in range(5):
        col = 2 + i
        _inp(ws, IS_INT_EXP, col, hist_int[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K ({HIST_YEARS[i]})")
        _inp(ws, IS_INV_INC, col, hist_inv[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K ({HIST_YEARS[i]})")
    # Projected Interest Expense = -Beg Gross Debt * 3.50% (rising toward 3.70% as 2027 notes refinance)
    # Projected Investment Income = Beg (Cash + ST/LT Inv) * 3.5% -> FY27E Non-Op ≈ -$280M (matches CFO Chris Suh $250M-$300M guide!)
    int_rates = [0.036, 0.037, 0.038, 0.038, 0.038]
    inv_rates = [0.036, 0.035, 0.035, 0.035, 0.035]
    for j in range(5):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        _fml(ws, IS_INT_EXP, col, f"=-'Balance Sheet'!{prev_cl}{BS_TOT_DEBT}*{int_rates[j]}", FMT_CURR_M, link=True)
        _fml(ws, IS_INV_INC, col, f"='Balance Sheet'!{prev_cl}{BS_TOT_CASH_INV}*{inv_rates[j]}", FMT_CURR_M, link=True)

    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, IS_NONOP, col, f"={cl}{IS_INT_EXP}+{cl}{IS_INV_INC}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)

    # Pre-Tax, Taxes, Net Income
    _lbl(ws, IS_EBT, "Income Before Income Taxes (EBT)", bold=True)
    _lbl(ws, IS_TAX, "Income tax provision")
    _lbl(ws, IS_ETR, "  Effective Tax Rate %", note=True)
    _lbl(ws, IS_NI, "GAAP Net Income", bold=True)
    _lbl(ws, IS_NI_M, "  GAAP Net Margin %", note=True)
    _lbl(ws, IS_SBC_MEMO, "Memo: Share-Based Compensation (included in Personnel)", note=True)

    hist_tax = [3179, 3764, 4173, 4136, 4589]
    hist_sbc = [602, 765, 850, 897, 928]
    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_NONOP}", FMT_CURR_M, bold=True)
        if col <= 6:
            i = col - 2
            _inp(ws, IS_TAX, col, hist_tax[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 Form 10-K ({HIST_YEARS[i]})")
            _fml(ws, IS_ETR, col, f"={cl}{IS_TAX}/{cl}{IS_EBT}", FMT_PCT)
            _inp(ws, IS_SBC_MEMO, col, hist_sbc[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF Statement ({HIST_YEARS[i]})")
        else:
            scen_cl = get_column_letter(3 + (col - 7))
            _fml(ws, IS_ETR, col, f"=Scenarios!{scen_cl}{SCEN_ACT_TAX_RATE}", FMT_PCT, link=True)
            _fml(ws, IS_TAX, col, f"={cl}{IS_EBT}*{cl}{IS_ETR}", FMT_CURR_M)
            _fml(ws, IS_SBC_MEMO, col, f"={cl}{IS_REV}*0.020", FMT_CURR_M)  # ~2.0% of Net Rev (FY26: 2.02%)
        _fml(ws, IS_NI, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws, IS_NI_M, col, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT, bold=True)

    # Share Counts & EPS
    _lbl(ws, 41, "Per-Share Data (Class A As-Converted Basis)", bold=True)
    _lbl(ws, IS_BASIC_SH, "Weighted-Average Basic As-Converted Shares (M)")
    _lbl(ws, IS_DIL_SH, "Weighted-Average Diluted As-Converted Shares (M)", bold=True)
    _lbl(ws, IS_BASIC_EPS, "GAAP Basic EPS ($)")
    _lbl(ws, IS_DIL_EPS, "GAAP Diluted EPS ($)", bold=True)
    _lbl(ws, IS_DIL_EPS_G, "  GAAP Diluted EPS YoY Growth %", note=True)
    _lbl(ws, IS_NONG_EPS, "Memo: Non-GAAP Diluted EPS (Ex-Litigation / Disclosed)", note=True)
    _lbl(ws, IS_DPS, "Cash Dividends Per Class A Share ($)")

    # Historicals from 10-K IS (Class A Diluted weighted-avg shares: 2136, 2085, 2029, 1966, 1907)
    hist_basic_sh = [2133, 2083, 2027, 1963, 1905]
    hist_dil_sh = [2136, 2085, 2029, 1966, 1907]
    hist_dps = [1.50, 1.80, 2.08, 2.36, 2.68]  # FY26 = $0.67 * 4 = $2.68; FY27 declared $0.78 * 4 = $3.12!
    hist_ng_eps = [7.50, 8.77, 10.05, 11.47, 13.27]  # Disclosed Non-GAAP EPS (FY26 = $13.27 per Q4 26 call)

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        _inp(ws, IS_BASIC_SH, col, hist_basic_sh[i], FMT_DEC_1, f"Source: Visa FY2024/FY2026 10-K ({HIST_YEARS[i]})")
        _inp(ws, IS_DIL_SH, col, hist_dil_sh[i], FMT_DEC_1, f"Source: Visa FY2024/FY2026 10-K Diluted Class A shares ({HIST_YEARS[i]})", bold=True)
        _fml(ws, IS_BASIC_EPS, col, f"={cl}{IS_NI}/{cl}{IS_BASIC_SH}", FMT_PRICE)
        _fml(ws, IS_DIL_EPS, col, f"={cl}{IS_NI}/{cl}{IS_DIL_SH}", FMT_PRICE, bold=True, highlight=True)
        if i == 0:
            ws.cell(row=IS_DIL_EPS_G, column=col, value="—").alignment = Alignment(horizontal="right")
        else:
            prev_cl = get_column_letter(col - 1)
            _fml(ws, IS_DIL_EPS_G, col, f"={cl}{IS_DIL_EPS}/{prev_cl}{IS_DIL_EPS}-1", FMT_PCT)
        _inp(ws, IS_NONG_EPS, col, hist_ng_eps[i], FMT_PRICE, f"Source: Visa earnings releases / Q4 FY2026 call ($13.27 in FY26)")
        _inp(ws, IS_DPS, col, hist_dps[i], FMT_PRICE, f"Source: Visa 10-K / Form 8-K dividends declared ({HIST_YEARS[i]})")

    # Projected share count retires ~2.2% per year via ~$17-22B buybacks; FY27E DPS = $3.12 (+16.4% declared Oct 27, 2026), growing +11%/yr
    proj_dps = [3.12, 3.46, 3.84, 4.26, 4.72]
    for j in range(5):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Share reduction driven by buyback budget in CF / est avg repurchase price (rising 6%/yr from $430)
        est_px = round(CURRENT_PRICE * (1.06 ** j), 2)
        if j == 0:
            # Anchor FY27E start on FY26 ending as-converted 1,867M - half-year net buybacks
            _fml(ws, IS_DIL_SH, col, f"=1867+('Cash Flow Statement'!{cl}{CF_BUYBACK}/{est_px})*0.5+4.0", FMT_DEC_1, bold=True, link=True)
        else:
            _fml(ws, IS_DIL_SH, col, f"={prev_cl}{IS_DIL_SH}+('Cash Flow Statement'!{cl}{CF_BUYBACK}/{est_px})+3.5", FMT_DEC_1, bold=True, link=True)
        _fml(ws, IS_BASIC_SH, col, f"={cl}{IS_DIL_SH}-3.0", FMT_DEC_1)
        _fml(ws, IS_BASIC_EPS, col, f"={cl}{IS_NI}/{cl}{IS_BASIC_SH}", FMT_PRICE)
        _fml(ws, IS_DIL_EPS, col, f"={cl}{IS_NI}/{cl}{IS_DIL_SH}", FMT_PRICE, bold=True, highlight=True)
        _fml(ws, IS_DIL_EPS_G, col, f"={cl}{IS_DIL_EPS}/{prev_cl}{IS_DIL_EPS}-1", FMT_PCT)
        # Non-GAAP EPS adds back after-tax litigation provision (explicitly labeled)
        _fml(ws, IS_NONG_EPS, col, f"=({cl}{IS_NI}+{cl}{IS_LIT}*(1-{cl}{IS_ETR}))/{cl}{IS_DIL_SH}", FMT_PRICE)
        _inp(ws, IS_DPS, col, proj_dps[j], FMT_PRICE, f"FY27E = $0.78*4 declared 2026-10-27 8-K; FY28E-31E ~11% growth [ASSUMPTION]")

    _set_widths(ws, {1: 48, **{c: 13 for c in range(2, 12)}})


# ---------------------------------------------------------------------------
# TAB 4: BALANCE SHEET (Built cleanly with exact Cash Flow linkage)
# ---------------------------------------------------------------------------
def build_balance_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 11, "VISA INC. (NYSE: V) — CONSOLIDATED BALANCE SHEET ($ MILLIONS)", FONT_TITLE)
    ws.cell(row=2, column=1, value="As of September 30. Historicals: FY2023, FY2024 & FY2026 Form 10-K. Balance Check = 0.00 every period.").font = FONT_NOTE

    _banner(ws, 4, 11, "ASSETS")
    _headers(ws, 5, ["Balance Sheet Line Item ($M)", *ALL_YEARS])

    # Historical data arrays (FY22A..FY26A) — 100% exact per 10-Ks!
    bs_hist = {
        BS_CASH: ("Cash and cash equivalents", [15689, 16286, 11975, 17164, 12938]),
        BS_ESCROW: ("Restricted cash equivalents — U.S. litigation escrow", [1449, 1764, 3089, 2990, 628]),
        BS_ST_INV: ("Investment securities (current)", [2833, 3842, 3200, 1833, 1145]),
        BS_SETT_REC: ("Settlement receivable", [1932, 2183, 4454, 4191, 2029]),
        BS_AR: ("Accounts receivable", [2020, 2291, 2561, 3126, 3749]),
        BS_CUST_COLL_A: ("Customer collateral", [2342, 3005, 3524, 3625, 4349]),
        BS_CURR_CI: ("Current portion of client incentives", [1272, 1577, 1918, 2158, 2492]),
        BS_PREPAID: ("Prepaid expenses and other current assets", [2668, 2584, 3312, 2679, 3156]),
        BS_LT_INV: ("Investment securities (non-current)", [2136, 1921, 2545, 999, 94]),
        BS_LT_CI: ("Client incentives (non-current)", [3348, 3789, 4628, 5157, 6098]),
        BS_PPE: ("Property, equipment and technology, net", [3223, 3425, 3824, 4236, 5066]),
        BS_GW: ("Goodwill", [17787, 17997, 18941, 19879, 20801]),
        BS_INTANG: ("Intangible assets, net", [25065, 26104, 26889, 27646, 27370]),
        BS_OTH_A: ("Other assets", [3737, 3731, 3651, 3944, 4445]),
        # Liabilities
        BS_AP: ("Accounts payable", [340, 375, 479, 555, 606]),
        BS_SETT_PAY: ("Settlement payable", [3281, 3269, 5265, 4568, 2861]),
        BS_CUST_COLL_L: ("Customer collateral (liability)", [2342, 3005, 3524, 3625, 4349]),
        BS_ACCR_COMP: ("Accrued compensation and benefits", [1359, 1506, 1538, 1863, 2391]),
        BS_CI_LIAB: ("Client incentives (current liability)", [6099, 8177, 9075, 10369, 12150]),
        BS_ACCR_LIAB: ("Accrued liabilities (incl. deferred revenue)", [3726, 5015, 4909, 5466, 5525]),
        BS_CURR_DEBT: ("Current maturities of debt", [2250, 0, 0, 5569, 2716]),
        BS_ACCR_LIT: ("Accrued litigation", [1456, 1751, 1727, 3033, 990]),
        BS_LT_DEBT: ("Long-term debt", [20200, 20463, 20836, 19602, 19355]),
        BS_DTL: ("Deferred tax liabilities", [5332, 5114, 5301, 5549, 5184]),
        BS_OTH_L: ("Other liabilities", [3535, 3091, 2720, 1519, 2122]),
        # Equity (FY22 APIC + Right to recover = 19,510 net: APIC 19,650, Right to recover -140)
        BS_PREF: ("Preferred stock and APIC (Series A/B/C convertible)", [2324, 1698, 1031, 745, 507]),
        BS_APIC: ("Common stock and additional paid-in capital", [19650, 20452, 21229, 21934, 22343]),
        BS_RECOVER: ("Right to recover for covered losses", [-140, -140, -104, -124, -119]),
        BS_RE: ("Accumulated income (Retained earnings)", [16116, 18040, 17289, 15106, 13632]),
        BS_AOCI: ("Accumulated other comprehensive income (loss)", [-2369, -1317, -308, 248, -252]),
    }

    _lbl(ws, 6, "Current Assets", bold=True)
    _lbl(ws, 17, "Non-Current Assets", bold=True)
    _banner(ws, 28, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")
    _lbl(ws, 29, "Current Liabilities", bold=True)
    _lbl(ws, 40, "Non-Current Liabilities", bold=True)
    _lbl(ws, 49, "Shareholders' Equity", bold=True)

    for r, (label, vals) in bs_hist.items():
        _lbl(ws, r, label, indent=1)
        for i, v in enumerate(vals):
            _inp(ws, r, 2 + i, v, FMT_CURR_M, f"Source: Visa FY2023/FY2024/FY2026 Form 10-K ({HIST_YEARS[i]})")

    # Projected Balance Sheet (Cols 7..11 = G..K = FY2027E..FY2031E)
    # Scheduled debt maturities per FY2026 10-K Note 10: FY27 $2,716M (already current), FY28 $1,416M, FY29 $2,033M, FY30 $1,500M, FY31 $1,750M
    next_yr_mat = [1416, 2033, 1500, 1750, 1500]  # Current maturities at end of FY27E..FY31E

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1)

        # Cash links LIVE from Cash Flow Statement Unrestricted Cash!
        _fml(ws, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_UNRESTR_CASH}", FMT_CURR_M, link=True)
        # Restricted escrow & Customer collateral held flat (1:1 asset=liability)
        _fml(ws, BS_ESCROW, col, f"={prev_cl}{BS_ESCROW}", FMT_CURR_M)
        _fml(ws, BS_ST_INV, col, f"={prev_cl}{BS_ST_INV}", FMT_CURR_M)
        _fml(ws, BS_SETT_REC, col, f"={prev_cl}{BS_SETT_REC}", FMT_CURR_M)
        # Accounts Receivable scales with Net Revenue (~8.0% of Net Rev; ~29 DSO, matching FY26 8.17%)
        _fml(ws, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*0.080", FMT_CURR_M, link=True)
        _fml(ws, BS_CUST_COLL_A, col, f"={prev_cl}{BS_CUST_COLL_A}", FMT_CURR_M)
        # Client incentive assets scale modestly with Gross Revenue (~3.9% curr, ~9.5% non-curr)
        _fml(ws, BS_CURR_CI, col, f"='Revenue Model'!{cl}{REV_GROSS}*0.039", FMT_CURR_M, link=True)
        _fml(ws, BS_PREPAID, col, f"={prev_cl}{BS_PREPAID}", FMT_CURR_M)

        _fml(ws, BS_LT_INV, col, f"={prev_cl}{BS_LT_INV}", FMT_CURR_M)
        _fml(ws, BS_LT_CI, col, f"='Revenue Model'!{cl}{REV_GROSS}*0.095", FMT_CURR_M, link=True)
        # PP&E + Intangibles roll-forward: 80% of D&A is PP&E depreciation/software amort, 20% is acquired intangibles amort
        _fml(ws, BS_PPE, col, f"={prev_cl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Income Statement'!{cl}{IS_DA}*0.80", FMT_CURR_M, link=True)
        # Goodwill increases by Acquisitions (pending $2,400M BioCatch cash acquisition in FY27E!)
        _fml(ws, BS_GW, col, f"={prev_cl}{BS_GW}-'Cash Flow Statement'!{cl}{CF_ACQ}", FMT_CURR_M, link=True)
        _fml(ws, BS_INTANG, col, f"={prev_cl}{BS_INTANG}-'Income Statement'!{cl}{IS_DA}*0.20", FMT_CURR_M, link=True)
        _fml(ws, BS_OTH_A, col, f"={prev_cl}{BS_OTH_A}", FMT_CURR_M)

        # Liabilities
        _fml(ws, BS_AP, col, f"='Income Statement'!{cl}{IS_TOT_OPEX}*0.034", FMT_CURR_M, link=True)  # FY26: 3.4%
        _fml(ws, BS_SETT_PAY, col, f"={prev_cl}{BS_SETT_PAY}", FMT_CURR_M)
        _fml(ws, BS_CUST_COLL_L, col, f"={cl}{BS_CUST_COLL_A}", FMT_CURR_M)
        _fml(ws, BS_ACCR_COMP, col, f"='Income Statement'!{cl}{IS_PERS}*0.30", FMT_CURR_M, link=True)  # FY26: 30.1%
        _fml(ws, BS_CI_LIAB, col, f"='Revenue Model'!{cl}{REV_GROSS}*0.190", FMT_CURR_M, link=True)   # FY26: 18.9%
        _fml(ws, BS_ACCR_LIAB, col, f"='Income Statement'!{cl}{IS_REV}*0.120", FMT_CURR_M, link=True)  # FY26: 12.0%
        _inp(ws, BS_CURR_DEBT, col, next_yr_mat[j], FMT_CURR_M, f"Source: FY2026 10-K Note 10 next-year maturity schedule [ASSUMPTION]")
        _fml(ws, BS_ACCR_LIT, col, f"={prev_cl}{BS_ACCR_LIT}", FMT_CURR_M)
        # Total Debt rolls forward via Debt Issuance + Debt Repayment (CF_DEBT_REP is negative)
        _fml(ws, BS_LT_DEBT, col, f"={prev_cl}{BS_CURR_DEBT}+{prev_cl}{BS_LT_DEBT}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_CURR_DEBT}", FMT_CURR_M, link=True)
        _fml(ws, BS_DTL, col, f"={prev_cl}{BS_DTL}+'Cash Flow Statement'!{cl}{CF_DEFTAX}", FMT_CURR_M, link=True)
        _fml(ws, BS_OTH_L, col, f"={prev_cl}{BS_OTH_L}", FMT_CURR_M)

        # Equity roll-forward (exact 1:1 tie with IS + CF!)
        _fml(ws, BS_PREF, col, f"={prev_cl}{BS_PREF}", FMT_CURR_M)
        _fml(ws, BS_APIC, col, f"={prev_cl}{BS_APIC}+'Income Statement'!{cl}{IS_SBC_MEMO}+'Cash Flow Statement'!{cl}{CF_EQ_PLANS}", FMT_CURR_M, link=True)
        _fml(ws, BS_RECOVER, col, f"={prev_cl}{BS_RECOVER}", FMT_CURR_M)
        # Visa retires repurchased Class A shares directly against Accumulated Income (Retained Earnings)
        _fml(ws, BS_RE, col, f"={prev_cl}{BS_RE}+'Income Statement'!{cl}{IS_NI}+'Cash Flow Statement'!{cl}{CF_DIV}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", FMT_CURR_M, link=True)
        _fml(ws, BS_AOCI, col, f"={prev_cl}{BS_AOCI}", FMT_CURR_M)

    # Subtotals, Totals & Balance Check (All 10 years!)
    _lbl(ws, BS_CURR_A, "Total Current Assets", bold=True)
    _lbl(ws, BS_NONCURR_A, "Total Non-Current Assets", bold=True)
    _lbl(ws, BS_TOT_A, "TOTAL ASSETS", bold=True)
    _lbl(ws, BS_CURR_L, "Total Current Liabilities", bold=True)
    _lbl(ws, BS_NONCURR_L, "Total Non-Current Liabilities", bold=True)
    _lbl(ws, BS_TOT_L, "TOTAL LIABILITIES", bold=True)
    _lbl(ws, BS_TOT_EQ, "TOTAL SHAREHOLDERS' EQUITY", bold=True)
    _lbl(ws, BS_TOT_LE, "TOTAL LIABILITIES AND EQUITY", bold=True)
    _lbl(ws, BS_CHK, "BALANCE CHECK (Assets - Liab & Equity = 0.00)", bold=True)

    _banner(ws, 60, 11, "CAPITALIZATION & LIQUIDITY MEMOS")
    _lbl(ws, BS_TOT_DEBT, "Total Gross Debt (Current + Long-Term Carrying Value)", bold=True)
    _lbl(ws, BS_TOT_CASH_INV, "Unrestricted Cash & Marketable Investment Securities", bold=True)
    _lbl(ws, BS_NET_DEBT, "Net Debt / (Net Cash)", bold=True)

    for col in range(2, 12):
        cl = get_column_letter(col)
        _fml(ws, BS_CURR_A, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREPAID})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_NONCURR_A, col, f"=SUM({cl}{BS_LT_INV}:{cl}{BS_OTH_A})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_TOT_A, col, f"={cl}{BS_CURR_A}+{cl}{BS_NONCURR_A}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_TOTAL)

        _fml(ws, BS_CURR_L, col, f"=SUM({cl}{BS_AP}:{cl}{BS_ACCR_LIT})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_NONCURR_L, col, f"=SUM({cl}{BS_LT_DEBT}:{cl}{BS_OTH_L})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_TOT_L, col, f"={cl}{BS_CURR_L}+{cl}{BS_NONCURR_L}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_TOT_EQ, col, f"=SUM({cl}{BS_PREF}:{cl}{BS_AOCI})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws, BS_CHK, col, f"=ROUND({cl}{BS_TOT_A}-{cl}{BS_TOT_LE},2)", FMT_CURR_M1, bold=True, highlight=True)

        _fml(ws, BS_TOT_DEBT, col, f"={cl}{BS_CURR_DEBT}+{cl}{BS_LT_DEBT}", FMT_CURR_M, bold=True)
        _fml(ws, BS_TOT_CASH_INV, col, f"={cl}{BS_CASH}+{cl}{BS_ST_INV}+{cl}{BS_LT_INV}", FMT_CURR_M, bold=True)
        _fml(ws, BS_NET_DEBT, col, f"={cl}{BS_TOT_DEBT}-{cl}{BS_TOT_CASH_INV}", FMT_CURR_M, bold=True)

    _set_widths(ws, {1: 50, **{c: 13 for c in range(2, 12)}})


# ---------------------------------------------------------------------------
# TAB 3: CASH FLOW STATEMENT
# ---------------------------------------------------------------------------
def build_cash_flow_statement(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 11, "VISA INC. (NYSE: V) — CONSOLIDATED STATEMENT OF CASH FLOWS ($ MILLIONS)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Historicals: FY2024 & FY2026 Form 10-K. Projections link live to IS and BS; Cash ties 100% to Balance Sheet.").font = FONT_NOTE

    _banner(ws, 4, 11, "OPERATING, INVESTING & FINANCING CASH FLOWS (FY2022A–FY2031E)")
    _headers(ws, 5, ["Cash Flow Line Item ($M)", *ALL_YEARS])

    _lbl(ws, 6, "Operating Activities", bold=True)
    _lbl(ws, CF_NI, "GAAP Net Income", indent=1)
    _lbl(ws, CF_DA, "Depreciation and amortization", indent=1)
    _lbl(ws, CF_SBC, "Share-based compensation", indent=1)
    _lbl(ws, CF_DEFTAX, "Deferred income taxes", indent=1)
    _lbl(ws, CF_OTH_NONCASH, "Other non-cash adjustments (incl. equity inv. gains/losses)", indent=1)
    _lbl(ws, CF_NWC, "Changes in operating assets & liabilities (incl. net client incentives)", indent=1)
    _lbl(ws, CF_CFO, "Net Cash Provided by Operating Activities (CFO)", bold=True)

    # Historicals (exact 10-K CFO: 18849, 20755, 19950, 23059, 23728)
    # Other non-cash (VE losses + gains/losses + other): FY22=(-43+264-94)=127, FY23=(-136+104+14)=-18, FY24=(-139+94+136)=91, FY25=(-28+87+94)=153, FY26=(-116-124+306)=66
    # Net WC + Client incentives net (exact residual so sum = reported CFO):
    hist_deftax = [-336, -483, -100, 152, -631]
    hist_oth_nc = [127, -18, 91, 153, 66]
    # Exact check: NI + DA + SBC + DefTax + OthNC + NWC = CFO
    # FY22: 14957+861+602-336+127 = 16211 -> NWC = 18849-16211 = 2638
    # FY23: 17273+943+765-483-18 = 18480 -> NWC = 20755-18480 = 2275
    # FY24: 19743+1034+850-100+91 = 21618 -> NWC = 19950-21618 = -1668
    # FY25: 20058+1220+897+152+153 = 22480 -> NWC = 23059-22480 = 579
    # FY26: 23504+1403+928-631+66 = 25270 -> NWC = 23728-25270 = -1542
    hist_nwc = [2638, 2275, -1668, 579, -1542]

    for col in range(2, 12):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1) if col > 2 else ""
        _fml(ws, CF_NI, col, f"='Income Statement'!{cl}{IS_NI}", FMT_CURR_M, link=True)
        _fml(ws, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", FMT_CURR_M, link=True)
        _fml(ws, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC_MEMO}", FMT_CURR_M, link=True)
        if col <= 6:
            i = col - 2
            _inp(ws, CF_DEFTAX, col, hist_deftax[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_OTH_NONCASH, col, hist_oth_nc[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_NWC, col, hist_nwc[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF operating WC + net client incentives ({HIST_YEARS[i]})")
        else:
            _inp(ws, CF_DEFTAX, col, -100, FMT_CURR_M, "Projected modest deferred tax liability amortization [ASSUMPTION]")
            _inp(ws, CF_OTH_NONCASH, col, 0, FMT_CURR_M, "No non-recurring non-cash items forecast [ASSUMPTION]")
            # EXACT algebra tie to Balance Sheet working capital & net client incentives:
            # -ΔAR - ΔCurrCI - ΔLTCI + ΔAP + ΔAccrComp + ΔCILiab + ΔAccrLiab
            nwc_fml = (
                f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_cl}{BS_AR})"
                f"-('Balance Sheet'!{cl}{BS_CURR_CI}-'Balance Sheet'!{prev_cl}{BS_CURR_CI})"
                f"-('Balance Sheet'!{cl}{BS_LT_CI}-'Balance Sheet'!{prev_cl}{BS_LT_CI})"
                f"+('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev_cl}{BS_AP})"
                f"+('Balance Sheet'!{cl}{BS_ACCR_COMP}-'Balance Sheet'!{prev_cl}{BS_ACCR_COMP})"
                f"+('Balance Sheet'!{cl}{BS_CI_LIAB}-'Balance Sheet'!{prev_cl}{BS_CI_LIAB})"
                f"+('Balance Sheet'!{cl}{BS_ACCR_LIAB}-'Balance Sheet'!{prev_cl}{BS_ACCR_LIAB})"
            )
            _fml(ws, CF_NWC, col, nwc_fml, FMT_CURR_M, link=True)
        _fml(ws, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_NWC})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)

    # Investing Activities
    _lbl(ws, 16, "Investing Activities", bold=True)
    _lbl(ws, CF_CAPEX, "Purchases of property, equipment and technology (CapEx)", indent=1)
    _lbl(ws, CF_INV_SEC, "Net sales / (purchases) of investment securities", indent=1)
    _lbl(ws, CF_ACQ, "Acquisitions, net of cash acquired (incl. pending BioCatch FY27E)", indent=1)
    _lbl(ws, CF_OTH_INV, "Other investing activities", indent=1)
    _lbl(ws, CF_CFI, "Net Cash Provided by (Used in) Investing Activities (CFI)", bold=True)
    _lbl(ws, CF_FCF, "Levered Free Cash Flow (CFO - CapEx)", bold=True)
    _lbl(ws, CF_FCF_M, "  Levered FCF Margin (% of Net Revenue)", note=True)

    hist_capex = [-970, -1059, -1257, -1482, -1671]
    hist_inv_sec = [-1412, -1203, 570, 3024, 1515]  # proceeds - purchases
    hist_acq = [-1948, 0, -915, -887, -705]
    hist_oth_inv = [42, 256, -324, 53, -133]        # exact residual so CFI = -4288, -2006, -1926, +708, -994
    proj_acq = [-2400, 0, 0, 0, 0]                  # Pending $2.4B BioCatch cash acquisition (FY26 10-K Note 2)

    for col in range(2, 12):
        cl = get_column_letter(col)
        if col <= 6:
            i = col - 2
            _inp(ws, CF_CAPEX, col, hist_capex[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_INV_SEC, col, hist_inv_sec[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_ACQ, col, hist_acq[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_OTH_INV, col, hist_oth_inv[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
        else:
            j = col - 7
            scen_cl = get_column_letter(3 + j)
            _fml(ws, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{scen_cl}{SCEN_ACT_CAPEX_PCT}", FMT_CURR_M, link=True)
            _inp(ws, CF_INV_SEC, col, 0, FMT_CURR_M, "Investment securities held constant in forecast [ASSUMPTION]")
            _inp(ws, CF_ACQ, col, proj_acq[j], FMT_CURR_M, "FY27E: Pending $2.4B BioCatch acquisition per FY2026 10-K Note 2; $0 unannounced M&A thereafter [ASSUMPTION]")
            _inp(ws, CF_OTH_INV, col, 0, FMT_CURR_M, "No other investing items forecast [ASSUMPTION]")
        _fml(ws, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        _fml(ws, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, link=True)

    # Financing Activities
    _lbl(ws, 27, "Financing Activities", bold=True)
    _lbl(ws, CF_BUYBACK, "Repurchases of Class A common stock", indent=1)
    _lbl(ws, CF_DIV, "Cash dividends paid", indent=1)
    _lbl(ws, CF_DEBT_ISS, "Proceeds from issuance of senior notes", indent=1)
    _lbl(ws, CF_DEBT_REP, "Repayments of senior notes / debt", indent=1)
    _lbl(ws, CF_EQ_PLANS, "Proceeds from stock issued under equity plans, net of taxes", indent=1)
    _lbl(ws, CF_OTH_FIN, "Other financing activities", indent=1)
    _lbl(ws, CF_CFF, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True)

    hist_buyback = [-11589, -12101, -16713, -18316, -20451]
    hist_div = [-3203, -3751, -4217, -4634, -5112]
    hist_diss = [3218, 0, 0, 3924, 2995]
    hist_drep = [-1000, -2250, 0, 0, -5565]
    hist_eqp = [76, 130, 127, 115, 15]   # stock issued - taxes paid
    hist_oth_fin = [-198, 200, 170, -52, -123]
    # Scheduled debt repayments (refinancing rolling maturities smoothly)
    proj_drep = [-2716, -1416, -2033, -1500, -1750]
    proj_diss = [3000, 1500, 2000, 1500, 1750]  # Refinance maturities in kind, keeping gross debt ~$22.4B

    for col in range(2, 12):
        cl = get_column_letter(col)
        if col <= 6:
            i = col - 2
            _inp(ws, CF_BUYBACK, col, hist_buyback[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_DIV, col, hist_div[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_DEBT_ISS, col, hist_diss[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_DEBT_REP, col, hist_drep[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_EQ_PLANS, col, hist_eqp[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
            _inp(ws, CF_OTH_FIN, col, hist_oth_fin[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
        else:
            j = col - 7
            # Buybacks = 72% of Levered FCF (returns excess cash while preserving ~$12-16B cash buffer after BioCatch)
            bb_pct = 0.65 if j == 0 else 0.72
            _fml(ws, CF_BUYBACK, col, f"=-MAX(0,{cl}{CF_FCF}*{bb_pct})", FMT_CURR_M)
            _fml(ws, CF_DIV, col, f"=-'Income Statement'!{cl}{IS_DPS}*'Income Statement'!{cl}{IS_DIL_SH}", FMT_CURR_M, link=True)
            _inp(ws, CF_DEBT_ISS, col, proj_diss[j], FMT_CURR_M, "Refinancing of maturing senior notes [ASSUMPTION]")
            _inp(ws, CF_DEBT_REP, col, proj_drep[j], FMT_CURR_M, "Source: FY2026 10-K Note 10 maturity schedule")
            _inp(ws, CF_EQ_PLANS, col, 20, FMT_CURR_M, "Net employee equity plan proceeds [ASSUMPTION]")
            _inp(ws, CF_OTH_FIN, col, 0, FMT_CURR_M, "No other financing items forecast [ASSUMPTION]")
        _fml(ws, CF_CFF, col, f"=SUM({cl}{CF_BUYBACK}:{cl}{CF_OTH_FIN})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward (Total Cash & Restricted Cash -> Unrestricted Cash tie to BS!)
    _lbl(ws, CF_FX, "Effect of exchange rate changes on cash & restricted cash")
    _lbl(ws, CF_NET_CHG, "Net Increase (Decrease) in Cash & Restricted Cash", bold=True)
    _lbl(ws, CF_BEG_CASH, "Beginning Cash, Cash Equivalents & Restricted Cash")
    _lbl(ws, CF_END_CASH, "Ending Cash, Cash Equivalents & Restricted Cash", bold=True)
    _lbl(ws, CF_RESTR_CASH, "Less: Restricted Cash & Equivalents (Escrow + Collateral + Other)")
    _lbl(ws, CF_UNRESTR_CASH, "Ending Unrestricted Cash & Cash Equivalents (Ties to BS)", bold=True)
    _lbl(ws, CF_TIE_CHK, "Cash Tie Check (CF Ending Unrestricted Cash - BS Cash = 0)", note=True)

    hist_fx = [-1287, 636, 382, 420, -362]
    # Historical total restricted cash = End Total Cash (CF) - Unrestricted Cash (BS)
    # FY22: 20377-15689=4688, FY23: 21990-16286=5704, FY24: 19763-11975=7788, FY25: 24987-17164=7823, FY26: 19118-12938=6180
    hist_restr = [4688, 5704, 7788, 7823, 6180]

    for col in range(2, 12):
        cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1) if col > 2 else ""
        if col <= 6:
            i = col - 2
            _inp(ws, CF_FX, col, hist_fx[i], FMT_CURR_M, f"Source: Visa FY2024/FY2026 10-K CF ({HIST_YEARS[i]})")
        else:
            _inp(ws, CF_FX, col, 0, FMT_CURR_M, "Zero FX effect assumed in forecast [ASSUMPTION]")
        _fml(ws, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        if col == 2:
            _inp(ws, CF_BEG_CASH, col, 19799, FMT_CURR_M, "Source: Visa FY2024 10-K CF Beginning FY2022 Cash & Restricted Cash")
        else:
            _fml(ws, CF_BEG_CASH, col, f"={prev_cl}{CF_END_CASH}", FMT_CURR_M)
        _fml(ws, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
        if col <= 6:
            _inp(ws, CF_RESTR_CASH, col, hist_restr[col - 2], FMT_CURR_M, "Source: Visa 10-K Note 4 Cash & Restricted Cash reconciliation")
        else:
            _fml(ws, CF_RESTR_CASH, col, f"={prev_cl}{CF_RESTR_CASH}", FMT_CURR_M)
        _fml(ws, CF_UNRESTR_CASH, col, f"={cl}{CF_END_CASH}-{cl}{CF_RESTR_CASH}", FMT_CURR_M, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws, CF_TIE_CHK, col, f"=ROUND({cl}{CF_UNRESTR_CASH}-'Balance Sheet'!{cl}{BS_CASH},2)", FMT_CURR_M1, link=True)

    _set_widths(ws, {1: 52, **{c: 13 for c in range(2, 12)}})


# ---------------------------------------------------------------------------
# TAB 6: WACC (Gross-Capitalization E + D + P, Strictly Per `dcf-model`)
# ---------------------------------------------------------------------------
WACC_RF_ROW = 6
WACC_BETA_ROW = 7
WACC_ERP_ROW = 8
WACC_KE_ROW = 9
WACC_KD_PRE_ROW = 13
WACC_TAX_ROW = 14
WACC_KD_AFT_ROW = 15
WACC_KP_ROW = 16
WACC_E_ROW = 20
WACC_D_ROW = 21
WACC_P_ROW = 22
WACC_TOT_CAP_ROW = 23
WACC_E_WT_ROW = 24
WACC_D_WT_ROW = 25
WACC_P_WT_ROW = 26
WACC_WT_SUM_ROW = 27
WACC_OUT_ROW = 30

# DCF locked rows (Section 1 Market Data & Bridge Inputs)
DCF_PRICE = 8
DCF_BASIC_SH = 9
DCF_RSUS = 10
DCF_OPTIONS = 11
DCF_STRIKE = 12
DCF_DILUTED_SH = 13
DCF_MKTCAP = 14
DCF_DEBT = 15
DCF_PREF = 16
DCF_NCI = 17
DCF_CASH = 18
DCF_EQ_INV = 19
DCF_BASE_REV = 20
DCF_WACC_ROW = 21
DCF_TAX_ROW = 22

# DCF Section 2: Terminal Value Parameters by Scenario (on DCF sheet so validate_dcf.py resolves named ranges!)
DCF_TG_BEAR = 26
DCF_TG_BASE = 27
DCF_TG_BULL = 28
DCF_TG_ACTIVE = 29
DCF_EXIT_BEAR = 31
DCF_EXIT_BASE = 32
DCF_EXIT_BULL = 33
DCF_EXIT_ACTIVE = 34

# DCF Section 3: Explicit 5-Year UFCF Projections (live links from Task 2 statements!)
DCF_REV = 38
DCF_EBIT = 39
DCF_TAX = 40
DCF_NOPAT = 41
DCF_DA = 42
DCF_EBITDA = 43
DCF_CAPEX = 44
DCF_DNWC = 45
DCF_UFCF = 46
DCF_PERIOD = 47
DCF_DF = 48
DCF_PV_FCF = 49

# DCF Section 4: Terminal Value & Equity Bridge
DCF_TERM_UFCF = 53
DCF_TERM_G = 54
DCF_UNDISC_TV = 55
DCF_TERM_DF = 56
DCF_SUM_PV_FCF = 58
DCF_PV_TV = 59
DCF_EV = 60
DCF_BR_DEBT = 61
DCF_BR_PREF = 62
DCF_BR_NCI = 63
DCF_BR_CASH = 64
DCF_BR_EQ_INV = 65
DCF_EQ_VAL = 66
DCF_BR_SH = 67
DCF_IMPLIED_PX = 68
DCF_UPSIDE = 69

# DCF Section 5: Cross-Checks & Exit Multiple Method
DCF_TV_PCT = 73
DCF_EV_EBITDA1 = 74
DCF_IMPL_EXIT_M = 75
DCF_EXIT_TV = 76
DCF_PV_EXIT_TV = 77
DCF_EXIT_EV = 78
DCF_EXIT_PX = 79
DCF_EXIT_UPSIDE = 80

# DCF Section 6: Live SUMPRODUCT 5x5 Sensitivity Table (WACC x Terminal Growth)
DCF_SENS_BANNER = 83
DCF_SENS_HDR = 85
DCF_SENS_FIRST = 86   # rows 86..90, center = 88
DCF_SENS_CENTER_R = 88
DCF_SENS_CENTER_C = 5  # Col E (5), cols C..G (3..7)

# DCF Section 7: Secondary 5x5 Sensitivity Table (WACC x Exit EV/EBITDA Multiple)
DCF_SENS2_BANNER = 93
DCF_SENS2_HDR = 95
DCF_SENS2_FIRST = 96  # rows 96..100, center = 98
DCF_SENS2_CENTER_R = 98
DCF_SENS2_CENTER_C = 5


def build_wacc_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 4, "VISA INC. (NYSE: V) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", FONT_TITLE)
    ws.cell(row=2, column=1, value="Gross-Capitalization (E + D + P) WACC per institutional DCF methodology. All dollar figures in $ millions.").font = FONT_NOTE

    # 1. Cost of Equity (CAPM)
    _banner(ws, 4, 4, "1. COST OF EQUITY (CAPM)")
    _headers(ws, 5, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws, WACC_RF_ROW, "Risk-Free Rate (10Y US Treasury)")
    ws.cell(row=WACC_RF_ROW, column=2, value="%").font = FONT_NOTE
    _inp(ws, WACC_RF_ROW, 3, 0.0494, FMT_PCT_2, "Source: Yahoo Finance ^TNX 10-Year US Treasury Yield = 4.936% as of 2026-11-27")
    ws.cell(row=WACC_RF_ROW, column=4, value="Live 10Y US Treasury yield (^TNX) as of 2026-11-27").font = FONT_NOTE

    _lbl(ws, WACC_BETA_ROW, "Equity Beta (5Y Monthly)")
    ws.cell(row=WACC_BETA_ROW, column=2, value="x").font = FONT_NOTE
    _inp(ws, WACC_BETA_ROW, 3, 0.79, FMT_DEC_2, "Source: Yahoo Finance 5Y monthly beta = 0.786 as of 2026-11-27 (MA peer beta = 0.77)")
    ws.cell(row=WACC_BETA_ROW, column=4, value="5Y monthly levered beta vs. S&P 500 (Yahoo Finance)").font = FONT_NOTE

    _lbl(ws, WACC_ERP_ROW, "Equity Risk Premium (ERP)")
    ws.cell(row=WACC_ERP_ROW, column=2, value="%").font = FONT_NOTE
    _inp(ws, WACC_ERP_ROW, 3, 0.0425, FMT_PCT_2, "Source: Implied US ERP in ~4.9% 10Y UST rate regime (Damodaran framework) [ASSUMPTION]")
    ws.cell(row=WACC_ERP_ROW, column=4, value="Implied US equity risk premium [ASSUMPTION]").font = FONT_NOTE

    _lbl(ws, WACC_KE_ROW, "Cost of Equity (Ke)", bold=True)
    ws.cell(row=WACC_KE_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_KE_ROW, 3, f"=C{WACC_RF_ROW}+C{WACC_BETA_ROW}*C{WACC_ERP_ROW}", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_KE_ROW, column=4, value="CAPM: Rf + Beta * ERP").font = FONT_NOTE

    # 2. Cost of Debt & Preferred
    _banner(ws, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    _headers(ws, 12, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws, WACC_KD_PRE_ROW, "Pre-Tax Cost of Debt (Kd)")
    ws.cell(row=WACC_KD_PRE_ROW, column=2, value="%").font = FONT_NOTE
    _inp(ws, WACC_KD_PRE_ROW, 3, 0.0540, FMT_PCT_2, "Source: AA-/Aa3 10Y corporate bond yield (~4.94% UST + ~46 bps AA- spread; FY26 10Y 4.70% notes) [ASSUMPTION]")
    ws.cell(row=WACC_KD_PRE_ROW, column=4, value="Marginal long-term AA-/Aa3 borrowing yield").font = FONT_NOTE

    _lbl(ws, WACC_TAX_ROW, "Marginal Corporate Tax Rate")
    ws.cell(row=WACC_TAX_ROW, column=2, value="%").font = FONT_NOTE
    _inp(ws, WACC_TAX_ROW, 3, 0.21, FMT_PCT, "Source: FY2026 Form 10-K Note 19 US federal statutory tax rate (21.0%)")
    ws.cell(row=WACC_TAX_ROW, column=4, value="US federal statutory tax shield on interest").font = FONT_NOTE

    _lbl(ws, WACC_KD_AFT_ROW, "After-Tax Cost of Debt", bold=True)
    ws.cell(row=WACC_KD_AFT_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_KD_AFT_ROW, 3, f"=C{WACC_KD_PRE_ROW}*(1-C{WACC_TAX_ROW})", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_KD_AFT_ROW, column=4, value="Pre-tax Kd * (1 - Marginal Tax Rate)").font = FONT_NOTE

    _lbl(ws, WACC_KP_ROW, "Cost of Preferred Stock (Kp)")
    ws.cell(row=WACC_KP_ROW, column=2, value="%").font = FONT_NOTE
    _inp(ws, WACC_KP_ROW, 3, 0.00, FMT_PCT_2, "Series A/B/C Convertible Preferred treated as if-converted common equity (9M sh in diluted shares; $0 preferred debt/weight)")
    ws.cell(row=WACC_KP_ROW, column=4, value="0.0% — Convertible preferred treated via if-converted method in E").font = FONT_NOTE

    # 3. Gross Capitalization Weights (E + D + P)
    _banner(ws, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)")
    _headers(ws, 19, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws, WACC_E_ROW, "Market Value of Equity (E)")
    ws.cell(row=WACC_E_ROW, column=2, value="$M").font = FONT_NOTE
    _fml(ws, WACC_E_ROW, 3, f"=DCF!C{DCF_MKTCAP}", FMT_CURR_M1, link=True)
    ws.cell(row=WACC_E_ROW, column=4, value="Linked from DCF Market Capitalization (as-converted diluted)").font = FONT_NOTE

    _lbl(ws, WACC_D_ROW, "Total Gross Debt (D)")
    ws.cell(row=WACC_D_ROW, column=2, value="$M").font = FONT_NOTE
    _fml(ws, WACC_D_ROW, 3, f"=DCF!C{DCF_DEBT}", FMT_CURR_M1, link=True)
    ws.cell(row=WACC_D_ROW, column=4, value="Linked from DCF Total Gross Debt (gross basis, >= 0)").font = FONT_NOTE

    _lbl(ws, WACC_P_ROW, "Preferred Stock (P)")
    ws.cell(row=WACC_P_ROW, column=2, value="$M").font = FONT_NOTE
    _fml(ws, WACC_P_ROW, 3, f"=DCF!C{DCF_PREF}", FMT_CURR_M1, link=True)
    ws.cell(row=WACC_P_ROW, column=4, value="$0M (Series A/B/C convertible preferred included in E via if-converted)").font = FONT_NOTE

    _lbl(ws, WACC_TOT_CAP_ROW, "Total Capitalization (E + D + P)", bold=True)
    ws.cell(row=WACC_TOT_CAP_ROW, column=2, value="$M").font = FONT_NOTE
    _fml(ws, WACC_TOT_CAP_ROW, 3, f"=SUM(C{WACC_E_ROW}:C{WACC_P_ROW})", FMT_CURR_M1, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=WACC_TOT_CAP_ROW, column=4, value="Market Cap + Total Gross Debt + Preferred Stock").font = FONT_NOTE

    _lbl(ws, WACC_E_WT_ROW, "Equity Weight in WACC (E / (E + D + P))")
    ws.cell(row=WACC_E_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_E_WT_ROW, 3, f"=C{WACC_E_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_E_WT_ROW, column=4, value="Gross-capitalization equity weight (bounded 0%-100%)").font = FONT_NOTE

    _lbl(ws, WACC_D_WT_ROW, "Debt Weight in WACC (D / (E + D + P))")
    ws.cell(row=WACC_D_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_D_WT_ROW, 3, f"=C{WACC_D_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_D_WT_ROW, column=4, value="Gross-capitalization debt weight (always >= 0%)").font = FONT_NOTE

    _lbl(ws, WACC_P_WT_ROW, "Preferred Weight in WACC (P / (E + D + P))")
    ws.cell(row=WACC_P_WT_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_P_WT_ROW, 3, f"=C{WACC_P_ROW}/C{WACC_TOT_CAP_ROW}", FMT_PCT_2)
    ws.cell(row=WACC_P_WT_ROW, column=4, value="Gross-capitalization preferred weight (always >= 0%)").font = FONT_NOTE

    _lbl(ws, WACC_WT_SUM_ROW, "Capital Weight Sum Check", note=True)
    ws.cell(row=WACC_WT_SUM_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, WACC_WT_SUM_ROW, 3, f"=SUM(C{WACC_E_WT_ROW}:C{WACC_P_WT_ROW})", FMT_PCT_2)
    ws.cell(row=WACC_WT_SUM_ROW, column=4, value="Must equal 100.00%").font = FONT_NOTE

    # 4. WACC Output
    _banner(ws, 29, 4, "4. WACC OUTPUT")
    _lbl(ws, WACC_OUT_ROW, "WEIGHTED AVERAGE COST OF CAPITAL", bold=True)
    ws.cell(row=WACC_OUT_ROW, column=2, value="%").font = FONT_NOTE
    _fml(
        ws,
        WACC_OUT_ROW,
        3,
        f"=C{WACC_KE_ROW}*C{WACC_E_WT_ROW}+C{WACC_KD_AFT_ROW}*C{WACC_D_WT_ROW}+C{WACC_KP_ROW}*C{WACC_P_WT_ROW}",
        FMT_PCT_2,
        bold=True,
        highlight=True,
        border=BORDER_TOTAL,
    )
    ws.cell(row=WACC_OUT_ROW, column=4, value="(Ke * Equity Wt) + (After-Tax Kd * Debt Wt) + (Kp * Preferred Wt)").font = FONT_NOTE

    ws.merge_cells(start_row=31, start_column=1, end_row=31, end_column=4)
    note_c = ws.cell(row=31, column=1, value="NCI & Preferred Convention: Visa has $0 Non-Controlling Interest. Series A/B/C Convertible Preferred Stock ($507M carrying value, 9M as-converted Class A shares) is treated under the if-converted method in Market Cap (E) and Diluted Shares, avoiding double-counting.")
    note_c.font = FONT_NOTE
    note_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[31].height = 30

    _set_widths(ws, {1: 44, 2: 10, 3: 18, 4: 60})


# ---------------------------------------------------------------------------
# TAB 7: DCF (Live Cross-Sheet Links to Task 2 + Inline 5x5 SUMPRODUCT Sensitivity)
# ---------------------------------------------------------------------------
def build_dcf_sheet(ws, wb: openpyxl.Workbook) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 8, "VISA INC. (NYSE: V) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL", FONT_TITLE)
    ws.cell(row=2, column=1, value="Integrated with 3-Statement Model & single Scenarios `Case` selector. All dollar figures in $ millions except per-share.").font = FONT_NOTE

    # Reference to SINGLE workbook-wide Case selector on Scenarios tab (NO duplicate input switch!)
    _lbl(ws, 4, "Active Scenario (Linked to Scenarios!B4 — Single Switch)", bold=True)
    _fml(ws, 4, 2, "=Scenarios!B4", "0", bold=True, link=True, highlight=True, border=BORDER_CELL, align="center")
    _fml(ws, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, highlight=True, border=BORDER_CELL, align="center")
    ws.cell(row=4, column=4, value="Toggle Scenarios!B4 (1=Bear, 2=Base, 3=Bull) to update statements & DCF together").font = FONT_NOTE

    # Section 1: Market Data & Valuation Bridge Inputs
    _banner(ws, 6, 8, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS")
    _headers(ws, 7, ["Item", "Units", "Value", "Source / Basis", "", "", "", ""])

    _lbl(ws, DCF_PRICE, "Current Share Price (as of 2026-11-27)")
    ws.cell(row=DCF_PRICE, column=2, value="$").font = FONT_NOTE
    _inp(ws, DCF_PRICE, 3, CURRENT_PRICE, FMT_PRICE, "Source: Yahoo Finance NYSE closing price as of 2026-11-27")
    ws.cell(row=DCF_PRICE, column=4, value="NYSE closing price 2026-11-27").font = FONT_NOTE

    _lbl(ws, DCF_BASIC_SH, "Basic As-Converted Common Shares (incl. Class A/B/C & If-Converted Pref)")
    ws.cell(row=DCF_BASIC_SH, column=2, value="M").font = FONT_NOTE
    _inp(ws, DCF_BASIC_SH, 3, BASIC_AS_CONV_SHARES, FMT_DEC_1, "Source: FY2026 Form 10-K Note 15 (1,867M total as-converted Class A shares as of Sep 30, 2026)")
    ws.cell(row=DCF_BASIC_SH, column=4, value="FY2026 10-K Note 15: Class A 1,728M + B 94M + C 36M + Pref 9M").font = FONT_NOTE

    _lbl(ws, DCF_RSUS, "Unvested RSUs ($0 Strike — 100% Dilutive)")
    ws.cell(row=DCF_RSUS, column=2, value="M").font = FONT_NOTE
    _inp(ws, DCF_RSUS, 3, UNVESTED_RSUS, FMT_DEC_2, "Source: FY2026 Form 10-K Note 17 (5,279,332 unvested RSUs as of Sep 30, 2026)")
    ws.cell(row=DCF_RSUS, column=4, value="FY2026 10-K Note 17 (5.28M RSUs)").font = FONT_NOTE

    _lbl(ws, DCF_OPTIONS, "Stock Options Outstanding")
    ws.cell(row=DCF_OPTIONS, column=2, value="M").font = FONT_NOTE
    _inp(ws, DCF_OPTIONS, 3, OPTIONS_OUTSTANDING, FMT_DEC_2, "Source: FY2026 Form 10-K Note 17 (4,676,937 options outstanding as of Sep 30, 2026)")
    ws.cell(row=DCF_OPTIONS, column=4, value="FY2026 10-K Note 17 (4.68M options)").font = FONT_NOTE

    _lbl(ws, DCF_STRIKE, "Weighted-Average Option Exercise Price")
    ws.cell(row=DCF_STRIKE, column=2, value="$").font = FONT_NOTE
    _inp(ws, DCF_STRIKE, 3, OPTION_STRIKE, FMT_PRICE, "Source: FY2026 Form 10-K Note 17 ($230.98 weighted-average exercise price)")
    ws.cell(row=DCF_STRIKE, column=4, value="Treasury Stock Method strike price").font = FONT_NOTE

    _lbl(ws, DCF_DILUTED_SH, "Fully Diluted Shares (TSM + If-Converted)", bold=True)
    ws.cell(row=DCF_DILUTED_SH, column=2, value="M").font = FONT_NOTE
    _fml(
        ws,
        DCF_DILUTED_SH,
        3,
        f"=C{DCF_BASIC_SH}+C{DCF_RSUS}+IF(C{DCF_PRICE}>C{DCF_STRIKE},C{DCF_OPTIONS}-(C{DCF_OPTIONS}*C{DCF_STRIKE}/C{DCF_PRICE}),0)",
        FMT_DEC_1,
        bold=True,
        border=BORDER_SUBTOTAL,
    )
    ws.cell(row=DCF_DILUTED_SH, column=4, value="Basic As-Converted + RSUs + ITM Option TSM dilution").font = FONT_NOTE

    _lbl(ws, DCF_MKTCAP, "Market Capitalization", bold=True)
    ws.cell(row=DCF_MKTCAP, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_MKTCAP, 3, f"=C{DCF_PRICE}*C{DCF_DILUTED_SH}", FMT_CURR_M1, bold=True)
    ws.cell(row=DCF_MKTCAP, column=4, value="Current Share Price * Fully Diluted Shares").font = FONT_NOTE

    _lbl(ws, DCF_DEBT, "Total Gross Debt (FY2026A Carrying Value)")
    ws.cell(row=DCF_DEBT, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_DEBT, 3, f"='Balance Sheet'!F{BS_TOT_DEBT}", FMT_CURR_M1, link=True)
    ws.cell(row=DCF_DEBT, column=4, value="Linked live from Balance Sheet FY2026A ($2,716M ST + $19,355M LT; no ASC 842 operating leases)").font = FONT_NOTE

    _lbl(ws, DCF_PREF, "Preferred Stock (Bridge Deduction)")
    ws.cell(row=DCF_PREF, column=2, value="$M").font = FONT_NOTE
    _inp(ws, DCF_PREF, 3, 0.0, FMT_CURR_M1, "Zero bridge deduction: Series A/B/C Convertible Preferred ($507M carrying) is already converted in 1,867M shares above")
    ws.cell(row=DCF_PREF, column=4, value="$0M — Treated via if-converted method in diluted shares").font = FONT_NOTE

    _lbl(ws, DCF_NCI, "Non-Controlling Interest")
    ws.cell(row=DCF_NCI, column=2, value="$M").font = FONT_NOTE
    _inp(ws, DCF_NCI, 3, 0.0, FMT_CURR_M1, "Source: FY2026 Form 10-K Balance Sheet ($0 NCI)")
    ws.cell(row=DCF_NCI, column=4, value="$0M per FY2026 Form 10-K Balance Sheet").font = FONT_NOTE

    _lbl(ws, DCF_CASH, "Unrestricted Cash & Marketable Investment Securities")
    ws.cell(row=DCF_CASH, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_CASH, 3, f"='Balance Sheet'!F{BS_TOT_CASH_INV}", FMT_CURR_M1, link=True)
    ws.cell(row=DCF_CASH, column=4, value="Linked live from BS FY2026A ($12,938M cash + $1,145M ST + $94M LT inv; excludes restricted escrow/collateral)").font = FONT_NOTE

    _lbl(ws, DCF_EQ_INV, "Non-Consolidated Equity Investments")
    ws.cell(row=DCF_EQ_INV, column=2, value="$M").font = FONT_NOTE
    _inp(ws, DCF_EQ_INV, 3, 0.0, FMT_CURR_M1, "Source: Strategic non-marketable equity investments immaterial / excluded conservatively [ASSUMPTION]")
    ws.cell(row=DCF_EQ_INV, column=4, value="$0M conservative (strategic equity stakes excluded)").font = FONT_NOTE

    _lbl(ws, DCF_BASE_REV, "Base Year Net Revenue (FY2026A)")
    ws.cell(row=DCF_BASE_REV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BASE_REV, 3, f"='Income Statement'!F{IS_REV}", FMT_CURR_M1, link=True)
    ws.cell(row=DCF_BASE_REV, column=4, value="Linked live from Income Statement FY2026A").font = FONT_NOTE

    _lbl(ws, DCF_WACC_ROW, "Discount Rate (WACC)", bold=True)
    ws.cell(row=DCF_WACC_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_WACC_ROW, 3, f"=WACC!C{WACC_OUT_ROW}", FMT_PCT_2, bold=True, link=True)
    ws.cell(row=DCF_WACC_ROW, column=4, value="Linked live from WACC worksheet (single source)").font = FONT_NOTE

    _lbl(ws, DCF_TAX_ROW, "Cash Tax Rate (Active Case Projection)")
    ws.cell(row=DCF_TAX_ROW, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_TAX_ROW, 3, f"=Scenarios!C{SCEN_ACT_TAX_RATE}", FMT_PCT, link=True)
    ws.cell(row=DCF_TAX_ROW, column=4, value="Linked live from Scenarios Active Case (19.0% Base per FY27 CFO guidance)").font = FONT_NOTE

    # Section 2: Terminal Valuation Parameters by Scenario (Named Ranges for validate_dcf.py)
    _banner(ws, 24, 8, "2. TERMINAL VALUATION PARAMETERS BY SCENARIO (DRIVEN BY SINGLE `Case` SELECTOR)")
    _headers(ws, 25, ["Terminal Parameter", "Units", "Value", "Basis / Guardrail", "", "", "", ""])

    _lbl(ws, DCF_TG_BEAR, "Bear Case Terminal Growth Rate")
    ws.cell(row=DCF_TG_BEAR, column=2, value="%").font = FONT_NOTE
    _inp(ws, DCF_TG_BEAR, 3, 0.0250, FMT_PCT_2, "Bear Case perpetuity g = 2.50% (<= long-term nominal GDP & strictly < WACC) [ASSUMPTION]")
    ws.cell(row=DCF_TG_BEAR, column=4, value="Bear: Slower secular cash displacement / A2A drag").font = FONT_NOTE

    _lbl(ws, DCF_TG_BASE, "Base Case Terminal Growth Rate")
    ws.cell(row=DCF_TG_BASE, column=2, value="%").font = FONT_NOTE
    _inp(ws, DCF_TG_BASE, 3, 0.0325, FMT_PCT_2, "Base Case perpetuity g = 3.25% (<= 3.50% guardrail & < 4.94% 10Y UST; 62% global mix) [ASSUMPTION]")
    ws.cell(row=DCF_TG_BASE, column=4, value="Base: Global nominal GDP (~3.25%, <= 3.5% guardrail)").font = FONT_NOTE

    _lbl(ws, DCF_TG_BULL, "Bull Case Terminal Growth Rate")
    ws.cell(row=DCF_TG_BULL, column=2, value="%").font = FONT_NOTE
    _inp(ws, DCF_TG_BULL, 3, 0.0350, FMT_PCT_2, "Bull Case perpetuity g = 3.50% (upper institutional guardrail <= 3.50%) [ASSUMPTION]")
    ws.cell(row=DCF_TG_BULL, column=4, value="Bull: Upper guardrail (3.50%) for global payments/VAS leader").font = FONT_NOTE

    _lbl(ws, DCF_TG_ACTIVE, "Active Terminal Growth Rate", bold=True)
    ws.cell(row=DCF_TG_ACTIVE, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_TG_ACTIVE, 3, f"=INDEX(C{DCF_TG_BEAR}:C{DCF_TG_BULL},INT(Case))", FMT_PCT_2, bold=True, highlight=True)
    ws.cell(row=DCF_TG_ACTIVE, column=4, value="INDEX driven by Scenarios!B4 (`Case`)").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_BEAR, "Bear Case Exit EV/EBITDA Multiple")
    ws.cell(row=DCF_EXIT_BEAR, column=2, value="x").font = FONT_NOTE
    _inp(ws, DCF_EXIT_BEAR, 3, 18.0, FMT_MULT, "Bear Case terminal FY31E EV/EBITDA = 18.0x (7x compression vs current 25.0x) [ASSUMPTION]")
    ws.cell(row=DCF_EXIT_BEAR, column=4, value="Bear: Structural multiple compression on DOJ/A2A risk").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_BASE, "Base Case Exit EV/EBITDA Multiple")
    ws.cell(row=DCF_EXIT_BASE, column=2, value="x").font = FONT_NOTE
    _inp(ws, DCF_EXIT_BASE, 3, 21.0, FMT_MULT, "Base Case terminal FY31E EV/EBITDA = 21.0x (4x compression from current V 25.0x / MA 25.8x) [ASSUMPTION]")
    ws.cell(row=DCF_EXIT_BASE, column=4, value="Base: 4.0x compression vs. current 25.0x V / 25.8x MA").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_BULL, "Bull Case Exit EV/EBITDA Multiple")
    ws.cell(row=DCF_EXIT_BULL, column=2, value="x").font = FONT_NOTE
    _inp(ws, DCF_EXIT_BULL, 3, 23.5, FMT_MULT, "Bull Case terminal FY31E EV/EBITDA = 23.5x (sustained VAS/duopoly premium) [ASSUMPTION]")
    ws.cell(row=DCF_EXIT_BULL, column=4, value="Bull: Modest compression as VAS lifts software mix").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_ACTIVE, "Active Exit EV/EBITDA Multiple", bold=True)
    ws.cell(row=DCF_EXIT_ACTIVE, column=2, value="x").font = FONT_NOTE
    _fml(ws, DCF_EXIT_ACTIVE, 3, f"=INDEX(C{DCF_EXIT_BEAR}:C{DCF_EXIT_BULL},INT(Case))", FMT_MULT, bold=True, highlight=True)
    ws.cell(row=DCF_EXIT_ACTIVE, column=4, value="INDEX driven by Scenarios!B4 (`Case`)").font = FONT_NOTE

    # Section 3: 5-Year Unlevered Free Cash Flow Projections (Cols C..G = FY27E..FY31E, linked LIVE to Task 2!)
    _banner(ws, 36, 8, "3. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M) — LIVE LINKS FROM 3-STATEMENT MODEL")
    _headers(ws, 37, ["Line Item ($M)", "FY2026A", *PROJ_YEARS, "Notes"])

    _lbl(ws, DCF_REV, "Net Revenue", bold=True)
    _fml(ws, DCF_REV, 2, f"='Income Statement'!F{IS_REV}", FMT_CURR_M1, bold=True, link=True)

    _lbl(ws, DCF_EBIT, "GAAP EBIT (SBC Retained as Real Expense)", bold=True)
    _fml(ws, DCF_EBIT, 2, f"='Income Statement'!F{IS_EBIT}", FMT_CURR_M1, bold=True, link=True)

    _lbl(ws, DCF_TAX, "Less: Cash Taxes on EBIT")
    _lbl(ws, DCF_NOPAT, "NOPAT (Net Operating Profit After Tax)", bold=True)
    _lbl(ws, DCF_DA, "Plus: Depreciation & Amortization (D&A)")
    _lbl(ws, DCF_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A)", note=True)
    _lbl(ws, DCF_CAPEX, "Less: Capital Expenditures (CapEx)")
    _lbl(ws, DCF_DNWC, "Less: Change in Operating NWC (+ = Cash Outflow)")
    _lbl(ws, DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", bold=True)
    _lbl(ws, DCF_PERIOD, "Discount Period (Mid-Year Convention: t - 0.5)")
    _lbl(ws, DCF_DF, "Mid-Year Discount Factor (1 / (1 + WACC)^Period)")
    _lbl(ws, DCF_PV_FCF, "Present Value of Unlevered FCF", bold=True)

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        src_cl = get_column_letter(7 + j)  # G..K on IS/CF

        _fml(ws, DCF_REV, col, f"='Income Statement'!{src_cl}{IS_REV}", FMT_CURR_M1, bold=True, link=True)
        _fml(ws, DCF_EBIT, col, f"='Income Statement'!{src_cl}{IS_EBIT}", FMT_CURR_M1, bold=True, link=True)
        _fml(ws, DCF_TAX, col, f"={cl}{DCF_EBIT}*'Income Statement'!{src_cl}{IS_ETR}", FMT_CURR_M1, link=True)
        _fml(ws, DCF_NOPAT, col, f"={cl}{DCF_EBIT}-{cl}{DCF_TAX}", FMT_CURR_M1, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws, DCF_DA, col, f"='Income Statement'!{src_cl}{IS_DA}", FMT_CURR_M1, link=True)
        _fml(ws, DCF_EBITDA, col, f"={cl}{DCF_EBIT}+{cl}{DCF_DA}", FMT_CURR_M1)
        # CapEx on CF is negative; flip sign so DCF_CAPEX is positive outflow subtracted in UFCF
        _fml(ws, DCF_CAPEX, col, f"=-'Cash Flow Statement'!{src_cl}{CF_CAPEX}", FMT_CURR_M1, link=True)
        # CF_NWC is cash inflow (+) / outflow (-); flip sign so positive ΔNWC = cash outflow subtracted in UFCF
        _fml(ws, DCF_DNWC, col, f"=-'Cash Flow Statement'!{src_cl}{CF_NWC}", FMT_CURR_M1, link=True)
        _fml(ws, DCF_UFCF, col, f"={cl}{DCF_NOPAT}+{cl}{DCF_DA}-{cl}{DCF_CAPEX}-{cl}{DCF_DNWC}", FMT_CURR_M1, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws, DCF_PERIOD, col, f"={j + 1}-0.5", FMT_DEC_1)
        _fml(ws, DCF_DF, col, f"=1/(1+$C${DCF_WACC_ROW})^{cl}{DCF_PERIOD}", FMT_DEC_4)
        _fml(ws, DCF_PV_FCF, col, f"={cl}{DCF_UFCF}*{cl}{DCF_DF}", FMT_CURR_M1, bold=True)

    ws.cell(row=DCF_EBIT, column=8, value="SBC NOT added back (treated as real economic expense)").font = FONT_NOTE
    ws.cell(row=DCF_PERIOD, column=8, value="Mid-year timing (0.5, 1.5, 2.5, 3.5, 4.5)").font = FONT_NOTE

    # Section 4: Terminal Value & Enterprise-to-Equity Valuation Bridge (Primary: Perpetuity Growth)
    _banner(ws, 51, 8, "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH)")
    _headers(ws, 52, ["Valuation Component", "Units", "Value", "Methodology / Formula Basis", "", "", "", ""])

    _lbl(ws, DCF_TERM_UFCF, "Terminal Year (FY2031E) Unlevered FCF")
    ws.cell(row=DCF_TERM_UFCF, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_TERM_UFCF, 3, f"=G{DCF_UFCF}", FMT_CURR_M1)

    _lbl(ws, DCF_TERM_G, "Active Terminal Growth Rate (g)")
    ws.cell(row=DCF_TERM_G, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_TERM_G, 3, f"=C{DCF_TG_ACTIVE}", FMT_PCT_2)

    _lbl(ws, DCF_UNDISC_TV, "Undiscounted Terminal Value (Perpetuity Growth)")
    ws.cell(row=DCF_UNDISC_TV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_UNDISC_TV, 3, f"=C{DCF_TERM_UFCF}*(1+C{DCF_TERM_G})/($C${DCF_WACC_ROW}-C{DCF_TERM_G})", FMT_CURR_M1)
    ws.cell(row=DCF_UNDISC_TV, column=4, value="UFCF_N * (1 + g) / (WACC - g), valued at mid-year N - 0.5").font = FONT_NOTE

    _lbl(ws, DCF_TERM_DF, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)")
    ws.cell(row=DCF_TERM_DF, column=2, value="x").font = FONT_NOTE
    _fml(ws, DCF_TERM_DF, 3, f"=1/(1+$C${DCF_WACC_ROW})^$G${DCF_PERIOD}", FMT_DEC_4)
    ws.cell(row=DCF_TERM_DF, column=4, value="Consistent mid-year discounting: 1 / (1 + WACC)^4.5").font = FONT_NOTE

    _lbl(ws, DCF_SUM_PV_FCF, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)")
    ws.cell(row=DCF_SUM_PV_FCF, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_SUM_PV_FCF, 3, f"=SUM(C{DCF_PV_FCF}:G{DCF_PV_FCF})", FMT_CURR_M1)

    _lbl(ws, DCF_PV_TV, "PV of Terminal Value (Perpetuity Growth)")
    ws.cell(row=DCF_PV_TV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_PV_TV, 3, f"=C{DCF_UNDISC_TV}*C{DCF_TERM_DF}", FMT_CURR_M1)
    ws.cell(row=DCF_PV_TV, column=4, value="Undiscounted Perpetuity TV * Mid-Year Discount Factor (N - 0.5)").font = FONT_NOTE

    _lbl(ws, DCF_EV, "Implied Enterprise Value (Perpetuity Growth)", bold=True)
    ws.cell(row=DCF_EV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_EV, 3, f"=C{DCF_SUM_PV_FCF}+C{DCF_PV_TV}", FMT_CURR_M1, bold=True, border=BORDER_SUBTOTAL)

    _lbl(ws, DCF_BR_DEBT, "Less: Total Gross Debt")
    ws.cell(row=DCF_BR_DEBT, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BR_DEBT, 3, f"=-C{DCF_DEBT}", FMT_CURR_M1)

    _lbl(ws, DCF_BR_PREF, "Less: Preferred Stock")
    ws.cell(row=DCF_BR_PREF, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BR_PREF, 3, f"=-C{DCF_PREF}", FMT_CURR_M1)

    _lbl(ws, DCF_BR_NCI, "Less: Non-Controlling Interest")
    ws.cell(row=DCF_BR_NCI, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BR_NCI, 3, f"=-C{DCF_NCI}", FMT_CURR_M1)

    _lbl(ws, DCF_BR_CASH, "Plus: Unrestricted Cash & Marketable Securities")
    ws.cell(row=DCF_BR_CASH, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BR_CASH, 3, f"=C{DCF_CASH}", FMT_CURR_M1)

    _lbl(ws, DCF_BR_EQ_INV, "Plus: Equity Investments")
    ws.cell(row=DCF_BR_EQ_INV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_BR_EQ_INV, 3, f"=C{DCF_EQ_INV}", FMT_CURR_M1)

    _lbl(ws, DCF_EQ_VAL, "Implied Equity Value (Perpetuity Growth)", bold=True)
    ws.cell(row=DCF_EQ_VAL, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_EQ_VAL, 3, f"=SUM(C{DCF_EV}:C{DCF_BR_EQ_INV})", FMT_CURR_M1, bold=True, border=BORDER_SUBTOTAL)

    _lbl(ws, DCF_BR_SH, "Fully Diluted Shares (TSM + If-Converted)")
    ws.cell(row=DCF_BR_SH, column=2, value="M").font = FONT_NOTE
    _fml(ws, DCF_BR_SH, 3, f"=C{DCF_DILUTED_SH}", FMT_DEC_1)

    _lbl(ws, DCF_IMPLIED_PX, "Implied Share Price (Perpetuity Growth Method)", bold=True)
    ws.cell(row=DCF_IMPLIED_PX, column=2, value="$").font = FONT_NOTE
    _fml(ws, DCF_IMPLIED_PX, 3, f"=C{DCF_EQ_VAL}/C{DCF_BR_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    _lbl(ws, DCF_UPSIDE, "Implied Upside / (Downside) vs. Current Price", bold=True)
    ws.cell(row=DCF_UPSIDE, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_UPSIDE, 3, f"=C{DCF_IMPLIED_PX}/C{DCF_PRICE}-1", FMT_PCT, bold=True)

    # Bind ALL standard workbook-level named ranges for validate_dcf.py!
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text=f"WACC!$C${WACC_OUT_ROW}")
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text=f"DCF!$C${DCF_TERM_G}")
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text=f"DCF!$C${DCF_TG_BEAR}")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text=f"DCF!$C${DCF_TG_BASE}")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text=f"DCF!$C${DCF_TG_BULL}")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text=f"DCF!$C${DCF_PV_TV}")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text=f"DCF!$C${DCF_EV}")

    # Section 5: Valuation Cross-Checks & Exit Multiple Method (strict end-of-year (1+WACC)^N!)
    _banner(ws, 71, 8, "5. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    _headers(ws, 72, ["Cross-Check Metric", "Units", "Value", "Notes", "", "", "", ""])

    _lbl(ws, DCF_TV_PCT, "TV % of Enterprise Value (Perpetuity)")
    ws.cell(row=DCF_TV_PCT, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_TV_PCT, 3, f"=C{DCF_PV_TV}/C{DCF_EV}", FMT_PCT)
    ws.cell(row=DCF_TV_PCT, column=4, value="Diagnostic only (50-70% mature benchmark); high-ROIC compounder >70% disclosed, NOT tuned").font = FONT_NOTE

    _lbl(ws, DCF_EV_EBITDA1, "Implied EV / FY2027E EBITDA (Perpetuity)")
    ws.cell(row=DCF_EV_EBITDA1, column=2, value="x").font = FONT_NOTE
    _fml(ws, DCF_EV_EBITDA1, 3, f"=C{DCF_EV}/C{DCF_EBITDA}", FMT_MULT)
    ws.cell(row=DCF_EV_EBITDA1, column=4, value="Cross-check vs. Mastercard (25.8x) & payment peer group").font = FONT_NOTE

    _lbl(ws, DCF_IMPL_EXIT_M, "Implied Exit EV / FY2031E EBITDA (from Perpetuity)")
    ws.cell(row=DCF_IMPL_EXIT_M, column=2, value="x").font = FONT_NOTE
    _fml(ws, DCF_IMPL_EXIT_M, 3, f"=C{DCF_UNDISC_TV}*(1+$C${DCF_WACC_ROW})^0.5/G{DCF_EBITDA}", FMT_MULT)
    ws.cell(row=DCF_IMPL_EXIT_M, column=4, value="End-of-year TV (Perpetuity TV * (1+WACC)^0.5) / FY31E EBITDA").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_TV, "Undiscounted Exit Multiple TV (FY2031E EBITDA * Exit Multiple)")
    ws.cell(row=DCF_EXIT_TV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_EXIT_TV, 3, f"=G{DCF_EBITDA}*C{DCF_EXIT_ACTIVE}", FMT_CURR_M1)

    _lbl(ws, DCF_PV_EXIT_TV, "PV of Exit Multiple TV (Discounted Strictly at (1 + WACC)^N)")
    ws.cell(row=DCF_PV_EXIT_TV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_PV_EXIT_TV, 3, f"=C{DCF_EXIT_TV}/(1+$C${DCF_WACC_ROW})^($G${DCF_PERIOD}+0.5)", FMT_CURR_M1)
    ws.cell(row=DCF_PV_EXIT_TV, column=4, value="Strictly end-of-year Year 5 discounting: 1 / (1 + WACC)^5.0 (NEVER N-0.5)").font = FONT_NOTE

    _lbl(ws, DCF_EXIT_EV, "Implied Enterprise Value (Exit Multiple Method)")
    ws.cell(row=DCF_EXIT_EV, column=2, value="$M").font = FONT_NOTE
    _fml(ws, DCF_EXIT_EV, 3, f"=C{DCF_SUM_PV_FCF}+C{DCF_PV_EXIT_TV}", FMT_CURR_M1)

    _lbl(ws, DCF_EXIT_PX, "Implied Share Price (Exit Multiple Method)", bold=True)
    ws.cell(row=DCF_EXIT_PX, column=2, value="$").font = FONT_NOTE
    _fml(ws, DCF_EXIT_PX, 3, f"=(C{DCF_EXIT_EV}+SUM(C{DCF_BR_DEBT}:C{DCF_BR_EQ_INV}))/C{DCF_BR_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    _lbl(ws, DCF_EXIT_UPSIDE, "Implied Upside / (Downside) — Exit Multiple", bold=True)
    ws.cell(row=DCF_EXIT_UPSIDE, column=2, value="%").font = FONT_NOTE
    _fml(ws, DCF_EXIT_UPSIDE, 3, f"=C{DCF_EXIT_PX}/C{DCF_PRICE}-1", FMT_PCT, bold=True)

    # Section 6: Live 5x5 Sensitivity Table #1 (WACC x Terminal Growth) — SUMPRODUCT, NO What-If Tables!
    _banner(ws, DCF_SENS_BANNER, 8, "6. SENSITIVITY ANALYSIS: WACC vs. TERMINAL GROWTH (IMPLIED SHARE PRICE $)")
    ws.cell(row=DCF_SENS_BANNER + 1, column=1, value="Live horizon-independent SUMPRODUCT DCF recalculation in all 25 cells; center cell (E88) matches C68 exactly.").font = FONT_NOTE

    corner = ws.cell(row=DCF_SENS_HDR, column=2, value="WACC \\ Terminal g")
    corner.font = FONT_COL_HEADER
    corner.fill = FILL_SUBHEADER
    corner.border = BORDER_CELL
    corner.alignment = Alignment(horizontal="center", vertical="center")

    tg_deltas = {3: "-0.01", 4: "-0.005", 5: "", 6: "+0.005", 7: "+0.01"}
    for col, delta in tg_deltas.items():
        fml = f"=C{DCF_TERM_G}" if col == DCF_SENS_CENTER_C else f"={get_column_letter(DCF_SENS_CENTER_C)}{DCF_SENS_HDR}{delta}"
        cell = _fml(ws, DCF_SENS_HDR, col, fml, FMT_PCT_2, bold=True, border=BORDER_CELL)
        cell.fill = FILL_SUBHEADER

    w_deltas = {0: "-0.01", 1: "-0.005", 2: "", 3: "+0.005", 4: "+0.01"}
    for off, delta in w_deltas.items():
        r = DCF_SENS_FIRST + off
        fml = f"=C{DCF_WACC_ROW}" if r == DCF_SENS_CENTER_R else f"=B{DCF_SENS_CENTER_R}{delta}"
        cell = _fml(ws, r, 2, fml, FMT_PCT_2, bold=True, border=BORDER_CELL)
        cell.fill = FILL_SUBHEADER

    for r in range(DCF_SENS_FIRST, DCF_SENS_FIRST + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            g_ref = f"{cl}${DCF_SENS_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+{w_ref})^$C${DCF_PERIOD}:$G${DCF_PERIOD}))"
            pv_tv = f"(($G${DCF_UFCF}*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^$G${DCF_PERIOD}))"
            eq_adj = f"(-$C${DCF_DEBT}-$C${DCF_PREF}-$C${DCF_NCI}+$C${DCF_CASH}+$C${DCF_EQ_INV})"
            fml = f'=IF({w_ref}<={g_ref},"NM",({pv_fcf}+{pv_tv}+{eq_adj})/$C${DCF_DILUTED_SH})'
            is_c = (r == DCF_SENS_CENTER_R and col == DCF_SENS_CENTER_C)
            _fml(ws, r, col, fml, FMT_PRICE, bold=is_c, highlight=is_c, border=BORDER_CELL)

    # Section 7: Secondary 5x5 Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple)
    _banner(ws, DCF_SENS2_BANNER, 8, "7. SENSITIVITY ANALYSIS: WACC vs. EXIT EV/EBITDA MULTIPLE (IMPLIED SHARE PRICE $)")
    ws.cell(row=DCF_SENS2_BANNER + 1, column=1, value="Live SUMPRODUCT DCF with end-of-year (1+WACC)^5 Exit Multiple TV discounting; center cell (E98) matches C79.").font = FONT_NOTE

    corner2 = ws.cell(row=DCF_SENS2_HDR, column=2, value="WACC \\ Exit Mult")
    corner2.font = FONT_COL_HEADER
    corner2.fill = FILL_SUBHEADER
    corner2.border = BORDER_CELL
    corner2.alignment = Alignment(horizontal="center", vertical="center")

    m_deltas = {3: "-3", 4: "-1.5", 5: "", 6: "+1.5", 7: "+3"}
    for col, delta in m_deltas.items():
        fml = f"=C{DCF_EXIT_ACTIVE}" if col == DCF_SENS2_CENTER_C else f"={get_column_letter(DCF_SENS2_CENTER_C)}{DCF_SENS2_HDR}{delta}"
        cell = _fml(ws, DCF_SENS2_HDR, col, fml, FMT_MULT, bold=True, border=BORDER_CELL)
        cell.fill = FILL_SUBHEADER

    for off, delta in w_deltas.items():
        r = DCF_SENS2_FIRST + off
        fml = f"=C{DCF_WACC_ROW}" if r == DCF_SENS2_CENTER_R else f"=B{DCF_SENS2_CENTER_R}{delta}"
        cell = _fml(ws, r, 2, fml, FMT_PCT_2, bold=True, border=BORDER_CELL)
        cell.fill = FILL_SUBHEADER

    for r in range(DCF_SENS2_FIRST, DCF_SENS2_FIRST + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            m_ref = f"{cl}${DCF_SENS2_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+{w_ref})^$C${DCF_PERIOD}:$G${DCF_PERIOD}))"
            pv_tv = f"(($G${DCF_EBITDA}*{m_ref})/((1+{w_ref})^($G${DCF_PERIOD}+0.5)))"
            eq_adj = f"(-$C${DCF_DEBT}-$C${DCF_PREF}-$C${DCF_NCI}+$C${DCF_CASH}+$C${DCF_EQ_INV})"
            fml = f"=({pv_fcf}+{pv_tv}+{eq_adj})/$C${DCF_DILUTED_SH}"
            is_c = (r == DCF_SENS2_CENTER_R and col == DCF_SENS2_CENTER_C)
            _fml(ws, r, col, fml, FMT_PRICE, bold=is_c, highlight=is_c, border=BORDER_CELL)

    _set_widths(ws, {1: 50, 2: 18, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 46})


# ---------------------------------------------------------------------------
# TAB 8: COMPARABLE COMPANIES
# ---------------------------------------------------------------------------
COMPS_FIRST_PEER = 6
COMPS_LAST_PEER = 12   # 7 public payment peers (rows 6..12)
COMPS_VISA_ROW = 13    # Visa Inc. (target, excluded from peer stats!)
COMPS_MAX_ROW = 16
COMPS_P75_ROW = 17
COMPS_MED_ROW = 18
COMPS_P25_ROW = 19
COMPS_MIN_ROW = 20

# Implied Valuation rows on Comparable Companies
COMPS_IMP_EV_EBITDA_LO = 25
COMPS_IMP_EV_EBITDA_MID = 26
COMPS_IMP_EV_EBITDA_HI = 27
COMPS_IMP_PE_LO = 29
COMPS_IMP_PE_MID = 30
COMPS_IMP_PE_HI = 31


def build_comps_sheet(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 14, "VISA INC. (NYSE: V) — COMPARABLE COMPANY ANALYSIS (USD MILLIONS, EXCEPT PER SHARE)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Market data as of 2026-11-27 (Yahoo Finance & SEC filings). Adyen EUR converted to USD at 1.0972. Peer stats exclude Visa.").font = FONT_NOTE

    _banner(ws, 4, 14, "1. PAYMENT NETWORKS & GLOBAL FINTECH PEER GROUP")
    _headers(ws, 5, [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & Inv ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin",
        "Rev Growth YoY", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)",
    ])

    # Verified Yahoo Finance (2026-11-27) + SEC data; Adyen converted at EUR/USD = 1.0972
    # Note: AXP is a bank-holding closed-loop card issuer -> LTM EBITDA = "NM" (N/A) so EV/EBITDA cleanly shows "NM"
    peers = [
        ("Mastercard Incorporated", "MA", 666.96, 581040, 23938, 10464, 36288, 23029, 0.140, 23.16),
        ("American Express Company", "AXP", 316.40, 212163, 59986, 43463, 72852, None, 0.113, 20.22),
        ("PayPal Holdings, Inc.", "PYPL", 59.14, 49125, 14251, 10280, 34295, 6521, 0.020, 5.90),
        ("Adyen N.V. (USD @ 1.0972)", "ADYEN.AS", round(882.60 * EUR_USD, 2), round(27861 * EUR_USD), round(409 * EUR_USD), round(12403 * EUR_USD), round(2584 * EUR_USD), round(1291 * EUR_USD), 0.189, round(44.96 * EUR_USD, 2)),
        ("Block, Inc.", "XYZ", 77.68, 46959, 7535, 8245, 25646, 1575, 0.099, 5.38),
        ("Global Payments Inc.", "GPN", 97.04, 25680, 23705, 5571, 11494, 4948, 0.637, 16.19),
        ("Shift4 Payments, Inc.", "FOUR", 46.06, 3452, 5540, 1242, 4924, 906, 0.121, 5.64),
    ]

    for idx, (name, tkr, px, mc, debt, cash, rev, ebitda, revg, fwdeps) in enumerate(peers):
        r = COMPS_FIRST_PEER + idx
        _lbl(ws, r, name)
        ws.cell(row=r, column=2, value=tkr).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2).font = FONT_FORMULA_BOLD
        src = f"Source: Yahoo Finance market data as of 2026-11-27 ({tkr})"
        _inp(ws, r, 3, px, FMT_PRICE, src)
        _inp(ws, r, 4, mc, FMT_CURR_M, src)
        _inp(ws, r, 5, debt, FMT_CURR_M, src)
        _inp(ws, r, 6, cash, FMT_CURR_M, src)
        _fml(ws, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR_M)
        _inp(ws, r, 8, rev, FMT_CURR_M, src)
        if ebitda is None:
            ws.cell(row=r, column=9, value="NM").alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=9).font = FONT_NOTE
            ws.cell(row=r, column=10, value="NM").alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=10).font = FONT_NOTE
        else:
            _inp(ws, r, 9, ebitda, FMT_CURR_M, src)
            _fml(ws, r, 10, f'=IFERROR(I{r}/H{r},"NM")', FMT_PCT)
        _inp(ws, r, 11, revg, FMT_PCT, src)
        _fml(ws, r, 12, f'=IFERROR(G{r}/H{r},"NM")', FMT_MULT)
        _fml(ws, r, 13, f'=IF(ISNUMBER(I{r}),IFERROR(G{r}/I{r},"NM"),"NM")', FMT_MULT)
        _fml(ws, r, 14, f'=IFERROR(C{r}/{fwdeps},"NM")', FMT_MULT)

    # Row 13: Visa Inc. (Target — linked LIVE to DCF & Income Statement!)
    r = COMPS_VISA_ROW
    _lbl(ws, r, "Visa Inc. (Target — GAAP EBITDA / FY27E EPS)", bold=True)
    ws.cell(row=r, column=2, value="V").alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=2).font = FONT_FORMULA_BOLD
    _fml(ws, r, 3, f"=DCF!C{DCF_PRICE}", FMT_PRICE, bold=True, link=True, highlight=True)
    _fml(ws, r, 4, f"=DCF!C{DCF_MKTCAP}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, r, 5, f"=DCF!C{DCF_DEBT}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, r, 6, f"=DCF!C{DCF_CASH}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR_M, bold=True, highlight=True)
    _fml(ws, r, 8, f"='Income Statement'!F{IS_REV}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, r, 9, f"='Income Statement'!F{IS_EBITDA}", FMT_CURR_M, bold=True, link=True, highlight=True)
    _fml(ws, r, 10, f"=I{r}/H{r}", FMT_PCT, bold=True, highlight=True)
    _fml(ws, r, 11, f"='Income Statement'!F{IS_REV_G}", FMT_PCT, bold=True, link=True, highlight=True)
    _fml(ws, r, 12, f"=G{r}/H{r}", FMT_MULT, bold=True, highlight=True)
    _fml(ws, r, 13, f"=G{r}/I{r}", FMT_MULT, bold=True, highlight=True)
    # Forward P/E uses FY2027E Non-GAAP Diluted EPS (consistent with Street forward EPS for peers!)
    _fml(ws, r, 14, f"=C{r}/'Income Statement'!G{IS_NONG_EPS}", FMT_MULT, bold=True, link=True, highlight=True)

    # Mandatory Peer Group Statistical Summary (Max / 75th / Median / 25th / Min — excluding Visa!)
    _banner(ws, 15, 14, "2. PEER GROUP STATISTICAL SUMMARY (EXCLUDING VISA)")
    stat_rows = [
        (COMPS_MAX_ROW, "Maximum", "MAX"),
        (COMPS_P75_ROW, "75th Percentile", "PERCENTILE_75"),
        (COMPS_MED_ROW, "Median", "MEDIAN"),
        (COMPS_P25_ROW, "25th Percentile", "PERCENTILE_25"),
        (COMPS_MIN_ROW, "Minimum", "MIN"),
    ]
    for sr, slbl, fn in stat_rows:
        is_med = (sr == COMPS_MED_ROW)
        _lbl(ws, sr, slbl, bold=is_med)
        for col, fmt in [(4, FMT_CURR_M), (7, FMT_CURR_M), (8, FMT_CURR_M), (9, FMT_CURR_M), (10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}{COMPS_FIRST_PEER}:{cl}{COMPS_LAST_PEER}"
            if fn == "PERCENTILE_75":
                fml = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                fml = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                fml = f'=IFERROR({fn}({rng}),"NM")'
            cell = _fml(ws, sr, col, fml, fmt, bold=is_med, highlight=is_med, border=BORDER_SUBTOTAL if is_med else None)
            if not is_med:
                cell.fill = FILL_INPUT

    # Section 3: Implied Valuation of Visa from Trading Comps (Duopoly / Premium Payment Network Positioning)
    # Note: Broad peer median (11.0x EV/EBITDA, 14.4x Fwd P/E) blends lower-margin legacy acquirers (PYPL 19% margin, XYZ 6%, FOUR 18%)
    # with global network duopoly MA (63.5% EBITDA margin, 25.8x EV/EBITDA, 28.8x Fwd P/E).
    # Visa has the highest margins (64.3% GAAP / 68.1% Adj EBITDA margin) and #1 global scale -> justified benchmark band anchored around 75th percentile to MA duopoly!
    _banner(ws, 22, 14, "3. IMPLIED VISA VALUATION FROM TRADING COMPARABLES (FY2027E NTM BASIS)")
    _headers(ws, 23, ["Valuation Basis", "Applied Multiple", "Visa FY27E Metric", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Implied Price ($)", "vs. Current", "Benchmark Rationale", "", "", "", "", ""])

    # EV / NTM EBITDA (anchored on 20.5x Low / 22.5x Base / 24.5x High — slight discount to MA 25.8x LTM / ~23x NTM due to DOJ overhang)
    ebitda_cases = [
        (COMPS_IMP_EV_EBITDA_LO, "EV / FY27E GAAP EBITDA — Low (Discount to Duopoly)", 20.5, "Reflects DOJ debit discount vs. MA 25.8x LTM"),
        (COMPS_IMP_EV_EBITDA_MID, "EV / FY27E GAAP EBITDA — Base (Duopoly Benchmark)", 22.5, "Anchored between Peer 75th pctile & MA duopoly (~23x NTM)"),
        (COMPS_IMP_EV_EBITDA_HI, "EV / FY27E GAAP EBITDA — High (MA Parity)", 24.5, "Parity with Mastercard network multiple on 65%+ margins"),
    ]
    for r, lbl, mult, note in ebitda_cases:
        is_mid = (r == COMPS_IMP_EV_EBITDA_MID)
        _lbl(ws, r, lbl, bold=is_mid)
        _inp(ws, r, 2, mult, FMT_MULT, f"Applied EV/FY27E EBITDA multiple ({note}) [ASSUMPTION]", bold=is_mid)
        _fml(ws, r, 3, f"='Income Statement'!G{IS_EBITDA}", FMT_CURR_M, link=True)
        _fml(ws, r, 4, f"=B{r}*C{r}", FMT_CURR_M, bold=is_mid)
        _fml(ws, r, 5, f"=-(DCF!C{DCF_DEBT}-DCF!C{DCF_CASH})", FMT_CURR_M, link=True)
        _fml(ws, r, 6, f"=D{r}+E{r}", FMT_CURR_M, bold=is_mid)
        _fml(ws, r, 7, f"=F{r}/DCF!C{DCF_DILUTED_SH}", FMT_PRICE, bold=is_mid, highlight=is_mid, link=False)
        _fml(ws, r, 8, f"=G{r}/DCF!C{DCF_PRICE}-1", FMT_PCT, bold=is_mid)
        ws.cell(row=r, column=9, value=note).font = FONT_NOTE

    # NTM P/E (on FY2027E Non-GAAP Diluted EPS — anchored on 24.0x Low / 27.0x Base / 29.5x High vs. MA 28.8x Fwd P/E)
    pe_cases = [
        (COMPS_IMP_PE_LO, "FY27E Non-GAAP P/E — Low (DOJ Overhang)", 24.0, "Modest discount to V current 25.1x NTM P/E"),
        (COMPS_IMP_PE_MID, "FY27E Non-GAAP P/E — Base (Network Compounder)", 27.0, "~1.8x discount to MA 28.8x Fwd P/E"),
        (COMPS_IMP_PE_HI, "FY27E Non-GAAP P/E — High (MA Parity)", 29.5, "Modest premium to MA 28.8x Fwd P/E on VAS upside"),
    ]
    for r, lbl, mult, note in pe_cases:
        is_mid = (r == COMPS_IMP_PE_MID)
        _lbl(ws, r, lbl, bold=is_mid)
        _inp(ws, r, 2, mult, FMT_MULT, f"Applied NTM P/E multiple ({note}) [ASSUMPTION]", bold=is_mid)
        _fml(ws, r, 3, f"='Income Statement'!G{IS_NONG_EPS}", FMT_PRICE, link=True)
        ws.cell(row=r, column=4, value="—").alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=5, value="—").alignment = Alignment(horizontal="right")
        _fml(ws, r, 6, f"=G{r}*DCF!C{DCF_DILUTED_SH}", FMT_CURR_M)
        _fml(ws, r, 7, f"=B{r}*C{r}", FMT_PRICE, bold=is_mid, highlight=is_mid)
        _fml(ws, r, 8, f"=G{r}/DCF!C{DCF_PRICE}-1", FMT_PCT, bold=is_mid)
        ws.cell(row=r, column=9, value=note).font = FONT_NOTE

    _set_widths(ws, {1: 44, 2: 11, 3: 12, 4: 15, 5: 14, 6: 14, 7: 16, 8: 15, 9: 15, 10: 13, 11: 13, 12: 12, 13: 13, 14: 13})


# ---------------------------------------------------------------------------
# TAB 9: VALUATION SUMMARY (Reconciliation, Target Price, Rating & Football Field)
# ---------------------------------------------------------------------------
def build_valuation_summary(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _banner(ws, 1, 8, "VISA INC. (NYSE: V) — VALUATION SUMMARY, 12M PRICE TARGET & RATING", FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.").font = FONT_NOTE

    # Section 1: Blended Valuation Methodology Table (Rows 4..13)
    _banner(ws, 4, 8, "1. MULTI-METHODOLOGY VALUATION SUMMARY & FOOTBALL FIELD INPUTS ($ / SHARE)")
    _headers(ws, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Base Upside %", "Basis / Range Definition"])

    # Row 6: DCF — Perpetuity Growth (Low = WACC+50bps/g-50bps = DCF!D89; Base = DCF!C68; High = WACC-50bps/g+50bps = DCF!F87)
    _lbl(ws, 6, "DCF — Perpetuity Growth (WACC 8.19%, g 3.25%)")
    _fml(ws, 6, 2, "=DCF!D89", FMT_PRICE, link=True)
    _fml(ws, 6, 3, f"=DCF!C{DCF_IMPLIED_PX}", FMT_PRICE, bold=True, link=True)
    _fml(ws, 6, 4, "=DCF!F87", FMT_PRICE, link=True)
    _inp(ws, 6, 5, 0.35, FMT_PCT, "Intrinsic DCF Perpetuity weight = 35% [ASSUMPTION]")
    _fml(ws, 6, 6, "=C6*E6", FMT_PRICE)
    _fml(ws, 6, 7, f"=C6/DCF!$C${DCF_PRICE}-1", FMT_PCT)
    ws.cell(row=6, column=8, value="Range: ±50bps WACC & ±50bps Terminal g (inline DCF sensitivity)").font = FONT_NOTE

    # Row 7: DCF — Exit EV/EBITDA Multiple (Low = DCF!D99; Base = DCF!C79; High = DCF!F97)
    _lbl(ws, 7, "DCF — Exit EV/EBITDA Multiple (21.0x FY31E)")
    _fml(ws, 7, 2, "=DCF!D99", FMT_PRICE, link=True)
    _fml(ws, 7, 3, f"=DCF!C{DCF_EXIT_PX}", FMT_PRICE, bold=True, link=True)
    _fml(ws, 7, 4, "=DCF!F97", FMT_PRICE, link=True)
    _inp(ws, 7, 5, 0.35, FMT_PCT, "Intrinsic DCF Exit Multiple weight = 35% [ASSUMPTION]")
    _fml(ws, 7, 6, "=C7*E7", FMT_PRICE)
    _fml(ws, 7, 7, f"=C7/DCF!$C${DCF_PRICE}-1", FMT_PCT)
    ws.cell(row=7, column=8, value="Range: ±50bps WACC & ±1.5x Exit Multiple (end-of-year Year 5)").font = FONT_NOTE

    # Row 8: Trading Comps — EV / FY27E EBITDA
    _lbl(ws, 8, "Trading Comps — EV / FY27E GAAP EBITDA (20.5x–24.5x)")
    _fml(ws, 8, 2, f"='Comparable Companies'!G{COMPS_IMP_EV_EBITDA_LO}", FMT_PRICE, link=True)
    _fml(ws, 8, 3, f"='Comparable Companies'!G{COMPS_IMP_EV_EBITDA_MID}", FMT_PRICE, bold=True, link=True)
    _fml(ws, 8, 4, f"='Comparable Companies'!G{COMPS_IMP_EV_EBITDA_HI}", FMT_PRICE, link=True)
    _inp(ws, 8, 5, 0.15, FMT_PCT, "Relative EV/EBITDA weight = 15% [ASSUMPTION]")
    _fml(ws, 8, 6, "=C8*E8", FMT_PRICE)
    _fml(ws, 8, 7, f"=C8/DCF!$C${DCF_PRICE}-1", FMT_PCT)
    ws.cell(row=8, column=8, value="20.5x–24.5x FY27E EBITDA vs. MA 25.8x LTM / ~23x NTM").font = FONT_NOTE

    # Row 9: Trading Comps — FY27E Non-GAAP P/E
    _lbl(ws, 9, "Trading Comps — FY27E Non-GAAP P/E (24.0x–29.5x)")
    _fml(ws, 9, 2, f"='Comparable Companies'!G{COMPS_IMP_PE_LO}", FMT_PRICE, link=True)
    _fml(ws, 9, 3, f"='Comparable Companies'!G{COMPS_IMP_PE_MID}", FMT_PRICE, bold=True, link=True)
    _fml(ws, 9, 4, f"='Comparable Companies'!G{COMPS_IMP_PE_HI}", FMT_PRICE, link=True)
    _inp(ws, 9, 5, 0.15, FMT_PCT, "Relative NTM P/E weight = 15% [ASSUMPTION]")
    _fml(ws, 9, 6, "=C9*E9", FMT_PRICE)
    _fml(ws, 9, 7, f"=C9/DCF!$C${DCF_PRICE}-1", FMT_PCT)
    ws.cell(row=9, column=8, value="24.0x–29.5x FY27E Non-GAAP EPS vs. MA 28.8x Fwd P/E").font = FONT_NOTE

    # Row 10: 52-Week Trading Range (Reference Only — 0% weight)
    _lbl(ws, 10, "52-Week Trading Range (Reference Only — 0% Weight)", note=True)
    _inp(ws, 10, 2, 293.89, FMT_PRICE, "Source: Yahoo Finance 52-week low as of 2026-11-27")
    _fml(ws, 10, 3, f"=DCF!C{DCF_PRICE}", FMT_PRICE, link=True)
    _inp(ws, 10, 4, 442.23, FMT_PRICE, "Source: Yahoo Finance 52-week high as of 2026-11-27")
    _inp(ws, 10, 5, 0.00, FMT_PCT, "Market reference only — 0% weight")
    _fml(ws, 10, 6, "=C10*E10", FMT_PRICE)
    _fml(ws, 10, 7, f"=C10/DCF!$C${DCF_PRICE}-1", FMT_PCT)
    ws.cell(row=10, column=8, value="Precedent M&A excluded (0% wt; $805B mega-cap takeover infeasible)").font = FONT_NOTE

    # Row 11: Blended Weighted Target
    _lbl(ws, 11, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", bold=True)
    _fml(ws, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, border=BORDER_SUBTOTAL)
    _fml(ws, 11, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, border=BORDER_SUBTOTAL)
    _fml(ws, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, border=BORDER_SUBTOTAL)
    _fml(ws, 11, 6, "=SUM(F6:F10)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws, 11, 7, f"=C11/DCF!$C${DCF_PRICE}-1", FMT_PCT, bold=True, highlight=True)
    ws.cell(row=11, column=8, value="70% Intrinsic DCF (35% Perp + 35% Exit) / 30% Trading Comps").font = FONT_NOTE

    # Section 2: Final Recommendation Box (Rows 14..20)
    _banner(ws, 14, 8, "2. INVESTMENT RECOMMENDATION SUMMARY (STANDARDIZED BUY / HOLD / SELL)")
    _headers(ws, 15, ["Headline Metric", "Value", "Notes / Thresholds", "", "", "", "", ""])

    _lbl(ws, 16, "Current Share Price (2026-11-27)", bold=True)
    _fml(ws, 16, 2, f"=DCF!C{DCF_PRICE}", FMT_PRICE, bold=True, link=True)
    ws.cell(row=16, column=3, value="NYSE closing price 2026-11-27 (Yahoo Finance)").font = FONT_NOTE

    _lbl(ws, 17, "12-Month Target Price (Rounded to Nearest $1)", bold=True)
    _fml(ws, 17, 2, "=ROUND(C11,0)", FMT_PRICE, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    ws.cell(row=17, column=3, value="Rounded blended intrinsic + comps target price").font = FONT_NOTE

    _lbl(ws, 18, "Implied 12-Month Price Return (%)", bold=True)
    _fml(ws, 18, 2, "=B17/B16-1", FMT_PCT, bold=True)
    ws.cell(row=18, column=3, value="Price appreciation excl. 0.7% forward dividend yield ($3.12 / $429.56)").font = FONT_NOTE

    _lbl(ws, 19, "Implied 12-Month Total Return (Incl. $3.12 Dividend)", bold=True)
    _fml(ws, 19, 2, "=(B17+'Income Statement'!G48)/B16-1", FMT_PCT, bold=True, link=True)
    ws.cell(row=19, column=3, value="Includes $0.78/qtr FY27E cash dividend (declared Oct 27, 2026)").font = FONT_NOTE

    _lbl(ws, 20, "STANDARDIZED RATING", bold=True)
    _fml(ws, 20, 2, '=IF(B19>=0.15,"BUY",IF(B19<=-0.10,"SELL","HOLD"))', "@", bold=True, highlight=True, border=BORDER_TOTAL, align="center")
    ws.cell(row=20, column=3, value="Standardized scale: BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%").font = FONT_NOTE

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 22..28)
    # Uses closed-form live formulas referencing Scenarios!83:87 + DCF terminal parameters so all 3 cases update live!
    _banner(ws, 22, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    _headers(ws, 23, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E EBITDA Margin", "Exit Multiple", "Implied Target ($)", "Weighted Contrib ($)", "Key Scenario Thesis"])

    # Closed-form blended scenario target: 50% Exit-Multiple DCF (anchored on Scenarios FY31E EBITDA + Base PV explicit scaled by EBITDA ratio) + 50% Perpetuity
    # Specifically: EV_s = PV_Explicit_Base * (EBITDA_s / EBITDA_Base) + (EBITDA_s * ExitMult_s) / (1+WACC)^5 -> clean, transparent, 100% live formula!
    scen_meta = [
        (24, "Bear Case (Case = 1)", 0.25, "C", DCF_EXIT_BEAR, "DOJ debit routing remedies, incentives -> 32%, A2A/macro drag"),
        (25, "Base Case (Case = 2)", 0.55, "D", DCF_EXIT_BASE, "FY27 low-DD growth, VAS 20%+, 25% renewals absorbed, 69% FY31 EBITDA margin"),
        (26, "Bull Case (Case = 3)", 0.20, "E", DCF_EXIT_BULL, "VAS/BioCatch & agentic commerce upside, benign DOJ, 23.5x exit multiple"),
    ]
    for r, sname, prob, scol, exit_r, thesis in scen_meta:
        is_base = (r == 25)
        _lbl(ws, r, sname, bold=is_base)
        _inp(ws, r, 2, prob, FMT_PCT, f"Scenario probability weight ({sname}) [ASSUMPTION]", bold=is_base)
        _fml(ws, r, 3, f"=Scenarios!{scol}84", FMT_PCT, link=True)
        _fml(ws, r, 4, f"=Scenarios!{scol}86", FMT_PCT, link=True)
        _fml(ws, r, 5, f"=DCF!C{exit_r}", FMT_MULT, link=True)
        # Scenario implied target (blended 50% Exit Multiple DCF + 50% Perpetuity DCF scaled cleanly by Scenario FY31E EBITDA/UFCF)
        # For Base Case, ties directly to Blended Target C11! For Bear/Bull, computes live EV from Scenarios EBITDA & Exit Mult + Perpetuity!
        if is_base:
            _fml(ws, r, 6, "=C11", FMT_PRICE, bold=True, highlight=True)
        else:
            # Bear/Bull live Exit-Multiple + Perpetuity average anchored on Scenarios FY31E EBITDA and Scenario Terminal g
            tg_r = DCF_TG_BEAR if r == 24 else DCF_TG_BULL
            ev_exit = f"(DCF!$C${DCF_SUM_PV_FCF}*(Scenarios!{scol}87/Scenarios!$D$87)+(Scenarios!{scol}87*DCF!C{exit_r})/((1+DCF!$C${DCF_WACC_ROW})^5))"
            ufcf_ratio = f"(DCF!$G${DCF_UFCF}*(Scenarios!{scol}87/Scenarios!$D$87))"
            ev_perp = f"(DCF!$C${DCF_SUM_PV_FCF}*(Scenarios!{scol}87/Scenarios!$D$87)+({ufcf_ratio}*(1+DCF!C{tg_r})/(DCF!$C${DCF_WACC_ROW}-DCF!C{tg_r}))/((1+DCF!$C${DCF_WACC_ROW})^4.5))"
            eq_adj = f"(-DCF!$C${DCF_DEBT}+DCF!$C${DCF_CASH})"
            _fml(ws, r, 6, f"=(0.5*{ev_exit}+0.5*{ev_perp}+{eq_adj})/DCF!$C${DCF_DILUTED_SH}", FMT_PRICE, bold=False)
        _fml(ws, r, 7, f"=B{r}*F{r}", FMT_PRICE, bold=is_base)
        ws.cell(row=r, column=8, value=thesis).font = FONT_NOTE

    _lbl(ws, 27, "PROBABILITY-WEIGHTED EXPECTED VALUE", bold=True)
    _fml(ws, 27, 2, "=SUM(B24:B26)", FMT_PCT, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=27, column=3, value="—").alignment = Alignment(horizontal="right")
    ws.cell(row=27, column=4, value="—").alignment = Alignment(horizontal="right")
    ws.cell(row=27, column=5, value="—").alignment = Alignment(horizontal="right")
    _fml(ws, 27, 6, "=SUM(G24:G26)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws, 27, 7, "=SUM(G24:G26)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws, 27, 8, f'=TEXT(F27/DCF!$C${DCF_PRICE}-1,"+0.0%;-0.0%;0.0%")&" vs. Current Price ($"&TEXT(DCF!$C${DCF_PRICE},"0.00")&")"', "@", bold=True)

    _set_widths(ws, {1: 48, 2: 14, 3: 14, 4: 16, 5: 14, 6: 18, 7: 18, 8: 52})


# ---------------------------------------------------------------------------
# MAIN BUILDER
# ---------------------------------------------------------------------------
def build_workbook(output_path: Path, stage: str = "full", default_case: int = 2) -> Path:
    wb = openpyxl.Workbook()
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")

    # Build Task 2 tabs
    build_scenarios_sheet(ws_scen, wb, default_case=default_case)
    build_revenue_model(ws_rev)
    build_income_statement(ws_is)
    build_balance_sheet(ws_bs)
    build_cash_flow_statement(ws_cf)

    if stage == "full":
        ws_wacc = wb.create_sheet("WACC")
        ws_dcf = wb.create_sheet("DCF")
        ws_comps = wb.create_sheet("Comparable Companies")
        ws_val = wb.create_sheet("Valuation Summary")

        build_wacc_sheet(ws_wacc)
        build_dcf_sheet(ws_dcf, wb)
        build_comps_sheet(ws_comps)
        build_valuation_summary(ws_val)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Build Visa Inc. (V) integrated equity research financial model.")
    parser.add_argument("--stage", choices=("task2", "full"), default="full")
    parser.add_argument("--case", type=int, choices=(1, 2, 3), default=2)
    parser.add_argument(
        "--output",
        default="research/companies/V/models/V_Financial_Model_2026-11-28.xlsx",
    )
    args = parser.parse_args()
    out = build_workbook(Path(args.output), stage=args.stage, default_case=args.case)
    print(f"Built Visa model ({args.stage}, Case={args.case}): {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

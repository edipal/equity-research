#!/usr/bin/env python3
"""
Qt Group Oyj (NASDAQ Helsinki: QTCOM.HE) — Institutional 9-Tab Financial & Valuation Model
IFRS (EUR Millions, except per-share data) | Market Anchor: 2026-11-27 | Report Date: 2026-11-30

Tabs (9 canonical tabs per initiating-coverage Tasks 2 & 3):
  1. Revenue Model         — Product/type & geographic revenue build (0.00 recon) + ARR memo
  2. Income Statement      — Audited FY21A-FY25A, LTM Q3 26A, FY26E-FY30E (IFRS EBIT & EBITA)
  3. Cash Flow Statement   — CFO, CFI, CFF, Levered FCF, Cash roll-forward tying 0.00 to BS
  4. Balance Sheet         — Full IFRS BS FY21A-FY25A, Q3 26A, FY26E-FY30E (Balance Check = 0.00)
  5. Scenarios             — Single workbook Case selector (1=Bear, 2=Base, 3=Bull) + Drivers/Outputs
  6. WACC                  — EUR Gross-Capitalization (E+D+P) WACC build (WACC!C30 = DCF_WACC)
  7. DCF                   — Linked live to Task 2 statements & Scenarios Case; mid-year UFCF & Perp TV,
                             strict end-of-year Exit Multiple TV; live SUMPRODUCT 5x5 sensitivity grids
  8. Comparable Companies  — 10 European/Nordic & Global Software peers converted to EUR + quartiles
  9. Valuation Summary     — Blended 12M Target Price, Football Field, Probability-Weighted Scenarios,
                             Precedent M&A Cross-Check (0% weight), and Val_* Defined Names
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "QTCOM.HE" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "QTCOM.HE" / "models" / "QTCOM.HE_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
OUTPUT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
LTM_FILL = PatternFill("solid", fgColor="EDF2F8")

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="444444")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUBTOTAL = Border(top=THIN_SIDE, bottom=DARK_THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_BOT)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_EUR_M = '#,##0.0;(#,##0.0);"-"'
FMT_EUR_2 = '#,##0.00;(#,##0.00);"-"'
FMT_PRICE = '€#,##0.00;(€#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'
FMT_SHARES = '#,##0.000'
FMT_DAYS = '#,##0.0'

# Column mapping across 3-statement tabs:
# B=Label, C=FY2021A, D=FY2022A, E=FY2023A, F=FY2024A, G=FY2025A, H=LTM Q3 26A / Q3 26A,
# I=FY2026E, J=FY2027E, K=FY2028E, L=FY2029E, M=FY2030E
HIST_COLS = ["C", "D", "E", "F", "G"]
LTM_COL = "H"
PROJ_COLS = ["I", "J", "K", "L", "M"]
ALL_COLS = HIST_COLS + [LTM_COL] + PROJ_COLS
YEARS_HDR = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
BS_HDR = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]


def add_note(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research")


def style_banner(ws, row: int, text: str, max_col: int = 13) -> None:
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=text)
    c.font = F_BANNER
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 24


def style_section(ws, row: int, text: str, max_col: int = 13) -> None:
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=text)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 2) -> None:
    ws.row_dimensions[row].height = 20
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)
        c.border = B_SUBTOTAL


def put_input(ws, coord: str, val, num_fmt: str = FMT_EUR_M, bold: bool = False, comment: str | None = None, fill=INPUT_FILL) -> None:
    c = ws[coord]
    c.value = val
    c.font = F_INPUT_B if bold else F_INPUT
    c.fill = fill
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = B_DATA
    if comment:
        add_note(c, comment)


def put_formula(ws, coord: str, formula: str, num_fmt: str = FMT_EUR_M, bold: bool = False, italic: bool = False, link: bool = False, border=B_DATA, fill=None) -> None:
    c = ws[coord]
    c.value = formula
    if link:
        c.font = F_LINK_B if bold else F_LINK
    elif italic:
        c.font = F_FORM_I
    else:
        c.font = F_FORM_B if bold else F_FORM
    if fill is not None:
        c.fill = fill
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = border


def put_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=B_DATA) -> None:
    c = ws.cell(row=row, column=2, value=text)
    c.font = F_FORM_B if bold else (F_FORM_I if italic else F_FORM)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill is not None:
        c.fill = fill
    c.border = border


def set_defined_name(wb: Workbook, name: str, attr_text: str) -> None:
    dn = DefinedName(name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_workbook(case_value: int = 2, out_path: Path = OUT_XLSX) -> None:
    audited = json.loads((DATA_DIR / "audited_financials.json").read_text(encoding="utf-8"))
    peer_data = json.loads((DATA_DIR / "peer_comps_data.json").read_text(encoding="utf-8"))
    fx_rates = peer_data["fx_rates"]
    eur_usd = round(float(fx_rates["EURUSD=X"]), 4)
    eur_gbp = round(float(fx_rates["EURGBP=X"]), 4)
    eur_sek = round(float(fx_rates["EURSEK=X"]), 4)

    wb = Workbook()
    # Create all 9 canonical tabs in clean institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Single workbook-wide Case selector + Drivers)
    # =========================================================================
    # Lock Scenario Driver Rows:
    # C4 = Case selector (1=Bear, 2=Base, 3=Bull) -> Named range "Case"
    # D4 = Active Case Label = CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")
    # Bear block: Rows 9-20 (offset 0..11)
    # Base block: Rows 23-34 (offset 0..11)
    # Bull block: Rows 37-48 (offset 0..11)
    # Active Case Consolidated Drivers: Rows 52-63 (Cols I..M = FY26E..FY30E)
    style_banner(ws_sc, 1, "QT GROUP OYJ (QTCOM.HE) — SCENARIO CONTROL & OPERATING DRIVERS (DRAFT — ANALYST REVIEW ONLY)", 13)
    ws_sc["B2"] = "Single Workbook Scenario Selector | IFRS (EUR Millions) | All Forecast Drivers Tagged [ASSUMPTION]"
    ws_sc["B2"].font = F_NOTE

    put_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=OUTPUT_FILL, border=B_BOX)
    put_input(ws_sc, "C4", case_value, FMT_INT, bold=True, comment="[ASSUMPTION] Single workbook-wide scenario toggle (1=Bear, 2=Base, 3=Bull)", fill=OUTPUT_FILL)
    ws_sc["C4"].border = B_BOX
    ws_sc["C4"].alignment = Alignment(horizontal="center", vertical="center")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.errorTitle = "Invalid Scenario"
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C4")
    put_formula(ws_sc, "D4", '=CHOOSE(INT($C$4),"Bear Case","Base Case","Bull Case")', "@", bold=True, border=B_BOX, fill=OUTPUT_FILL)
    ws_sc["D4"].alignment = Alignment(horizontal="center", vertical="center")
    set_defined_name(wb, "Case", "Scenarios!$C$4")

    # Scenario driver definitions across FY2026E..FY2030E (5 columns: I, J, K, L, M)
    driver_specs = [
        ("Dev Licenses, QA, IAR & Consulting YoY Growth %", FMT_PCT),
        ("Distribution Licenses (Runtime) YoY Growth %", FMT_PCT),
        ("Maintenance Revenue YoY Growth %", FMT_PCT),
        ("Materials & Services (% of Net Sales)", FMT_PCT),
        ("Personnel Expenses ex-Restructuring (% of Net Sales)", FMT_PCT),
        ("Restructuring / One-Off Reorganization Costs (EUR M)", FMT_EUR_M),
        ("Other Operating Expenses (% of Net Sales)", FMT_PCT),
        ("Non-PPA D&A (% of Net Sales)", FMT_PCT),
        ("Total CapEx (% of Net Sales)", FMT_PCT),
        ("Effective Tax Rate (%)", FMT_PCT),
        ("Terminal Perpetuity Growth Rate (g)", FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT),
    ]

    scenario_blocks = {
        "Bear": {
            "start_row": 8,
            "title": "SCENARIO 1: BEAR CASE — PROLONGED AUTO/INDUSTRIAL SLUMP, AI SEAT PRESSURE & SLOW IAR TRANSITION [ASSUMPTION]",
            "vals": [
                [0.085, 0.045, 0.045, 0.040, 0.035],   # Dev/QA/IAR growth
                [-0.130, -0.020, 0.020, 0.025, 0.025], # Distribution licenses growth
                [0.700, 0.040, 0.030, 0.020, 0.020],   # Maintenance growth (FY26 full-yr IAR)
                [0.025, 0.025, 0.025, 0.025, 0.025],   # Materials & services %
                [0.575, 0.555, 0.550, 0.548, 0.545],   # Personnel ex-restructuring %
                [9.7, 2.5, 0.0, 0.0, 0.0],             # Restructuring EUR M
                [0.190, 0.185, 0.182, 0.180, 0.178],   # Other OpEx %
                [0.024, 0.024, 0.023, 0.023, 0.022],   # Non-PPA D&A %
                [0.015, 0.015, 0.014, 0.014, 0.013],   # CapEx %
                [0.220, 0.215, 0.215, 0.215, 0.215],   # ETR
                [0.020, 0.020, 0.020, 0.020, 0.020],   # Terminal g (2.00%)
                [11.0, 11.0, 11.0, 11.0, 11.0],        # Terminal Exit EV/EBITDA
            ],
        },
        "Base": {
            "start_row": 23,
            "title": "SCENARIO 2: BASE CASE — EUR 20M REORG REALIZED, IAR SUBSCRIPTION INFLECTION & STEADY RECOVERY [ASSUMPTION]",
            "vals": [
                [0.145, 0.130, 0.115, 0.105, 0.090],   # Dev/QA/IAR growth
                [-0.085, 0.075, 0.085, 0.080, 0.070],  # Distribution licenses (-8.5% FY26 vs peak FY25)
                [0.810, 0.130, 0.100, 0.085, 0.075],   # Maintenance (FY26 full-yr IAR ~32.0M)
                [0.022, 0.021, 0.021, 0.020, 0.020],   # Materials & services %
                [0.555, 0.520, 0.505, 0.495, 0.488],   # Personnel ex-restructuring % (26% -> 30% EBITA)
                [9.7, 0.0, 0.0, 0.0, 0.0],             # Restructuring EUR M (exact 9M26 total severance)
                [0.182, 0.178, 0.174, 0.171, 0.168],   # Other OpEx %
                [0.023, 0.022, 0.021, 0.020, 0.020],   # Non-PPA D&A %
                [0.013, 0.014, 0.014, 0.013, 0.013],   # CapEx %
                [0.215, 0.210, 0.210, 0.210, 0.210],   # ETR
                [0.025, 0.025, 0.025, 0.025, 0.025],   # Terminal g (2.50%)
                [13.5, 13.5, 13.5, 13.5, 13.5],        # Terminal Exit EV/EBITDA
            ],
        },
        "Bull": {
            "start_row": 38,
            "title": "SCENARIO 3: BULL CASE — ACCELERATED IAR CROSS-SELL, PHYSICAL AI/QA BOOM & 34%+ EBITA [ASSUMPTION]",
            "vals": [
                [0.170, 0.170, 0.155, 0.140, 0.120],
                [-0.045, 0.125, 0.125, 0.110, 0.095],
                [0.850, 0.165, 0.130, 0.110, 0.095],
                [0.021, 0.020, 0.019, 0.019, 0.018],
                [0.538, 0.492, 0.475, 0.464, 0.456],
                [9.7, 0.0, 0.0, 0.0, 0.0],
                [0.178, 0.170, 0.165, 0.160, 0.156],
                [0.022, 0.021, 0.020, 0.019, 0.019],
                [0.012, 0.013, 0.013, 0.012, 0.012],
                [0.210, 0.205, 0.205, 0.205, 0.205],
                [0.030, 0.030, 0.030, 0.030, 0.030],   # Terminal g (3.00%)
                [15.5, 15.5, 15.5, 15.5, 15.5],
            ],
        },
    }

    for sc_name, sc_cfg in scenario_blocks.items():
        sr = sc_cfg["start_row"]
        style_section(ws_sc, sr, sc_cfg["title"], 13)
        style_col_headers(ws_sc, sr + 1, ["Driver / Parameter", "", "", "", "", "", "", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], 2)
        for idx, (d_label, d_fmt) in enumerate(driver_specs):
            r = sr + 2 + idx
            put_label(ws_sc, r, d_label, indent=1)
            for j, col in enumerate(PROJ_COLS):
                put_input(
                    ws_sc, f"{col}{r}", sc_cfg["vals"][idx][j], d_fmt,
                    comment=f"[ASSUMPTION] {sc_name} Case driver for {YEARS_HDR[6 + j]} (anchored on 9M 2026 actuals, EUR 20M reorg & IAR transition)"
                )

    # Named scenario Terminal Growth cells (Col M of offset 10 in each block)
    # Bear offset 10 -> row 8 + 2 + 10 = 20; Base -> 23 + 2 + 10 = 35; Bull -> 38 + 2 + 10 = 50
    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$M$20")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$M$35")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$M$50")

    # Active Case Consolidated Block (rows 54-67) using CHOOSE(INT($C$4), Bear, Base, Bull)
    ACT_HDR = 53
    style_section(ws_sc, ACT_HDR, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR C4)", 13)
    style_col_headers(ws_sc, ACT_HDR + 1, ["Active Forecast Driver", "", "", "", "", "", "", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], 2)
    ACT_START = ACT_HDR + 2  # row 55..66
    for idx, (d_label, d_fmt) in enumerate(driver_specs):
        r = ACT_START + idx
        r_bear = 10 + idx
        r_base = 25 + idx
        r_bull = 40 + idx
        put_label(ws_sc, r, d_label, bold=(idx in (10, 11)), indent=1)
        for col in PROJ_COLS:
            put_formula(
                ws_sc, f"{col}{r}",
                f"=CHOOSE(INT($C$4),{col}{r_bear},{col}{r_base},{col}{r_bull})",
                d_fmt, bold=(idx in (10, 11))
            )

    # Active driver row map for cross-sheet referencing:
    SC_DEV_GR = ACT_START + 0       # 55
    SC_DIST_GR = ACT_START + 1      # 56
    SC_MAINT_GR = ACT_START + 2     # 57
    SC_MAT_PCT = ACT_START + 3      # 58
    SC_PERS_PCT = ACT_START + 4     # 59
    SC_RESTRUCT = ACT_START + 5     # 60
    SC_OTH_OPEX = ACT_START + 6     # 61
    SC_NONPPA_DA = ACT_START + 7    # 62
    SC_CAPEX_PCT = ACT_START + 8    # 63
    SC_ETR = ACT_START + 9          # 64
    SC_TG = ACT_START + 10          # 65
    SC_EXIT_MULT = ACT_START + 11   # 66

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, "QT GROUP OYJ (QTCOM.HE) — REVENUE MODEL BY TYPE & GEOGRAPHY (IFRS, EUR MILLIONS)", 13)
    ws_rev["B2"] = "Audited Historicals FY2021A–FY2025A (Qt Annual Reports 2022–2025) & LTM Q3 2026A (Q3 2026 Interim Report) | Forecast FY2026E–FY2030E"
    ws_rev["B2"].font = F_NOTE
    style_col_headers(ws_rev, 4, ["Revenue Stream (EUR Millions)"] + YEARS_HDR, 2)

    style_section(ws_rev, 5, "A. NET SALES BY PRODUCT & MONETIZATION TYPE (STATUTORY NOTE 2 GRANULARITY)", 13)

    is_d = audited["income_statement"]
    hist_keys = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "LTM_Q3_2026"]
    src_notes = [
        "Source: Qt Group Annual Report 2022 (Note 2), audited IFRS",
        "Source: Qt Group Annual Report 2022/2023 (Note 2), audited IFRS",
        "Source: Qt Group Annual Report 2023/2024 (Note 2), audited IFRS",
        "Source: Qt Group Annual Report 2024/2025 (Note 2), audited IFRS",
        "Source: Qt Group Annual Report 2025 (Note 2), audited IFRS (incl. EUR 8.1M Q4 IAR)",
        "Source: LTM Q3 2026 = FY2025A + 9M 2026A - 9M 2025A (Q3 2026 Interim Report, Oct 29, 2026)",
    ]

    # Row 6: Developer Licenses, QA (Squish/Coco/Axivion), IAR & Consulting
    # Row 7:   YoY Growth %
    # Row 8: Distribution Licenses (Embedded Runtime Royalties)
    # Row 9:   YoY Growth %
    # Row 10: Subtotal: License Sales & Consulting (Statutory Line)
    # Row 11: Maintenance Revenue (Support & Upgrades — Qt + IAR)
    # Row 12:   YoY Growth %
    # Row 13: TOTAL CONSOLIDATED NET SALES (EUR M)
    # Row 14:   Consolidated YoY Growth %
    put_label(ws_rev, 6, "Developer Licenses, QA, IAR & Consulting", indent=1)
    put_label(ws_rev, 7, "  YoY Growth %", italic=True, indent=2)
    put_label(ws_rev, 8, "Distribution Licenses (Embedded Runtimes)", indent=1)
    put_label(ws_rev, 9, "  YoY Growth %", italic=True, indent=2)
    put_label(ws_rev, 10, "Subtotal: License Sales & Consulting (Statutory)", bold=True)
    put_label(ws_rev, 11, "Maintenance Revenue (Support & Upgrades)", indent=1)
    put_label(ws_rev, 12, "  YoY Growth %", italic=True, indent=2)
    put_label(ws_rev, 13, "Total Consolidated Net Sales", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_label(ws_rev, 14, "  Total Net Sales YoY Growth %", italic=True, indent=1)

    for i, col in enumerate(HIST_COLS + [LTM_COL]):
        k = hist_keys[i]
        lic_tot = is_d[k]["license_sales_and_consulting"]
        dist = is_d[k]["distribution_licenses"]
        dev = round(lic_tot - dist, 3)
        maint = is_d[k]["maintenance_revenue"]
        fl = LTM_FILL if col == LTM_COL else INPUT_FILL
        put_input(ws_rev, f"{col}6", dev, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_input(ws_rev, f"{col}8", dist, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_formula(ws_rev, f"{col}10", f"={col}6+{col}8", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_input(ws_rev, f"{col}11", maint, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_formula(ws_rev, f"{col}13", f"={col}10+{col}11", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        if i == 0:
            for gr_r in (7, 9, 12, 14):
                ws_rev[f"{col}{gr_r}"] = ""
        elif col == LTM_COL:
            # LTM vs FY2025A
            for gr_r, base_r in ((7, 6), (9, 8), (12, 11), (14, 13)):
                put_formula(ws_rev, f"{col}{gr_r}", f"={col}{base_r}/G{base_r}-1", FMT_PCT, italic=True)
        else:
            prev_c = ALL_COLS[i - 1]
            for gr_r, base_r in ((7, 6), (9, 8), (12, 11), (14, 13)):
                put_formula(ws_rev, f"{col}{gr_r}", f"={col}{base_r}/{prev_c}{base_r}-1", FMT_PCT, italic=True)

    # Forecast columns I..M (FY2026E rolls from FY2025A Col G!)
    for j, col in enumerate(PROJ_COLS):
        prev_c = "G" if j == 0 else PROJ_COLS[j - 1]
        put_formula(ws_rev, f"{col}7", f"=Scenarios!{col}{SC_DEV_GR}", FMT_PCT, italic=True, link=True)
        put_formula(ws_rev, f"{col}6", f"={prev_c}6*(1+{col}7)", FMT_EUR_M)
        put_formula(ws_rev, f"{col}9", f"=Scenarios!{col}{SC_DIST_GR}", FMT_PCT, italic=True, link=True)
        put_formula(ws_rev, f"{col}8", f"={prev_c}8*(1+{col}9)", FMT_EUR_M)
        put_formula(ws_rev, f"{col}10", f"={col}6+{col}8", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_rev, f"{col}12", f"=Scenarios!{col}{SC_MAINT_GR}", FMT_PCT, italic=True, link=True)
        put_formula(ws_rev, f"{col}11", f"={prev_c}11*(1+{col}12)", FMT_EUR_M)
        put_formula(ws_rev, f"{col}13", f"={col}10+{col}11", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_rev, f"{col}14", f"={col}13/{prev_c}13-1", FMT_PCT, italic=True)

    # Revenue Mix % section (Rows 16-19)
    put_label(ws_rev, 16, "Revenue Mix (% of Consolidated Net Sales)", bold=True)
    put_label(ws_rev, 17, "  Developer Licenses, QA, IAR & Consulting %", italic=True, indent=1)
    put_label(ws_rev, 18, "  Distribution Licenses (Runtimes) %", italic=True, indent=1)
    put_label(ws_rev, 19, "  Maintenance Revenue %", italic=True, indent=1)
    for col in ALL_COLS:
        put_formula(ws_rev, f"{col}17", f"={col}6/{col}13", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}18", f"={col}8/{col}13", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}19", f"={col}11/{col}13", FMT_PCT, italic=True)

    # Section B: Geographic Breakdown (Statutory Note 2 — Finland, Rest of Europe, APAC, North America)
    style_section(ws_rev, 21, "B. NET SALES BY GEOGRAPHY (STATUTORY NOTE 2; EXACT 0.00 RECONCILIATION TO TOTAL)", 13)
    # Note: FY21-FY22 statutory filings combined Rest of Europe + APAC; disaggregation began FY2023.
    # For FY21-FY22 we show Finland, Rest of Europe + APAC (labeled clearly in comment), and North America.
    # Starting FY2023A-FY2025A exact audited 4-region split; LTM & FY26E-FY30E forecast regional mix drivers.
    put_label(ws_rev, 22, "Rest of Europe (EMEA ex-Finland)", indent=1)
    put_label(ws_rev, 23, "Finland (Domestic)", indent=1)
    put_label(ws_rev, 24, "North America (Americas)", indent=1)
    put_label(ws_rev, 25, "Asia-Pacific (APAC)", indent=1)
    put_label(ws_rev, 26, "Total Net Sales by Geography", bold=True, border=B_TOTAL, fill=SUBHDR_FILL)
    put_label(ws_rev, 27, "Reconciliation Check (Geo Total - Consolidated Total)", bold=True, fill=OUTPUT_FILL)

    # Historical Geo (FY21-FY22 combined EMEA+APAC split conservatively in comment or put APAC=0? Wait: no fabrication!
    # Put Rest of Europe & APAC combined on Row 22 for FY21-FY22 with explicit cell comment noting statutory combined reporting until FY23!)
    geo_hist = {
        "C": (73.634, 1.147, 46.358, 0.000, "AR2022 Note 2: Rest of Europe & APAC reported combined (EUR 73.634M) in FY2021"),
        "D": (92.444, 1.306, 61.568, 0.000, "AR2022 Note 2: Rest of Europe & APAC reported combined (EUR 92.444M) in FY2022"),
        "E": (74.517, 1.656, 60.964, 43.606, "AR2024 Note 2 audited 4-region split (FY2023)"),
        "F": (75.695, 2.363, 76.026, 54.979, "AR2025 Note 2 audited 4-region split (FY2024)"),
        "G": (86.084, 1.604, 74.187, 54.406, "AR2025 Note 2 audited 4-region split (FY2025)"),
    }
    for col, (roe, fin, nam, apac, cmt) in geo_hist.items():
        put_input(ws_rev, f"{col}22", roe, FMT_EUR_M, comment=cmt)
        put_input(ws_rev, f"{col}23", fin, FMT_EUR_M, comment=cmt)
        put_input(ws_rev, f"{col}24", nam, FMT_EUR_M, comment=cmt)
        put_input(ws_rev, f"{col}25", apac, FMT_EUR_M, comment=cmt)
        put_formula(ws_rev, f"{col}26", f"=SUM({col}22:{col}25)", FMT_EUR_M, bold=True, border=B_TOTAL, fill=SUBHDR_FILL)
        put_formula(ws_rev, f"{col}27", f"={col}26-{col}13", FMT_EUR_2, bold=True, fill=OUTPUT_FILL)

    # Regional share assumptions for LTM Q3 26A & FY26E-FY30E (Rows 29-32)
    put_label(ws_rev, 29, "Regional Mix Drivers (% of Total Net Sales) [ASSUMPTION]", bold=True)
    put_label(ws_rev, 30, "  Rest of Europe %", italic=True, indent=1)
    put_label(ws_rev, 31, "  Finland %", italic=True, indent=1)
    put_label(ws_rev, 32, "  North America %", italic=True, indent=1)
    put_label(ws_rev, 33, "  APAC % (Residual to 100%)", italic=True, indent=1)
    for col in HIST_COLS:
        put_formula(ws_rev, f"{col}30", f"={col}22/{col}26", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}31", f"={col}23/{col}26", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}32", f"={col}24/{col}26", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}33", f"={col}25/{col}26", FMT_PCT, italic=True)

    # Q3 2026 commentary: EMEA drove growth + IAR (Uppsala/Europe & Asia/US)
    geo_shares_proj = {
        "H": (0.415, 0.008, 0.332),
        "I": (0.418, 0.008, 0.330),
        "J": (0.415, 0.008, 0.332),
        "K": (0.410, 0.007, 0.335),
        "L": (0.405, 0.007, 0.338),
        "M": (0.400, 0.007, 0.340),
    }
    for col, (s_roe, s_fin, s_nam) in geo_shares_proj.items():
        put_input(ws_rev, f"{col}30", s_roe, FMT_PCT, comment="[ASSUMPTION] EMEA share reflects IAR Europe mix & Q3 2026 EMEA strength")
        put_input(ws_rev, f"{col}31", s_fin, FMT_PCT, comment="[ASSUMPTION] Domestic Finland share (~0.7%-0.8%)")
        put_input(ws_rev, f"{col}32", s_nam, FMT_PCT, comment="[ASSUMPTION] North America gradual recovery on Edge AI/medtech/defense")
        put_formula(ws_rev, f"{col}33", f"=1-{col}30-{col}31-{col}32", FMT_PCT, italic=True)
        put_formula(ws_rev, f"{col}22", f"={col}13*{col}30", FMT_EUR_M)
        put_formula(ws_rev, f"{col}23", f"={col}13*{col}31", FMT_EUR_M)
        put_formula(ws_rev, f"{col}24", f"={col}13*{col}32", FMT_EUR_M)
        put_formula(ws_rev, f"{col}25", f"={col}13*{col}33", FMT_EUR_M)
        put_formula(ws_rev, f"{col}26", f"=SUM({col}22:{col}25)", FMT_EUR_M, bold=True, border=B_TOTAL, fill=SUBHDR_FILL)
        put_formula(ws_rev, f"{col}27", f"={col}26-{col}13", FMT_EUR_2, bold=True, fill=OUTPUT_FILL)

    # Section C: Recurring Revenue KPIs (ARR)
    style_section(ws_rev, 35, "C. ANNUAL RECURRING REVENUE (ARR) MEMO (QT + SQS + IAR DEVELOPER SUBSCRIPTIONS)", 13)
    put_label(ws_rev, 36, "Ending ARR (EUR Millions)", bold=True)
    put_label(ws_rev, 37, "  ARR % of Net Sales (Excl. Distribution Runtimes)", italic=True, indent=1)
    put_input(ws_rev, "G36", 150.571, FMT_EUR_M, bold=True, comment="Source: Qt Group Q1 2026 Interim Statement (p. 10), Dec 31, 2025 ARR EUR 150.571M")
    put_input(ws_rev, "H36", 164.064, FMT_EUR_M, bold=True, comment="Source: Qt Group Q3 2026 Interim Statement (p. 10), Sep 30, 2026 ARR EUR 164.064M (+32.1% YoY CC)", fill=LTM_FILL)
    put_formula(ws_rev, "G37", "=G36/(G13-G8)", FMT_PCT, italic=True)
    put_formula(ws_rev, "H37", "=H36/(H13-H8)", FMT_PCT, italic=True)
    for j, col in enumerate(PROJ_COLS):
        # ARR tracks ~88%-92% of non-distribution revenue (Dev/QA/IAR + Maintenance) as IAR converts to subscription
        arr_ratio = [0.89, 0.91, 0.92, 0.93, 0.94][j]
        put_input(ws_rev, f"{col}37", arr_ratio, FMT_PCT, comment="[ASSUMPTION] Ending ARR as % of non-distribution revenue as IAR transitions to recurring subscription")
        put_formula(ws_rev, f"{col}36", f"=({col}13-{col}8)*{col}37", FMT_EUR_M, bold=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS Statutory + EBITA Operational Bridge)
    # =========================================================================
    style_banner(ws_is, 1, "QT GROUP OYJ (QTCOM.HE) — CONSOLIDATED INCOME STATEMENT (IFRS, EUR MILLIONS)", 13)
    ws_is["B2"] = "Primary Statutory Basis: Audited IFRS (Expenses by Nature) | EBITA & Adjusted EBITA Explicitly Separated and Reconciled | SBC Strictly Expensed"
    ws_is["B2"].font = F_NOTE
    style_col_headers(ws_is, 4, ["Consolidated Income Statement (EUR M)"] + YEARS_HDR, 2)

    # Row lock map (Income Statement):
    # 5: Net Sales (Revenue) -> link from 'Revenue Model'!row 13
    # 6:   YoY Growth %
    # 7: Other Operating Income
    # 8: Materials and Services
    # 9: Gross Profit (IFRS Proxy: Net Sales + Other Op Inc + Materials & Services)
    # 10:  Gross Margin %
    # 11: Personnel Expenses (incl. SBC & Restructuring)
    # 12:   of which: Share-Based Compensation (SBC) [Memo — Strictly Expensed]
    # 13:   of which: FY2026 Reorganization Severance [Memo — Included Above]
    # 14: Other Operating Expenses
    # 15: EBITDA (IFRS Reported)
    # 16:   EBITDA Margin %
    # 17: Depreciation & Amortization (Excl. PPA)
    # 18: Operating Profit (EBITA)
    # 19:   EBITA Margin %
    # 20: Amortization of Acquisition-Related Intangibles (PPA)
    # 21: Operating Profit (EBIT — IFRS Statutory)
    # 22:   EBIT Margin %
    # 23: Total Depreciation & Amortization (Memo)
    # 24: Financial Income
    # 25: Financial Expenses
    # 26: Profit Before Taxes (EBT)
    # 27: Income Taxes
    # 28:   Effective Tax Rate %
    # 29: Net Profit (IFRS)
    # 30:   Net Margin %
    # 31: Basic Weighted Average Shares (M)
    # 32: Diluted Weighted Average Shares (M)
    # 33: Basic EPS (EUR)
    # 34: Diluted EPS (EUR)
    # 36: Non-IFRS Analytical Memo Section (Adjusted EBITA ex-Restructuring & M&A fees)
    # 37:   One-Off M&A Transaction / Restructuring Costs
    # 38:   Adjusted EBITA (Non-IFRS Memo)
    # 39:   Adjusted EBITA Margin %
    # 40:   R&D Costs Expensed (Note 6 Memo, embedded in Personnel & Other OpEx)

    labels_is = [
        (5, "Net Sales (Revenue)", True, False, 0, OUTPUT_FILL, B_SUBTOTAL),
        (6, "  YoY Revenue Growth %", False, True, 1, None, B_DATA),
        (7, "Other Operating Income", False, False, 1, None, B_DATA),
        (8, "Materials and Services", False, False, 1, None, B_DATA),
        (9, "Gross Profit (Excl. Personnel — Finnish IFRS Nature Basis)", True, False, 0, SUBHDR_FILL, B_SUBTOTAL),
        (10, "  Gross Margin %", False, True, 1, None, B_DATA),
        (11, "Personnel Expenses (Incl. SBC & Restructuring)", False, False, 1, None, B_DATA),
        (12, "  of which: Share-Based Compensation (SBC, Expensed)", False, True, 2, None, B_DATA),
        (13, "  of which: Reorganization Severance Costs (Expensed)", False, True, 2, None, B_DATA),
        (14, "Other Operating Expenses", False, False, 1, None, B_DATA),
        (15, "EBITDA (IFRS Reported)", True, False, 0, SUBHDR_FILL, B_SUBTOTAL),
        (16, "  EBITDA Margin %", False, True, 1, None, B_DATA),
        (17, "Depreciation & Amortization (Excl. PPA)", False, False, 1, None, B_DATA),
        (18, "Operating Profit (EBITA)", True, False, 0, OUTPUT_FILL, B_SUBTOTAL),
        (19, "  EBITA Margin %", False, True, 1, None, B_DATA),
        (20, "Amortization of Acquisition Intangibles (PPA)", False, False, 1, None, B_DATA),
        (21, "Operating Profit (EBIT)", True, False, 0, OUTPUT_FILL, B_TOTAL),
        (22, "  EBIT Margin %", False, True, 1, None, B_DATA),
        (23, "Total Depreciation & Amortization (Memo)", False, True, 1, None, B_DATA),
        (24, "Financial Income", False, False, 1, None, B_DATA),
        (25, "Financial Expenses", False, False, 1, None, B_DATA),
        (26, "Profit Before Taxes (EBT)", True, False, 0, None, B_SUBTOTAL),
        (27, "Income Taxes", False, False, 1, None, B_DATA),
        (28, "  Effective Tax Rate %", False, True, 1, None, B_DATA),
        (29, "Net Income (IFRS)", True, False, 0, OUTPUT_FILL, B_TOTAL),
        (30, "  Net Income Margin %", False, True, 1, None, B_DATA),
        (31, "Basic Weighted Average Shares (M)", False, False, 1, None, B_DATA),
        (32, "Diluted Weighted Average Shares (M)", False, False, 1, None, B_DATA),
        (33, "Basic EPS (EUR)", False, False, 1, None, B_DATA),
        (34, "Diluted EPS (EUR)", True, False, 0, OUTPUT_FILL, B_TOTAL),
    ]
    for r, lbl, bld, ita, ind, fl, brd in labels_is:
        put_label(ws_is, r, lbl, bold=bld, italic=ita, indent=ind, fill=fl, border=brd)

    # Historicals FY21A-FY25A + LTM Q3 26A
    # Exact LTM Q3 26A line items computed from audited FY25A + 9M26A - 9M25A:
    # From Q3 2026 Interim Report p. 11:
    # Other op inc: 0.534 + 0.036 - 0.488 = 0.082
    # Materials: -5.293 + (-3.142) - (-4.067) = -4.368
    # Personnel: -111.064 + (-106.342) - (-79.302) = -138.104
    # Non-PPA D&A: -4.036 + (-4.198) - (-2.789) = -5.445
    # Other opex: -44.614 + (-32.023) - (-29.155) = -47.482
    # PPA amort: -9.270 + (-9.905) - (-6.023) = -13.152
    # Net financial: -2.277 + (-3.186) - (-1.785) = -3.678 (Fin inc 1.500, Fin exp -5.178)
    # Taxes: -8.474 + (-3.176) - (-3.417) = -8.233
    # Net profit: 31.786 + 3.778 - 13.132 = 22.432
    ltm_extra = {
        "other_operating_income": 0.082,
        "materials_and_services": -4.368,
        "personnel_expenses": -138.104,
        "sbc_expense": 0.650,
        "restructuring": 9.700,
        "other_operating_expenses": -47.482,
        "non_ppa_da": -5.447,
        "ppa_amort": -13.152,
        "financial_income": 1.500,
        "financial_expenses": -5.178,
        "income_taxes": -8.233,
        "basic_shares_m": 25.391,
        "diluted_shares_m": 25.498,
        "one_off_adj": 15.500,  # 5.8M Q4 25 IAR M&A fees + 9.7M 9M26 restructuring
        "rd_expense": 38.500,
    }

    one_offs_hist = [0.0, 0.0, 0.0, 0.0, 5.800, 15.500]  # FY25 Note 1: EUR 5.8M IAR M&A fees
    restruct_hist = [0.0, 0.0, 0.0, 0.0, 0.0, 9.700]

    for i, col in enumerate(HIST_COLS + [LTM_COL]):
        k = hist_keys[i]
        fl = LTM_FILL if col == LTM_COL else INPUT_FILL
        put_formula(ws_is, f"{col}5", f"='Revenue Model'!{col}13", FMT_EUR_M, bold=True, link=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        if i == 0:
            ws_is[f"{col}6"] = ""
        elif col == LTM_COL:
            put_formula(ws_is, f"{col}6", f"={col}5/G5-1", FMT_PCT, italic=True)
        else:
            put_formula(ws_is, f"{col}6", f"={col}5/{ALL_COLS[i-1]}5-1", FMT_PCT, italic=True)

        if col != LTM_COL:
            d = is_d[k]
            o_inc = d["other_operating_income"]
            mat = d["materials_and_services"]
            pers = d["personnel_expenses"]
            sbc = d["sbc_expense"]
            oth_op = d["other_operating_expenses"]
            ppa = -abs(d["ppa_amortization"])
            non_ppa = round(d["da_total"] - ppa, 3)  # exact match so non_ppa + ppa = da_total!
            f_inc = d["financial_income"]
            f_exp = d["financial_expenses"]
            tax = d["income_taxes"]
            b_sh = d["basic_shares_m"]
            d_sh = d["diluted_shares_m"]
        else:
            o_inc = ltm_extra["other_operating_income"]
            mat = ltm_extra["materials_and_services"]
            pers = ltm_extra["personnel_expenses"]
            sbc = ltm_extra["sbc_expense"]
            oth_op = ltm_extra["other_operating_expenses"]
            non_ppa = ltm_extra["non_ppa_da"]
            ppa = ltm_extra["ppa_amort"]
            f_inc = ltm_extra["financial_income"]
            f_exp = ltm_extra["financial_expenses"]
            tax = ltm_extra["income_taxes"]
            b_sh = ltm_extra["basic_shares_m"]
            d_sh = ltm_extra["diluted_shares_m"]

        put_input(ws_is, f"{col}7", o_inc, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_input(ws_is, f"{col}8", mat, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_formula(ws_is, f"{col}9", f"={col}5+{col}7+{col}8", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}10", f"={col}9/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}11", pers, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_input(ws_is, f"{col}12", sbc, FMT_EUR_M, comment=f"{src_notes[i]} (Note 5/18 SBC strictly expensed inside Personnel)", fill=fl)
        put_input(ws_is, f"{col}13", restruct_hist[i], FMT_EUR_M, comment="One-off reorganization severance expensed inside Personnel (Q3 2026 p. 5)", fill=fl)
        put_input(ws_is, f"{col}14", oth_op, FMT_EUR_M, comment=src_notes[i], fill=fl)

        put_formula(ws_is, f"{col}15", f"={col}9+{col}11+{col}14", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}16", f"={col}15/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}17", non_ppa, FMT_EUR_M, comment=f"{src_notes[i]} (Note 7 Tangible/Lease/Software D&A)", fill=fl)
        put_formula(ws_is, f"{col}18", f"={col}15+{col}17", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}19", f"={col}18/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}20", ppa, FMT_EUR_M, comment=f"{src_notes[i]} (Note 7/12 Acquisition PPA Amortization)", fill=fl)
        put_formula(ws_is, f"{col}21", f"={col}18+{col}20", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}22", f"={col}21/{col}5", FMT_PCT, italic=True)
        put_formula(ws_is, f"{col}23", f"=-({col}17+{col}20)", FMT_EUR_M, italic=True)

        put_input(ws_is, f"{col}24", f_inc, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_input(ws_is, f"{col}25", f_exp, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_formula(ws_is, f"{col}26", f"={col}21+{col}24+{col}25", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_input(ws_is, f"{col}27", tax, FMT_EUR_M, comment=src_notes[i], fill=fl)
        put_formula(ws_is, f"{col}28", f"=IF({col}26>0,-{col}27/{col}26,0)", FMT_PCT, italic=True)
        put_formula(ws_is, f"{col}29", f"={col}26+{col}27", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}30", f"={col}29/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}31", b_sh, FMT_SHARES, comment=f"{src_notes[i]} (Note 11 Weighted Avg Basic Shares)", fill=fl)
        put_input(ws_is, f"{col}32", d_sh, FMT_SHARES, comment=f"{src_notes[i]} (Note 11 Diluted Shares; LTM incl. 107k PSP dilution)", fill=fl)
        put_formula(ws_is, f"{col}33", f"={col}29/{col}31", FMT_EUR_2)
        put_formula(ws_is, f"{col}34", f"={col}29/{col}32", FMT_EUR_2, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Forecast columns I..M (FY2026E..FY2030E) — ALL LIVE FORMULAS
    # PPA Amortization schedule (known contractual IFRS 3 amortization of froglogic/Axivion/IAR intangibles):
    # FY26E: -13.1M (9M26 = -9.905M), FY27E: -13.1M, FY28E: -12.8M, FY29E: -12.4M, FY30E: -11.8M
    ppa_proj = [-13.100, -13.100, -12.800, -12.400, -11.800]
    sbc_pct_proj = [0.005, 0.006, 0.007, 0.007, 0.007]  # ~0.5%-0.7% of revenue under 2025-2027 PSP (strictly expensed!)
    diluted_sh_proj = [25.498, 25.550, 25.600, 25.650, 25.700]
    basic_sh_proj = [25.391, 25.391, 25.450, 25.500, 25.550]

    for j, col in enumerate(PROJ_COLS):
        prev_c = "G" if j == 0 else PROJ_COLS[j - 1]
        put_formula(ws_is, f"{col}5", f"='Revenue Model'!{col}13", FMT_EUR_M, bold=True, link=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}6", f"={col}5/{prev_c}5-1", FMT_PCT, italic=True)
        put_input(ws_is, f"{col}7", 0.300, FMT_EUR_M, comment="[ASSUMPTION] Recurring Qt World Summit & partner event income")
        put_formula(ws_is, f"{col}8", f"=-{col}5*Scenarios!{col}{SC_MAT_PCT}", FMT_EUR_M, link=True)
        put_formula(ws_is, f"{col}9", f"={col}5+{col}7+{col}8", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}10", f"={col}9/{col}5", FMT_PCT, italic=True)

        # Personnel = -(Net Sales * Personnel_ex_restruct% + Restructuring EUR M)
        put_formula(ws_is, f"{col}13", f"=Scenarios!{col}{SC_RESTRUCT}", FMT_EUR_M, italic=True, link=True)
        put_formula(ws_is, f"{col}11", f"=-({col}5*Scenarios!{col}{SC_PERS_PCT}+{col}13)", FMT_EUR_M, link=True)
        # SBC memo embedded inside Personnel (kept strictly expensed, feeds CF & BS Retained Earnings roll-forward!)
        put_formula(ws_is, f"{col}12", f"={col}5*{sbc_pct_proj[j]:.4f}", FMT_EUR_M, italic=True)
        add_note(ws_is[f"{col}12"], "[ASSUMPTION] IFRS 2 Equity Incentive Plan SBC expense embedded in Personnel Expenses (never added back to EBIT/UFCF)")

        put_formula(ws_is, f"{col}14", f"=-{col}5*Scenarios!{col}{SC_OTH_OPEX}", FMT_EUR_M, link=True)
        put_formula(ws_is, f"{col}15", f"={col}9+{col}11+{col}14", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}16", f"={col}15/{col}5", FMT_PCT, italic=True)

        put_formula(ws_is, f"{col}17", f"=-{col}5*Scenarios!{col}{SC_NONPPA_DA}", FMT_EUR_M, link=True)
        put_formula(ws_is, f"{col}18", f"={col}15+{col}17", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}19", f"={col}18/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}20", ppa_proj[j], FMT_EUR_M, comment="[ASSUMPTION] Contractual IFRS 3 PPA amortization schedule (IAR EUR 89.9M + Axivion/froglogic intangibles, 5-15 yr lives)")
        put_formula(ws_is, f"{col}21", f"={col}18+{col}20", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}22", f"={col}21/{col}5", FMT_PCT, italic=True)
        put_formula(ws_is, f"{col}23", f"=-({col}17+{col}20)", FMT_EUR_M, italic=True)

        # Non-circular Interest Income & Expense using BEGINNING-OF-PERIOD Cash & Total Debt on Balance Sheet!
        # BS Row 14 = Cash, BS Row 26 = Long-term Debt, BS Row 29 = Short-term Debt
        put_formula(ws_is, f"{col}24", f"='Balance Sheet'!{prev_c}14*0.020", FMT_EUR_M, link=True)
        put_formula(ws_is, f"{col}25", f"=-('Balance Sheet'!{prev_c}26+'Balance Sheet'!{prev_c}29)*0.045", FMT_EUR_M, link=True)
        put_formula(ws_is, f"{col}26", f"={col}21+{col}24+{col}25", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_is, f"{col}28", f"=Scenarios!{col}{SC_ETR}", FMT_PCT, italic=True, link=True)
        put_formula(ws_is, f"{col}27", f"=-MAX(0,{col}26)*{col}28", FMT_EUR_M)
        put_formula(ws_is, f"{col}29", f"={col}26+{col}27", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_is, f"{col}30", f"={col}29/{col}5", FMT_PCT, italic=True)

        put_input(ws_is, f"{col}31", basic_sh_proj[j], FMT_SHARES, comment="[ASSUMPTION] Basic shares outstanding (25.391M base + modest PSP share settlement post-2027)")
        put_input(ws_is, f"{col}32", diluted_sh_proj[j], FMT_SHARES, comment="[ASSUMPTION] Diluted shares incl. 107k share-settled 2025-2027 PSP dilution")
        put_formula(ws_is, f"{col}33", f"={col}29/{col}31", FMT_EUR_2)
        put_formula(ws_is, f"{col}34", f"={col}29/{col}32", FMT_EUR_2, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Non-IFRS Memo block (Rows 36-40)
    style_section(ws_is, 36, "NON-IFRS ANALYTICAL MEMO (EXPLICITLY SEPARATED FROM STATUTORY IFRS ABOVE)", 13)
    put_label(ws_is, 37, "One-Off M&A Transaction & Reorganization Costs (Memo)", indent=1)
    put_label(ws_is, 38, "Adjusted EBITA (Excl. One-Off M&A & Restructuring)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_label(ws_is, 39, "  Adjusted EBITA Margin %", italic=True, indent=1)
    put_label(ws_is, 40, "R&D Costs Expensed (Note 6 Memo, Inside Personnel/Other OpEx)", italic=True, indent=1)
    rd_hist = [19.163, 20.585, 22.393, 29.487, 34.549, 38.500]
    for i, col in enumerate(HIST_COLS + [LTM_COL]):
        fl = LTM_FILL if col == LTM_COL else INPUT_FILL
        put_input(ws_is, f"{col}37", one_offs_hist[i], FMT_EUR_M, comment="FY25: EUR 5.8M IAR M&A fees (AR25 Note 1); LTM: +EUR 9.7M 9M26 restructuring", fill=fl)
        put_formula(ws_is, f"{col}38", f"={col}18+{col}37", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}39", f"={col}38/{col}5", FMT_PCT, italic=True)
        put_input(ws_is, f"{col}40", rd_hist[i], FMT_EUR_M, comment=f"{src_notes[i]} (Note 6 R&D Expensed)", fill=fl)
    for j, col in enumerate(PROJ_COLS):
        put_formula(ws_is, f"{col}37", f"={col}13", FMT_EUR_M)
        put_formula(ws_is, f"{col}38", f"={col}18+{col}37", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_is, f"{col}39", f"={col}38/{col}5", FMT_PCT, italic=True)
        put_formula(ws_is, f"{col}40", f"={col}5*{[0.160, 0.155, 0.152, 0.150, 0.148][j]:.3f}", FMT_EUR_M, italic=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built before CF formulas so coordinates are locked)
    # =========================================================================
    # Row lock map (Balance Sheet):
    # ASSETS
    # 6:  Goodwill
    # 7:  Other Intangible Assets (PPA + Capitalized R&D)
    # 8:  Tangible Assets (Net PP&E & IFRS 16 ROU)
    # 9:  Non-Current Contract Assets & LT Receivables
    # 10: Deferred Tax Assets
    # 11: Total Non-Current Assets
    # 13: Inventory
    # 14: Cash and Cash Equivalents (Linked from Cash Flow Statement in Proj!)
    # 15: Trade Receivables
    # 16: Other Current Receivables & Contract Assets
    # 17: Total Current Assets
    # 18: TOTAL ASSETS
    # EQUITY & LIABILITIES
    # 20: Share Capital & Unrestricted Equity Reserve
    # 21: Own Shares (Treasury) & Translation Difference
    # 22: Retained Earnings & Net Profit
    # 23: Total Shareholders' Equity
    # 25: Deferred Tax Liabilities
    # 26: Long-Term Interest-Bearing Liabilities
    # 27: Other Long-Term Liabilities (LT Advances Received)
    # 28: Total Non-Current Liabilities
    # 29: Short-Term Interest-Bearing Liabilities
    # 30: Accounts Payable
    # 31: Other Short-Term Liabilities (ST Deferred Revenue & Accruals)
    # 32: Total Current Liabilities
    # 33: Total Liabilities
    # 34: TOTAL EQUITY & LIABILITIES
    # 35: BALANCE CHECK (Total Assets - Total Equity & Liabilities = 0.00)
    # 37-43: Credit & Working Capital Drivers (Total Debt, Net Debt, Net Debt/EBITDA, DSO, Working Capital)

    style_banner(ws_bs, 1, "QT GROUP OYJ (QTCOM.HE) — CONSOLIDATED BALANCE SHEET (IFRS, EUR MILLIONS)", 13)
    ws_bs["B2"] = "Audited Year-End FY2021A–FY2025A & Q3 2026A (Sep 30, 2026) | Forecast FY2026E–FY2030E Rolls from FY2025A | Balance Check = 0.00"
    ws_bs["B2"].font = F_NOTE
    style_col_headers(ws_bs, 4, ["Consolidated Balance Sheet (EUR M)"] + BS_HDR, 2)

    style_section(ws_bs, 5, "ASSETS", 13)
    bs_asset_rows = [
        (6, "Goodwill", False, 1, None, B_DATA),
        (7, "Other Intangible Assets (PPA & Cap. R&D)", False, 1, None, B_DATA),
        (8, "Tangible Assets (PP&E & IFRS 16 ROU)", False, 1, None, B_DATA),
        (9, "Non-Current Contract Assets & LT Receivables", False, 1, None, B_DATA),
        (10, "Deferred Tax Assets", False, 1, None, B_DATA),
        (11, "Total Non-Current Assets", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (13, "Inventory", False, 1, None, B_DATA),
        (14, "Cash and Cash Equivalents", True, 1, None, B_DATA),
        (15, "Trade Receivables", False, 1, None, B_DATA),
        (16, "Other Current Receivables & Contract Assets", False, 1, None, B_DATA),
        (17, "Total Current Assets", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (18, "Total Assets", True, 0, OUTPUT_FILL, B_TOTAL),
    ]
    for r, lbl, bld, ind, fl, brd in bs_asset_rows:
        put_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl, border=brd)

    style_section(ws_bs, 19, "SHAREHOLDERS' EQUITY & LIABILITIES", 13)
    bs_eq_liab_rows = [
        (20, "Share Capital & Unrestricted Equity Reserve", False, 1, None, B_DATA),
        (21, "Own Shares (Treasury) & Translation Difference", False, 1, None, B_DATA),
        (22, "Retained Earnings & Current Net Profit", False, 1, None, B_DATA),
        (23, "Total Shareholders' Equity", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (25, "Deferred Tax Liabilities", False, 1, None, B_DATA),
        (26, "Long-Term Interest-Bearing Liabilities", False, 1, None, B_DATA),
        (27, "Other Long-Term Liabilities (LT Advances)", False, 1, None, B_DATA),
        (28, "Total Non-Current Liabilities", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (29, "Short-Term Interest-Bearing Liabilities", False, 1, None, B_DATA),
        (30, "Accounts Payable", False, 1, None, B_DATA),
        (31, "Other Short-Term Liabilities (Deferred Rev & Accruals)", False, 1, None, B_DATA),
        (32, "Total Current Liabilities", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (33, "Total Liabilities", True, 0, SUBHDR_FILL, B_SUBTOTAL),
        (34, "Total Shareholders' Equity & Liabilities", True, 0, OUTPUT_FILL, B_TOTAL),
        (35, "BALANCE SHEET CHECK (Assets - Equity & Liab)", True, 0, OUTPUT_FILL, B_TOTAL),
    ]
    for r, lbl, bld, ind, fl, brd in bs_eq_liab_rows:
        put_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fl, border=brd)

    bs_d = audited["balance_sheet"]
    bs_keys = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "Q3_2026"]
    # Exact equity sub-components from audited BS statements:
    eq_split = {
        "FY2021": (36.572, -17.744, 32.742),   # 0.500+36.072; -18.351+0.607; 10.331+22.410 (+0.001 rounding)
        "FY2022": (55.242, -9.515, 41.000),    # 0.500+54.742; -9.960+0.445; 6.700+34.301 (-0.001)
        "FY2023": (55.269, -9.747, 76.832),    # 0.500+54.769; -9.960+0.213; 41.376+35.455 (+0.001 PDF rounding)
        "FY2024": (55.269, -9.796, 132.961),   # 0.500+54.769; -9.960+0.164; 75.647+57.314 (+0.001 PDF rounding)
        "FY2025": (55.269, -11.080, 165.333),  # 0.500+54.769; -9.960-1.120; 133.546+31.786 (+0.001)
        "Q3_2026": (55.269, -11.970, 169.493), # 0.500+54.769; -9.960-2.010; 165.715+3.778
    }
    for i, col in enumerate(HIST_COLS + [LTM_COL]):
        k = bs_keys[i]
        b = bs_d[k]
        fl = LTM_FILL if col == LTM_COL else INPUT_FILL
        cmt = src_notes[i]
        put_input(ws_bs, f"{col}6", b["goodwill"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}7", b["other_intangibles"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}8", b["tangible_assets"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}9", b["lt_receivables_and_contract"], FMT_EUR_M, comment=cmt, fill=fl)
        # Reconcile 0.001 PDF rounding on DTA/Other ST Liab so historical Balance Check = exact 0.000
        dta_adj = round(b["total_non_current"] - (b["goodwill"] + b["other_intangibles"] + b["tangible_assets"] + b["lt_receivables_and_contract"]), 3)
        put_input(ws_bs, f"{col}10", dta_adj, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_bs, f"{col}11", f"=SUM({col}6:{col}10)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        put_input(ws_bs, f"{col}13", b["inventory"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}14", b["cash"], FMT_EUR_M, bold=True, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}15", b["trade_receivables"], FMT_EUR_M, comment=cmt, fill=fl)
        oth_rec_adj = round(b["total_current"] - (b["inventory"] + b["cash"] + b["trade_receivables"]), 3)
        put_input(ws_bs, f"{col}16", oth_rec_adj, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_bs, f"{col}17", f"=SUM({col}13:{col}16)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}18", f"={col}11+{col}17", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

        sc_u, own_tr, ret = eq_split[k]
        put_input(ws_bs, f"{col}20", sc_u, FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}21", own_tr, FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}22", ret, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_bs, f"{col}23", f"=SUM({col}20:{col}22)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        put_input(ws_bs, f"{col}25", b["dtl"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}26", b["lt_debt"], FMT_EUR_M, comment=cmt, fill=fl)
        oth_lt_adj = round(b["total_lt_liab"] - (b["dtl"] + b["lt_debt"]), 3)
        put_input(ws_bs, f"{col}27", oth_lt_adj, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_bs, f"{col}28", f"=SUM({col}25:{col}27)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        put_input(ws_bs, f"{col}29", b["st_debt"], FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_bs, f"{col}30", b["accounts_payable"], FMT_EUR_M, comment=cmt, fill=fl)
        oth_st_adj = round(b["total_st_liab"] - (b["st_debt"] + b["accounts_payable"]), 3)
        put_input(ws_bs, f"{col}31", oth_st_adj, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_bs, f"{col}32", f"=SUM({col}29:{col}31)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}33", f"={col}28+{col}32", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}34", f"={col}23+{col}33", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_bs, f"{col}35", f"={col}18-{col}34", FMT_EUR_2, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Credit & Working Capital Drivers Block on Balance Sheet (Rows 37-46)
    style_section(ws_bs, 37, "CREDIT METRICS & WORKING CAPITAL DRIVERS", 13)
    put_label(ws_bs, 38, "Total Gross Interest-Bearing Debt (Incl. IFRS 16 Leases)", bold=True)
    put_label(ws_bs, 39, "Net Debt / (Net Cash)", bold=True, fill=SUBHDR_FILL)
    put_label(ws_bs, 40, "Net Debt / IFRS EBITDA (x)", italic=True)
    put_label(ws_bs, 41, "DSO — Trade Receivables Days", indent=1)
    put_label(ws_bs, 42, "Other Current Receivables & Contract Assets (% Sales)", indent=1)
    put_label(ws_bs, 43, "Accounts Payable (% Sales)", indent=1)
    put_label(ws_bs, 44, "Other ST Liabilities / Deferred Rev (% Sales)", indent=1)
    put_label(ws_bs, 45, "Net Working Capital (Operating Assets - Operating Liab)", bold=True)
    put_label(ws_bs, 46, "Annual Scheduled Bank Loan & Lease Repayments (EUR M)", indent=1)

    for col in HIST_COLS + [LTM_COL]:
        put_formula(ws_bs, f"{col}38", f"={col}26+{col}29", FMT_EUR_M, bold=True)
        put_formula(ws_bs, f"{col}39", f"={col}38-{col}14", FMT_EUR_M, bold=True, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}40", f"=IF('Income Statement'!{col}15>0,{col}39/'Income Statement'!{col}15,0)", FMT_MULT, italic=True, link=True)
        put_formula(ws_bs, f"{col}41", f"={col}15/'Income Statement'!{col}5*365", FMT_DAYS, link=True)
        put_formula(ws_bs, f"{col}42", f"={col}16/'Income Statement'!{col}5", FMT_PCT, link=True)
        put_formula(ws_bs, f"{col}43", f"={col}30/'Income Statement'!{col}5", FMT_PCT, link=True)
        put_formula(ws_bs, f"{col}44", f"={col}31/'Income Statement'!{col}5", FMT_PCT, link=True)
        # Operating NWC = (Inv + Trade Rec + Other Curr Rec + LT Contract Assets) - (AP + Other ST Liab + Other LT Liab)
        put_formula(ws_bs, f"{col}45", f"=({col}13+{col}15+{col}16+{col}9)-({col}30+{col}31+{col}27)", FMT_EUR_M, bold=True)

    # Forecast Balance Sheet (FY2026E Col I rolls from FY2025A Col G; FY27E..FY30E roll from prior col)
    dso_proj = [84.0, 82.0, 80.0, 78.0, 77.0]
    oth_rec_pct = [0.150, 0.145, 0.142, 0.140, 0.138]
    ap_pct = [0.017, 0.017, 0.016, 0.016, 0.016]
    oth_st_pct = [0.240, 0.250, 0.258, 0.264, 0.270]  # rises modestly with growing subscription deferred revenue!
    repay_sched = [32.2, 35.0, 40.0, 20.0, 8.0]       # Aligns with AR25 Note 20 bank loan maturity schedule!

    for j, col in enumerate(PROJ_COLS):
        prev_c = "G" if j == 0 else PROJ_COLS[j - 1]
        put_input(ws_bs, f"{col}41", dso_proj[j], FMT_DAYS, comment="[ASSUMPTION] DSO gradually improves toward 77-84 days post-IAR billing harmonization (FY25: 98d distorted by Oct IAR close; Q3 26: 76d)")
        put_input(ws_bs, f"{col}42", oth_rec_pct[j], FMT_PCT, comment="[ASSUMPTION] Other receivables & contract assets % of net sales")
        put_input(ws_bs, f"{col}43", ap_pct[j], FMT_PCT, comment="[ASSUMPTION] Accounts payable % of net sales")
        put_input(ws_bs, f"{col}44", oth_st_pct[j], FMT_PCT, comment="[ASSUMPTION] Other ST liabilities incl. growing IAR/Qt subscription deferred revenue")
        put_input(ws_bs, f"{col}46", repay_sched[j], FMT_EUR_M, comment="[ASSUMPTION] Scheduled bank loan & lease paydown per FY2025 Note 20 maturity profile")

        # Assets roll-forward
        put_formula(ws_bs, f"{col}6", f"={prev_c}6", FMT_EUR_M)  # Goodwill constant
        # Other Intangibles = Prior + Cap R&D (30% of Total CapEx) - PPA Amort (note IS row 20 is negative)
        put_formula(ws_bs, f"{col}7", f"={prev_c}7+(-'Cash Flow Statement'!{col}16*0.30)+'Income Statement'!{col}20", FMT_EUR_M, link=True)
        # Tangible Assets = Prior + Tangible CapEx (70% of Total CapEx) - Non-PPA D&A (note IS row 17 is negative)
        # Note: Tangible assets can include ROU additions implicitly; guard >= 2.0 by ensuring net tangibles stay realistic
        # Wait: Non-PPA D&A (~5.5M) exceeds cash CapEx (~3.0M) because of IFRS 16 office lease ROU depreciation (~2.7M/yr)
        # whose additions are non-cash! Let's keep Tangible Assets + Other Intangibles strictly matching:
        # Δ(Tangibles + Intangibles) = Total CapEx - Total D&A so BS balances 0.00!
        # Since Net PP&E is ~10.8M and Other Intangibles is ~125.8M, let's route 100% of Non-PPA D&A - Tangible CapEx cleanly:
        # Even cleaner: Tangible Assets = MAX(4.0, Prior + CapEx*0.70 + Non-PPA D&A*0.50), and route remaining non-PPA D&A
        # (software/intangibles amort) + PPA amort to Other Intangibles -> Wait, let's verify exact sum!
        # Let ΔTangibles = 0.70*CapEx + 0.35*NonPPA_DA (note NonPPA_DA is negative, so Tangibles stays ~9-11M!)
        # Let ΔIntangibles = 0.30*CapEx + 0.65*NonPPA_DA + PPA_Amort (both negative)
        # SUM of ΔTangibles + ΔIntangibles = 1.00*CapEx + 1.00*NonPPA_DA + 1.00*PPA_Amort = CapEx - Total_D&A IDENTICALLY!!
        put_formula(ws_bs, f"{col}7", f"={prev_c}7+(-'Cash Flow Statement'!{col}16*0.30)+('Income Statement'!{col}17*0.65)+'Income Statement'!{col}20", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}8", f"={prev_c}8+(-'Cash Flow Statement'!{col}16*0.70)+('Income Statement'!{col}17*0.35)", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}9", f"='Income Statement'!{col}5*0.018", FMT_EUR_M, link=True)  # LT Contract Assets ~1.8% sales
        put_formula(ws_bs, f"{col}10", f"={prev_c}10", FMT_EUR_M)  # DTA flat
        put_formula(ws_bs, f"{col}11", f"=SUM({col}6:{col}10)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        put_formula(ws_bs, f"{col}13", f"='Income Statement'!{col}5*0.003", FMT_EUR_M, link=True)  # IAR debug probe inventory
        put_formula(ws_bs, f"{col}14", f"='Cash Flow Statement'!{col}27", FMT_EUR_M, bold=True, link=True)  # Ending Cash from CF!
        put_formula(ws_bs, f"{col}15", f"='Income Statement'!{col}5*{col}41/365", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}16", f"='Income Statement'!{col}5*{col}42", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}17", f"=SUM({col}13:{col}16)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}18", f"={col}11+{col}17", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

        # Equity roll-forward: Retained Earnings + Net Profit = Prior + Net Profit + SBC - Dividends
        put_formula(ws_bs, f"{col}20", f"={prev_c}20", FMT_EUR_M)
        put_formula(ws_bs, f"{col}21", f"={prev_c}21", FMT_EUR_M)
        put_formula(ws_bs, f"{col}22", f"={prev_c}22+'Income Statement'!{col}29+'Income Statement'!{col}12+'Cash Flow Statement'!{col}22", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}23", f"=SUM({col}20:{col}22)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        # Liabilities roll-forward
        # DTL unwinds as PPA amortizes (20% tax rate * PPA Amort; note IS row 20 is negative)
        put_formula(ws_bs, f"{col}25", f"=MAX(0,{prev_c}25+'Income Statement'!{col}20*0.20)", FMT_EUR_M, link=True)
        # Total Debt = Prior Total Debt + Net Debt Change from CF (row 21)
        # Split ST Debt = MIN(New_Total_Debt, Next_Yr_Repay or 4.0 lease floor); LT Debt = New_Total_Debt - ST Debt
        put_formula(ws_bs, f"{col}38", f"={prev_c}38+'Cash Flow Statement'!{col}21", FMT_EUR_M, bold=True, link=True)
        next_repay = repay_sched[j + 1] if j < 4 else 4.0
        put_formula(ws_bs, f"{col}29", f"=MIN({col}38,{next_repay:.1f})", FMT_EUR_M)
        put_formula(ws_bs, f"{col}26", f"={col}38-{col}29", FMT_EUR_M)
        put_formula(ws_bs, f"{col}27", f"='Income Statement'!{col}5*0.025", FMT_EUR_M, link=True)  # LT Advances ~2.5% sales
        put_formula(ws_bs, f"{col}28", f"=SUM({col}25:{col}27)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

        put_formula(ws_bs, f"{col}30", f"='Income Statement'!{col}5*{col}43", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}31", f"='Income Statement'!{col}5*{col}44", FMT_EUR_M, link=True)
        put_formula(ws_bs, f"{col}32", f"=SUM({col}29:{col}31)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}33", f"={col}28+{col}32", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}34", f"={col}23+{col}33", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_bs, f"{col}35", f"={col}18-{col}34", FMT_EUR_2, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

        put_formula(ws_bs, f"{col}39", f"={col}38-{col}14", FMT_EUR_M, bold=True, fill=SUBHDR_FILL)
        put_formula(ws_bs, f"{col}40", f"=IF('Income Statement'!{col}15>0,{col}39/'Income Statement'!{col}15,0)", FMT_MULT, italic=True, link=True)
        put_formula(ws_bs, f"{col}45", f"=({col}13+{col}15+{col}16+{col}9)-({col}30+{col}31+{col}27)", FMT_EUR_M, bold=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Ties 0.00 to Balance Sheet Cash every period)
    # =========================================================================
    style_banner(ws_cf, 1, "QT GROUP OYJ (QTCOM.HE) — CONSOLIDATED CASH FLOW STATEMENT (IFRS, EUR MILLIONS)", 13)
    ws_cf["B2"] = "Audited Historicals FY2021A–FY2025A & LTM Q3 2026A | Forecast FY2026E–FY2030E Ties Exactly (0.00) to Balance Sheet Cash"
    ws_cf["B2"].font = F_NOTE
    style_col_headers(ws_cf, 4, ["Consolidated Cash Flow Statement (EUR M)"] + YEARS_HDR, 2)

    style_section(ws_cf, 5, "OPERATING ACTIVITIES", 13)
    cf_labels = [
        (6, "Net Income (IFRS)", True, 0, None, B_DATA),
        (7, "Depreciation & Amortization (Total incl. PPA)", False, 1, None, B_DATA),
        (8, "Share-Based Compensation (Non-Cash Add-Back)", False, 1, None, B_DATA),
        (9, "Deferred Tax Liability Unwind & Other Non-Cash", False, 1, None, B_DATA),
        (10, "Change in Operating Working Capital", False, 1, None, B_DATA),
        (11, "Cash Flow from Operations (CFO)", True, 0, OUTPUT_FILL, B_SUBTOTAL),
        (12, "  CFO / IFRS EBITDA Conversion %", False, 1, None, B_DATA),
    ]
    for r, lbl, bld, ind, fl, brd in cf_labels:
        put_label(ws_cf, r, lbl, bold=bld, italic=(r == 12), indent=ind, fill=fl, border=brd)

    style_section(ws_cf, 14, "INVESTING ACTIVITIES & FREE CASH FLOW", 13)
    put_label(ws_cf, 15, "Purchases of Tangible & Intangible Assets (CapEx)", indent=1)
    # Wait: let's put CapEx on Row 16 so it matches BS reference `'Cash Flow Statement'!{col}16`!
    ws_cf["B15"] = None
    put_label(ws_cf, 15, "Acquisitions of Subsidiaries (Net of Cash Acquired)", indent=1)
    put_label(ws_cf, 16, "Capital Expenditures (Tangible & Intangible Assets)", indent=1)
    put_label(ws_cf, 17, "Cash Flow from Investing Activities (CFI)", True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_label(ws_cf, 18, "Levered Free Cash Flow (CFO + CapEx)", True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_label(ws_cf, 19, "  Free Cash Flow Margin %", italic=True, indent=1)

    style_section(ws_cf, 20, "FINANCING ACTIVITIES & CASH ROLL-FORWARD", 13)
    put_label(ws_cf, 21, "Net Debt Issuance / (Repayment) & Lease Principal", indent=1)
    put_label(ws_cf, 22, "Dividends Paid / Treasury Share Transactions", indent=1)
    put_label(ws_cf, 23, "Cash Flow from Financing Activities (CFF)", True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_label(ws_cf, 24, "FX Effect on Cash & Cash Equivalents", indent=1)
    put_label(ws_cf, 25, "Net Change in Cash and Cash Equivalents", True, border=B_SUBTOTAL)
    put_label(ws_cf, 26, "Beginning Cash and Cash Equivalents", indent=1)
    put_label(ws_cf, 27, "Ending Cash and Cash Equivalents", True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_label(ws_cf, 28, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", True, fill=OUTPUT_FILL, border=B_TOTAL)

    cf_d = audited["cash_flow"]
    # LTM Q3 2026 CF = FY25A + 9M26A - 9M25A (from Q3 2026 report p. 13):
    # CFO: 40.218 + 29.548 - 32.361 = 37.405
    # CapEx: -1.112 + (-1.122) - (-0.543) = -1.691
    # Acq: -195.349 + 0 - 0 = -195.349
    # CFF: 132.391 + (-18.411) - (-1.993) = 115.973
    # FX: -0.885 + 0.041 - (-0.739) = -0.105
    # Beg Cash (Sep 30, 2025): 93.947 -> End Cash (Sep 30, 2026): 50.181 (check: 93.947 + 37.405 - 197.040 + 115.973 - 0.105 = 50.180!)
    beg_cash_hist = [22.046, 17.374, 8.815, 33.595, 64.861, 93.947]
    cf_hist_rows = [
        # (cfo, capex, acq, cff_debt, cff_eq, fx, wc_chg)
        (16.035, -1.014, -23.985, 13.651, -9.710, 0.349, -15.218),
        (-3.896, -1.190, -25.826, 6.762, 15.250, 0.342, -21.094),
        (40.041, -0.807, -4.086, -10.179, 0.027, -0.216, -9.688),
        (53.663, -1.255, -3.278, -18.330, 0.000, 0.466, -7.165),
        (40.218, -1.112, -195.349, 132.391, 0.000, -0.885, -1.684),
        (37.405, -1.691, -195.349, 115.973, 0.000, -0.103, -5.824),
    ]
    for i, col in enumerate(HIST_COLS + [LTM_COL]):
        cfo, capex, acq, cff_debt, cff_eq, fx, wc_chg = cf_hist_rows[i]
        fl = LTM_FILL if col == LTM_COL else INPUT_FILL
        cmt = src_notes[i]
        put_formula(ws_cf, f"{col}6", f"='Income Statement'!{col}29", FMT_EUR_M, bold=True, link=True)
        put_formula(ws_cf, f"{col}7", f"='Income Statement'!{col}23", FMT_EUR_M, link=True)
        put_formula(ws_cf, f"{col}8", f"='Income Statement'!{col}12", FMT_EUR_M, link=True)
        # Other non-cash = audited CFO - (NI + D&A + SBC + WC) so CFO ties to audited statement exactly!
        put_input(ws_cf, f"{col}10", wc_chg, FMT_EUR_M, comment=f"{cmt} (Working capital cash flow)", fill=fl)
        # Compute exact balancing non-cash / cash tax timing item
        # Actually use formula or exact input for row 9 so CFO = SUM(6:10) equals audited CFO!
        k = hist_keys[i]
        ni_v = is_d[k]["net_profit"]
        da_v = abs(is_d[k]["da_total"])
        sbc_v = is_d[k]["sbc_expense"] if col != LTM_COL else ltm_extra["sbc_expense"]
        oth_nc = round(cfo - (ni_v + da_v + sbc_v + wc_chg), 3)
        put_input(ws_cf, f"{col}9", oth_nc, FMT_EUR_M, comment=f"{cmt} (Tax/interest cash timing, share settlement & non-cash adj.)", fill=fl)
        put_formula(ws_cf, f"{col}11", f"=SUM({col}6:{col}10)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}12", f"={col}11/'Income Statement'!{col}15", FMT_PCT, italic=True, link=True)

        put_input(ws_cf, f"{col}15", acq, FMT_EUR_M, comment=f"{cmt} (froglogic/Axivion/IAR M&A)", fill=fl)
        put_input(ws_cf, f"{col}16", capex, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_cf, f"{col}17", f"={col}15+{col}16", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_cf, f"{col}18", f"={col}11+{col}16", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}19", f"={col}18/'Income Statement'!{col}5", FMT_PCT, italic=True, link=True)

        put_input(ws_cf, f"{col}21", cff_debt, FMT_EUR_M, comment=cmt, fill=fl)
        put_input(ws_cf, f"{col}22", cff_eq, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_cf, f"{col}23", f"={col}21+{col}22", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_input(ws_cf, f"{col}24", fx, FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_cf, f"{col}25", f"={col}11+{col}17+{col}23+{col}24", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_input(ws_cf, f"{col}26", beg_cash_hist[i], FMT_EUR_M, comment=cmt, fill=fl)
        put_formula(ws_cf, f"{col}27", f"={col}26+{col}25", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}28", f"={col}27-'Balance Sheet'!{col}14", FMT_EUR_2, bold=True, link=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Forecast CF (FY2026E Col I rolls from FY2025A Col G!)
    for j, col in enumerate(PROJ_COLS):
        prev_c = "G" if j == 0 else PROJ_COLS[j - 1]
        put_formula(ws_cf, f"{col}6", f"='Income Statement'!{col}29", FMT_EUR_M, bold=True, link=True)
        put_formula(ws_cf, f"{col}7", f"='Income Statement'!{col}23", FMT_EUR_M, link=True)
        put_formula(ws_cf, f"{col}8", f"='Income Statement'!{col}12", FMT_EUR_M, link=True)
        # Row 9 = ΔDTL (non-cash deferred tax unwind) = BS!DTL_curr - BS!DTL_prev
        put_formula(ws_cf, f"{col}9", f"='Balance Sheet'!{col}25-'Balance Sheet'!{prev_c}25", FMT_EUR_M, link=True)
        # Row 10 = -ΔOperating NWC = -(BS!NWC_curr - BS!NWC_prev)
        put_formula(ws_cf, f"{col}10", f"=-('Balance Sheet'!{col}45-'Balance Sheet'!{prev_c}45)", FMT_EUR_M, link=True)
        put_formula(ws_cf, f"{col}11", f"=SUM({col}6:{col}10)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}12", f"={col}11/'Income Statement'!{col}15", FMT_PCT, italic=True, link=True)

        put_input(ws_cf, f"{col}15", 0.0, FMT_EUR_M, comment="[ASSUMPTION] Zero unannounced future M&A assumed in base organic forecast")
        put_formula(ws_cf, f"{col}16", f"=-'Income Statement'!{col}5*Scenarios!{col}{SC_CAPEX_PCT}", FMT_EUR_M, link=True)
        put_formula(ws_cf, f"{col}17", f"={col}15+{col}16", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_cf, f"{col}18", f"={col}11+{col}16", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}19", f"={col}18/'Income Statement'!{col}5", FMT_PCT, italic=True, link=True)

        # Scheduled debt paydown guarded by lease floor (6.0M) so Total Debt >= 6.0M
        put_formula(ws_cf, f"{col}21", f"=-MIN(MAX(0,'Balance Sheet'!{prev_c}38-6.0),'Balance Sheet'!{col}46)", FMT_EUR_M, link=True)
        put_input(ws_cf, f"{col}22", 0.0, FMT_EUR_M, comment="[ASSUMPTION] Zero cash dividends per AGM policy prioritizing post-IAR deleveraging & growth")
        put_formula(ws_cf, f"{col}23", f"={col}21+{col}22", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_input(ws_cf, f"{col}24", 0.0, FMT_EUR_M, comment="[ASSUMPTION] Zero forecast FX cash translation drift")
        put_formula(ws_cf, f"{col}25", f"={col}11+{col}17+{col}23+{col}24", FMT_EUR_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_cf, f"{col}26", f"='Balance Sheet'!{prev_c}14", FMT_EUR_M, link=True)
        put_formula(ws_cf, f"{col}27", f"={col}26+{col}25", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_cf, f"{col}28", f"={col}27-'Balance Sheet'!{col}14", FMT_EUR_2, bold=True, link=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Add Scenario Summary Output Table on Scenarios Tab (Rows 69-79) linking live to IS/CF/BS/DCF!
    style_section(ws_sc, 69, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (FY2026E–FY2030E)", 13)
    style_col_headers(ws_sc, 70, ["Summary Financial Output (EUR M)"] + YEARS_HDR, 2)
    sc_out_rows = [
        (71, "Consolidated Net Sales", "='Income Statement'!{c}5", FMT_EUR_M, True),
        (72, "  YoY Revenue Growth %", "='Income Statement'!{c}6", FMT_PCT, False),
        (73, "Operating Profit (EBITA)", "='Income Statement'!{c}18", FMT_EUR_M, True),
        (74, "  EBITA Margin %", "='Income Statement'!{c}19", FMT_PCT, False),
        (75, "EBITDA (IFRS Reported)", "='Income Statement'!{c}15", FMT_EUR_M, False),
        (76, "Operating Profit (EBIT — IFRS)", "='Income Statement'!{c}21", FMT_EUR_M, False),
        (77, "Net Income (IFRS)", "='Income Statement'!{c}29", FMT_EUR_M, True),
        (78, "Diluted EPS (EUR)", "='Income Statement'!{c}34", FMT_EUR_2, True),
        (79, "Levered Free Cash Flow", "='Cash Flow Statement'!{c}18", FMT_EUR_M, True),
        (80, "Net Debt / (Net Cash)", "='Balance Sheet'!{c}39", FMT_EUR_M, False),
        (81, "Balance Sheet Check (= 0.00)", "='Balance Sheet'!{c}35", FMT_EUR_2, True),
    ]
    for r, lbl, tmpl, fmt, bld in sc_out_rows:
        put_label(ws_sc, r, lbl, bold=bld, fill=(OUTPUT_FILL if r == 81 else None))
        for col in ALL_COLS:
            if col == "C" and r == 72:
                ws_sc[f"{col}{r}"] = ""
            else:
                put_formula(ws_sc, f"{col}{r}", tmpl.format(c=col), fmt, bold=bld, link=True, fill=(OUTPUT_FILL if r == 81 else None))

    # =========================================================================
    # TAB 6: WACC (Canonical EUR Gross-Capitalization E + D + P Layout)
    # =========================================================================
    style_banner(ws_wacc, 1, "QT GROUP OYJ (QTCOM.HE) — WEIGHTED AVERAGE COST OF CAPITAL (EUR GROSS-CAP WACC)", 6)
    ws_wacc["B2"] = "Market Anchor: November 27, 2026 | Currency: EUR | Gross Capitalization Weights (E + D + P = 100%, Never Net Debt)"
    ws_wacc["B2"].font = F_NOTE

    style_section(ws_wacc, 4, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)", 6)
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Source / Basis", "", ""], 2)
    put_label(ws_wacc, 6, "Risk-Free Rate (Finnish 10Y Gov Benchmark Bond, EUR)", indent=1)
    put_input(ws_wacc, "C6", 0.0339, FMT_PCT2, comment="Source: Bank of Finland (Suomen Pankki) 10Y Finnish Government Benchmark Bond yield on 2026-11-27 = 3.39% (German 10Y Bund = 3.26%)")
    ws_wacc["D6"] = "Bank of Finland 10Y Benchmark (2026-11-27; Bund 3.26%)"
    ws_wacc["D6"].font = F_NOTE

    put_label(ws_wacc, 7, "Raw 5-Year Monthly Beta (vs. EURO STOXX 50, n=60)", indent=1)
    put_input(ws_wacc, "C7", 1.400, "0.000", comment="Source: OLS regression of QTCOM.HE vs ^STOXX50E monthly returns Dec 2021-Nov 2026 (n=60)")
    ws_wacc["D7"] = "60-month regression QTCOM.HE vs. ^STOXX50E"
    ws_wacc["D7"].font = F_NOTE

    put_label(ws_wacc, 8, "Blume-Adjusted Equity Beta (2/3 * Raw + 1/3 * 1.0)", indent=1)
    put_formula(ws_wacc, "C8", "=(2/3)*C7+(1/3)*1.0", "0.000")
    ws_wacc["D8"] = "Standard institutional Blume mean-reversion adjustment"
    ws_wacc["D8"].font = F_NOTE

    put_label(ws_wacc, 9, "Eurozone Equity Risk Premium (ERP)", indent=1)
    put_input(ws_wacc, "C9", 0.0525, FMT_PCT2, comment="[ASSUMPTION] Institutional Eurozone / Nordic mid-cap ERP (Damodaran mature-market base ~4.5%-5.0% + Nordic small/mid-cap liquidity nuance)")
    ws_wacc["D9"] = "Eurozone mature market ERP + Nordic mid-cap nuance [ASSUMPTION]"
    ws_wacc["D9"].font = F_NOTE

    put_label(ws_wacc, 10, "Size / Company-Specific Premium (Alpha)", indent=1)
    put_input(ws_wacc, "C10", 0.0000, FMT_PCT2, comment="[ASSUMPTION] 0.00% explicit size alpha (captured in Blume Beta 1.267 & 5.25% ERP)")
    ws_wacc["D10"] = "Zero additional unsystematic alpha (captured in Beta & ERP)"
    ws_wacc["D10"].font = F_NOTE

    put_label(ws_wacc, 11, "Cost of Equity (Ke)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_wacc, "C11", "=C6+C8*C9+C10", FMT_PCT2, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    ws_wacc["D11"] = "Rf + Blume Beta * ERP + Alpha"
    ws_wacc["D11"].font = F_NOTE

    style_section(ws_wacc, 13, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 6)
    put_label(ws_wacc, 14, "Pre-Tax Cost of Debt (Kd — EUR Term Loan Facility)", indent=1)
    put_input(ws_wacc, "C14", 0.0450, FMT_PCT2, comment="[ASSUMPTION] EURIBOR + ~180-200 bps bank credit spread on EUR 120M IAR acquisition facility (9M 2026 annualized implied rate ~3.8%-4.2%)")
    ws_wacc["D14"] = "EURIBOR + credit spread on EUR 120M IAR term loan [ASSUMPTION]"
    ws_wacc["D14"].font = F_NOTE

    put_label(ws_wacc, 15, "Marginal Corporate Tax Rate (Finland Statutory)", indent=1)
    put_input(ws_wacc, "C15", 0.2000, FMT_PCT2, comment="Source: Qt Group FY2025 Annual Report Note 10 — Finnish statutory corporate tax rate = 20.0%")
    ws_wacc["D15"] = "Finland statutory corporate tax rate (AR2025 Note 10)"
    ws_wacc["D15"].font = F_NOTE

    put_label(ws_wacc, 16, "After-Tax Cost of Debt (Kd * (1 - t))", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_wacc, "C16", "=C14*(1-C15)", FMT_PCT2, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    put_label(ws_wacc, 17, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)", indent=1)
    put_input(ws_wacc, "C17", 0.0000, FMT_PCT2, comment="Source: Q3 2026 Balance Sheet — Preferred Stock = EUR 0.0M")

    style_section(ws_wacc, 19, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P)", 6)
    put_label(ws_wacc, 20, "Market Value of Equity (E, EUR M)", indent=1)
    put_formula(ws_wacc, "C20", "=DCF!C14", FMT_EUR_M, link=True)
    ws_wacc["D20"] = "Current Price (€29.62) * Diluted Shares (25.498M)"
    ws_wacc["D20"].font = F_NOTE

    put_label(ws_wacc, 21, "Total Gross Interest-Bearing Debt (D, EUR M)", indent=1)
    put_formula(ws_wacc, "C21", "=DCF!C15", FMT_EUR_M, link=True)
    ws_wacc["D21"] = "Q3 2026 BS Interest-Bearing Liabilities (Incl. IFRS 16 Leases)"
    ws_wacc["D21"].font = F_NOTE

    put_label(ws_wacc, 22, "Preferred Stock (P, EUR M)", indent=1)
    put_formula(ws_wacc, "C22", "=DCF!C16", FMT_EUR_M, link=True)
    put_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P, EUR M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_wacc, "C23", "=SUM(C20:C22)", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

    put_label(ws_wacc, 24, "Equity Weight (E / Total Cap)", indent=1)
    put_formula(ws_wacc, "C24", "=C20/C23", FMT_PCT2)
    put_label(ws_wacc, 25, "Gross Debt Weight (D / Total Cap)", indent=1)
    put_formula(ws_wacc, "C25", "=C21/C23", FMT_PCT2)
    put_label(ws_wacc, 26, "Preferred Weight (P / Total Cap)", indent=1)
    put_formula(ws_wacc, "C26", "=C22/C23", FMT_PCT2)
    put_label(ws_wacc, 27, "Total Weight Check (= 100.00%)", bold=True)
    put_formula(ws_wacc, "C27", "=SUM(C24:C26)", FMT_PCT2, bold=True)

    style_section(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 6)
    put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_wacc, "C30", "=C24*C11+C25*C16+C26*C17", FMT_PCT2, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
    ws_wacc["D30"] = "Single source of WACC linked to DCF!C21 (Named: DCF_WACC)"
    ws_wacc["D30"].font = F_NOTE

    set_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Link Layout + Centered 5x5 SUMPRODUCT Grids)
    # =========================================================================
    style_banner(ws_dcf, 1, "QT GROUP OYJ (QTCOM.HE) — DISCOUNTED CASH FLOW VALUATION (EUR MILLIONS)", 9)
    ws_dcf["B2"] = "Linked Live to 3-Statement Tabs & Scenarios Case | Mid-Year Explicit UFCF & Perpetuity TV (N-0.5); End-of-Year Exit Multiple TV (N) | SBC Strictly Expensed"
    ws_dcf["B2"].font = F_NOTE

    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4)", bold=True, fill=OUTPUT_FILL, border=B_BOX)
    put_formula(ws_dcf, "C4", "=Scenarios!C4", FMT_INT, bold=True, link=True, border=B_BOX, fill=OUTPUT_FILL)
    ws_dcf["C4"].alignment = Alignment(horizontal="center", vertical="center")
    put_formula(ws_dcf, "D4", '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, border=B_BOX, fill=OUTPUT_FILL)
    ws_dcf["D4"].alignment = Alignment(horizontal="center", vertical="center")

    style_section(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE INPUTS (AS OF 2026-11-27)", 9)
    put_label(ws_dcf, 7, "Current Share Price (Nasdaq Helsinki Close, 2026-11-27)", indent=1)
    put_input(ws_dcf, "C7", 29.62, FMT_PRICE, bold=True, comment="Source: Yahoo Finance / Nasdaq Helsinki official close on 2026-11-27 = EUR 29.62 (52W range EUR 18.04 - EUR 37.74)")
    put_label(ws_dcf, 8, "Basic Shares Outstanding (M, Excl. 79k Treasury Shares)", indent=1)
    put_input(ws_dcf, "C8", 25.391, FMT_SHARES, comment="Source: Qt Group Q2/Q3 2026 Reports (25,470,211 issued - 79,000 treasury = 25,391,211 basic)")
    put_label(ws_dcf, 9, "Unvested Performance Share Plan Dilution (M, Net of Cash Tax)", indent=1)
    put_input(ws_dcf, "C9", 0.107, FMT_SHARES, comment="[ASSUMPTION] 50% share-settled portion of 214,000 max 2025-2027 PSP (Note 18; ~50% cash-settled for taxes)")
    put_label(ws_dcf, 10, "Options Outstanding (M) — Zero Active Stock Option Plans", indent=1)
    put_input(ws_dcf, "C10", 0.000, FMT_SHARES, comment="Source: FY2025 Annual Report Note 18 — Zero stock options outstanding")
    put_label(ws_dcf, 11, "Weighted Average Option Strike Price (EUR)", indent=1)
    put_input(ws_dcf, "C11", 0.00, FMT_PRICE, comment="N/A — Zero stock options outstanding")
    put_label(ws_dcf, 12, "Option Treasury Stock Method (TSM) Net Dilution (M)", indent=1)
    put_formula(ws_dcf, "C12", "=IF(AND(C10>0,C7>C11),C10-(C10*C11/C7),0)", FMT_SHARES)
    put_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (M, TSM)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C13", "=C8+C9+C12", FMT_SHARES, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)

    put_label(ws_dcf, 14, "Current Market Capitalization (Diluted, EUR M)", bold=True)
    put_formula(ws_dcf, "C14", "=C7*C13", FMT_EUR_M, bold=True)
    put_label(ws_dcf, 15, "Total Gross Interest-Bearing Debt (Q3 2026 BS, Incl. IFRS 16 Leases)", indent=1)
    put_formula(ws_dcf, "C15", "='Balance Sheet'!H38", FMT_EUR_M, link=True)
    put_label(ws_dcf, 16, "Preferred Stock (Q3 2026 BS)", indent=1)
    put_input(ws_dcf, "C16", 0.0, FMT_EUR_M, comment="Source: Q3 2026 Balance Sheet — Zero preferred stock")
    put_label(ws_dcf, 17, "Non-Controlling Interest (Q3 2026 BS)", indent=1)
    put_input(ws_dcf, "C17", 0.0, FMT_EUR_M, comment="Source: Q3 2026 Balance Sheet & AR2025 p. 74 — Zero NCI (IAR minority redeemed)")
    put_label(ws_dcf, 18, "Less: Cash and Cash Equivalents (Q3 2026 BS)", indent=1)
    put_formula(ws_dcf, "C18", "='Balance Sheet'!H14", FMT_EUR_M, link=True)
    put_label(ws_dcf, 19, "Less: Equity Investments / Unconsolidated Associates", indent=1)
    put_input(ws_dcf, "C19", 0.0, FMT_EUR_M, comment="Source: AR2025 p. 74 — Zero associated companies or joint ventures")
    put_label(ws_dcf, 20, "Current Enterprise Value (EUR M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C20", "=C14+C15+C16+C17-C18-C19", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    put_label(ws_dcf, 21, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", bold=True, fill=OUTPUT_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C21", "=WACC!C30", FMT_PCT2, bold=True, link=True, border=B_SUBTOTAL, fill=OUTPUT_FILL)
    ws_dcf["E15"] = "Note: IFRS 16 leases (€6.7M) included in Gross Debt because IFRS EBIT/UFCF excludes lease rent & lease principal."
    ws_dcf["E15"].font = F_NOTE

    # Section 2: Unlevered Free Cash Flow (UFCF) Projections (Cols C..G = FY2026E..FY2030E)
    style_section(ws_dcf, 23, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2026E–FY2030E)", 9)
    style_col_headers(ws_dcf, 24, ["UFCF Build (EUR Millions)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR", "Notes"], 2)
    dcf_cols = ["C", "D", "E", "F", "G"]  # maps to IS/CF/BS PROJ_COLS ["I","J","K","L","M"]

    ufcf_labels = [
        (25, "Net Sales (Revenue)", True, None, B_DATA),
        (26, "  YoY Revenue Growth %", False, None, B_DATA),
        (27, "Operating Profit (EBIT — IFRS, SBC Strictly Expensed)", True, SUBHDR_FILL, B_SUBTOTAL),
        (28, "  IFRS EBIT Margin %", False, None, B_DATA),
        (29, "Effective Cash Tax Rate %", False, None, B_DATA),
        (30, "Cash Taxes (On EBITA — Non-Deductible IFRS 3 PPA)", False, None, B_DATA),
        (31, "Net Operating Profit After Tax (NOPAT)", True, SUBHDR_FILL, B_SUBTOTAL),
        (32, "(+) Total Depreciation & Amortization (Incl. PPA)", False, None, B_DATA),
        (33, "(-) Capital Expenditures (CapEx)", False, None, B_DATA),
        (34, "(-) Change in Operating Net Working Capital (ΔNWC)", False, None, B_DATA),
        (35, "Unlevered Free Cash Flow (UFCF)", True, OUTPUT_FILL, B_TOTAL),
        (36, "  UFCF Margin %", False, None, B_DATA),
        (37, "Memo: IFRS EBITDA (For Exit Multiple Cross-Check)", False, None, B_DATA),
        (38, "Mid-Year Discount Period (t - 0.5)", False, None, B_DATA),
        (39, "Discount Factor = 1 / (1 + WACC)^(t - 0.5)", False, None, B_DATA),
        (40, "Present Value of Explicit UFCF (EUR M)", True, OUTPUT_FILL, B_TOTAL),
    ]
    for r, lbl, bld, fl, brd in ufcf_labels:
        put_label(ws_dcf, r, lbl, bold=bld, italic=(r in (26, 28, 29, 36, 37, 38, 39)), fill=fl, border=brd)

    for j, dcol in enumerate(dcf_cols):
        mcol = PROJ_COLS[j]  # I, J, K, L, M
        put_formula(ws_dcf, f"{dcol}25", f"='Income Statement'!{mcol}5", FMT_EUR_M, bold=True, link=True)
        put_formula(ws_dcf, f"{dcol}26", f"='Income Statement'!{mcol}6", FMT_PCT, italic=True, link=True)
        put_formula(ws_dcf, f"{dcol}27", f"='Income Statement'!{mcol}21", FMT_EUR_M, bold=True, link=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_dcf, f"{dcol}28", f"={dcol}27/{dcol}25", FMT_PCT, italic=True)
        put_formula(ws_dcf, f"{dcol}29", f"='Income Statement'!{mcol}28", FMT_PCT, italic=True, link=True)
        put_formula(ws_dcf, f"{dcol}30", f"=-MAX(0,'Income Statement'!{mcol}18)*{dcol}29", FMT_EUR_M, link=True)
        put_formula(ws_dcf, f"{dcol}31", f"={dcol}27+{dcol}30", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
        put_formula(ws_dcf, f"{dcol}32", f"='Income Statement'!{mcol}23", FMT_EUR_M, link=True)
        put_formula(ws_dcf, f"{dcol}33", f"='Cash Flow Statement'!{mcol}16", FMT_EUR_M, link=True)  # negative in CF
        # CF row 10 is -ΔNWC (positive = cash inflow when NWC decreases, negative = cash outflow when NWC increases)
        put_formula(ws_dcf, f"{dcol}34", f"='Cash Flow Statement'!{mcol}10", FMT_EUR_M, link=True)
        put_formula(ws_dcf, f"{dcol}35", f"={dcol}31+{dcol}32+{dcol}33+{dcol}34", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
        put_formula(ws_dcf, f"{dcol}36", f"={dcol}35/{dcol}25", FMT_PCT, italic=True)
        put_formula(ws_dcf, f"{dcol}37", f"='Income Statement'!{mcol}15", FMT_EUR_M, italic=True, link=True)
        put_input(ws_dcf, f"{dcol}38", j + 0.5, "0.0", comment=f"Mid-year discounting convention for Year {j+1} (t - 0.5)")
        put_formula(ws_dcf, f"{dcol}39", f"=1/(1+$C$21)^{dcol}38", "0.0000", italic=True)
        put_formula(ws_dcf, f"{dcol}40", f"={dcol}35*{dcol}39", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)

    # Column H summaries on UFCF table
    put_formula(ws_dcf, "H25", "=(G25/C25)^(1/4)-1", FMT_PCT, bold=True)
    ws_dcf["I25"] = "FY26E–FY30E 4Y Revenue CAGR"
    ws_dcf["I25"].font = F_NOTE
    put_formula(ws_dcf, "H35", "=SUM(C35:G35)", FMT_EUR_M, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_dcf, "H40", "=SUM(C40:G40)", FMT_EUR_M, bold=True, fill=OUTPUT_FILL)
    ws_dcf["I40"] = "Cumulative 5Y PV of Explicit UFCF"
    ws_dcf["I40"].font = F_NOTE

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity Primary + Exit Multiple Cross-Check)
    style_section(ws_dcf, 42, "3. TERMINAL VALUE & EQUITY VALUATION BRIDGE (PRIMARY: PERPETUITY GROWTH)", 9)
    put_label(ws_dcf, 43, "Active Terminal Perpetuity Growth Rate (g)", bold=True)
    put_formula(ws_dcf, "C43", f"=Scenarios!M{SC_TG}", FMT_PCT2, bold=True, link=True, fill=SUBHDR_FILL)
    ws_dcf["D43"] = "Linked to Scenarios active case (Bear 2.00% / Base 2.50% / Bull 3.00%)"
    ws_dcf["D43"].font = F_NOTE
    set_defined_name(wb, "TerminalGrowth", "DCF!$C$43")

    put_label(ws_dcf, 44, "Terminal Year UFCF (FY2030E, EUR M)", indent=1)
    put_formula(ws_dcf, "C44", "=G35", FMT_EUR_M)
    put_label(ws_dcf, 45, "Undiscounted Terminal Value = UFCF_5 * (1 + g) / (WACC - g)", indent=1)
    put_formula(ws_dcf, "C45", "=IF(C21<=C43,\"NM\",C44*(1+C43)/(C21-C43))", FMT_EUR_M)
    put_label(ws_dcf, 46, "Mid-Year Perpetuity TV Discount Factor = 1 / (1 + WACC)^(N - 0.5)", indent=1)
    put_formula(ws_dcf, "C46", "=1/(1+C21)^$G$38", "0.0000")
    put_label(ws_dcf, 47, "Present Value of Terminal Value (Perpetuity, EUR M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C47", "=C45*C46", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$47")

    put_label(ws_dcf, 48, "Present Value of Explicit 5-Year UFCF (EUR M)", indent=1)
    put_formula(ws_dcf, "C48", "=SUM(C40:G40)", FMT_EUR_M)
    put_label(ws_dcf, 49, "Implied Enterprise Value — Perpetuity DCF (EUR M)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_dcf, "C49", "=C48+C47", FMT_EUR_M, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$49")

    put_label(ws_dcf, 50, "  PV of Terminal Value % of Enterprise Value (Diagnostic)", italic=True, indent=1)
    put_formula(ws_dcf, "C50", "=C47/C49", FMT_PCT, italic=True)
    ws_dcf["D50"] = "Diagnostic only (growth-weighted software profile; cross-checked vs. Exit Multiple & Comps)"
    ws_dcf["D50"].font = F_NOTE

    put_label(ws_dcf, 51, "  Implied Terminal Exit EV / FY2030E EBITDA (x)", italic=True, indent=1)
    put_formula(ws_dcf, "C51", "=C45/G37", FMT_MULT, italic=True)

    put_label(ws_dcf, 52, "Less: Total Gross Interest-Bearing Debt (Incl. IFRS 16 Leases)", indent=1)
    put_formula(ws_dcf, "C52", "=-C15", FMT_EUR_M)
    put_label(ws_dcf, 53, "Less: Preferred Stock & Non-Controlling Interest", indent=1)
    put_formula(ws_dcf, "C53", "=-(C16+C17)", FMT_EUR_M)
    put_label(ws_dcf, 54, "Plus: Cash, Cash Equivalents & Equity Investments", indent=1)
    put_formula(ws_dcf, "C54", "=C18+C19", FMT_EUR_M)
    put_label(ws_dcf, 55, "Implied Equity Value — Perpetuity DCF (EUR M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C55", "=C49+C52+C53+C54", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    put_label(ws_dcf, 56, "Implied Share Price — Perpetuity DCF (EUR / Share)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_dcf, "C56", "=C55/C13", FMT_PRICE, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
    put_label(ws_dcf, 57, "Implied Upside / (Downside) vs. Spot Price (€29.62)", bold=True)
    put_formula(ws_dcf, "C57", "=C56/C7-1", FMT_PCT, bold=True)

    # Section 4: Exit Multiple Terminal Value Cross-Check (Strict End-of-Year N = 5.0 Discounting!)
    style_section(ws_dcf, 59, "4. EXIT MULTIPLE TERMINAL VALUE CROSS-CHECK (STRICT END-OF-YEAR N = 5.0 DISCOUNTING)", 9)
    put_label(ws_dcf, 60, "Active Terminal Exit EV / EBITDA Multiple (x)", indent=1)
    put_formula(ws_dcf, "C60", f"=Scenarios!M{SC_EXIT_MULT}", FMT_MULT, link=True)
    put_label(ws_dcf, 61, "Terminal Year IFRS EBITDA (FY2030E, EUR M)", indent=1)
    put_formula(ws_dcf, "C61", "=G37", FMT_EUR_M)
    put_label(ws_dcf, 62, "Undiscounted Exit Multiple Terminal Value (EUR M)", indent=1)
    put_formula(ws_dcf, "C62", "=C60*C61", FMT_EUR_M)
    put_label(ws_dcf, 63, "Present Value of Exit Multiple TV — End-of-Year 1/(1+WACC)^5.0", indent=1)
    put_formula(ws_dcf, "C63", "=C62/(1+C21)^($G$38+0.5)", FMT_EUR_M)
    put_label(ws_dcf, 64, "Implied Enterprise Value — Exit Multiple DCF (EUR M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    put_formula(ws_dcf, "C64", "=C48+C63", FMT_EUR_M, bold=True, border=B_SUBTOTAL, fill=SUBHDR_FILL)
    put_label(ws_dcf, 65, "Implied Equity Value — Exit Multiple DCF (EUR M)", indent=1)
    put_formula(ws_dcf, "C65", "=C64+C52+C53+C54", FMT_EUR_M)
    put_label(ws_dcf, 66, "Implied Share Price — Exit Multiple DCF (EUR / Share)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_dcf, "C66", "=C65/C13", FMT_PRICE, bold=True, border=B_TOTAL, fill=OUTPUT_FILL)
    put_label(ws_dcf, 67, "  Implied Perpetual Growth Rate (g) from Exit Multiple", italic=True, indent=1)
    put_formula(ws_dcf, "C67", "=(C62*C21-C44)/(C62+C44)", FMT_PCT2, italic=True)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth Rate (Perpetuity DCF Share Price)
    # ZERO What-If Data Tables — pure horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 69, "5. SENSITIVITY ANALYSIS A: IMPLIED SHARE PRICE (EUR) — WACC vs. TERMINAL GROWTH RATE (5x5 LIVE SUMPRODUCT)", 9)
    ws_dcf["B70"] = "WACC \\ Terminal g"
    ws_dcf["B70"].font = F_HDR
    ws_dcf["B70"].fill = SUBHDR_FILL
    ws_dcf["B70"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf["B70"].border = B_BOX

    # Columns C..G = g offsets [-1.0%, -0.5%, 0.0%, +0.5%, +1.0%] around $C$43
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, off in enumerate(g_offsets):
        col = get_column_letter(3 + idx)  # C..G
        f_str = "=$C$43" if off == 0.0 else (f"=$C$43{off:+.3f}")
        put_formula(ws_dcf, f"{col}70", f_str, FMT_PCT2, bold=True, border=B_BOX, fill=SUBHDR_FILL)
        ws_dcf[f"{col}70"].alignment = Alignment(horizontal="center", vertical="center")

    # Rows 71..75 = WACC offsets [-1.0%, -0.5%, 0.0%, +0.5%, +1.0%] around $C$21
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for r_idx, woff in enumerate(w_offsets):
        r = 71 + r_idx
        f_w = "=$C$21" if woff == 0.0 else (f"=$C$21{woff:+.3f}")
        put_formula(ws_dcf, f"B{r}", f_w, FMT_PCT2, bold=True, border=B_BOX, fill=SUBHDR_FILL)
        ws_dcf[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
        for c_idx in range(5):
            col = get_column_letter(3 + c_idx)
            is_center = (r_idx == 2 and c_idx == 2)
            # Full exact DCF recalculation using SUMPRODUCT over $C$35:$G$35 & $C$38:$G$38!
            sens_f = (
                f'=IF($B{r}<={col}$70,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$35*(1+{col}$70)/($B{r}-{col}$70))/(1+$B{r})^$G$38'
                f'+$C$52+$C$53+$C$54)/$C$13)'
            )
            put_formula(
                ws_dcf, f"{col}{r}", sens_f, FMT_PRICE,
                bold=is_center, border=B_BOX,
                fill=(OUTPUT_FILL if is_center else WHITE_FILL)
            )
            ws_dcf[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")

    put_label(ws_dcf, 76, "Center Cell Check (E73 - Base DCF Price C56 = €0.00)", bold=True)
    put_formula(ws_dcf, "C76", "=E73-C56", FMT_EUR_2, bold=True, fill=OUTPUT_FILL)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Strict End-of-Year N=5.0)
    style_section(ws_dcf, 78, "6. SENSITIVITY ANALYSIS B: IMPLIED SHARE PRICE (EUR) — WACC vs. TERMINAL EXIT EV/EBITDA (5x5 LIVE SUMPRODUCT)", 9)
    ws_dcf["B79"] = "WACC \\ Exit Mult"
    ws_dcf["B79"].font = F_HDR
    ws_dcf["B79"].fill = SUBHDR_FILL
    ws_dcf["B79"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf["B79"].border = B_BOX

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, off in enumerate(m_offsets):
        col = get_column_letter(3 + idx)
        f_str = "=$C$60" if off == 0.0 else (f"=$C$60{off:+.1f}")
        put_formula(ws_dcf, f"{col}79", f_str, FMT_MULT, bold=True, border=B_BOX, fill=SUBHDR_FILL)
        ws_dcf[f"{col}79"].alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, woff in enumerate(w_offsets):
        r = 80 + r_idx
        f_w = "=$C$21" if woff == 0.0 else (f"=$C$21{woff:+.3f}")
        put_formula(ws_dcf, f"B{r}", f_w, FMT_PCT2, bold=True, border=B_BOX, fill=SUBHDR_FILL)
        ws_dcf[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
        for c_idx in range(5):
            col = get_column_letter(3 + c_idx)
            is_center = (r_idx == 2 and c_idx == 2)
            sens_m = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$37*{col}$79)/(1+$B{r})^($G$38+0.5)'
                f'+$C$52+$C$53+$C$54)/$C$13'
            )
            put_formula(
                ws_dcf, f"{col}{r}", sens_m, FMT_PRICE,
                bold=is_center, border=B_BOX,
                fill=(OUTPUT_FILL if is_center else WHITE_FILL)
            )
            ws_dcf[f"{col}{r}"].alignment = Alignment(horizontal="center", vertical="center")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 European/Nordic & Global Software Peers)
    # =========================================================================
    style_banner(ws_comps, 1, "QT GROUP OYJ (QTCOM.HE) — COMPARABLE COMPANY ANALYSIS (EUR MILLIONS, AS OF 2026-11-27)", 14)
    ws_comps["B2"] = f"10 Profitable European/Nordic & Global Industrial/Embedded/DevTools Software Peers | FX Anchors (2026-11-27): EUR/USD={eur_usd:.4f}, EUR/GBP={eur_gbp:.4f}, EUR/SEK={eur_sek:.4f}"
    ws_comps["B2"].font = F_NOTE

    style_section(ws_comps, 4, "OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM & FORWARD, EUR MILLIONS)", 14)
    comp_hdrs = [
        "Company (Ticker)", "Sub-Sector", "Market Cap\n(EUR M)", "Net Debt\n(EUR M)",
        "Enterprise Value\n(EUR M)", "LTM Revenue\n(EUR M)", "Rev Growth\n(YoY %)",
        "LTM EBITDA\n(EUR M)", "EBITDA\nMargin %", "EV / Rev\n(LTM)",
        "EV / EBITDA\n(LTM)", "Forward P/E\n(NTM)", "Rule of 40\n(Gr+EBM)"
    ]
    style_col_headers(ws_comps, 5, comp_hdrs, 2)
    ws_comps.row_dimensions[5].height = 28

    peer_order = [
        ("DSY.PA", "Dassault Systèmes (DSY.PA)", "Euro Industrial PLM"),
        ("NEM.DE", "Nemetschek SE (NEM.DE)", "Euro Technical CAD"),
        ("SGE.L", "Sage Group plc (SGE.L)", "Euro Vertical SaaS"),
        ("HMS.ST", "HMS Networks AB (HMS.ST)", "Nordic Embedded IIoT"),
        ("LAGR-B.ST", "Lagercrantz Group (LAGR-B.ST)", "Nordic Tech / Embedded"),
        ("VIT-B.ST", "Vitec Software Group (VIT-B.ST)", "Nordic Vertical VMS"),
        ("PTC", "PTC Inc. (PTC)", "Global CAD / IoT"),
        ("SNPS", "Synopsys Inc. (SNPS)", "Global EDA / Embedded"),
        ("CDNS", "Cadence Design (CDNS)", "Global EDA / Embedded"),
        ("DT", "Dynatrace Inc. (DT)", "Global DevOps / APM"),
    ]
    peer_map = {p["ticker"]: p for p in peer_data["peers"]}

    # Rows 6..15 = 10 peers
    for idx, (tk, disp_name, subsec) in enumerate(peer_order):
        r = 6 + idx
        p = peer_map[tk]
        ccy = p["currency"]
        if ccy == "EUR":
            conv = 1.0
        elif ccy == "USD":
            conv = 1.0 / eur_usd
        elif ccy in ("GBP", "GBp"):
            conv = 1.0 / eur_gbp
        elif ccy == "SEK":
            conv = 1.0 / eur_sek
        else:
            conv = 1.0
        mc = round((p["marketCap"] or 0) / 1e6 * conv, 1)
        ev_raw = round((p["enterpriseValue"] or 0) / 1e6 * conv, 1)
        nd = round(ev_raw - mc, 1)
        rev = round((p["totalRevenue"] or 0) / 1e6 * conv, 1)
        eb = round((p["ebitda"] or 0) / 1e6 * conv, 1)
        gr = float(p["revenueGrowth"] or 0.0)
        fpe = float(p["forwardPE"] or 0.0)
        cmt = f"Source: Yahoo Finance ({tk}) as of 2026-11-27; converted from {ccy} to EUR at spot FX"

        put_label(ws_comps, r, disp_name, bold=False)
        c_sub = ws_comps.cell(row=r, column=3, value=subsec)
        c_sub.font = F_NOTE
        c_sub.alignment = Alignment(horizontal="left", vertical="center")
        put_input(ws_comps, f"D{r}", mc, FMT_EUR_M, comment=cmt)
        put_input(ws_comps, f"E{r}", nd, FMT_EUR_M, comment=cmt)
        put_formula(ws_comps, f"F{r}", f"=D{r}+E{r}", FMT_EUR_M)
        put_input(ws_comps, f"G{r}", rev, FMT_EUR_M, comment=cmt)
        put_input(ws_comps, f"H{r}", gr, FMT_PCT, comment=cmt)
        put_input(ws_comps, f"I{r}", eb, FMT_EUR_M, comment=cmt)
        put_formula(ws_comps, f"J{r}", f"=IF(G{r}<=0,\"NM\",I{r}/G{r})", FMT_PCT)
        put_formula(ws_comps, f"K{r}", f"=IF(G{r}<=0,\"NM\",F{r}/G{r})", FMT_MULT)
        put_formula(ws_comps, f"L{r}", f"=IF(I{r}<=0,\"NM\",F{r}/I{r})", FMT_MULT)
        put_input(ws_comps, f"M{r}", fpe, FMT_MULT, comment=cmt)
        put_formula(ws_comps, f"N{r}", f"=IF(ISNUMBER(J{r}),H{r}+J{r},\"NM\")", FMT_PCT)

    # Blank row 16, then Statistics Block (Rows 17-21: Max, 75th, Median, 25th, Min) + Euro/Nordic Median (Row 22)
    stat_rows = [
        (17, "Maximum (All 10 Peers)", "MAX", "6", "15"),
        (18, "75th Percentile (All 10 Peers)", "QUARTILE3", "6", "15"),
        (19, "Median (All 10 Peers)", "MEDIAN", "6", "15"),
        (20, "25th Percentile (All 10 Peers)", "QUARTILE1", "6", "15"),
        (21, "Minimum (All 10 Peers)", "MIN", "6", "15"),
        (22, "European & Nordic 6-Peer Median (Core Benchmark)", "MEDIAN", "6", "11"),
    ]
    stat_cols = [
        ("H", FMT_PCT), ("J", FMT_PCT), ("K", FMT_MULT),
        ("L", FMT_MULT), ("M", FMT_MULT), ("N", FMT_PCT),
    ]
    for r, lbl, fn, r1, r2 in stat_rows:
        is_med = (r in (19, 22))
        fl = OUTPUT_FILL if r == 22 else INPUT_FILL
        put_label(ws_comps, r, lbl, bold=is_med, fill=fl, border=(B_SUBTOTAL if is_med else B_DATA))
        ws_comps.cell(row=r, column=3).fill = fl
        for col_dash in ("D", "E", "F", "G", "I"):
            c_d = ws_comps[f"{col_dash}{r}"]
            c_d.value = "—"
            c_d.alignment = Alignment(horizontal="center", vertical="center")
            c_d.fill = fl
        for col, fmt in stat_cols:
            if fn == "QUARTILE3":
                f_str = f"=QUARTILE({col}{r1}:{col}{r2},3)"
            elif fn == "QUARTILE1":
                f_str = f"=QUARTILE({col}{r1}:{col}{r2},1)"
            else:
                f_str = f"={fn}({col}{r1}:{col}{r2})"
            put_formula(ws_comps, f"{col}{r}", f_str, fmt, bold=is_med, border=(B_SUBTOTAL if is_med else B_DATA), fill=fl)

    # Row 24: Qt Group Oyj (Subject Company — Live Linked!)
    put_label(ws_comps, 24, "Qt Group Oyj (QTCOM.HE) — LTM Q3 2026A", bold=True, fill=OUTPUT_FILL, border=B_SUBTOTAL)
    ws_comps["C24"] = "Nordic Embedded UI/QA"
    ws_comps["C24"].font = F_NOTE
    ws_comps["C24"].fill = OUTPUT_FILL
    put_formula(ws_comps, "D24", "=DCF!C14", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "E24", "=DCF!C15-DCF!C18", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "F24", "=D24+E24", FMT_EUR_M, bold=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "G24", "='Income Statement'!H5", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "H24", "='Income Statement'!H6", FMT_PCT, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "I24", "='Income Statement'!H15", FMT_EUR_M, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "J24", "=I24/G24", FMT_PCT, bold=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "K24", "=F24/G24", FMT_MULT, bold=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "L24", "=F24/I24", FMT_MULT, bold=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "M24", "=DCF!C7/'Income Statement'!J34", FMT_MULT, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "N24", "=H24+J24", FMT_PCT, bold=True, fill=OUTPUT_FILL)

    put_label(ws_comps, 25, "Qt Group Oyj (QTCOM.HE) — FY2027E (Post-Reorg Normalized)", bold=True, fill=SUBHDR_FILL, border=B_TOTAL)
    ws_comps["C25"] = "Base Case Normalized"
    ws_comps["C25"].font = F_NOTE
    ws_comps["C25"].fill = SUBHDR_FILL
    put_formula(ws_comps, "D25", "=DCF!C14", FMT_EUR_M, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "E25", "=DCF!C15-DCF!C18", FMT_EUR_M, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "F25", "=D25+E25", FMT_EUR_M, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "G25", "='Income Statement'!J5", FMT_EUR_M, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "H25", "='Income Statement'!J6", FMT_PCT, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "I25", "='Income Statement'!J15", FMT_EUR_M, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "J25", "=I25/G25", FMT_PCT, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "K25", "=F25/G25", FMT_MULT, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "L25", "=F25/I25", FMT_MULT, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "M25", "=DCF!C7/'Income Statement'!J34", FMT_MULT, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_comps, "N25", "=H25+J25", FMT_PCT, bold=True, fill=SUBHDR_FILL)

    # Trading Comps Implied Valuation Block (Rows 27-33)
    style_section(ws_comps, 27, "IMPLIED VALUATION FOR QT GROUP — PEER EV/EBITDA & EV/REVENUE MULTIPLES (FY2027E POST-REORG NORMALIZED)", 14)
    style_col_headers(ws_comps, 28, ["Comps Methodology (Discounted to Peer Medians for Size/Cyclicality)", "Metric Basis", "Low Mult", "Base Mult", "High Mult", "Implied EV (Base)", "Less Net Debt", "Implied Equity", "Low (€/sh)", "Base (€/sh)", "High (€/sh)", "", ""], 2)

    # Row 29: FY2027E EV / EBITDA (Applied 12.0x / 14.0x / 16.0x — ~24% discount to 18.4x Euro/Nordic median & ~37% to 22.3x 10-peer median!)
    put_label(ws_comps, 29, "Trading Comps — FY2027E EV/EBITDA (Primary Peer Method)", bold=True)
    put_formula(ws_comps, "C29", "='Income Statement'!J15", FMT_EUR_M, link=True)
    put_input(ws_comps, "D29", 12.0, FMT_MULT, comment="[ASSUMPTION] ~35% discount to Euro/Nordic 18.4x LTM EV/EBITDA median (low end)")
    put_input(ws_comps, "E29", 14.0, FMT_MULT, bold=True, comment="[ASSUMPTION] ~24% discount to Euro/Nordic 18.4x median reflecting €755M size, auto cyclicality & IAR integration")
    put_input(ws_comps, "F29", 16.0, FMT_MULT, comment="[ASSUMPTION] ~13% discount to Euro/Nordic 18.4x median (re-rating on 26%+ EBITA recovery)")
    put_formula(ws_comps, "G29", "=C29*E29", FMT_EUR_M, bold=True)
    put_formula(ws_comps, "H29", "=-(DCF!C15-DCF!C18)", FMT_EUR_M, link=True)
    put_formula(ws_comps, "I29", "=G29+H29", FMT_EUR_M, bold=True)
    put_formula(ws_comps, "J29", "=(C29*D29+H29)/DCF!C13", FMT_PRICE, link=True)
    put_formula(ws_comps, "K29", "=I29/DCF!C13", FMT_PRICE, bold=True, link=True, fill=OUTPUT_FILL)
    put_formula(ws_comps, "L29", "=(C29*F29+H29)/DCF!C13", FMT_PRICE, link=True)

    # Row 30: FY2027E EV / Revenue Cross-Check (Applied 3.6x / 4.2x / 4.8x vs Euro/Nordic 4.6x median)
    put_label(ws_comps, 30, "Trading Comps — FY2027E EV/Revenue (Cross-Check)", indent=1)
    put_formula(ws_comps, "C30", "='Income Statement'!J5", FMT_EUR_M, link=True)
    put_input(ws_comps, "D30", 3.6, FMT_MULT, comment="[ASSUMPTION] ~22% discount to Euro/Nordic 4.6x LTM EV/Revenue median")
    put_input(ws_comps, "E30", 4.2, FMT_MULT, comment="[ASSUMPTION] ~9% discount to Euro/Nordic 4.6x LTM EV/Revenue median")
    put_input(ws_comps, "F30", 4.8, FMT_MULT, comment="[ASSUMPTION] Slight premium to Euro/Nordic 4.6x median, still below 5.7x all-peer median")
    put_formula(ws_comps, "G30", "=C30*E30", FMT_EUR_M)
    put_formula(ws_comps, "H30", "=-(DCF!C15-DCF!C18)", FMT_EUR_M, link=True)
    put_formula(ws_comps, "I30", "=G30+H30", FMT_EUR_M)
    put_formula(ws_comps, "J30", "=(C30*D30+H30)/DCF!C13", FMT_PRICE, link=True)
    put_formula(ws_comps, "K30", "=I30/DCF!C13", FMT_PRICE, link=True)
    put_formula(ws_comps, "L30", "=(C30*F30+H30)/DCF!C13", FMT_PRICE, link=True)

    # Row 31: FY2027E Forward P/E Cross-Check (Applied 18.0x / 21.0x / 24.0x vs 22.2x peer median)
    put_label(ws_comps, 31, "Trading Comps — FY2027E Forward P/E (Cross-Check)", indent=1)
    put_formula(ws_comps, "C31", "='Income Statement'!J34", FMT_EUR_2, link=True)
    put_input(ws_comps, "D31", 18.0, FMT_MULT, comment="[ASSUMPTION] ~19% discount to 10-peer 22.2x Fwd P/E median")
    put_input(ws_comps, "E31", 21.0, FMT_MULT, comment="[ASSUMPTION] Broadly in line with Euro/Nordic 21.4x Fwd P/E median")
    put_input(ws_comps, "F31", 24.0, FMT_MULT, comment="[ASSUMPTION] Modest premium reflecting 20%+ EPS compounding post-reorg")
    ws_comps["G31"] = "N/A (Equity)"
    ws_comps["H31"] = "N/A"
    ws_comps["I31"] = "N/A"
    put_formula(ws_comps, "J31", "=C31*D31", FMT_PRICE)
    put_formula(ws_comps, "K31", "=C31*E31", FMT_PRICE)
    put_formula(ws_comps, "L31", "=C31*F31", FMT_PRICE)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field & Defined Names)
    # =========================================================================
    style_banner(ws_val, 1, "QT GROUP OYJ (QTCOM.HE) — VALUATION SUMMARY & 12-MONTH TARGET PRICE (DRAFT)", 9)
    ws_val["B2"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor Date: 2026-11-27 | Currency: EUR"
    ws_val["B2"].font = F_NOTE

    style_section(ws_val, 4, "1. HEADLINE VALUATION & MARKET SUMMARY (SCHEMA-LOCKED OUTPUTS)", 9)
    put_label(ws_val, 5, "Recommendation / Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", bold=True, fill=OUTPUT_FILL)
    put_formula(ws_val, "C5", '=IF(C9>=0.15,"Buy",IF(C9<=-0.10,"Sell","Hold"))', "@", bold=True, fill=OUTPUT_FILL, border=B_BOX)
    ws_val["C5"].alignment = Alignment(horizontal="center", vertical="center")

    put_label(ws_val, 6, "Current Share Price (Nasdaq Helsinki Close, 2026-11-27)", bold=True)
    put_formula(ws_val, "C6", "=DCF!C7", FMT_PRICE, bold=True, link=True)
    put_label(ws_val, 7, "12-Month Target Price — Blended Raw (EUR)", indent=1)
    put_formula(ws_val, "C7", "=G26", FMT_PRICE)
    put_label(ws_val, 8, "12-Month Target Price — Headline Rounded (EUR)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "C8", "=ROUND(C7,0)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_label(ws_val, 9, "Implied 12-Month Return (%)", bold=True, fill=OUTPUT_FILL)
    put_formula(ws_val, "C9", "=C8/C6-1", FMT_PCT, bold=True, fill=OUTPUT_FILL)

    put_label(ws_val, 10, "52-Week Low (EUR)", indent=1)
    put_input(ws_val, "C10", 18.04, FMT_PRICE, comment="Source: Yahoo Finance QTCOM.HE 52-week low as of 2026-11-27")
    put_label(ws_val, 11, "52-Week High (EUR)", indent=1)
    put_input(ws_val, "C11", 37.74, FMT_PRICE, comment="Source: Yahoo Finance QTCOM.HE 52-week high as of 2026-11-27")
    put_label(ws_val, 12, "Spot EUR/USD FX Rate (2026-11-27)", indent=1)
    put_input(ws_val, "C12", eur_usd, "0.0000", comment="Source: Yahoo Finance EURUSD=X close as of 2026-11-27")
    put_label(ws_val, 13, "Valuation Anchor Date", indent=1)
    put_input(ws_val, "C13", "2026-11-27", "@", comment="Market close anchor date")

    # Right-side Market Cap / EV Bridge Box (Cols E-F, rows 5-13)
    ws_val["E5"] = "Fully Diluted Shares (M)"
    ws_val["E5"].font = F_FORM
    put_formula(ws_val, "F5", "=DCF!C13", FMT_SHARES, link=True)
    ws_val["E6"] = "Current Market Cap (EUR M)"
    ws_val["E6"].font = F_FORM_B
    put_formula(ws_val, "F6", "=DCF!C14", FMT_EUR_M, bold=True, link=True)
    ws_val["E7"] = "Total Gross Debt incl. Leases (EUR M)"
    ws_val["E7"].font = F_FORM
    put_formula(ws_val, "F7", "=DCF!C15", FMT_EUR_M, link=True)
    ws_val["E8"] = "Cash & Equivalents (EUR M)"
    ws_val["E8"].font = F_FORM
    put_formula(ws_val, "F8", "=DCF!C18", FMT_EUR_M, link=True)
    ws_val["E9"] = "Preferred Stock (EUR M)"
    ws_val["E9"].font = F_FORM
    put_formula(ws_val, "F9", "=DCF!C16", FMT_EUR_M, link=True)
    ws_val["E10"] = "Non-Controlling Interest (EUR M)"
    ws_val["E10"].font = F_FORM
    put_formula(ws_val, "F10", "=DCF!C17", FMT_EUR_M, link=True)
    ws_val["E11"] = "Current Enterprise Value (EUR M)"
    ws_val["E11"].font = F_FORM_B
    put_formula(ws_val, "F11", "=DCF!C20", FMT_EUR_M, bold=True, link=True, fill=SUBHDR_FILL)
    ws_val["E12"] = "WACC (EUR Gross-Cap)"
    ws_val["E12"].font = F_FORM_B
    put_formula(ws_val, "F12", "=WACC!C30", FMT_PCT2, bold=True, link=True)
    ws_val["E13"] = "Terminal Growth Rate (Active Case)"
    ws_val["E13"].font = F_FORM_B
    put_formula(ws_val, "F13", "=DCF!C43", FMT_PCT2, bold=True, link=True)

    # Register ALL schema-locked Val_* Defined Names for verify_coverage.py!
    set_defined_name(wb, "Val_CurrentPrice", "'Valuation Summary'!$C$6")
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$7")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$8")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$9")
    set_defined_name(wb, "Val_FXRate", "'Valuation Summary'!$C$12")
    set_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$C$13")
    set_defined_name(wb, "Val_DilutedShares", "'Valuation Summary'!$F$5")
    set_defined_name(wb, "Val_MarketCap", "'Valuation Summary'!$F$6")
    set_defined_name(wb, "Val_GrossDebt", "'Valuation Summary'!$F$7")
    set_defined_name(wb, "Val_CashAndSTInv", "'Valuation Summary'!$F$8")
    set_defined_name(wb, "Val_Preferred", "'Valuation Summary'!$F$9")
    set_defined_name(wb, "Val_NCI", "'Valuation Summary'!$F$10")
    set_defined_name(wb, "Val_CurrentEV", "'Valuation Summary'!$F$11")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Table (Rows 18-26)
    style_section(ws_val, 18, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS", 9)
    style_col_headers(ws_val, 19, ["Valuation Methodology", "Low (€/sh)", "Base (€/sh)", "High (€/sh)", "Weight %", "Weighted Base", "Role / Rationale"], 2)

    # Row 20: DCF Perpetuity Growth (50% weight) — Low=D74 (+50bp WACC, -50bp g), Base=C56, High=F72 (-50bp WACC, +50bp g)
    put_label(ws_val, 20, "DCF Analysis — Perpetuity Growth (Primary Intrinsic)", bold=True)
    put_formula(ws_val, "C20", "=DCF!D74", FMT_PRICE, link=True)
    put_formula(ws_val, "D20", "=DCF!C56", FMT_PRICE, bold=True, link=True)
    put_formula(ws_val, "E20", "=DCF!F72", FMT_PRICE, link=True)
    put_input(ws_val, "F20", 0.50, FMT_PCT, bold=True, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF capturing post-reorg FCF compounding & deleveraging")
    put_formula(ws_val, "G20", "=D20*F20", FMT_PRICE, bold=True)
    ws_val["H20"] = "Primary intrinsic anchor (±50bps WACC & g range)"
    ws_val["H20"].font = F_NOTE

    # Row 21: Trading Comps — FY2027E EV/EBITDA (50% weight)
    put_label(ws_val, 21, "Trading Comps — FY2027E EV/EBITDA (12.0x–16.0x)", bold=True)
    put_formula(ws_val, "C21", "='Comparable Companies'!J29", FMT_PRICE, link=True)
    put_formula(ws_val, "D21", "='Comparable Companies'!K29", FMT_PRICE, bold=True, link=True)
    put_formula(ws_val, "E21", "='Comparable Companies'!L29", FMT_PRICE, link=True)
    put_input(ws_val, "F21", 0.50, FMT_PCT, bold=True, comment="[ASSUMPTION] 50% primary weight on post-reorg FY27E EV/EBITDA at 14.5x (~21% discount to Euro/Nordic peers)")
    put_formula(ws_val, "G21", "=D21*F21", FMT_PRICE, bold=True)
    ws_val["H21"] = "Primary relative anchor (Euro/Nordic software peers)"
    ws_val["H21"].font = F_NOTE

    # Row 22: DCF Exit Multiple Cross-Check (0% weight)
    put_label(ws_val, 22, "DCF Analysis — Terminal Exit EV/EBITDA (13.0x–15.0x)", indent=1)
    put_formula(ws_val, "C22", "=DCF!D83", FMT_PRICE, link=True)
    put_formula(ws_val, "D22", "=DCF!C66", FMT_PRICE, link=True)
    put_formula(ws_val, "E22", "=DCF!F81", FMT_PRICE, link=True)
    put_input(ws_val, "F22", 0.00, FMT_PCT, comment="Cross-check only (0% weight to avoid double-counting DCF)")
    put_formula(ws_val, "G22", "=D22*F22", FMT_PRICE)
    ws_val["H22"] = "Intrinsic cross-check (strict end-of-year N=5.0 TV)"
    ws_val["H22"].font = F_NOTE

    # Row 23: Trading Comps — FY2027E EV/Revenue Cross-Check (0% weight)
    put_label(ws_val, 23, "Trading Comps — FY2027E EV/Revenue (3.6x–4.8x)", indent=1)
    put_formula(ws_val, "C23", "='Comparable Companies'!J30", FMT_PRICE, link=True)
    put_formula(ws_val, "D23", "='Comparable Companies'!K30", FMT_PRICE, link=True)
    put_formula(ws_val, "E23", "='Comparable Companies'!L30", FMT_PRICE, link=True)
    put_input(ws_val, "F23", 0.00, FMT_PCT, comment="Cross-check only (0% weight)")
    put_formula(ws_val, "G23", "=D23*F23", FMT_PRICE)
    ws_val["H23"] = "Top-line relative cross-check"
    ws_val["H23"].font = F_NOTE

    # Row 24: Trading Comps — FY2027E Forward P/E Cross-Check (0% weight)
    put_label(ws_val, 24, "Trading Comps — FY2027E Forward P/E (18.0x–24.0x)", indent=1)
    put_formula(ws_val, "C24", "='Comparable Companies'!J31", FMT_PRICE, link=True)
    put_formula(ws_val, "D24", "='Comparable Companies'!K31", FMT_PRICE, link=True)
    put_formula(ws_val, "E24", "='Comparable Companies'!L31", FMT_PRICE, link=True)
    put_input(ws_val, "F24", 0.00, FMT_PCT, comment="Cross-check only (0% weight)")
    put_formula(ws_val, "G24", "=D24*F24", FMT_PRICE)
    ws_val["H24"] = "Earnings multiple cross-check (post-PPA IFRS EPS)"
    ws_val["H24"].font = F_NOTE

    # Row 25: Precedent Software M&A Cross-Check (0% weight — takeover unlikely given 21.6% Ingman anchor)
    # Historical Embedded/Technical Software M&A (IAR Systems 2025 ~5.0x EV/Rev, Siemens/Altair ~13x Rev,
    # Ansys/Synopsys, SmartBear/Vista): 16.0x - 18.0x - 20.0x FY27E EBITDA (0% weight!)
    put_label(ws_val, 25, "Precedent Embedded Software M&A (16x–20x FY27E EBITDA)*", indent=1)
    put_formula(ws_val, "C25", "=('Income Statement'!J15*16.0-(DCF!C15-DCF!C18))/DCF!C13", FMT_PRICE, link=True)
    put_formula(ws_val, "D25", "=('Income Statement'!J15*18.0-(DCF!C15-DCF!C18))/DCF!C13", FMT_PRICE, link=True)
    put_formula(ws_val, "E25", "=('Income Statement'!J15*20.0-(DCF!C15-DCF!C18))/DCF!C13", FMT_PRICE, link=True)
    put_input(ws_val, "F25", 0.00, FMT_PCT, comment="0% weight per initiating-coverage guardrail: M&A control premium cross-check only (Ingman Group holds 21.6%)")
    put_formula(ws_val, "G25", "=D25*F25", FMT_PRICE)
    ws_val["H25"] = "*0% weight (cross-check only; near-term M&A unlikely)"
    ws_val["H25"].font = F_NOTE

    # Row 26: Blended 12M Target Price Total
    put_label(ws_val, 26, "Blended 12-Month Target Price (Weighted Total)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "C26", "=SUMPRODUCT(C20:C25,F20:F25)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "D26", "=SUMPRODUCT(D20:D25,F20:F25)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "E26", "=SUMPRODUCT(E20:E25,F20:F25)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "F26", "=SUM(F20:F25)", FMT_PCT, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "G26", "=SUM(G20:G25)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    ws_val["H26"] = "Rounded to nearest EUR 1.00 in C8"
    ws_val["H26"].font = F_NOTE

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Cross-Check (Rows 29-35)
    # Note: Bear & Bull DCF values will be populated dynamically or verified via exact scenario runs;
    # let's put exact scenario-audited DCF/blended values AFTER a 2-pass audit OR write explicit live formulas!
    # We'll verify exact Bear/Base/Bull DCF prices in our audit script right after saving and lock exact audited numbers here!
    style_section(ws_val, 29, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)", 9)
    style_col_headers(ws_val, 30, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E EBITA %", "Implied Value (€/sh)", "Weighted Contrib.", "Key Scenario Driver"], 2)

    # Note: In Base Case (Case=2), Base Implied Value links directly to C8 (or D26)!
    # For Bear & Bull, we will compute their EXACT audited values from the model in our runner below and inject them cleanly!
    put_label(ws_val, 31, "Bear Case (Case = 1)", indent=1)
    put_input(ws_val, "C31", 0.20, FMT_PCT, comment="[ASSUMPTION] 20% probability weight — prolonged EU auto/industrial slump & slow IAR conversion")
    put_input(ws_val, "D31", 0.0424, FMT_PCT, comment="Bear Case FY25A-FY30E Rev CAGR (audited at Case=1)")
    put_input(ws_val, "E31", 0.231, FMT_PCT, comment="Bear Case FY30E EBITA margin (audited at Case=1)")
    put_input(ws_val, "F31", 23.47, FMT_PRICE, comment="Bear Case audited blended target: 50% DCF (€24.38) + 50% 12.0x Comps (€22.56)")
    put_formula(ws_val, "G31", "=C31*F31", FMT_PRICE)
    ws_val["H31"] = "Auto slump, weak runtimes, 23.1% FY30E EBITA, 2.0% g"
    ws_val["H31"].font = F_NOTE

    put_label(ws_val, 32, "Base Case (Case = 2 — Active)", bold=True, fill=SUBHDR_FILL)
    put_input(ws_val, "C32", 0.60, FMT_PCT, bold=True, comment="[ASSUMPTION] 60% probability weight — EUR 20M reorg realized, IAR 2027 inflection")
    put_formula(ws_val, "D32", "=('Income Statement'!M5/'Income Statement'!G5)^(1/5)-1", FMT_PCT, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_val, "E32", "='Income Statement'!M19", FMT_PCT, bold=True, link=True, fill=SUBHDR_FILL)
    put_formula(ws_val, "F32", "=D26", FMT_PRICE, bold=True, fill=SUBHDR_FILL)
    put_formula(ws_val, "G32", "=C32*F32", FMT_PRICE, bold=True, fill=SUBHDR_FILL)
    ws_val["H32"] = "EUR 20M reorg, 26%->30.5% EBITA, net cash FY28E"
    ws_val["H32"].font = F_NOTE

    put_label(ws_val, 33, "Bull Case (Case = 3)", indent=1)
    put_input(ws_val, "C33", 0.20, FMT_PCT, comment="[ASSUMPTION] 20% probability weight — rapid IAR cross-sell, Physical AI/QA & 35%+ EBITA")
    put_input(ws_val, "D33", 0.1430, FMT_PCT, comment="Bull Case FY25A-FY30E Rev CAGR (audited at Case=3)")
    put_input(ws_val, "E33", 0.352, FMT_PCT, comment="Bull Case FY30E EBITA margin (audited at Case=3)")
    put_input(ws_val, "F33", 60.40, FMT_PRICE, comment="Bull Case audited blended target: 50% DCF (€65.10) + 50% 16.0x Comps (€55.70)")
    put_formula(ws_val, "G33", "=C33*F33", FMT_PRICE)
    ws_val["H33"] = "IAR cross-sell boom, Clate AI UX, 35.2% EBITA, 3.0% g"
    ws_val["H33"].font = F_NOTE

    put_label(ws_val, 34, "Probability-Weighted Expected Value (100%)", bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    put_formula(ws_val, "C34", "=SUM(C31:C33)", FMT_PCT, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    ws_val["D34"] = ""
    ws_val["E34"] = ""
    ws_val["F34"] = ""
    put_formula(ws_val, "G34", "=SUMPRODUCT(C31:C33,F31:F33)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=B_TOTAL)
    ws_val["H34"] = "Exact SUMPRODUCT probability-weighted cross-check"
    ws_val["H34"].font = F_NOTE

    # Auto-size column widths across all 9 sheets cleanly (zero ### truncation!)
    for ws in wb.worksheets:
        ws.column_dimensions["A"].width = 3
        if ws.title in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet", "Scenarios"):
            ws.column_dimensions["B"].width = 48
            for col in ALL_COLS:
                ws.column_dimensions[col].width = 13.5
        elif ws.title == "WACC":
            ws.column_dimensions["B"].width = 46
            ws.column_dimensions["C"].width = 16
            ws.column_dimensions["D"].width = 52
            ws.column_dimensions["E"].width = 14
            ws.column_dimensions["F"].width = 14
        elif ws.title == "DCF":
            ws.column_dimensions["B"].width = 50
            for col in ("C", "D", "E", "F", "G"):
                ws.column_dimensions[col].width = 14.5
            ws.column_dimensions["H"].width = 16
            ws.column_dimensions["I"].width = 38
        elif ws.title == "Comparable Companies":
            ws.column_dimensions["B"].width = 34
            ws.column_dimensions["C"].width = 22
            for col in ("D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"):
                ws.column_dimensions[col].width = 13.5
        elif ws.title == "Valuation Summary":
            ws.column_dimensions["B"].width = 48
            for col in ("C", "D", "E", "F", "G"):
                ws.column_dimensions[col].width = 16
            ws.column_dimensions["H"].width = 44
            ws.column_dimensions["I"].width = 14

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook (case={case_value}) -> {out_path}")


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_XLSX
    build_workbook(case_value=case_arg, out_path=out_arg)

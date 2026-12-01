#!/usr/bin/env python3
"""
Build institutional 9-tab integrated financial model and valuation workbook for
Agilent Technologies, Inc. (NYSE: A, SEC CIK 0001090872).

All historical actuals FY2022A-FY2025A are sourced directly from SEC EDGAR 10-K XBRL
(FY2025 Form 10-K filed 2025-12-22). Preliminary FY2026P actuals (fiscal year ended
October 31, 2026) are sourced directly from Q4 FY2026 Form 8-K (Exhibit 99.1, filed
2026-11-23). Explicit forecast covers FY2027E-FY2031E with dynamic Case switching
(1=Bear, 2=Base, 3=Bull).

Tabs (9):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/A/data"
OUT_XLSX = REPO_ROOT / "research/companies/A/models/A_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_HEX = "1F4E79"
LIGHT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LIGHT_GREY_HEX = "F2F2F2"
WHITE_HEX = "FFFFFF"

FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor=NAVY_HEX)
FILL_LBLUE = PatternFill("solid", fgColor=LIGHT_BLUE_HEX)
FILL_MBLUE = PatternFill("solid", fgColor=MED_BLUE_HEX)
FILL_GREY = PatternFill("solid", fgColor=LIGHT_GREY_HEX)
FILL_WHITE = PatternFill("solid", fgColor=WHITE_HEX)

FONT_BANNER = Font(name=FONT_NAME, size=11, bold=True, color=WHITE_HEX)
FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color=WHITE_HEX)
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="404040")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY_HEX)
DOUBLE_BOT = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Analyst")
    c.width = 280
    c.height = 75
    return c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = FONT_TITLE
    cell.fill = FILL_NAVY
    cell.alignment = ALIGN_L
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = FONT_SUBTITLE
        sc.fill = FILL_LBLUE
        sc.alignment = ALIGN_L
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_LBLUE
        c.alignment = ALIGN_L if idx == 0 else ALIGN_C
        c.border = BORDER_HDR


def set_input(ws, r: int, c: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False, shade: bool = True):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    if shade:
        cell.fill = FILL_GREY
    cell.number_format = fmt
    cell.alignment = ALIGN_R
    cell.border = BORDER_DATA
    if comment:
        cell.comment = cmt(comment)
    return cell


def set_formula(ws, r: int, c: int, formula: str, fmt: str = FMT_USD, bold: bool = False, link: bool = False, fill=None, border=None, italic: bool = False):
    cell = ws.cell(row=r, column=c, value=formula)
    if link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        cell.font = FONT_FORMULA_ITALIC
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        cell.fill = fill
    cell.number_format = fmt
    cell.alignment = ALIGN_R
    cell.border = border if border else BORDER_DATA
    return cell


def set_label(ws, r: int, c: int, text: str, bold: bool = False, italic: bool = False, fill=None, indent: int = 0):
    cell = ws.cell(row=r, column=c, value=("  " * indent) + text)
    if italic:
        cell.font = FONT_FORMULA_ITALIC
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        cell.fill = fill
    cell.alignment = ALIGN_L
    return cell


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str):
    sn = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sn}!{coord}")
    wb.defined_names.add(dn)


def build_model():
    wb = Workbook()
    # Create all 9 canonical tabs in exact order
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

    # Column mapping across 3-statement & Revenue tabs:
    # Col A (1): Line Item | Col B (2): Units/Notes
    # Historical audited: C=FY2022A (3), D=FY2023A (4), E=FY2024A (5), F=FY2025A (6)
    # Preliminary unaudited (Q4 FY26 Form 8-K, filed 2026-11-23): G=FY2026P (7)
    # Forecast (5-yr explicit): H=FY2027E (8), I=FY2028E (9), J=FY2029E (10), K=FY2030E (11), L=FY2031E (12)
    PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026P", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COL_FY22, COL_FY23, COL_FY24, COL_FY25, COL_FY26 = 3, 4, 5, 6, 7
    FCST_COLS = [8, 9, 10, 11, 12]  # H, I, J, K, L
    ALL_DATA_COLS = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]

    SRC_10K = "Source: Agilent FY2025 Form 10-K (filed 2025-12-22), SEC EDGAR CIK 0001090872, USD Millions."
    SRC_8K = "Source: Agilent Q4 FY2026 Form 8-K Exhibit 99.1 (filed 2026-11-23), Preliminary Unaudited FY2026 (ended Oct 31, 2026), USD Millions."
    SRC_ASSUMP = "[ASSUMPTION] Analyst forecast driver calibrated to FY2027 guidance (Form 8-K 2026-11-23), Biocare M&A wrap, Infinity III LC cycle, and Ignite Operating System."

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so all tabs link cleanly)
    # =========================================================================
    # Columns on Scenarios:
    # Col A: Driver Label | Col B: Units | Col C: FY2027E | Col D: FY2028E | Col E: FY2029E | Col F: FY2030E | Col G: FY2031E | Col H: Rationale/Source
    style_banner(
        ws_sc, 1, 8,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — SCENARIO MANAGER & FORECAST DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Fiscal Year End: October 31 | All USD in Millions except per-share data | Valuation Date: 2026-11-27"
    )
    # Case selector at C4 (Named Range: Case)
    set_label(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_MBLUE)
    ws_sc.cell(row=4, column=2, value="Case #").font = FONT_HDR
    ws_sc.cell(row=4, column=2).fill = FILL_MBLUE
    ws_sc.cell(row=4, column=2).alignment = ALIGN_C
    c_case = set_input(ws_sc, 4, 3, 2, FMT_INT, "Scenario selector: 1=Bear, 2=Base, 3=Bull. Drives entire workbook dynamically.", bold=True, shade=False)
    c_case.fill = FILL_MBLUE
    c_case.alignment = ALIGN_C
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    c_case_lbl = set_formula(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_MBLUE)
    c_case_lbl.alignment = ALIGN_C
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Stacked blocks with exact 15-row stride:
    # Active Case Block: Rows 7..20 (Row 6 section banner, Row 7 col headers, Rows 8..20 drivers = 13 drivers)
    # Bear Case Block (1): Rows 23..36 (Row 22 banner, Row 23 headers, Rows 24..36 drivers)
    # Base Case Block (2): Rows 39..52 (Row 38 banner, Row 39 headers, Rows 40..52 drivers)
    # Bull Case Block (3): Rows 55..68 (Row 54 banner, Row 55 headers, Rows 56..68 drivers)
    DRIVER_META = [
        ("LDG Revenue Growth (%)", "%", FMT_PCT),           # offset 0 -> Active row 8
        ("ACG Revenue Growth (%)", "%", FMT_PCT),           # offset 1 -> Active row 9
        ("AMG Revenue Growth (%)", "%", FMT_PCT),           # offset 2 -> Active row 10
        ("GAAP Gross Margin (%)", "%", FMT_PCT),            # offset 3 -> Active row 11
        ("GAAP R&D (% of Revenue)", "%", FMT_PCT),          # offset 4 -> Active row 12
        ("GAAP SG&A (% of Revenue)", "%", FMT_PCT),         # offset 5 -> Active row 13
        ("GAAP Effective Tax Rate (%)", "%", FMT_PCT),      # offset 6 -> Active row 14
        ("D&A (% of Revenue)", "%", FMT_PCT),               # offset 7 -> Active row 15
        ("SBC (% of Revenue, Embedded in GAAP)", "%", FMT_PCT), # offset 8 -> Active row 16
        ("CapEx (% of Revenue)", "%", FMT_PCT),             # offset 9 -> Active row 17
        ("Share Repurchases ($M)", "$M", FMT_USD),          # offset 10 -> Active row 18
        ("Perpetuity Terminal Growth Rate (g)", "%", FMT_PCT2), # offset 11 -> Active row 19 (Col C used)
        ("DCF Terminal Exit EV/EBITDA Multiple", "x", FMT_MULT), # offset 12 -> Active row 20 (Col C used)
    ]

    # Calibrated Bear / Base / Bull assumptions (FY27E-FY31E):
    # FY26P base: LDG=$3,000M, ACG=$3,102M, AMG=$1,449M (Total=$7,551M); GAAP GM=54.56%, R&D=6.53%, SG&A=25.45%, GAAP EBIT=22.58% (22.0% ex-tariff refund)
    # FY27 Guidance: Rev $8.00B-$8.15B (+6.0% to +8.0% rep, +5.0% to +7.0% core); Non-GAAP OpM +70bps ex-tariff (~27.5%); Non-GAAP EPS $6.73-$6.86.
    # Biocare closed June 24, 2026 (~$120M annualized run-rate, ~$33M in FY26 -> ~$87M wrap in FY27 -> ~+2.9% LDG M&A tailwind!).
    SCENARIO_DATA = {
        "Bear": {
            "banner": "BEAR CASE ASSUMPTIONS (Case = 1) — China Drag, NIH Cuts, Tariff Friction & Biocare Integration Lag",
            "start_row": 24,
            "vals": [
                [0.055, 0.035, 0.030, 0.025, 0.025],   # LDG growth (Biocare wrap helps FY27, then stalls)
                [0.040, 0.035, 0.035, 0.030, 0.030],   # ACG growth (recurring resilience)
                [0.035, 0.020, 0.020, 0.020, 0.020],   # AMG growth (industrial/China slowdown)
                [0.542, 0.540, 0.538, 0.538, 0.538],   # GAAP GM (tariff/price pressure, no tariff refund repeat)
                [0.067, 0.068, 0.068, 0.068, 0.068],   # R&D %
                [0.258, 0.257, 0.256, 0.255, 0.255],   # SG&A % (slower Ignite leverage -> ~21.5% GAAP EBIT)
                [0.165, 0.170, 0.175, 0.180, 0.195],   # Effective tax rate (Singapore holiday sunset step-up FY31)
                [0.041, 0.040, 0.039, 0.038, 0.038],   # D&A % (higher Biocare intang amort ~$108M/yr + depr)
                [0.018, 0.018, 0.018, 0.018, 0.018],   # SBC % (embedded in GAAP OpEx/COGS)
                [0.046, 0.044, 0.042, 0.040, 0.040],   # CapEx %
                [300.0, 300.0, 350.0, 350.0, 400.0],   # Buybacks $M
                [0.025, 0.025, 0.025, 0.025, 0.025],   # Terminal g (2.50%)
                [17.5,  17.5,  17.5,  17.5,  17.5],    # Exit EV/EBITDA (17.5x)
            ],
            "notes": [
                "[ASSUMPTION] Biocare wrap (+3pp FY27) offset by muted biopharma capex & China localization.",
                "[ASSUMPTION] Resilient CrossLab services/consumables grow LSD despite lower instrument placements.",
                "[ASSUMPTION] Industrial chemicals & China tariffs slow AMG after FY26 spike.",
                "[ASSUMPTION] Tariffs & lower instrument mix hold GAAP GM below FY26P (54.6%).",
                "[ASSUMPTION] Sustained R&D intensity to defend LC/MS share vs Waters/Thermo.",
                "[ASSUMPTION] Ignite cost savings offset by lower top-line leverage.",
                "[ASSUMPTION] Pillar Two / Singapore holiday expiry raises ETR toward 19.5% by FY31E.",
                "[ASSUMPTION] Reflects ~$108M/yr intangible amort (incl. Biocare) + PP&E depreciation.",
                "[ASSUMPTION] Historical ~1.8% of rev; strictly expensed in GAAP EBIT & UFCF.",
                "[ASSUMPTION] Normalized CapEx ~4.0%-4.6% after NASD/BIOVECTRA capacity build.",
                "[ASSUMPTION] Conservative capital return preserving net leverage <1.2x.",
                "[ASSUMPTION] Bear perpetuity growth 2.50% (below US nominal GDP).",
                "[ASSUMPTION] Bear exit multiple 17.5x FY31E GAAP EBITDA (trough tools multiple).",
            ],
        },
        "Base": {
            "banner": "BASE CASE ASSUMPTIONS (Case = 2) — FY27 Guidance Execution, Biopharma Replacement & Ignite Margin Expansion",
            "start_row": 40,
            "vals": [
                [0.095, 0.080, 0.070, 0.065, 0.060],   # LDG: Biocare wrap + Infinity III LC + BIOVECTRA ramp
                [0.060, 0.065, 0.065, 0.060, 0.055],   # ACG: recurring consumables/services compounding 5.5-6.5%
                [0.065, 0.055, 0.050, 0.045, 0.040],   # AMG: PFAS regulatory tailwind + chemical/semi normalization
                [0.552, 0.558, 0.564, 0.568, 0.572],   # GAAP GM: +60bps/yr Ignite procurement/pricing/mix
                [0.065, 0.064, 0.064, 0.063, 0.063],   # R&D %: disciplined innovation investment
                [0.249, 0.244, 0.240, 0.237, 0.235],   # SG&A %: Ignite OpEx leverage -> GAAP EBIT 23.8% -> 27.4%
                [0.160, 0.165, 0.168, 0.170, 0.185],   # ETR: 16.0% FY27 (vs 16.0% FY26P), gradual step-up post-2030
                [0.039, 0.038, 0.037, 0.036, 0.035],   # D&A %: ~$108M intang amort (guidance $27M/qtr) + depr
                [0.018, 0.018, 0.018, 0.017, 0.017],   # SBC %: strictly expensed in GAAP EBIT & UFCF
                [0.045, 0.043, 0.041, 0.039, 0.038],   # CapEx %: steps down from 4.7% FY26P to 3.8% steady-state
                [500.0, 600.0, 700.0, 800.0, 900.0],   # Buybacks $M: active 2024 repurchase authorization
                [0.030, 0.030, 0.030, 0.030, 0.030],   # Terminal g (3.00%)
                [21.0,  21.0,  21.0,  21.0,  21.0],    # Exit EV/EBITDA (21.0x vs 23.4x peer median)
            ],
            "notes": [
                "[ASSUMPTION] FY27 +9.5% (Biocare ~+2.9pp wrap + ~6.6% core); FY27E total rev $8,116M (within $8.00-8.15B guide).",
                "[ASSUMPTION] High-margin CrossLab consumables, services & OpenLab software grow 5.5%-6.5% annually.",
                "[ASSUMPTION] PFAS testing & advanced materials drive 6.5% FY27 moderating to 4.0% steady-state.",
                "[ASSUMPTION] Ignite pricing, supply-chain efficiency & recurring mix lift GAAP GM +260bps by FY31E.",
                "[ASSUMPTION] Sustains ~6.3%-6.5% R&D (~$525-$670M) behind Infinity III LC, Mass Spec & AI lab automation.",
                "[ASSUMPTION] Ignite Operating System drives ~200bps SG&A leverage; GAAP EBIT reaches 27.4% by FY31E.",
                "[ASSUMPTION] Matches FY26P 16.0% GAAP ETR; models +150bps step-up in FY31E upon Singapore tax holiday renewal.",
                "[ASSUMPTION] Incorporates management Q4 8-K guidance of ~$27M/qtr ($108M/yr) intangible amortization + PP&E depr.",
                "[ASSUMPTION] Matches FY26P 1.8% of rev ($135M); kept strictly expensed in GAAP EBIT and DCF UFCF.",
                "[ASSUMPTION] CapEx moderates from $354M (4.7%) in FY26P toward 3.8% maintenance + growth steady state.",
                "[ASSUMPTION] Disciplined buybacks ($500M-$900M/yr) utilizing FCF after ~$300M+ dividend & debt paydown.",
                "[ASSUMPTION] Base terminal growth 3.00% (<= long-term nominal GDP; reflects secular life-sciences intensity).",
                "[ASSUMPTION] Base exit multiple 21.0x FY31E GAAP EBITDA (~2.4x discount to current 23.4x peer median).",
            ],
        },
        "Bull": {
            "banner": "BULL CASE ASSUMPTIONS (Case = 3) — Biopharma Replacement Super-Cycle, China Stimulus & Ignite Upside",
            "start_row": 56,
            "vals": [
                [0.120, 0.110, 0.095, 0.085, 0.080],   # LDG: strong Infinity III LC + Biocare synergy + NASD/BIOVECTRA
                [0.080, 0.085, 0.080, 0.075, 0.070],   # ACG: attach-rate expansion & connected/AI lab subscriptions
                [0.090, 0.075, 0.065, 0.060, 0.055],   # AMG: global PFAS mandates + China stimulus rebound
                [0.560, 0.570, 0.578, 0.584, 0.590],   # GAAP GM: strong instrument/consumable mix & Ignite
                [0.063, 0.062, 0.061, 0.060, 0.060],   # R&D %
                [0.244, 0.237, 0.232, 0.228, 0.225],   # SG&A % -> GAAP EBIT 25.3% -> 30.5%
                [0.155, 0.158, 0.160, 0.162, 0.175],   # ETR
                [0.038, 0.037, 0.035, 0.034, 0.033],   # D&A %
                [0.017, 0.017, 0.017, 0.016, 0.016],   # SBC %
                [0.044, 0.042, 0.040, 0.038, 0.037],   # CapEx %
                [600.0, 800.0, 950.0, 1100.0, 1200.0], # Buybacks $M
                [0.0325, 0.0325, 0.0325, 0.0325, 0.0325], # Terminal g (3.25%)
                [24.0,  24.0,  24.0,  24.0,  24.0],    # Exit EV/EBITDA (24.0x)
            ],
            "notes": [
                "[ASSUMPTION] Biopharma replacement super-cycle + Biocare cross-sell + GLP-1/oligo CDMO surge.",
                "[ASSUMPTION] Accelerated attach rates & enterprise lab-automation software push ACG to 7%-8.5%.",
                "[ASSUMPTION] EPA/EU PFAS enforcement + China fiscal stimulus drive sustained MSD-HSD AMG growth.",
                "[ASSUMPTION] Strong volume leverage + Ignite procurement lift GAAP GM to 59.0% by FY31E.",
                "[ASSUMPTION] Operating leverage on R&D while increasing dollar spend >$700M by FY31E.",
                "[ASSUMPTION] Ignite transformation unlocks ~300bps SG&A leverage; GAAP EBIT exceeds 30%.",
                "[ASSUMPTION] Favorable geographic mix & extended Singapore incentive keep ETR low.",
                "[ASSUMPTION] Fixed-asset & intangible amortization leverage on higher revenue base.",
                "[ASSUMPTION] SBC strictly expensed in GAAP EBIT & UFCF.",
                "[ASSUMPTION] Capital-light growth scaling existing NASD/BIOVECTRA & Singapore footprint.",
                "[ASSUMPTION] Accelerated share retirements funded by surging >$2.5B FCF.",
                "[ASSUMPTION] Bull terminal growth 3.25% (upper bound of disciplined long-term nominal GDP).",
                "[ASSUMPTION] Bull exit multiple 24.0x FY31E GAAP EBITDA (aligned with peer premium quartile).",
            ],
        },
    }

    # Build Active Case Consolidation Block (Rows 6-20)
    style_section(ws_sc, 6, 8, "ACTIVE CASE DRIVERS (Dynamically Driven by Cell C4 — Case Selector)")
    style_col_headers(ws_sc, 7, ["Driver / Assumption", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Active Case Source"])
    for idx, (lbl, unit, fmt) in enumerate(DRIVER_META):
        r = 8 + idx
        set_label(ws_sc, r, 1, lbl, bold=(idx >= 11))
        ws_sc.cell(row=r, column=2, value=unit).alignment = ALIGN_C
        ws_sc.cell(row=r, column=2).font = FONT_FORMULA
        bear_r = 24 + idx
        base_r = 40 + idx
        bull_r = 56 + idx
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            f = f"=CHOOSE(INT($C$4),{cl}{bear_r},{cl}{base_r},{cl}{bull_r})"
            set_formula(ws_sc, r, col, f, fmt, bold=(idx >= 11), fill=(FILL_MBLUE if idx >= 11 else None))
        ws_sc.cell(row=r, column=8, value=f'=CHOOSE(INT($C$4),H{bear_r},H{base_r},H{bull_r})').font = FONT_NOTE

    # Build Bear, Base, Bull input blocks
    for sc_name in ("Bear", "Base", "Bull"):
        cfg = SCENARIO_DATA[sc_name]
        sr = cfg["start_row"]
        style_section(ws_sc, sr - 2, 8, cfg["banner"])
        style_col_headers(ws_sc, sr - 1, ["Driver / Assumption", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Source"])
        for idx, (lbl, unit, fmt) in enumerate(DRIVER_META):
            r = sr + idx
            set_label(ws_sc, r, 1, lbl)
            ws_sc.cell(row=r, column=2, value=unit).alignment = ALIGN_C
            ws_sc.cell(row=r, column=2).font = FONT_FORMULA
            for ci in range(5):
                col = 3 + ci
                set_input(ws_sc, r, col, cfg["vals"][idx][ci], fmt, f"{sc_name} Case: {cfg['notes'][idx]}")
            nc = ws_sc.cell(row=r, column=8, value=cfg["notes"][idx])
            nc.font = FONT_NOTE
            nc.alignment = ALIGN_WRAP

    # Add Scenario Output Comparison Dashboard on Scenarios tab (Rows 71-80) - wired after DCF/IS built
    SC_ACTIVE_ROW = {
        "ldg_g": 8, "acg_g": 9, "amg_g": 10, "gm": 11, "rd": 12, "sga": 13,
        "tax": 14, "da": 15, "sbc": 16, "capex": 17, "buyback": 18, "tg": 19, "exit_mult": 20
    }
    # Register scenario-specific Terminal Growth named ranges for validate_dcf.py exact binding
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$35")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$51")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$C$67")
    # Map forecast col H..L (8..12) to Scenarios col C..G (3..7): col_sc = col - 5

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — REVENUE MODEL & SEGMENT DISAGGREGATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY Ends Oct 31 | FY22A-FY25A: SEC 10-K | FY26P: Q4 FY26 Form 8-K (2026-11-23)"
    )
    style_col_headers(ws_rev, 3, ["Line Item", "Units"] + PERIODS)

    # Section A: Reportable Segments (Post-FY25 Reorg: LDG, ACG, AMG)
    # Note: Recast segment data disclosed in FY25 10-K for FY23-FY25 and Q4 FY26 8-K for FY26P.
    # For FY22A, consolidated total is $6,848M (10-K); recast FY22A segment split was not recast in FY25 10-K, so mark FY22A segments N/A and link FY22A Total directly.
    style_section(ws_rev, 4, 12, "REPORTABLE SEGMENT REVENUE BUILD (Recast Post-FY2025 Market-Focused Reorganization)")
    # Rows:
    # 5: Life Sciences and Diagnostics Markets (LDG)
    # 6:   YoY Growth %
    # 7:   % of Total Revenue
    # 8: Agilent CrossLab Group (ACG)
    # 9:   YoY Growth %
    # 10:  % of Total Revenue
    # 11: Applied Markets Group (AMG)
    # 12:  YoY Growth %
    # 13:  % of Total Revenue
    # 14: Total Consolidated Net Revenue
    # 15:  Consolidated YoY Growth %
    rev_segs = {
        "LDG": (5, {4: 2780.0, 5: 2466.0, 6: 2726.0, 7: 3000.0}, SC_ACTIVE_ROW["ldg_g"]),
        "ACG": (8, {4: 2656.0, 5: 2747.0, 6: 2908.0, 7: 3102.0}, SC_ACTIVE_ROW["acg_g"]),
        "AMG": (11, {4: 1397.0, 5: 1297.0, 6: 1314.0, 7: 1449.0}, SC_ACTIVE_ROW["amg_g"]),
    }
    seg_labels = {
        "LDG": "Life Sciences and Diagnostics Markets Group (LDG)",
        "ACG": "Agilent CrossLab Group (ACG)",
        "AMG": "Applied Markets Group (AMG)",
    }
    for key, (r, hist_map, sc_r) in rev_segs.items():
        set_label(ws_rev, r, 1, seg_labels[key], bold=True)
        ws_rev.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        ws_rev.cell(row=r, column=3, value="N/A").alignment = ALIGN_C  # FY22 not recast
        ws_rev.cell(row=r, column=3).font = FONT_NOTE
        for col, val in hist_map.items():
            set_input(ws_rev, r, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
        for col in FCST_COLS:
            prev_cl = get_column_letter(col - 1)
            sc_cl = get_column_letter(col - 5)
            set_formula(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{sc_cl}{sc_r})", FMT_USD, link=False)
        # YoY Growth row
        set_label(ws_rev, r + 1, 1, f"{key} YoY Growth (%)", italic=True, indent=1)
        ws_rev.cell(row=r + 1, column=2, value="%").alignment = ALIGN_C
        for col in range(5, 13):
            cl = get_column_letter(col)
            pcl = get_column_letter(col - 1)
            set_formula(ws_rev, r + 1, col, f"=IFERROR({cl}{r}/{pcl}{r}-1,0)", FMT_PCT, italic=True)
        # % of Total row
        set_label(ws_rev, r + 2, 1, f"{key} % of Total Revenue", italic=True, indent=1)
        ws_rev.cell(row=r + 2, column=2, value="%").alignment = ALIGN_C
        for col in range(4, 13):
            cl = get_column_letter(col)
            set_formula(ws_rev, r + 2, col, f"=IFERROR({cl}{r}/{cl}14,0)", FMT_PCT, italic=True)

    # Row 14: Total Consolidated Net Revenue
    set_label(ws_rev, 14, 1, "Total Consolidated Net Revenue", bold=True, fill=FILL_MBLUE)
    ws_rev.cell(row=14, column=2, value="$M").alignment = ALIGN_C
    ws_rev.cell(row=14, column=2).fill = FILL_MBLUE
    set_input(ws_rev, 14, 3, 6848.0, FMT_USD, SRC_10K + " Consolidated FY2022A revenue (pre-FY25 segment recast).", bold=True, shade=False)
    ws_rev.cell(row=14, column=3).fill = FILL_MBLUE
    for col in range(4, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, 14, col, f"={cl}5+{cl}8+{cl}11", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    set_label(ws_rev, 15, 1, "Consolidated Revenue YoY Growth (%)", italic=True, indent=1)
    ws_rev.cell(row=15, column=2, value="%").alignment = ALIGN_C
    for col in range(4, 13):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_formula(ws_rev, 15, col, f"=IFERROR({cl}14/{pcl}14-1,0)", FMT_PCT, italic=True)

    # Section B: Segment Non-GAAP Operating Income & Margins (Historical Disclosed FY23A-FY26P)
    style_section(ws_rev, 17, 12, "REPORTABLE SEGMENT OPERATING INCOME & MARGIN (Management Non-GAAP Basis, Disclosed FY23A-FY26P)")
    seg_opinc = [
        (18, "LDG Segment Operating Income", {4: 673.0, 5: 484.0, 6: 536.0, 7: 664.0}, 5),
        (20, "ACG Segment Operating Income", {4: 839.0, 5: 925.0, 6: 946.0, 7: 1028.0}, 8),
        (22, "AMG Segment Operating Income", {4: 363.0, 5: 312.0, 6: 301.0, 7: 376.0}, 11),
    ]
    for r, lbl, hmap, rev_r in seg_opinc:
        set_label(ws_rev, r, 1, lbl, bold=True)
        ws_rev.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_rev, r, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
        set_label(ws_rev, r + 1, 1, lbl.replace("Operating Income", "Operating Margin (%)"), italic=True, indent=1)
        ws_rev.cell(row=r + 1, column=2, value="%").alignment = ALIGN_C
        for col in hmap:
            cl = get_column_letter(col)
            set_formula(ws_rev, r + 1, col, f"=IFERROR({cl}{r}/{cl}{rev_r},0)", FMT_PCT, italic=True)
    set_label(ws_rev, 24, 1, "Total Segment Operating Income (Non-GAAP)", bold=True, fill=FILL_LBLUE)
    ws_rev.cell(row=24, column=2, value="$M").alignment = ALIGN_C
    ws_rev.cell(row=24, column=2).fill = FILL_LBLUE
    for col in [4, 5, 6, 7]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 24, col, f"={cl}18+{cl}20+{cl}22", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 25, 1, "Total Segment Non-GAAP Operating Margin (%)", italic=True, indent=1)
    ws_rev.cell(row=25, column=2, value="%").alignment = ALIGN_C
    for col in [4, 5, 6, 7]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 25, col, f"=IFERROR({cl}24/{cl}14,0)", FMT_PCT, italic=True)

    # Section C: Revenue by End Market (6 End Markets, FY23A-FY25A per FY25 10-K Note 4)
    style_section(ws_rev, 27, 12, "DISAGGREGATED REVENUE BY END MARKET (FY23A-FY25A per FY25 Form 10-K Note 4)")
    em_rows = [
        (28, "Pharmaceutical and Biopharmaceutical", {4: 2433.0, 5: 2242.0, 6: 2507.0}),
        (29, "Chemicals and Advanced Materials", {4: 1543.0, 5: 1495.0, 6: 1561.0}),
        (30, "Diagnostics and Clinical", {4: 966.0, 5: 964.0, 6: 1029.0}),
        (31, "Environmental and Forensics", {4: 662.0, 5: 650.0, 6: 674.0}),
        (32, "Food", {4: 628.0, 5: 592.0, 6: 637.0}),
        (33, "Academia and Government", {4: 601.0, 5: 567.0, 6: 540.0}),
    ]
    for r, lbl, hmap in em_rows:
        set_label(ws_rev, r, 1, lbl)
        ws_rev.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_rev, r, col, val, FMT_USD, SRC_10K + " Note 4 Disaggregated Revenue.")
    set_label(ws_rev, 34, 1, "Total Revenue by End Market", bold=True, fill=FILL_LBLUE)
    ws_rev.cell(row=34, column=2, value="$M").alignment = ALIGN_C
    ws_rev.cell(row=34, column=2).fill = FILL_LBLUE
    for col in [4, 5, 6]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 34, col, f"=SUM({cl}28:{cl}33)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    # Section D: Revenue by Type & Geographic Region (FY23A-FY25A per FY25 10-K Note 4 & Note 21)
    style_section(ws_rev, 36, 12, "REVENUE BY TYPE & GEOGRAPHIC REGION (FY23A-FY25A per FY25 Form 10-K Notes 4 & 21)")
    type_geo = [
        (37, "Instrumentation", {4: 2742.0, 5: 2354.0, 6: 2427.0}),
        (38, "Non-Instrumentation & Recurring (Consumables, Services, CDMO, Software)", {4: 4091.0, 5: 4156.0, 6: 4521.0}),
    ]
    for r, lbl, hmap in type_geo:
        set_label(ws_rev, r, 1, lbl)
        ws_rev.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_rev, r, col, val, FMT_USD, SRC_10K + " Note 4.")
    set_label(ws_rev, 39, 1, "Non-Instrumentation / Recurring Share (%)", italic=True, indent=1)
    ws_rev.cell(row=39, column=2, value="%").alignment = ALIGN_C
    for col in [4, 5, 6]:
        cl = get_column_letter(col)
        set_formula(ws_rev, 39, col, f"=IFERROR({cl}38/({cl}37+{cl}38),0)", FMT_PCT, italic=True)

    geo_rows = [
        (41, "Americas", {4: 2732.0, 5: 2573.0, 6: 2806.0}),
        (42, "Europe", {4: 1754.0, 5: 1770.0, 6: 1923.0}),
        (43, "Asia Pacific", {4: 2347.0, 5: 2167.0, 6: 2219.0}),
        (44, "Total Regional Revenue", None),
        (45, "Memo: United States", {4: 2410.0, 5: 2246.0, 6: 2342.0}),
        (46, "Memo: China (including Hong Kong)", {4: 1383.0, 5: 1217.0, 6: 1224.0}),
        (47, "Memo: Rest of World", {4: 3040.0, 5: 3047.0, 6: 3382.0}),
    ]
    for r, lbl, hmap in geo_rows:
        set_label(ws_rev, r, 1, lbl, bold=(r == 44), italic=(r >= 45))
        ws_rev.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        if hmap:
            for col, val in hmap.items():
                set_input(ws_rev, r, col, val, FMT_USD, SRC_10K + " Notes 4 & 21.")
        else:
            for col in [4, 5, 6]:
                cl = get_column_letter(col)
                set_formula(ws_rev, r, col, f"=SUM({cl}41:{cl}43)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP Primary Basis + Non-GAAP Reconciliation Memo)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY BASIS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | FY22A-FY25A: SEC 10-K | FY26P: Q4 FY26 Form 8-K | SBC & D&A Embedded in GAAP Lines"
    )
    style_col_headers(ws_is, 3, ["Line Item", "Units"] + PERIODS)
    style_section(ws_is, 4, 12, "CONSOLIDATED STATEMENT OF OPERATIONS (US GAAP — Statutory Primary Basis)")

    # Exact Row Map on Income Statement:
    # 5: Net Revenue (link from Revenue Model!14)
    # 6:   Revenue YoY Growth %
    # 7: Cost of Products and Services
    # 8: Gross Profit
    # 9:   Gross Margin %
    # 10: Research and Development (R&D)
    # 11: Selling, General and Administrative (SG&A)
    # 12: Total Operating Expenses
    # 13: Operating Income (GAAP EBIT)
    # 14:   GAAP Operating Margin %
    # 15: Interest Income
    # 16: Interest Expense (shown negative so EBT = SUM)
    # 17: Other Income (Expense), Net
    # 18: Income Before Taxes (EBT)
    # 19: Provision for Income Taxes
    # 20:   Effective Tax Rate %
    # 21: Net Income (GAAP)
    # 22:   GAAP Net Margin %
    # 23: Weighted Average Basic Shares
    # 24: Weighted Average Diluted Shares
    # 25: GAAP Basic EPS
    # 26: GAAP Diluted EPS
    # 27: Dividends Per Share ($)
    # Section: Profitability & Cash-Flow Memo (Rows 29-37)
    # 30: Depreciation & Amortization (Memo — embedded in COGS/OpEx)
    # 31: GAAP EBITDA (= GAAP EBIT + D&A; SBC strictly expensed)
    # 32:   GAAP EBITDA Margin %
    # 33: Stock-Based Compensation (Memo — embedded in GAAP COGS/OpEx, NOT added back)
    # 34: Non-GAAP Operating Adjustments (Intang Amort, Transformation, Restructuring, M&A)
    # 35: Non-GAAP Operating Income (Memo)
    # 36:   Non-GAAP Operating Margin % (Memo)
    # 37: Non-GAAP Net Income (Memo)
    # 38: Non-GAAP Diluted EPS (Memo)

    # Row 5: Net Revenue
    set_label(ws_is, 5, 1, "Net Revenue", bold=True)
    ws_is.cell(row=5, column=2, value="$M").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 5, col, f"='Revenue Model'!{cl}14", FMT_USD, bold=True, link=True)

    # Row 6: YoY Growth
    set_label(ws_is, 6, 1, "YoY Growth (%)", italic=True, indent=1)
    ws_is.cell(row=6, column=2, value="%").alignment = ALIGN_C
    for col in range(4, 13):
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_formula(ws_is, 6, col, f"=IFERROR({cl}5/{pcl}5-1,0)", FMT_PCT, italic=True)

    # Row 7: COGS
    hist_cogs = {3: 3126.0, 4: 3368.0, 5: 2975.0, 6: 3305.0, 7: 3431.0}
    set_label(ws_is, 7, 1, "Cost of Products and Services")
    ws_is.cell(row=7, column=2, value="$M").alignment = ALIGN_C
    for col, val in hist_cogs.items():
        set_input(ws_is, 7, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
    for col in FCST_COLS:
        cl, sc_cl = get_column_letter(col), get_column_letter(col - 5)
        set_formula(ws_is, 7, col, f"={cl}5*(1-Scenarios!{sc_cl}{SC_ACTIVE_ROW['gm']})", FMT_USD)

    # Row 8: Gross Profit & Row 9: Gross Margin
    set_label(ws_is, 8, 1, "Gross Profit", bold=True, fill=FILL_LBLUE)
    ws_is.cell(row=8, column=2, value="$M").alignment = ALIGN_C
    ws_is.cell(row=8, column=2).fill = FILL_LBLUE
    set_label(ws_is, 9, 1, "Gross Margin (%)", italic=True, indent=1)
    ws_is.cell(row=9, column=2, value="%").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 8, col, f"={cl}5-{cl}7", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 9, col, f"=IFERROR({cl}8/{cl}5,0)", FMT_PCT, italic=True)

    # Row 10: R&D & Row 11: SG&A
    hist_rd = {3: 467.0, 4: 481.0, 5: 479.0, 6: 455.0, 7: 493.0}
    hist_sga = {3: 1637.0, 4: 1634.0, 5: 1568.0, 6: 1709.0, 7: 1922.0}
    set_label(ws_is, 10, 1, "Research and Development (R&D)")
    ws_is.cell(row=10, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 11, 1, "Selling, General and Administrative (SG&A)")
    ws_is.cell(row=11, column=2, value="$M").alignment = ALIGN_C
    for col, val in hist_rd.items():
        set_input(ws_is, 10, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
    for col, val in hist_sga.items():
        set_input(ws_is, 11, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
    for col in FCST_COLS:
        cl, sc_cl = get_column_letter(col), get_column_letter(col - 5)
        set_formula(ws_is, 10, col, f"={cl}5*Scenarios!{sc_cl}{SC_ACTIVE_ROW['rd']}", FMT_USD)
        set_formula(ws_is, 11, col, f"={cl}5*Scenarios!{sc_cl}{SC_ACTIVE_ROW['sga']}", FMT_USD)

    # Row 12: Total Operating Expenses
    set_label(ws_is, 12, 1, "Total Operating Expenses", bold=True)
    ws_is.cell(row=12, column=2, value="$M").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 12, col, f"={cl}10+{cl}11", FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    # Row 13: Operating Income (GAAP EBIT) & Row 14: Operating Margin
    set_label(ws_is, 13, 1, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_MBLUE)
    ws_is.cell(row=13, column=2, value="$M").alignment = ALIGN_C
    ws_is.cell(row=13, column=2).fill = FILL_MBLUE
    set_label(ws_is, 14, 1, "GAAP Operating Margin (%)", italic=True, indent=1)
    ws_is.cell(row=14, column=2, value="%").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 13, col, f"={cl}8-{cl}12", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 14, col, f"=IFERROR({cl}13/{cl}5,0)", FMT_PCT, italic=True)

    # Row 15: Interest Income, Row 16: Interest Expense (negative), Row 17: Other Income (Expense), Net
    # Verify exact EBT ties to 10-K/8-K:
    # FY22: EBIT 1618 + 9 - 84 - 39 = 1504 (Exact!)
    # FY23: EBIT 1350 + 51 - 95 + 33 = 1339 (Exact!)
    # FY24: EBIT 1488 + 80 - 96 + 49 = 1521 (Exact!)
    # FY25: EBIT 1479 + 62 - 112 + 6 = 1435 (Exact!)
    # FY26P: EBIT 1705 + 57 - 110 + 82 = 1734 (Exact!)
    hist_int_inc = {3: 9.0, 4: 51.0, 5: 80.0, 6: 62.0, 7: 57.0}
    hist_int_exp = {3: -84.0, 4: -95.0, 5: -96.0, 6: -112.0, 7: -110.0}
    hist_other = {3: -39.0, 4: 33.0, 5: 49.0, 6: 6.0, 7: 82.0}
    set_label(ws_is, 15, 1, "Interest Income")
    ws_is.cell(row=15, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 16, 1, "Interest Expense")
    ws_is.cell(row=16, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 17, 1, "Other Income (Expense), Net")
    ws_is.cell(row=17, column=2, value="$M").alignment = ALIGN_C
    for col in [3, 4, 5, 6, 7]:
        src = SRC_8K if col == 7 else SRC_10K
        set_input(ws_is, 15, col, hist_int_inc[col], FMT_USD, src)
        set_input(ws_is, 16, col, hist_int_exp[col], FMT_USD, src + " Presented as negative outflow.")
        set_input(ws_is, 17, col, hist_other[col], FMT_USD, src)
    # Forecast non-operating items (non-circular beginning-of-period cash & debt balances on BS!)
    # BS Cash = Row 6, BS ST Debt = Row 21, BS LT Debt = Row 24
    # Weighted-average coupon on FY26P debt: ~$125M on $3,650M (~3.42% blended fixed notes, stepping slightly as 4.20% 2027 notes roll off)
    # Interest income rate on beginning cash: 3.50% (conservative cash yield)
    for col in FCST_COLS:
        pcl = get_column_letter(col - 1)
        set_formula(ws_is, 15, col, f"='Balance Sheet'!{pcl}6*0.0425", FMT_USD, link=True)
        set_formula(ws_is, 16, col, f"=-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}25)*0.0342", FMT_USD, link=True)
        set_input(ws_is, 17, col, 45.0, FMT_USD, "[ASSUMPTION] Recurring defined-benefit pension return credit & misc other income (~$45M/yr; normalized below $82M FY26P).")

    # Row 18: EBT
    set_label(ws_is, 18, 1, "Income Before Taxes (EBT)", bold=True)
    ws_is.cell(row=18, column=2, value="$M").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 18, col, f"={cl}13+{cl}15+{cl}16+{cl}17", FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    # Row 19: Provision for Income Taxes & Row 20: ETR
    hist_tax = {3: 250.0, 4: 99.0, 5: 232.0, 6: 132.0, 7: 277.0}
    set_label(ws_is, 19, 1, "Provision for Income Taxes")
    ws_is.cell(row=19, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 20, 1, "Effective Tax Rate (%)", italic=True, indent=1)
    ws_is.cell(row=20, column=2, value="%").alignment = ALIGN_C
    for col, val in hist_tax.items():
        set_input(ws_is, 19, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)
    for col in FCST_COLS:
        cl, sc_cl = get_column_letter(col), get_column_letter(col - 5)
        set_formula(ws_is, 19, col, f"=MAX(0,{cl}18*Scenarios!{sc_cl}{SC_ACTIVE_ROW['tax']})", FMT_USD)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 20, col, f"=IFERROR({cl}19/{cl}18,0)", FMT_PCT, italic=True)

    # Row 21: Net Income (GAAP) & Row 22: Net Margin
    set_label(ws_is, 21, 1, "Net Income (GAAP)", bold=True, fill=FILL_MBLUE)
    ws_is.cell(row=21, column=2, value="$M").alignment = ALIGN_C
    ws_is.cell(row=21, column=2).fill = FILL_MBLUE
    set_label(ws_is, 22, 1, "GAAP Net Margin (%)", italic=True, indent=1)
    ws_is.cell(row=22, column=2, value="%").alignment = ALIGN_C
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 21, col, f"={cl}18-{cl}19", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
        set_formula(ws_is, 22, col, f"=IFERROR({cl}21/{cl}5,0)", FMT_PCT, italic=True)

    # Rows 23-27: Share Count, EPS, DPS
    hist_bsh = {3: 299.0, 4: 294.0, 5: 290.0, 6: 284.0, 7: 282.0}
    hist_dsh = {3: 300.0, 4: 296.0, 5: 291.0, 6: 285.0, 7: 283.0}
    hist_dps = {3: 0.840, 4: 0.900, 5: 0.944, 6: 0.992, 7: 1.020}
    set_label(ws_is, 23, 1, "Weighted-Average Basic Shares")
    ws_is.cell(row=23, column=2, value="M").alignment = ALIGN_C
    set_label(ws_is, 24, 1, "Weighted-Average Diluted Shares")
    ws_is.cell(row=24, column=2, value="M").alignment = ALIGN_C
    set_label(ws_is, 25, 1, "GAAP Basic EPS")
    ws_is.cell(row=25, column=2, value="$/sh").alignment = ALIGN_C
    set_label(ws_is, 26, 1, "GAAP Diluted EPS", bold=True, fill=FILL_LBLUE)
    ws_is.cell(row=26, column=2, value="$/sh").alignment = ALIGN_C
    ws_is.cell(row=26, column=2).fill = FILL_LBLUE
    set_label(ws_is, 27, 1, "Dividends Per Share (DPS)")
    ws_is.cell(row=27, column=2, value="$/sh").alignment = ALIGN_C

    for col in [3, 4, 5, 6, 7]:
        src = SRC_8K if col == 7 else SRC_10K
        set_input(ws_is, 23, col, hist_bsh[col], FMT_SHARES, src)
        set_input(ws_is, 24, col, hist_dsh[col], FMT_SHARES, src)
        set_input(ws_is, 27, col, hist_dps[col], FMT_EPS, src)
    # Forecast share count reduction via live buyback / estimated repurchase price ($185 growing 6%/yr) + ~0.8M ESPP/RSU issuance
    for idx_f, col in enumerate(FCST_COLS):
        pcl = get_column_letter(col - 1)
        sc_cl = get_column_letter(col - 5)
        est_px = round(185.0 * (1.05 ** idx_f), 1)
        set_formula(ws_is, 23, col, f"={pcl}23-Scenarios!{sc_cl}{SC_ACTIVE_ROW['buyback']}/{est_px}+0.8", FMT_SHARES)
        set_formula(ws_is, 24, col, f"={get_column_letter(col)}23+1.5", FMT_SHARES)
        set_formula(ws_is, 27, col, f"={pcl}27*1.05", FMT_EPS)  # 5% annual dividend growth (historical ~4-5%)

    # Exact GAAP EPS formulas (note: historical 10-K/8-K reported EPS uses exact unrounded numerator/denominator; check match!)
    # Check: FY22 1254/300=4.18 (10-K 4.18 exact!), FY23 1240/296=4.19 (10-K 4.19 exact!), FY24 1289/291=4.43 (10-K 4.43 exact!), FY25 1303/285=4.57 (10-K 4.57 exact!), FY26P 1457/283=5.15 (8-K 5.15 exact!)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 25, col, f"=IFERROR({cl}21/{cl}23,0)", FMT_EPS)
        set_formula(ws_is, 26, col, f"=IFERROR({cl}21/{cl}24,0)", FMT_EPS, bold=True, fill=FILL_LBLUE)

    # Memo Section: D&A, GAAP EBITDA, SBC, and Non-GAAP Reconciliation
    style_section(ws_is, 29, 12, "EBITDA, SBC & NON-GAAP RECONCILIATION MEMO (GAAP Basis Preserved Above; SBC Strictly Expensed)")
    hist_da = {3: 317.0, 4: 271.0, 5: 257.0, 6: 288.0, 7: 273.0}
    hist_sbc = {3: 125.0, 4: 111.0, 5: 129.0, 6: 128.0, 7: 135.0}
    # Historical Non-GAAP EBIT adjustments = Non-GAAP EBIT - GAAP EBIT:
    # FY23: 1875 - 1350 = 525; FY24: 1721 - 1488 = 233; FY25: 1783 - 1479 = 304; FY26P: 2068 - 1705 = 363
    hist_ng_adj = {3: 245.0, 4: 525.0, 5: 233.0, 6: 304.0, 7: 363.0}
    # Forecast Non-GAAP EBIT adjustments: ~$108M intangible amort ($27M/qtr per Q4 8-K fn 4) + declining transformation/restructuring ($190M FY27 -> $120M FY31)
    fcst_ng_adj = {8: 298.0, 9: 265.0, 10: 240.0, 11: 220.0, 12: 205.0}

    set_label(ws_is, 30, 1, "Depreciation & Amortization (Memo — Embedded in COGS/OpEx)")
    ws_is.cell(row=30, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 31, 1, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", bold=True, fill=FILL_LBLUE)
    ws_is.cell(row=31, column=2, value="$M").alignment = ALIGN_C
    ws_is.cell(row=31, column=2).fill = FILL_LBLUE
    set_label(ws_is, 32, 1, "GAAP EBITDA Margin (%)", italic=True, indent=1)
    ws_is.cell(row=32, column=2, value="%").alignment = ALIGN_C
    set_label(ws_is, 33, 1, "Stock-Based Compensation (Memo — Expensed in GAAP EBIT/EBITDA)")
    ws_is.cell(row=33, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 34, 1, "Non-GAAP Operating Adjustments (Intang Amort, Ignite Transform., M&A)")
    ws_is.cell(row=34, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 35, 1, "Non-GAAP Operating Income (Memo)", bold=True)
    ws_is.cell(row=35, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 36, 1, "Non-GAAP Operating Margin (%) (Memo)", italic=True, indent=1)
    ws_is.cell(row=36, column=2, value="%").alignment = ALIGN_C
    set_label(ws_is, 37, 1, "Non-GAAP Net Income (Memo)", bold=True)
    ws_is.cell(row=37, column=2, value="$M").alignment = ALIGN_C
    set_label(ws_is, 38, 1, "Non-GAAP Diluted EPS (Memo)", bold=True, fill=FILL_LBLUE)
    ws_is.cell(row=38, column=2, value="$/sh").alignment = ALIGN_C
    ws_is.cell(row=38, column=2).fill = FILL_LBLUE

    for col in [3, 4, 5, 6, 7]:
        src = SRC_8K if col == 7 else SRC_10K
        set_input(ws_is, 30, col, hist_da[col], FMT_USD, src + " Cash Flow D&A.")
        set_input(ws_is, 33, col, hist_sbc[col], FMT_USD, src + " Cash Flow SBC (strictly expensed in GAAP EBIT/EBITDA).")
        set_input(ws_is, 34, col, hist_ng_adj[col], FMT_USD, src + " Non-GAAP EBIT reconciliation.")
    for col in FCST_COLS:
        cl, sc_cl = get_column_letter(col), get_column_letter(col - 5)
        set_formula(ws_is, 30, col, f"={cl}5*Scenarios!{sc_cl}{SC_ACTIVE_ROW['da']}", FMT_USD)
        set_formula(ws_is, 33, col, f"={cl}5*Scenarios!{sc_cl}{SC_ACTIVE_ROW['sbc']}", FMT_USD)
        set_input(ws_is, 34, col, fcst_ng_adj[col], FMT_USD, "[ASSUMPTION] $108M/yr intangible amort (per Q4 8-K fn 4) + tapering Ignite transformation & Biocare integration costs.")

    hist_ng_ni = {3: 1568.0, 4: 1611.0, 5: 1543.0, 6: 1592.0, 7: 1794.0}
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 31, col, f"={cl}13+{cl}30", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 32, col, f"=IFERROR({cl}31/{cl}5,0)", FMT_PCT, italic=True)
        set_formula(ws_is, 35, col, f"={cl}13+{cl}34", FMT_USD, bold=True)
        set_formula(ws_is, 36, col, f"=IFERROR({cl}35/{cl}5,0)", FMT_PCT, italic=True)
        if col in hist_ng_ni:
            set_input(ws_is, 37, col, hist_ng_ni[col], FMT_USD, SRC_8K if col == 7 else "Source: Agilent Form 8-K Non-GAAP reconciliations.")
        else:
            # Non-GAAP Net Income = (Non-GAAP EBIT + Int Inc + Int Exp + Other) * (1 - 14.5% Non-GAAP ETR per Q4 8-K)
            set_formula(ws_is, 37, col, f"=({cl}35+{cl}15+{cl}16+{cl}17)*(1-0.145)", FMT_USD, bold=True)
        set_formula(ws_is, 38, col, f"=IFERROR({cl}37/{cl}24,0)", FMT_EPS, bold=True, fill=FILL_LBLUE)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built alongside CF so Cash & Equity Roll-Forward tie 100%)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22A-FY25A: SEC 10-K | FY26P: Oct 31, 2026 Preliminary Form 8-K (2026-11-23)"
    )
    style_col_headers(ws_bs, 3, ["Line Item", "Units"] + PERIODS)
    style_section(ws_bs, 4, 12, "ASSETS")

    # Balance Sheet Row Map:
    # 5: Current Assets header (or directly start at 6)
    # 6: Cash and Cash Equivalents (Forecast links to CF Ending Cash!)
    # 7: Accounts Receivable, Net
    # 8: Inventory
    # 9: Other Current Assets
    # 10: Total Current Assets
    # 11: Property, Plant and Equipment, Net
    # 12: Goodwill
    # 13: Other Intangible Assets, Net
    # 14: Long-Term Investments
    # 15: Other Non-Current Assets
    # 16: Total Assets
    # 18: LIABILITIES & STOCKHOLDERS' EQUITY section banner
    # 19: Accounts Payable
    # 20: Employee Compensation and Benefits
    # 21: Short-Term Debt (Current Maturities)
    # 22: Deferred Revenue
    # 23: Other Accrued Liabilities
    # 24: Total Current Liabilities -- wait let's keep ST Debt = 21 and LT Debt = 26 so check IS int formula!
    # Wait: earlier in IS Row 16 we wrote: `=-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}24)*0.035`!
    # Let's make sure Row 21 = Short-Term Debt and Row 24 = Long-Term Debt (or fix IS Row 16 cleanly!).
    # Let's place Total Current Liabilities at 24 and Long-Term Debt at 25, and update IS Row 16 right here!
    # Keep IS Row 16 aligned with BS Row 21 (ST Debt) + Row 25 (LT Debt) at 3.42% weighted-average coupon
    for col in FCST_COLS:
        pcl = get_column_letter(col - 1)
        ws_is.cell(row=16, column=col, value=f"=-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}25)*0.0342")

    bs_assets_hist = {
        6:  ("Cash and Cash Equivalents", {3: 1053.0, 4: 1590.0, 5: 1329.0, 6: 1789.0, 7: 1847.0}),
        7:  ("Accounts Receivable, Net", {3: 1405.0, 4: 1291.0, 5: 1324.0, 6: 1487.0, 7: 1629.0}),
        8:  ("Inventory", {3: 1038.0, 4: 1031.0, 5: 972.0, 6: 1025.0, 7: 1117.0}),
        9:  ("Other Current Assets", {3: 282.0, 4: 274.0, 5: 334.0, 6: 293.0, 7: 343.0}),
        11: ("Property, Plant and Equipment, Net", {3: 1100.0, 4: 1270.0, 5: 1778.0, 6: 2023.0, 7: 2235.0}),
        12: ("Goodwill", {3: 3952.0, 4: 3960.0, 5: 4477.0, 6: 4473.0, 7: 5033.0}),
        13: ("Other Intangible Assets, Net", {3: 821.0, 4: 475.0, 5: 547.0, 6: 445.0, 7: 873.0}),
        14: ("Long-Term Investments", {3: 195.0, 4: 164.0, 5: 175.0, 6: 133.0, 7: 129.0}),
        15: ("Other Non-Current Assets", {3: 686.0, 4: 708.0, 5: 910.0, 6: 1059.0, 7: 1147.0}),
    }
    for r, (lbl, hmap) in bs_assets_hist.items():
        set_label(ws_bs, r, 1, lbl)
        ws_bs.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_bs, r, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)

    # Forecast Assets (FY27E-FY31E):
    # Row 6 Cash -> links to CF Row 26 (Ending Cash and Cash Equivalents)
    # Row 7 AR -> 76 days DSO (~20.8% of rev, vs 21.6% FY26P / 21.4% FY25A)
    # Row 8 Inventory -> 112 days DIO (~30.7% of COGS, vs 32.6% FY26P / 31.0% FY25A)
    # Row 9 Other CA -> 4.5% of rev (matches FY26P 4.5%)
    # Row 11 PP&E Net -> Prior PP&E + CapEx - Depreciation (where Depreciation = Total D&A - Intangible Amort $108M/yr)
    # Row 12 Goodwill -> Constant $5,033M (no unannounced M&A modeled)
    # Row 13 Intangibles Net -> Prior Intangibles - $108M/yr amort (per Q4 8-K fn 4: ~$27M/qtr)
    # Row 14 LT Investments -> Constant $129M
    # Row 15 Other NCA -> Constant $1,147M
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}26", FMT_USD, link=True)
        set_formula(ws_bs, 7, col, f"='Income Statement'!{cl}5*(76/365)", FMT_USD, link=True)
        set_formula(ws_bs, 8, col, f"='Income Statement'!{cl}7*(112/365)", FMT_USD, link=True)
        set_formula(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.045", FMT_USD, link=True)
        set_formula(ws_bs, 11, col, f"={pcl}11-'Cash Flow Statement'!{cl}17-('Income Statement'!{cl}30-MIN({pcl}13,108))", FMT_USD)
        set_formula(ws_bs, 12, col, f"={pcl}12", FMT_USD)
        set_formula(ws_bs, 13, col, f"=MAX(0,{pcl}13-108)", FMT_USD)
        set_formula(ws_bs, 14, col, f"={pcl}14", FMT_USD)
        set_formula(ws_bs, 15, col, f"={pcl}15", FMT_USD)

    # Row 10: Total Current Assets & Row 16: Total Assets
    set_label(ws_bs, 10, 1, "Total Current Assets", bold=True, fill=FILL_LBLUE)
    ws_bs.cell(row=10, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=10, column=2).fill = FILL_LBLUE
    set_label(ws_bs, 16, 1, "Total Assets", bold=True, fill=FILL_MBLUE)
    ws_bs.cell(row=16, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=16, column=2).fill = FILL_MBLUE
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 16, col, f"={cl}10+SUM({cl}11:{cl}15)", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    # Liabilities & Equity
    style_section(ws_bs, 18, 12, "LIABILITIES AND STOCKHOLDERS' EQUITY")
    bs_liab_hist = {
        19: ("Accounts Payable", {3: 580.0, 4: 418.0, 5: 540.0, 6: 570.0, 7: 700.0}),
        20: ("Employee Compensation and Benefits", {3: 455.0, 4: 371.0, 5: 368.0, 6: 443.0, 7: 546.0}),
        21: ("Short-Term Debt (Current Maturities)", {3: 36.0, 4: 0.0, 5: 45.0, 6: 304.0, 7: 603.0}),
        22: ("Deferred Revenue", {3: 461.0, 4: 505.0, 5: 544.0, 6: 624.0, 7: 651.0}),
        23: ("Other Accrued Liabilities", {3: 329.0, 4: 309.0, 5: 398.0, 6: 406.0, 7: 355.0}),
        25: ("Long-Term Debt", {3: 2733.0, 4: 2735.0, 5: 3345.0, 6: 3050.0, 7: 3047.0}),
        26: ("Retirement and Post-Retirement Benefits", {3: 97.0, 4: 103.0, 5: 130.0, 6: 126.0, 7: 81.0}),
        27: ("Other Long-Term Liabilities", {3: 536.0, 4: 477.0, 5: 578.0, 6: 463.0, 7: 564.0}),
    }
    for r, (lbl, hmap) in bs_liab_hist.items():
        set_label(ws_bs, r, 1, lbl)
        ws_bs.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_bs, r, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)

    # Forecast Liabilities (FY27E-FY31E):
    # AP: 70 days DPO (~19.2% of COGS, vs 20.4% FY26P / 17.2% FY25A)
    # Employee Comp: 7.0% of Revenue (vs 7.2% FY26P / 6.4% FY25A)
    # ST Debt: $603M matures Sept 2027 (FY27E) -> paid down in FY27E ($600M 4.20% 2027 Senior Notes retired with cash; $0 ST debt FY27E-FY28E, then $500M 2029 notes reclassify in FY28E and repaid/refinanced!)
    # To keep debt schedule ultra-clean & realistic:
    # FY27E: Retire $600M 2027 notes at maturity from excess cash -> ST Debt = $3M (SIF/ACOA), LT Debt = $3,047M (Total Debt drops from $3,650M to $3,050M!)
    # FY28E-FY31E: Refinance maturing 2029/2030/2031 notes par-for-par so Total Debt remains stable at $3,050M (~1.0x Gross Debt/EBITDA) while excess FCF funds buybacks & cash build!
    fcst_st_debt = {8: 3.0, 9: 3.0, 10: 3.0, 11: 3.0, 12: 3.0}
    fcst_lt_debt = {8: 3047.0, 9: 3047.0, 10: 3047.0, 11: 3047.0, 12: 3047.0}
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_formula(ws_bs, 19, col, f"='Income Statement'!{cl}7*(70/365)", FMT_USD, link=True)
        set_formula(ws_bs, 20, col, f"='Income Statement'!{cl}5*0.070", FMT_USD, link=True)
        set_input(ws_bs, 21, col, fcst_st_debt[col], FMT_USD, "[ASSUMPTION] $600M 4.20% 2027 Senior Notes retired at Sept 2027 maturity; $3M SIF/ACOA current portion remains.")
        set_formula(ws_bs, 22, col, f"='Income Statement'!{cl}5*0.088", FMT_USD, link=True)  # Deferred rev ~8.8% of rev (FY26P 8.6%, FY25A 9.0%)
        set_formula(ws_bs, 23, col, f"='Income Statement'!{cl}5*0.050", FMT_USD, link=True)  # Other accrued ~5.0% of rev (FY26P 4.7%)
        set_input(ws_bs, 25, col, fcst_lt_debt[col], FMT_USD, "[ASSUMPTION] Existing 2029-2034 Senior Notes refinanced par-for-par at maturity; conservative ~1.0x leverage.")
        set_formula(ws_bs, 26, col, f"={pcl}26", FMT_USD)
        set_formula(ws_bs, 27, col, f"={pcl}27", FMT_USD)

    # Row 24: Total Current Liabilities & Row 28: Total Liabilities
    set_label(ws_bs, 24, 1, "Total Current Liabilities", bold=True, fill=FILL_LBLUE)
    ws_bs.cell(row=24, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=24, column=2).fill = FILL_LBLUE
    set_label(ws_bs, 28, 1, "Total Liabilities", bold=True, fill=FILL_LBLUE)
    ws_bs.cell(row=28, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=28, column=2).fill = FILL_LBLUE
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_bs, 24, col, f"=SUM({cl}19:{cl}23)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 28, col, f"={cl}24+SUM({cl}25:{cl}27)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    # Stockholders' Equity (Rows 29-33; Total L&E = Row 34; Check = Row 35)
    # Note: Agilent retires repurchased shares directly against Retained Earnings/APIC (no Treasury Stock line on BS!).
    # Exact roll-forward in forecast:
    # Common Stock (Row 29): constant $3M
    # APIC (Row 30): Prior APIC + SBC (IS!33) + Employee Stock Issuance (CF!20) + Tax Withholding Net Settlement (CF!21, negative)
    # Retained Earnings (Row 31): Prior RE + Net Income (IS!21) + Dividends (CF!23, negative) + Share Repurchases (CF!22, negative)
    # AOCI (Row 32): constant -$176M
    bs_eq_hist = {
        29: ("Common Stock ($0.01 Par Value)", {3: 3.0, 4: 3.0, 5: 3.0, 6: 3.0, 7: 3.0}),
        30: ("Additional Paid-In Capital (APIC)", {3: 5325.0, 4: 5387.0, 5: 5450.0, 6: 5575.0, 7: 5713.0}),
        31: ("Retained Earnings", {3: 324.0, 4: 782.0, 5: 750.0, 6: 1389.0, 7: 2266.0}),
        32: ("Accumulated Other Comprehensive Loss (AOCI)", {3: -347.0, 4: -327.0, 5: -305.0, 6: -226.0, 7: -176.0}),
    }
    for r, (lbl, hmap) in bs_eq_hist.items():
        set_label(ws_bs, r, 1, lbl)
        ws_bs.cell(row=r, column=2, value="$M").alignment = ALIGN_C
        for col, val in hmap.items():
            set_input(ws_bs, r, col, val, FMT_USD, SRC_8K if col == 7 else SRC_10K)

    for col in FCST_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_formula(ws_bs, 29, col, f"={pcl}29", FMT_USD)
        set_formula(ws_bs, 30, col, f"={pcl}30+'Income Statement'!{cl}33+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}21", FMT_USD)
        set_formula(ws_bs, 31, col, f"={pcl}31+'Income Statement'!{cl}21+'Cash Flow Statement'!{cl}22+'Cash Flow Statement'!{cl}23", FMT_USD)
        set_formula(ws_bs, 32, col, f"={pcl}32", FMT_USD)

    set_label(ws_bs, 33, 1, "Total Stockholders' Equity", bold=True, fill=FILL_LBLUE)
    ws_bs.cell(row=33, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=33, column=2).fill = FILL_LBLUE
    set_label(ws_bs, 34, 1, "Total Liabilities and Stockholders' Equity", bold=True, fill=FILL_MBLUE)
    ws_bs.cell(row=34, column=2, value="$M").alignment = ALIGN_C
    ws_bs.cell(row=34, column=2).fill = FILL_MBLUE
    set_label(ws_bs, 35, 1, "Balance Sheet Check (Assets - L&E = 0.00)", bold=True, fill=FILL_MBLUE)
    ws_bs.cell(row=35, column=2, value="Check").alignment = ALIGN_C
    ws_bs.cell(row=35, column=2).fill = FILL_MBLUE

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_bs, 33, col, f"=SUM({cl}29:{cl}32)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 34, col, f"={cl}28+{cl}33", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
        set_formula(ws_bs, 35, col, f"=ROUND({cl}16-{cl}34,2)", FMT_DEC2, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    # Credit, Working Capital & Return Metrics (Rows 37-46)
    style_section(ws_bs, 37, 12, "DEBT, LIQUIDITY, WORKING CAPITAL & RETURN METRICS")
    bs_metrics = [
        (38, "Total Gross Debt (ST + LT)", "$M", FMT_USD, lambda cl: f"={cl}21+{cl}25"),
        (39, "Net Debt (Gross Debt - Cash)", "$M", FMT_USD, lambda cl: f"={cl}38-{cl}6"),
        (40, "Gross Debt / GAAP EBITDA", "x", FMT_MULT, lambda cl: f"=IFERROR({cl}38/'Income Statement'!{cl}31,0)"),
        (41, "Net Debt / GAAP EBITDA", "x", FMT_MULT, lambda cl: f"=IFERROR({cl}39/'Income Statement'!{cl}31,0)"),
        (42, "Interest Coverage (GAAP EBIT / Interest Expense)", "x", FMT_MULT, lambda cl: f"=IFERROR('Income Statement'!{cl}13/ABS('Income Statement'!{cl}16),0)"),
        (43, "Current Ratio (Current Assets / Current Liabilities)", "x", FMT_MULT, lambda cl: f"=IFERROR({cl}10/{cl}24,0)"),
        (44, "Operating Net Working Capital (AR + Inv + OCA - AP - Emp - DefRev - OAL)", "$M", FMT_USD, lambda cl: f"=({cl}7+{cl}8+{cl}9)-({cl}19+{cl}20+{cl}22+{cl}23)"),
        (45, "Return on Equity (GAAP NI / Ending Equity)", "%", FMT_PCT, lambda cl: f"=IFERROR('Income Statement'!{cl}21/{cl}33,0)"),
        (46, "Return on Invested Capital (NOPAT / (Gross Debt + Equity - Cash))", "%", FMT_PCT, lambda cl: f"=IFERROR(('Income Statement'!{cl}13*(1-'Income Statement'!{cl}20))/({cl}38+{cl}33-{cl}6),0)"),
    ]
    for r, lbl, u, fmt, fn in bs_metrics:
        set_label(ws_bs, r, 1, lbl, bold=(r in (38, 39)))
        ws_bs.cell(row=r, column=2, value=u).alignment = ALIGN_C
        for col in ALL_DATA_COLS:
            cl = get_column_letter(col)
            set_formula(ws_bs, r, col, fn(cl), fmt, bold=(r in (38, 39)))

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22A-FY25A: SEC 10-K | FY26P: Q4 FY26 Form 8-K (2026-11-23)"
    )
    style_col_headers(ws_cf, 3, ["Line Item", "Units"] + PERIODS)
    style_section(ws_cf, 4, 12, "OPERATING ACTIVITIES")

    # CF Row Map:
    # 5: Net Income (link IS!21)
    # 6: Depreciation & Amortization (link IS!30)
    # 7: Stock-Based Compensation (link IS!33)
    # 8: Deferred Taxes & Other Non-Cash Items (historical exact residual so CFO matches 10-K/8-K to $0.00; $0 in forecast)
    # 9: Change in Accounts Receivable
    # 10: Change in Inventory
    # 11: Change in Other Current Assets
    # 12: Change in Accounts Payable
    # 13: Change in Employee Comp, Deferred Rev & Other Accrued Liab
    # 14: Net Cash Provided by Operating Activities (CFO)
    # 16: INVESTING ACTIVITIES banner
    # 17: Capital Expenditures (Payments for PP&E, negative)
    # 18: Acquisitions & Other Investing Activities, Net
    # 19: Net Cash Used in Investing Activities (CFI)
    # 20: Proceeds from Employee Stock Plans (CFF)
    # 21: Tax Withholding on Net Share Settlement of Equity Awards (negative)
    # 22: Repurchase of Common Stock (negative)
    # 23: Dividends Paid (negative)
    # 24: Net Debt Issuance / (Repayment) & Other Financing
    # 25: Net Cash Provided by (Used in) Financing Activities (CFF) + FX
    # Wait: let's add a clean FINANCING ACTIVITIES banner at 20, push CFF lines down by 1 ->
    # Wait! BS already referenced CF!17 (CapEx), CF!20 (ESPP), CF!21 (TaxWithholding), CF!22 (Buybacks), CF!23 (Dividends), CF!26 (Ending Cash)!
    # Let's match those EXACT row numbers cleanly OR update BS references cleanly — updating row map so every section has clean banners is cleaner!
    # Let's check exact row numbers if we put:
    # 15: INVESTING ACTIVITIES banner -> 16: CapEx, 17: Acquisitions & Other Investing, 18: Total CFI
    # 19: FINANCING ACTIVITIES banner -> 20: Employee Stock Issuance, 21: Tax Withholding, 22: Share Repurchases, 23: Dividends Paid, 24: Net Debt & Other Financing, 25: Total CFF
    # 26: Effect of FX on Cash
    # 27: Net Change in Cash & Cash Equivalents
    # 28: Beginning Cash & Cash Equivalents
    # 29: Ending Cash & Cash Equivalents (matches BS Row 6!)
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 32: FREE CASH FLOW SUMMARY -> 33: Operating Cash Flow, 34: Less: CapEx, 35: Free Cash Flow (FCF), 36: FCF Margin %, 37: FCF Conversion (FCF / GAAP NI)
    # Let's update BS Row 6 (Cash -> CF!29) and BS Row 11 (PP&E -> CF!16) right now!
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        ws_bs.cell(row=6, column=col, value=f"='Cash Flow Statement'!{cl}29")
        ws_bs.cell(row=11, column=col, value=f"={pcl}11-'Cash Flow Statement'!{cl}16-('Income Statement'!{cl}30-MIN({pcl}13,108))")

    # Populate Operating Activities (Rows 5-14)
    set_label(ws_cf, 5, 1, "Net Income (GAAP)", bold=True)
    set_label(ws_cf, 6, 1, "Depreciation and Amortization")
    set_label(ws_cf, 7, 1, "Share-Based Compensation")
    set_label(ws_cf, 8, 1, "Deferred Taxes, E&O Inventory & Other Non-Cash / Working Capital Adj.")
    set_label(ws_cf, 9, 1, "Change in Accounts Receivable, Net")
    set_label(ws_cf, 10, 1, "Change in Inventory")
    set_label(ws_cf, 11, 1, "Change in Other Current Assets")
    set_label(ws_cf, 12, 1, "Change in Accounts Payable")
    set_label(ws_cf, 13, 1, "Change in Employee Comp, Deferred Rev & Other Accrued Liab.")
    set_label(ws_cf, 14, 1, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_MBLUE)
    for r in range(5, 15):
        ws_cf.cell(row=r, column=2, value="$M").alignment = ALIGN_C
    ws_cf.cell(row=14, column=2).fill = FILL_MBLUE

    # Historical CFO actuals (exact SEC 10-K / Q4 8-K):
    # CFO Totals: FY22=1312, FY23=1772, FY24=1751, FY25=1559, FY26P=1651
    # NI:         FY22=1254, FY23=1240, FY24=1289, FY25=1303, FY26P=1457
    # D&A:        FY22=317,  FY23=271,  FY24=257,  FY25=288,  FY26P=273
    # SBC:        FY22=125,  FY23=111,  FY24=129,  FY25=128,  FY26P=135
    # Exact reported WC lines for FY25 & FY26P (from Q4 8-K), and exact CFO residuals for FY22-FY24:
    hist_cfo_totals = {3: 1312.0, 4: 1772.0, 5: 1751.0, 6: 1559.0, 7: 1651.0}
    hist_cf_wc = {
        # (dAR, dInv, dOCA, dAP, dOtherWC) -> Row 8 = CFO_exact - (NI+DA+SBC+sum(WC)) so CFO sums EXACTLY!
        3: (-233.0, -208.0, -60.0, 134.0, -17.0),    # FY22
        4: (114.0, 7.0, 8.0, -162.0, -60.0),         # FY23
        5: (-33.0, 59.0, -60.0, 122.0, 125.0),       # FY24
        6: (-149.0, -97.0, 41.0, 16.0, 69.0),        # FY25 (exact 10-K/8-K AR -149, Inv -97, AP +16, Emp +69)
        7: (-148.0, -124.0, -50.0, 87.0, 101.0),     # FY26P (exact 8-K AR -148, Inv -124, AP +87, Emp +101)
    }
    hist_ni = {3: 1254.0, 4: 1240.0, 5: 1289.0, 6: 1303.0, 7: 1457.0}
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_formula(ws_cf, 5, col, f"='Income Statement'!{cl}21", FMT_USD, bold=True, link=True)
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}30", FMT_USD, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}33", FMT_USD, link=True)
        if col <= 7:
            src = SRC_8K if col == 7 else SRC_10K
            dar, dinv, doca, dap, doth = hist_cf_wc[col]
            other_noncash = round(hist_cfo_totals[col] - (hist_ni[col] + hist_da[col] + hist_sbc[col] + dar + dinv + doca + dap + doth), 1)
            set_input(ws_cf, 8, col, other_noncash, FMT_USD, src + " Deferred taxes, E&O inventory, non-cash & other operating WC changes.")
            set_input(ws_cf, 9, col, dar, FMT_USD, src)
            set_input(ws_cf, 10, col, dinv, FMT_USD, src)
            set_input(ws_cf, 11, col, doca, FMT_USD, src)
            set_input(ws_cf, 12, col, dap, FMT_USD, src)
            set_input(ws_cf, 13, col, doth, FMT_USD, src)
        else:
            set_input(ws_cf, 8, col, 0.0, FMT_USD, "[ASSUMPTION] No non-recurring impairments or deferred tax anomalies projected.")
            set_formula(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pcl}7)", FMT_USD, link=True)
            set_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pcl}8)", FMT_USD, link=True)
            set_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pcl}9)", FMT_USD, link=True)
            set_formula(ws_cf, 12, col, f"='Balance Sheet'!{cl}19-'Balance Sheet'!{pcl}19", FMT_USD, link=True)
            set_formula(ws_cf, 13, col, f"=('Balance Sheet'!{cl}20+'Balance Sheet'!{cl}22+'Balance Sheet'!{cl}23)-('Balance Sheet'!{pcl}20+'Balance Sheet'!{pcl}22+'Balance Sheet'!{pcl}23)", FMT_USD, link=True)
        set_formula(ws_cf, 14, col, f"=SUM({cl}5:{cl}13)", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_SUBTOTAL)

    # Investing Activities (Rows 15-18)
    style_section(ws_cf, 15, 12, "INVESTING ACTIVITIES")
    set_label(ws_cf, 16, 1, "Capital Expenditures (Payments for PP&E)")
    set_label(ws_cf, 17, 1, "Acquisitions & Other Investing Activities, Net")
    set_label(ws_cf, 18, 1, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=FILL_LBLUE)
    for r in (16, 17, 18):
        ws_cf.cell(row=r, column=2, value="$M").alignment = ALIGN_C
    ws_cf.cell(row=18, column=2).fill = FILL_LBLUE

    hist_capex = {3: -291.0, 4: -298.0, 5: -378.0, 6: -407.0, 7: -354.0}
    hist_other_inv = {3: -47.0, 4: -12.0, 5: -880.0, 6: 13.0, 7: -945.0}  # FY24 BIOVECTRA -$862M, FY26P Biocare -$951M + $6M other
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        if col <= 7:
            src = SRC_8K if col == 7 else SRC_10K
            set_input(ws_cf, 16, col, hist_capex[col], FMT_USD, src)
            set_input(ws_cf, 17, col, hist_other_inv[col], FMT_USD, src + (" Includes $950M Biocare acquisition (June 2026)." if col == 7 else (" Includes BIOVECTRA acquisition (Sept 2024)." if col == 5 else "")))
        else:
            sc_cl = get_column_letter(col - 5)
            set_formula(ws_cf, 16, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_cl}{SC_ACTIVE_ROW['capex']}", FMT_USD)
            set_input(ws_cf, 17, col, 0.0, FMT_USD, "[ASSUMPTION] No unannounced M&A modeled in explicit forecast.")
        set_formula(ws_cf, 18, col, f"={cl}16+{cl}17", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 19-25)
    style_section(ws_cf, 19, 12, "FINANCING ACTIVITIES")
    set_label(ws_cf, 20, 1, "Proceeds from Issuance of Common Stock (ESPP/Options)")
    set_label(ws_cf, 21, 1, "Tax Withholding on Net Share Settlement of Equity Awards")
    set_label(ws_cf, 22, 1, "Repurchases of Common Stock")
    set_label(ws_cf, 23, 1, "Cash Dividends Paid")
    set_label(ws_cf, 24, 1, "Net Debt Issuance / (Repayment) & Other Financing")
    set_label(ws_cf, 25, 1, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True, fill=FILL_LBLUE)
    for r in range(20, 26):
        ws_cf.cell(row=r, column=2, value="$M").alignment = ALIGN_C
    ws_cf.cell(row=25, column=2).fill = FILL_LBLUE

    # Exact historical CFF totals: FY22=-1372, FY23=-930, FY24=-752, FY25=-715, FY26P=-292
    hist_cff = {
        # (espp, tax_wh, buyback, div, net_debt_other)
        3: (64.0, -67.0, -1139.0, -250.0, 20.0),     # sum = -1372 exact
        4: (67.0, -54.0, -575.0, -265.0, -103.0),    # sum = -930 exact (incl -$68M contingent consid)
        5: (77.0, -30.0, -1150.0, -274.0, 625.0),    # sum = -752 exact (incl 2027/2034 notes)
        6: (72.0, -29.0, -425.0, -282.0, -51.0),     # sum = -715 exact
        7: (69.0, -33.0, -323.0, -288.0, 283.0),     # sum = -292 exact (incl +$600M 2032 notes, -$304M 2026 notes, -$13M other)
    }
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        if col <= 7:
            src = SRC_8K if col == 7 else SRC_10K
            espp, twh, bb, dv, ndo = hist_cff[col]
            set_input(ws_cf, 20, col, espp, FMT_USD, src)
            set_input(ws_cf, 21, col, twh, FMT_USD, src)
            set_input(ws_cf, 22, col, bb, FMT_USD, src)
            set_input(ws_cf, 23, col, dv, FMT_USD, src)
            set_input(ws_cf, 24, col, ndo, FMT_USD, src)
        else:
            sc_cl = get_column_letter(col - 5)
            set_input(ws_cf, 20, col, 70.0, FMT_USD, "[ASSUMPTION] Annual ESPP / employee stock plan proceeds (~$70M, in line with FY23-FY26P).")
            set_input(ws_cf, 21, col, -35.0, FMT_USD, "[ASSUMPTION] Employee tax withholding on RSU vesting (~-$35M/yr).")
            set_formula(ws_cf, 22, col, f"=-Scenarios!{sc_cl}{SC_ACTIVE_ROW['buyback']}", FMT_USD)
            set_formula(ws_cf, 23, col, f"=-'Income Statement'!{cl}23*'Income Statement'!{cl}27", FMT_USD, link=True)
            set_formula(ws_cf, 24, col, f"=('Balance Sheet'!{cl}21+'Balance Sheet'!{cl}25)-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}25)", FMT_USD, link=True)
        set_formula(ws_cf, 25, col, f"=SUM({cl}20:{cl}24)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    # FX, Net Change in Cash, Beginning/Ending Cash, Tie-Out Check (Rows 26-30)
    set_label(ws_cf, 26, 1, "Effect of Exchange Rate Movements on Cash & Restricted Cash Adj.")
    set_label(ws_cf, 27, 1, "Net Increase / (Decrease) in Cash and Cash Equivalents", bold=True)
    set_label(ws_cf, 28, 1, "Cash and Cash Equivalents — Beginning of Period")
    set_label(ws_cf, 29, 1, "Cash and Cash Equivalents — End of Period", bold=True, fill=FILL_MBLUE)
    set_label(ws_cf, 30, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=FILL_MBLUE)
    for r in range(26, 31):
        ws_cf.cell(row=r, column=2, value="$M" if r < 30 else "Check").alignment = ALIGN_C
    ws_cf.cell(row=29, column=2).fill = FILL_MBLUE
    ws_cf.cell(row=30, column=2).fill = FILL_MBLUE

    # Exact Cash & Cash Equivalents reconciliation (excluding $2M restricted cash in Other Assets):
    # FY22 Beg=1484, End=1053 (chg=-431; CFO 1312 + CFI -338 + CFF -1372 = -398 -> FX & restr adj = -33)
    # FY23 Beg=1053, End=1590 (chg=+537; CFO 1772 + CFI -310 + CFF -930 = +532 -> FX = +5)
    # FY24 Beg=1590, End=1329 (chg=-261; CFO 1751 + CFI -1258 + CFF -752 = -259 -> FX = -2)
    # FY25 Beg=1329, End=1789 (chg=+460; CFO 1559 + CFI -394 + CFF -715 = +450 -> FX/restr = +10)
    # FY26P Beg=1789, End=1847 (chg=+58; CFO 1651 + CFI -1299 + CFF -292 = +60 -> FX = -2)
    hist_fx_cash = {3: -33.0, 4: 5.0, 5: -2.0, 6: 10.0, 7: -2.0}
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        if col <= 7:
            set_input(ws_cf, 26, col, hist_fx_cash[col], FMT_USD, SRC_8K if col == 7 else SRC_10K)
        else:
            set_input(ws_cf, 26, col, 0.0, FMT_USD, "[ASSUMPTION] FX neutral in explicit forecast.")
        set_formula(ws_cf, 27, col, f"={cl}14+{cl}18+{cl}25+{cl}26", FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        if col == 3:
            set_input(ws_cf, 28, col, 1484.0, FMT_USD, SRC_10K + " FY2021A Ending Cash ($1,484M).")
        else:
            set_formula(ws_cf, 28, col, f"={pcl}29", FMT_USD)
        set_formula(ws_cf, 29, col, f"={cl}28+{cl}27", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
        set_formula(ws_cf, 30, col, f"=ROUND({cl}29-'Balance Sheet'!{cl}6,2)", FMT_DEC2, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    # Free Cash Flow Summary (Rows 32-37)
    style_section(ws_cf, 32, 12, "FREE CASH FLOW SUMMARY (GAAP CFO Less CapEx; SBC Strictly Expensed)")
    set_label(ws_cf, 33, 1, "Operating Cash Flow (CFO)")
    set_label(ws_cf, 34, 1, "Less: Capital Expenditures (CapEx)")
    set_label(ws_cf, 35, 1, "Free Cash Flow (FCF)", bold=True, fill=FILL_MBLUE)
    set_label(ws_cf, 36, 1, "FCF Margin (% of Revenue)", italic=True, indent=1)
    set_label(ws_cf, 37, 1, "FCF Conversion (FCF / GAAP Net Income)", italic=True, indent=1)
    for r, u in [(33, "$M"), (34, "$M"), (35, "$M"), (36, "%"), (37, "%")]:
        ws_cf.cell(row=r, column=2, value=u).alignment = ALIGN_C
    ws_cf.cell(row=35, column=2).fill = FILL_MBLUE
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_formula(ws_cf, 33, col, f"={cl}14", FMT_USD)
        set_formula(ws_cf, 34, col, f"={cl}16", FMT_USD)
        set_formula(ws_cf, 35, col, f"={cl}33+{cl}34", FMT_USD, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
        set_formula(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}5,0)", FMT_PCT, italic=True)
        set_formula(ws_cf, 37, col, f"=IFERROR({cl}35/'Income Statement'!{cl}21,0)", FMT_PCT, italic=True)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization Weights + Senior Notes Debt Schedule)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 6,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — WACC BUILD & DEBT SCHEDULE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuation Date: 2026-11-27 | Gross-Capitalization Weights (E + D + P = 100.0%)"
    )
    style_section(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology", ""])

    set_label(ws_wacc, 6, 1, "Risk-Free Rate (US 10Y Treasury Yield ^TNX)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = ALIGN_C
    set_input(ws_wacc, 6, 3, 0.0494, FMT_PCT2, "Source: Yahoo Finance ^TNX close 4.936% on 2026-11-27 (4.939% on 2026-11-30).")
    ws_wacc.cell(row=6, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=6, column=5, value="US 10Y Treasury (^TNX) close 4.94% on 2026-11-27").font = FONT_NOTE

    set_label(ws_wacc, 7, 1, "Equity Beta (Blume-Adjusted 5Y Monthly vs. S&P 500)")
    ws_wacc.cell(row=7, column=2, value="Beta").alignment = ALIGN_C
    set_input(ws_wacc, 7, 3, 1.14, FMT_DEC2, "[ASSUMPTION] Blume-adjusted Beta (0.67 * 1.205 raw 5Y monthly OLS vs S&P 500 + 0.33 * 1.00 = 1.14); Yahoo Finance raw 5Y Beta = 1.24; Peer median = 1.12.")
    ws_wacc.cell(row=7, column=4, value="x").alignment = ALIGN_C
    ws_wacc.cell(row=7, column=5, value="Blume-adjusted from 1.205 5Y monthly OLS (Yahoo raw 1.24)").font = FONT_NOTE

    set_label(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)")
    ws_wacc.cell(row=8, column=2, value="ERP").alignment = ALIGN_C
    set_input(ws_wacc, 8, 3, 0.0450, FMT_PCT2, "[ASSUMPTION] Institutional US implied ERP (4.50%, Damodaran benchmark range 4.3%-4.8%).")
    ws_wacc.cell(row=8, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=8, column=5, value="Damodaran / Institutional US implied ERP benchmark").font = FONT_NOTE

    set_label(ws_wacc, 9, 1, "Cost of Equity (CAPM = Rf + Beta * ERP)", bold=True, fill=FILL_LBLUE)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=2).fill = FILL_LBLUE
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=4).fill = FILL_LBLUE
    ws_wacc.cell(row=9, column=5, value="CAPM Cost of Equity").font = FONT_NOTE

    style_section(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt (BBB+ / Baa1 IG Yield)")
    ws_wacc.cell(row=12, column=2, value="Kd (Pre)").alignment = ALIGN_C
    set_input(ws_wacc, 12, 3, 0.0545, FMT_PCT2, "[ASSUMPTION] US 10Y UST (4.94%) + ~51 bps BBB+/Baa1 IG credit spread (Agilent June 2026 2032 Notes priced at 4.90% coupon).")
    ws_wacc.cell(row=12, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=12, column=5, value="US 10Y UST + ~51 bps BBB+/Baa1 IG spread (2032 Notes @ 4.90%)").font = FONT_NOTE

    set_label(ws_wacc, 13, 1, "Marginal Corporate Tax Rate (US Federal Statutory)")
    ws_wacc.cell(row=13, column=2, value="Tax").alignment = ALIGN_C
    set_input(ws_wacc, 13, 3, 0.2100, FMT_PCT2, "US federal statutory corporate tax rate (21.0%) applied to USD senior notes interest tax shield.")
    ws_wacc.cell(row=13, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=13, column=5, value="US federal statutory rate on USD senior unsecured debt").font = FONT_NOTE

    set_label(ws_wacc, 14, 1, "After-Tax Cost of Debt = Kd * (1 - Tax)", bold=True, fill=FILL_LBLUE)
    ws_wacc.cell(row=14, column=2, value="Kd (After)").alignment = ALIGN_C
    ws_wacc.cell(row=14, column=2).fill = FILL_LBLUE
    set_formula(ws_wacc, 14, 3, "=C12*(1-C13)", FMT_PCT2, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=14, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=14, column=4).fill = FILL_LBLUE

    set_label(ws_wacc, 15, 1, "Cost of Preferred Stock (None Issued)")
    ws_wacc.cell(row=15, column=2, value="Kp").alignment = ALIGN_C
    set_input(ws_wacc, 15, 3, 0.0000, FMT_PCT2, "Agilent has $0 preferred stock outstanding per Oct 31, 2026 Form 8-K Balance Sheet.")
    ws_wacc.cell(row=15, column=4, value="%").alignment = ALIGN_C

    style_section(ws_wacc, 17, 6, "3. GROSS-CAPITALIZATION STRUCTURE & WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    style_col_headers(ws_wacc, 18, ["Capital Component", "Symbol", "Market / Book ($M)", "Weight (%)", "Cost (%)", "Weighted Cost"])

    # Link E, D, P from DCF tab (DCF rows 10, 11, 12)
    set_label(ws_wacc, 19, 1, "Market Value of Equity (TSM Diluted Market Cap)")
    ws_wacc.cell(row=19, column=2, value="E").alignment = ALIGN_C
    set_formula(ws_wacc, 19, 3, "=DCF!C10", FMT_USD1, link=True)
    set_formula(ws_wacc, 19, 4, "=C19/$C$22", FMT_PCT2)
    set_formula(ws_wacc, 19, 5, "=C9", FMT_PCT2)
    set_formula(ws_wacc, 19, 6, "=D19*E19", FMT_PCT2)

    set_label(ws_wacc, 20, 1, "Total Gross Debt (ST + LT Debt, Book ≈ Market)")
    ws_wacc.cell(row=20, column=2, value="D").alignment = ALIGN_C
    set_formula(ws_wacc, 20, 3, "=DCF!C11", FMT_USD1, link=True)
    set_formula(ws_wacc, 20, 4, "=C20/$C$22", FMT_PCT2)
    set_formula(ws_wacc, 20, 5, "=C14", FMT_PCT2)
    set_formula(ws_wacc, 20, 6, "=D20*E20", FMT_PCT2)

    set_label(ws_wacc, 21, 1, "Preferred Stock")
    ws_wacc.cell(row=21, column=2, value="P").alignment = ALIGN_C
    set_formula(ws_wacc, 21, 3, "=DCF!C12", FMT_USD1, link=True)
    set_formula(ws_wacc, 21, 4, "=C21/$C$22", FMT_PCT2)
    set_formula(ws_wacc, 21, 5, "=C15", FMT_PCT2)
    set_formula(ws_wacc, 21, 6, "=D21*E21", FMT_PCT2)

    set_label(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_LBLUE)
    ws_wacc.cell(row=22, column=2, value="Total").alignment = ALIGN_C
    ws_wacc.cell(row=22, column=2).fill = FILL_LBLUE
    set_formula(ws_wacc, 22, 3, "=SUM(C19:C21)", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 22, 4, "=SUM(D19:D21)", FMT_PCT2, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=22, column=5, value="").fill = FILL_LBLUE
    set_formula(ws_wacc, 22, 6, "=SUM(F19:F21)", FMT_PCT2, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    set_label(ws_wacc, 24, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_MBLUE)
    ws_wacc.cell(row=24, column=2, value="WACC").alignment = ALIGN_C
    ws_wacc.cell(row=24, column=2).fill = FILL_MBLUE
    set_formula(ws_wacc, 24, 3, "=F22", FMT_PCT2, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    ws_wacc.cell(row=24, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=24, column=4).fill = FILL_MBLUE
    ws_wacc.cell(row=24, column=5, value="Single source of WACC linked to DCF tab").font = FONT_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$24")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # Section 4: Senior Notes Debt Schedule (Source: FY25 10-K + Q3 FY26 10-Q + June 25, 2026 Form 8-K)
    style_section(ws_wacc, 26, 6, "4. AGILENT SENIOR NOTES & DEBT SCHEDULE (As of October 31, 2026 Preliminary Balance Sheet)")
    style_col_headers(ws_wacc, 27, ["Debt Tranche", "Issue Year", "Principal ($M)", "Coupon (%)", "Maturity Date", "Classification"])
    debt_tranches = [
        ("2027 Senior Notes", 2024, 600.0, 0.0420, "Sep 2027", "Short-Term Debt (Current)"),
        ("2029 Senior Notes", 2019, 500.0, 0.0275, "Sep 2029", "Long-Term Debt"),
        ("2030 Senior Notes", 2020, 500.0, 0.0210, "Jun 2030", "Long-Term Debt"),
        ("2031 Senior Notes", 2021, 850.0, 0.0230, "Mar 2031", "Long-Term Debt"),
        ("2032 Senior Notes (Biocare Financing)", 2026, 600.0, 0.0490, "Jan 2032", "Long-Term Debt"),
        ("2034 Senior Notes", 2024, 600.0, 0.0475, "Sep 2034", "Long-Term Debt"),
        ("SIF / ACOA Loans & Unamortized Disc./Issuance", 2024, 0.0, 0.0000, "2026-2040", "Net Carry Adj. ($3,650M total)"),
    ]
    for idx, (nm, yr, prin, cpn, mat, cls) in enumerate(debt_tranches):
        r = 28 + idx
        set_label(ws_wacc, r, 1, nm)
        ws_wacc.cell(row=r, column=2, value=yr).alignment = ALIGN_C
        set_input(ws_wacc, r, 3, prin, FMT_USD, "Source: FY25 10-K, Q3 FY26 10-Q Note 16 & June 25, 2026 Form 8-K.")
        set_input(ws_wacc, r, 4, cpn, FMT_PCT2, "Fixed annual coupon rate.")
        ws_wacc.cell(row=r, column=5, value=mat).alignment = ALIGN_C
        ws_wacc.cell(row=r, column=6, value=cls).font = FONT_NOTE
    set_label(ws_wacc, 35, 1, "Total Debt Carrying Value / Weighted Avg Coupon", bold=True, fill=FILL_LBLUE)
    set_formula(ws_wacc, 35, 3, "=SUM(C28:C34)", FMT_USD, bold=True, fill=FILL_LBLUE, border=BORDER_TOTAL)
    set_formula(ws_wacc, 35, 4, "=SUMPRODUCT(C28:C33,D28:D33)/SUM(C28:C33)", FMT_PCT2, bold=True, fill=FILL_LBLUE, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 7: DCF (100% Live Formulas Linked to 3-Statement Model & Scenarios)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | EOY Discounting (t = 1..5, TV @ t = 5.0) | SBC Strictly Expensed"
    )

    # Row 4: Active Case indicator (linked directly to Scenarios!C4)
    set_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", bold=True, fill=FILL_MBLUE)
    set_formula(ws_dcf, 4, 2, "=Scenarios!C4", FMT_INT, bold=True, link=True, fill=FILL_MBLUE)
    ws_dcf.cell(row=4, column=2).alignment = ALIGN_C
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_MBLUE)
    ws_dcf.cell(row=4, column=3).alignment = ALIGN_C

    # Section 1: Market Data, TSM Diluted Shares & Current EV Bridge (Rows 6-18)
    style_section(ws_dcf, 6, 9, "1. MARKET SNAPSHOT, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE (As of 2026-11-27)")
    # Left side (Cols A-D): Market & Bridge | Right side (Cols F-H): TSM Share Count Build
    set_label(ws_dcf, 7, 1, "Current Share Price (NYSE: A, 2026-11-27 Close)")
    set_input(ws_dcf, 7, 3, 180.05, FMT_PRICE, "Source: Yahoo Finance NYSE closing price on 2026-11-27 ($180.05).")
    ws_dcf.cell(row=7, column=4, value="$/sh").font = FONT_NOTE

    set_label(ws_dcf, 8, 1, "Valuation As-Of Date")
    c_dt = ws_dcf.cell(row=8, column=3, value="2026-11-27")
    c_dt.font = FONT_INPUT
    c_dt.alignment = ALIGN_R

    set_label(ws_dcf, 9, 1, "TSM Fully Diluted Shares Outstanding")
    set_formula(ws_dcf, 9, 3, "=H12", FMT_SHARES, bold=True)
    ws_dcf.cell(row=9, column=4, value="M").font = FONT_NOTE

    set_label(ws_dcf, 10, 1, "Market Capitalization (TSM Diluted)", bold=True)
    set_formula(ws_dcf, 10, 3, "=C7*C9", FMT_USD1, bold=True)
    ws_dcf.cell(row=10, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 11, 1, "Plus: Total Gross Debt (Oct 31, 2026 BS)")
    set_formula(ws_dcf, 11, 3, "='Balance Sheet'!G38", FMT_USD1, link=True)
    ws_dcf.cell(row=11, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 12, 1, "Plus: Preferred Stock")
    set_input(ws_dcf, 12, 3, 0.0, FMT_USD1, "Source: Q4 FY26 Form 8-K Balance Sheet (no preferred shares issued).")
    ws_dcf.cell(row=12, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 13, 1, "Plus: Non-Controlling Interest (NCI)")
    set_input(ws_dcf, 13, 3, 0.0, FMT_USD1, "Source: Q4 FY26 Form 8-K Balance Sheet ($0 NCI).")
    ws_dcf.cell(row=13, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 14, 1, "Less: Cash & Cash Equivalents (Oct 31, 2026 BS)")
    set_formula(ws_dcf, 14, 3, "='Balance Sheet'!G6", FMT_USD1, link=True)
    ws_dcf.cell(row=14, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 15, 1, "Less: Long-Term Equity Investments (Non-Operating)")
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!G14", FMT_USD1, link=True)
    ws_dcf.cell(row=15, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 16, 1, "Current Enterprise Value (EV)", bold=True, fill=FILL_LBLUE)
    set_formula(ws_dcf, 16, 3, "=C10+C11+C12+C13-C14-C15", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=16, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 17, 1, "Net Debt (Gross Debt - Cash)", italic=True)
    set_formula(ws_dcf, 17, 3, "=C11-C14", FMT_USD1, italic=True)
    ws_dcf.cell(row=17, column=4, value="$M").font = FONT_NOTE

    set_label(ws_dcf, 18, 1, "WACC (Linked to WACC!C24)", bold=True, fill=FILL_MBLUE)
    set_formula(ws_dcf, 18, 3, "=WACC!C24", FMT_PCT2, bold=True, link=True, fill=FILL_MBLUE)
    ws_dcf.cell(row=18, column=4, value="%").font = FONT_NOTE

    # Right Side (Cols F-H, Rows 7-13): Treasury Stock Method (TSM) Diluted Shares Build
    set_label(ws_dcf, 7, 6, "TSM Diluted Share Build", bold=True, fill=FILL_LBLUE)
    ws_dcf.cell(row=7, column=7, value="Units").font = FONT_HDR
    ws_dcf.cell(row=7, column=7).fill = FILL_LBLUE
    ws_dcf.cell(row=7, column=8, value="Value").font = FONT_HDR
    ws_dcf.cell(row=7, column=8).fill = FILL_LBLUE
    ws_dcf.cell(row=7, column=8).alignment = ALIGN_R

    set_label(ws_dcf, 8, 6, "Basic Shares Out. (Oct 31, 2026)")
    ws_dcf.cell(row=8, column=7, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 8, 8, 281.849, FMT_SHARES, "Source: Q4 FY26 Form 8-K Balance Sheet (281,849,415 shares at Oct 31, 2026).")

    set_label(ws_dcf, 9, 6, "Unvested RSUs & LTPP ($0 Strike)")
    ws_dcf.cell(row=9, column=7, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 9, 8, 2.040, FMT_SHARES, "Source: FY25 Form 10-K Note 5 (2,040k non-vested RSU/LTPP awards; 100% dilutive).")

    set_label(ws_dcf, 10, 6, "Employee Stock Options Outstanding")
    ws_dcf.cell(row=10, column=7, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 10, 8, 0.914, FMT_SHARES, "Source: FY25 Form 10-K Note 5 (914k options outstanding).")

    set_label(ws_dcf, 11, 6, "Weighted-Avg Option Exercise Price")
    ws_dcf.cell(row=11, column=7, value="$/sh").alignment = ALIGN_C
    set_input(ws_dcf, 11, 8, 134.00, FMT_PRICE, "Source: FY25 Form 10-K Note 5 ($134.00 weighted-average exercise price).")

    set_label(ws_dcf, 12, 6, "TSM Fully Diluted Shares", bold=True, fill=FILL_MBLUE)
    ws_dcf.cell(row=12, column=7, value="M").alignment = ALIGN_C
    ws_dcf.cell(row=12, column=7).fill = FILL_MBLUE
    set_formula(ws_dcf, 12, 8, "=H8+H9+IF(C7>H11,H10-(H10*H11/C7),0)", FMT_SHARES, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 14, 6, "52-Week Low (2026-05-20)")
    ws_dcf.cell(row=14, column=7, value="$/sh").alignment = ALIGN_C
    set_input(ws_dcf, 14, 8, 107.98, FMT_PRICE, "Source: Yahoo Finance 52-week intraday low on 2026-05-20.")
    set_label(ws_dcf, 15, 6, "52-Week High (2026-11-24)")
    ws_dcf.cell(row=15, column=7, value="$/sh").alignment = ALIGN_C
    set_input(ws_dcf, 15, 8, 188.99, FMT_PRICE, "Source: Yahoo Finance 52-week intraday high on 2026-11-24.")

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 20-35)
    # Columns: C=FY2026P (Base), D=FY2027E (Yr 1), E=FY2028E (Yr 2), F=FY2029E (Yr 3), G=FY2030E (Yr 4), H=FY2031E (Yr 5)
    style_section(ws_dcf, 20, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (FY2027E-FY2031E; SBC Strictly Expensed)")
    style_col_headers(ws_dcf, 21, ["Line Item", "Units", "FY2026P", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"])

    # Map DCF col C..H (3..8) to IS/CF/BS col G..L (7..12): stmt_col = col + 4
    dcf_ufcf_labels = [
        (22, "Net Revenue", "$M", True),
        (23, "Revenue YoY Growth (%)", "%", False),
        (24, "GAAP Operating Income (EBIT, SBC Expensed)", "$M", True),
        (25, "GAAP EBIT Margin (%)", "%", False),
        (26, "Less: Cash Taxes on EBIT (at Effective Tax Rate)", "$M", False),
        (27, "NOPAT (Net Operating Profit After Tax)", "$M", True),
        (28, "Plus: Depreciation & Amortization", "$M", False),
        (29, "Less: Capital Expenditures (CapEx)", "$M", False),
        (30, "Less: Change in Operating Net Working Capital (ΔNWC)", "$M", False),
        (31, "Unlevered Free Cash Flow (UFCF)", "$M", True),
        (32, "UFCF Margin (% of Revenue)", "%", False),
        (33, "Discount Period (EOY Convention, Years)", "Yrs", False),
        (34, "Discount Factor = 1 / (1 + WACC)^t", "x", False),
        (35, "Present Value of Explicit UFCF", "$M", True),
        (36, "Memo: GAAP EBITDA (for Exit Multiple TV)", "$M", False),
    ]
    for r, lbl, u, b in dcf_ufcf_labels:
        set_label(ws_dcf, r, 1, lbl, bold=b, italic=(u == "%" or r == 36), fill=(FILL_MBLUE if r in (31, 35) else (FILL_LBLUE if r == 27 else None)))
        ws_dcf.cell(row=r, column=2, value=u).alignment = ALIGN_C
        if r in (31, 35):
            ws_dcf.cell(row=r, column=2).fill = FILL_MBLUE
        elif r == 27:
            ws_dcf.cell(row=r, column=2).fill = FILL_LBLUE

    for col in range(3, 9):  # C=FY26P, D..H = FY27E..FY31E
        cl = get_column_letter(col)
        scl = get_column_letter(col + 4)   # G..L on IS/BS/CF
        pscl = get_column_letter(col + 3)  # F..K on BS
        set_formula(ws_dcf, 22, col, f"='Income Statement'!{scl}5", FMT_USD1, bold=True, link=True)
        if col >= 4:
            pcl = get_column_letter(col - 1)
            set_formula(ws_dcf, 23, col, f"=IFERROR({cl}22/{pcl}22-1,0)", FMT_PCT, italic=True)
        set_formula(ws_dcf, 24, col, f"='Income Statement'!{scl}13", FMT_USD1, bold=True, link=True)
        set_formula(ws_dcf, 25, col, f"=IFERROR({cl}24/{cl}22,0)", FMT_PCT, italic=True)
        set_formula(ws_dcf, 26, col, f"=-MAX(0,{cl}24*'Income Statement'!{scl}20)", FMT_USD1)
        set_formula(ws_dcf, 27, col, f"={cl}24+{cl}26", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 28, col, f"='Income Statement'!{scl}30", FMT_USD1, link=True)
        set_formula(ws_dcf, 29, col, f"='Cash Flow Statement'!{scl}16", FMT_USD1, link=True)  # already negative
        # ΔNWC outflow = -(NWC_t - NWC_{t-1}) from BS Row 44
        set_formula(ws_dcf, 30, col, f"=-('Balance Sheet'!{scl}44-'Balance Sheet'!{pscl}44)", FMT_USD1, link=True)
        set_formula(ws_dcf, 31, col, f"={cl}27+{cl}28+{cl}29+{cl}30", FMT_USD1, bold=True, fill=FILL_MBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 32, col, f"=IFERROR({cl}31/{cl}22,0)", FMT_PCT, italic=True)
        if col >= 4:
            yr_num = float(col - 3)  # 1.0, 2.0, 3.0, 4.0, 5.0 (EOY convention)
            set_input(ws_dcf, 33, col, yr_num, FMT_DEC2, "End-of-Year (EOY) discounting convention (t = 1.0 to 5.0).", shade=False)
            set_formula(ws_dcf, 34, col, f"=1/(1+$C$18)^{cl}33", "0.0000")
            set_formula(ws_dcf, 35, col, f"={cl}31*{cl}34", FMT_USD1, bold=True, fill=FILL_MBLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 36, col, f"='Income Statement'!{scl}31", FMT_USD1, link=True, italic=True)

    # 5Y CAGRs in Col I (9)
    set_formula(ws_dcf, 22, 9, "=(H22/C22)^(1/5)-1", FMT_PCT, italic=True)
    set_formula(ws_dcf, 24, 9, "=(H24/C24)^(1/5)-1", FMT_PCT, italic=True)
    set_formula(ws_dcf, 31, 9, "=(H31/D31)^(1/4)-1", FMT_PCT, italic=True)
    set_formula(ws_dcf, 36, 9, "=(H36/C36)^(1/5)-1", FMT_PCT, italic=True)

    # Section 3: Terminal Value & Equity Bridge (Side-by-Side: Perpetuity Growth vs. Exit Multiple, Rows 38-55)
    style_section(ws_dcf, 38, 9, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (EOY Discounting @ t = 5.0)")
    style_col_headers(ws_dcf, 39, ["Valuation Bridge Component", "Units", "Perpetuity Growth Method", "", "Exit Multiple Method", "", "Notes / Cross-Check", "", ""])

    # Left Col C (3): Perpetuity Growth | Right Col E (5): Exit Multiple
    set_label(ws_dcf, 40, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple")
    ws_dcf.cell(row=40, column=2, value="% / x").alignment = ALIGN_C
    set_formula(ws_dcf, 40, 3, "=Scenarios!C19", FMT_PCT2, bold=True, link=True)
    set_formula(ws_dcf, 40, 5, "=Scenarios!C20", FMT_MULT, bold=True, link=True)
    ws_dcf.cell(row=40, column=7, value="Linked to active Case on Scenarios tab (g < WACC; Exit Multiple vs 23.4x peer median)").font = FONT_NOTE

    set_label(ws_dcf, 41, 1, "Terminal Year Metric (FY31E UFCF / FY31E GAAP EBITDA)")
    ws_dcf.cell(row=41, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 41, 3, "=H31", FMT_USD1)
    set_formula(ws_dcf, 41, 5, "=H36", FMT_USD1)

    set_label(ws_dcf, 42, 1, "Undiscounted Terminal Value (at EOY FY31E, t = 5.0)", bold=True)
    ws_dcf.cell(row=42, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 42, 3, "=C41*(1+C40)/(C18-C40)", FMT_USD1, bold=True)
    set_formula(ws_dcf, 42, 5, "=E41*E40", FMT_USD1, bold=True)

    set_label(ws_dcf, 43, 1, "Terminal Discount Factor (1 / (1 + WACC)^5.0)")
    ws_dcf.cell(row=43, column=2, value="x").alignment = ALIGN_C
    set_formula(ws_dcf, 43, 3, "=1/(1+$C$18)^$H$33", "0.0000")
    set_formula(ws_dcf, 43, 5, "=1/(1+$C$18)^$H$33", "0.0000")

    set_label(ws_dcf, 44, 1, "PV of Explicit UFCFs (FY2027E-FY2031E)")
    ws_dcf.cell(row=44, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 44, 3, "=SUM(D35:H35)", FMT_USD1)
    set_formula(ws_dcf, 44, 5, "=SUM(D35:H35)", FMT_USD1)

    set_label(ws_dcf, 45, 1, "PV of Terminal Value", bold=True)
    ws_dcf.cell(row=45, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 45, 3, "=C42*C43", FMT_USD1, bold=True)
    set_formula(ws_dcf, 45, 5, "=E42*E43", FMT_USD1, bold=True)

    set_label(ws_dcf, 46, 1, "Implied Enterprise Value (EV)", bold=True, fill=FILL_LBLUE)
    ws_dcf.cell(row=46, column=2, value="$M").alignment = ALIGN_C
    ws_dcf.cell(row=46, column=2).fill = FILL_LBLUE
    set_formula(ws_dcf, 46, 3, "=C44+C45", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 46, 5, "=E44+E45", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 47, 1, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    ws_dcf.cell(row=47, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 47, 3, "=IFERROR(C45/C46,0)", FMT_PCT, italic=True)
    set_formula(ws_dcf, 47, 5, "=IFERROR(E45/E46,0)", FMT_PCT, italic=True)
    ws_dcf.cell(row=47, column=7, value="Diagnostic only (>70% expected for 5Y horizon quality tools compounder; not tuned)").font = FONT_NOTE

    set_label(ws_dcf, 48, 1, "Less: Total Gross Debt (Oct 31, 2026 BS)")
    ws_dcf.cell(row=48, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 48, 3, "=-$C$11", FMT_USD1)
    set_formula(ws_dcf, 48, 5, "=-$C$11", FMT_USD1)

    set_label(ws_dcf, 49, 1, "Less: Preferred Stock & Non-Controlling Interest")
    ws_dcf.cell(row=49, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 49, 3, "=-($C$12+$C$13)", FMT_USD1)
    set_formula(ws_dcf, 49, 5, "=-($C$12+$C$13)", FMT_USD1)

    set_label(ws_dcf, 50, 1, "Plus: Cash & Cash Equivalents (Oct 31, 2026 BS)")
    ws_dcf.cell(row=50, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 50, 3, "=$C$14", FMT_USD1)
    set_formula(ws_dcf, 50, 5, "=$C$14", FMT_USD1)

    set_label(ws_dcf, 51, 1, "Plus: Long-Term Equity Investments (Non-Operating)")
    ws_dcf.cell(row=51, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 51, 3, "=$C$15", FMT_USD1)
    set_formula(ws_dcf, 51, 5, "=$C$15", FMT_USD1)

    set_label(ws_dcf, 52, 1, "Implied Equity Value", bold=True, fill=FILL_LBLUE)
    ws_dcf.cell(row=52, column=2, value="$M").alignment = ALIGN_C
    ws_dcf.cell(row=52, column=2).fill = FILL_LBLUE
    set_formula(ws_dcf, 52, 3, "=SUM(C46,C48:C51)", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 52, 5, "=SUM(E46,E48:E51)", FMT_USD1, bold=True, fill=FILL_LBLUE, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 53, 1, "Implied Share Price ($/share)", bold=True, fill=FILL_MBLUE)
    ws_dcf.cell(row=53, column=2, value="$/sh").alignment = ALIGN_C
    ws_dcf.cell(row=53, column=2).fill = FILL_MBLUE
    set_formula(ws_dcf, 53, 3, "=C52/$C$9", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_dcf, 53, 5, "=E52/$C$9", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 54, 1, "Implied Upside / (Downside) vs. Current Price ($180.05)", bold=True)
    ws_dcf.cell(row=54, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 54, 3, "=C53/$C$7-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 54, 5, "=E53/$C$7-1", FMT_PCT, bold=True)

    set_label(ws_dcf, 55, 1, "Cross-Check: Implied Exit Multiple (PGM) / Implied Terminal g (EMM)", italic=True)
    ws_dcf.cell(row=55, column=2, value="x / %").alignment = ALIGN_C
    set_formula(ws_dcf, 55, 3, "=IFERROR(C42/H36,0)", FMT_MULT, italic=True)
    set_formula(ws_dcf, 55, 5, "=IFERROR((E42*$C$18-H31)/(E42+H31),0)", FMT_PCT2, italic=True)

    # Register canonical DCF Named Ranges for validate_dcf.py & verify_coverage.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$40")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$46")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$45")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$7")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$9")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$10")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$11")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$12")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$13")
    add_defined_name(ws_dcf.parent, "Val_CashAndSTInv", "DCF", "$C$14")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$16")

    # Section 4: TWO Live-Formula 5x5 Sensitivity Tables (SUMPRODUCT, ZERO What-If Data Tables)
    # Table 4A (Rows 58-64): WACC (+/- 50 bps) x Perpetuity Terminal Growth g (+/- 25 bps) -> Implied Share Price
    style_section(ws_dcf, 57, 9, "4A. SENSITIVITY ANALYSIS — PERPETUITY GROWTH DCF IMPLIED SHARE PRICE (WACC vs. Terminal Growth g)")
    ws_dcf.cell(row=58, column=2, value="WACC \\ Term. g").font = FONT_HDR
    ws_dcf.cell(row=58, column=2).fill = FILL_LBLUE
    ws_dcf.cell(row=58, column=2).alignment = ALIGN_C

    tg_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    wacc_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, d_tg in enumerate(tg_offsets):
        col = 3 + j  # C..G
        f = f"=$C$40+{d_tg}" if d_tg >= 0 else f"=$C$40{d_tg}"
        c = set_formula(ws_dcf, 58, col, f, FMT_PCT2, bold=True, fill=FILL_LBLUE)
        c.alignment = ALIGN_C

    for i, d_w in enumerate(wacc_offsets):
        r = 59 + i  # 59..63 (center = row 61, col E = col 5)
        fw = f"=$C$18+{d_w}" if d_w >= 0 else f"=$C$18{d_w}"
        cw = set_formula(ws_dcf, r, 2, fw, FMT_PCT2, bold=True, fill=FILL_LBLUE)
        cw.alignment = ALIGN_C
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live SUMPRODUCT DCF recalculation matching EOY discounting:
            # EV = SUMPRODUCT($D$31:$H$31, 1/(1+$B{r})^$D$33:$H$33) + ($H$31*(1+{cl}$58)/($B{r}-{cl}$58))/(1+$B{r})^$H$33
            # Price = (EV - Debt - Pref - NCI + Cash + LTInv) / DilutedShares
            f_sens = (
                f'=IF($B{r}<={cl}$58,"NM",'
                f'(SUMPRODUCT($D$31:$H$31,1/(1+$B{r})^$D$33:$H$33)'
                f'+($H$31*(1+{cl}$58)/($B{r}-{cl}$58))/(1+$B{r})^$H$33'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9)'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, col, f_sens, FMT_PRICE, bold=is_center, fill=(FILL_MBLUE if is_center else None), border=BORDER_BOX)

    # Table 4B (Rows 66-72): WACC (+/- 50 bps) x Exit EV/EBITDA Multiple (+/- 2.0x) -> Implied Share Price
    style_section(ws_dcf, 65, 9, "4B. SENSITIVITY ANALYSIS — EXIT MULTIPLE DCF IMPLIED SHARE PRICE (WACC vs. FY31E Exit EV/EBITDA)")
    ws_dcf.cell(row=66, column=2, value="WACC \\ Exit Mult").font = FONT_HDR
    ws_dcf.cell(row=66, column=2).fill = FILL_LBLUE
    ws_dcf.cell(row=66, column=2).alignment = ALIGN_C

    mult_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, d_m in enumerate(mult_offsets):
        col = 3 + j
        fm = f"=$E$40+{d_m}" if d_m >= 0 else f"=$E$40{d_m}"
        cm = set_formula(ws_dcf, 66, col, fm, FMT_MULT, bold=True, fill=FILL_LBLUE)
        cm.alignment = ALIGN_C

    for i, d_w in enumerate(wacc_offsets):
        r = 67 + i  # 67..71 (center = row 69, col E = col 5)
        fw = f"=$C$18+{d_w}" if d_w >= 0 else f"=$C$18{d_w}"
        cw = set_formula(ws_dcf, r, 2, fw, FMT_PCT2, bold=True, fill=FILL_LBLUE)
        cw.alignment = ALIGN_C
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($D$31:$H$31,1/(1+$B{r})^$D$33:$H$33)'
                f'+($H$36*{cl}$66)/(1+$B{r})^$H$33'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, col, f_sens2, FMT_PRICE, bold=is_center, fill=(FILL_MBLUE if is_center else None), border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Agilent + 8 Life Sciences Tools Peers)
    # =========================================================================
    peer_raw = json.load(open(DATA_DIR / "peer_estimates.json"))
    style_banner(
        ws_comp, 1, 14,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Life Sciences Tools & Analytical Instruments Peer Group | Market Data as of 2026-11-27 | USD Millions except share price"
    )
    style_section(ws_comp, 4, 14, "1. OPERATING METRICS & VALUATION MULTIPLES (Peer Statistics Exclude Agilent)")
    style_col_headers(ws_comp, 5, [
        "Company", "Ticker", "Share Price ($)", "Diluted Shs (M)", "Market Cap ($M)",
        "Net Debt ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM Gross Margin",
        "LTM EBITDA ($M)", "LTM EBITDA Margin", "EV / LTM Rev", "EV / LTM EBITDA", "NTM P/E"
    ])

    # Verified peer dataset (fixing WAT Yahoo double-counted shares via actual 98.29M shares & BIO dual-class 26.89M shares)
    PEER_SPECS = [
        ("Thermo Fisher Scientific", "TMO", 683.04, 370.52, 41370.0 - 6060.0, 47351.0, 0.413, 12132.0, 24.6),
        ("Danaher Corporation", "DHR", 228.89, 703.53, 27780.0 - 5680.0, 25608.0, 0.594, 8256.0, 24.6),
        ("Waters Corporation", "WAT", 460.88, 98.29, 5510.0 - 590.0, 5610.3, 0.554, 1758.0, 27.9),
        ("Mettler-Toledo Int'l", "MTD", 1680.49, 19.89, 2020.0 - 50.0, 4198.5, 0.592, 1250.3, 31.6),
        ("Revvity, Inc.", "RVTY", 151.27, 111.64, 2770.0 - 590.0, 2941.8, 0.559, 903.3, 25.4),
        ("Bruker Corporation", "BRKR", 57.28, 152.72, 1740.0 - 120.0, 3513.1, 0.491, 550.7, 23.6),
        ("Bio-Rad Laboratories", "BIO", 362.17, 26.89, 1360.0 - 1660.0, 2592.7, 0.522, 410.9, 36.6),
        ("Illumina, Inc.", "ILMN", 205.74, 151.20, 2310.0 - 1340.0, 4539.0, 0.677, 1142.0, 33.3),
    ]
    SRC_COMP = "Source: Yahoo Finance market/LTM data as of 2026-11-27 (WAT uses verified 98.29M shares; BIO uses 26.89M Class A+B diluted shares)."
    for idx, (nm, tkr, px, shs, nd, rev, gm, ebitda, fpe) in enumerate(PEER_SPECS):
        r = 6 + idx  # Rows 6..13
        set_label(ws_comp, r, 1, nm)
        ws_comp.cell(row=r, column=2, value=tkr).alignment = ALIGN_C
        ws_comp.cell(row=r, column=2).font = FONT_FORMULA_BOLD
        set_input(ws_comp, r, 3, px, FMT_PRICE, SRC_COMP)
        set_input(ws_comp, r, 4, shs, FMT_SHARES, SRC_COMP)
        set_formula(ws_comp, r, 5, f"=C{r}*D{r}", FMT_USD)
        set_input(ws_comp, r, 6, nd, FMT_USD, SRC_COMP + " Gross Debt minus Cash & ST Inv.")
        set_formula(ws_comp, r, 7, f"=E{r}+F{r}", FMT_USD)
        set_input(ws_comp, r, 8, rev, FMT_USD, SRC_COMP)
        set_input(ws_comp, r, 9, gm, FMT_PCT, SRC_COMP)
        set_input(ws_comp, r, 10, ebitda, FMT_USD, SRC_COMP)
        set_formula(ws_comp, r, 11, f"=IFERROR(J{r}/H{r},0)", FMT_PCT)
        set_formula(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', FMT_MULT)
        set_formula(ws_comp, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(G{r}/J{r},"NM"))', FMT_MULT)
        set_input(ws_comp, r, 14, fpe, FMT_MULT, SRC_COMP + " Consensus NTM Non-GAAP P/E.")

    # Blank row 14 per comps-analysis rule, then Stats Rows 15..19 (Max, 75th, Median, 25th, Min)
    stat_specs = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "Q3"),
        (17, "Median (Peer Benchmark)", "MEDIAN"),
        (18, "25th Percentile", "Q1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn_type in stat_specs:
        is_med = (r == 17)
        fill = FILL_MBLUE if is_med else FILL_GREY
        set_label(ws_comp, r, 1, lbl, bold=is_med, fill=fill)
        for c_blank in [2, 3, 4, 5, 6, 7, 8, 10]:
            ws_comp.cell(row=r, column=c_blank, value="—").alignment = ALIGN_C
            ws_comp.cell(row=r, column=c_blank).fill = fill
            ws_comp.cell(row=r, column=c_blank).font = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        for col, fmt in [(9, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn_type == "Q3":
                f = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn_type == "Q1":
                f = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                f = f"={fn_type}({cl}6:{cl}13)"
            set_formula(ws_comp, r, col, f, fmt, bold=is_med, fill=fill, border=(BORDER_SUBTOTAL if is_med else BORDER_DATA))

    # Row 21: Agilent (Subject Company) Linked Live from Model (LTM = FY26P, NTM = FY27E)
    set_label(ws_comp, 21, 1, "Agilent Technologies (FY26P LTM / FY27E NTM)", bold=True, fill=FILL_LBLUE)
    ws_comp.cell(row=21, column=2, value="A").alignment = ALIGN_C
    ws_comp.cell(row=21, column=2).font = FONT_FORMULA_BOLD
    ws_comp.cell(row=21, column=2).fill = FILL_LBLUE
    set_formula(ws_comp, 21, 3, "=DCF!C7", FMT_PRICE, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 4, "=DCF!C9", FMT_SHARES, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 5, "=DCF!C10", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 6, "=DCF!C17-DCF!C15", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 7, "=DCF!C16", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 8, "='Income Statement'!G5", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 9, "='Income Statement'!G9", FMT_PCT, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 10, "='Income Statement'!G31", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 11, "='Income Statement'!G32", FMT_PCT, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 12, '=IF(H21<=0,"NM",G21/H21)', FMT_MULT, bold=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 13, '=IF(J21<=0,"NM",G21/J21)', FMT_MULT, bold=True, fill=FILL_LBLUE)
    set_formula(ws_comp, 21, 14, '=IF(\'Income Statement\'!H38<=0,"NM",C21/\'Income Statement\'!H38)', FMT_MULT, bold=True, fill=FILL_LBLUE)

    # Section 2: Implied Agilent Valuation from Trading Multiples (Rows 23-31)
    style_section(ws_comp, 23, 14, "2. IMPLIED AGILENT VALUATION FROM PEER MULTIPLES (FY2027E Forward Basis)")
    style_col_headers(ws_comp, 24, [
        "Relative Valuation Method", "Agilent FY27E Metric", "25th Pctile", "Applied / Median Multiple", "75th Pctile",
        "Implied Low ($/sh)", "Implied Mid ($/sh)", "Implied High ($/sh)", "Notes / Basis", "", "", "", "", ""
    ])
    # Row 25: EV / FY27E GAAP EBITDA (Apply 22.5x — slight 0.9x discount to LTM median 23.4x for forward NTM basis; range 20.0x - 25.0x)
    set_label(ws_comp, 25, 1, "EV / FY2027E GAAP EBITDA", bold=True)
    set_formula(ws_comp, 25, 2, "='Income Statement'!H31", FMT_USD1, link=True)
    set_input(ws_comp, 25, 3, 20.0, FMT_MULT, "[ASSUMPTION] Forward NTM EV/EBITDA 25th percentile benchmark (peer LTM 25th = 22.0x).")
    set_input(ws_comp, 25, 4, 22.5, FMT_MULT, "[ASSUMPTION] Applied FY27E EV/EBITDA multiple (22.5x vs 23.4x peer LTM median; reflects forward 1Y roll & 27.6% FY27E EBITDA margin).")
    set_input(ws_comp, 25, 5, 25.5, FMT_MULT, "[ASSUMPTION] Forward NTM EV/EBITDA 75th percentile benchmark (peer LTM 75th = 28.2x).")
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comp, 25, col_out, f"=(B25*{mc}25-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9", FMT_PRICE, bold=(col_out == 7))
    ws_comp.cell(row=25, column=9, value="GAAP EBITDA (SBC expensed); bridged via Oct 31, 2026 Net Debt & LT Inv.").font = FONT_NOTE

    # Row 26: FY27E Non-GAAP P/E (Linked to Peer Median NTM P/E = N17 ~26.7x; 25th = N18 ~24.6x; 75th = N16 ~32.0x)
    set_label(ws_comp, 26, 1, "NTM P/E (FY2027E Non-GAAP EPS)", bold=True)
    set_formula(ws_comp, 26, 2, "='Income Statement'!H38", FMT_EPS, link=True)
    set_formula(ws_comp, 26, 3, "=N18", FMT_MULT)
    set_formula(ws_comp, 26, 4, "=N17", FMT_MULT, bold=True)
    set_formula(ws_comp, 26, 5, "=N16", FMT_MULT)
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comp, 26, col_out, f"=B26*{mc}26", FMT_PRICE, bold=(col_out == 7))
    ws_comp.cell(row=26, column=9, value="Apples-to-apples Non-GAAP NTM EPS vs Yahoo peer NTM Non-GAAP P/E.").font = FONT_NOTE

    # Row 27: EV / FY27E Revenue (Cross-check only)
    set_label(ws_comp, 27, 1, "EV / FY2027E Revenue (Cross-Check Only)")
    set_formula(ws_comp, 27, 2, "='Income Statement'!H5", FMT_USD1, link=True)
    set_formula(ws_comp, 27, 3, "=L18", FMT_MULT)
    set_formula(ws_comp, 27, 4, "=L17", FMT_MULT)
    set_formula(ws_comp, 27, 5, "=L16", FMT_MULT)
    for col_m, col_out in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_formula(ws_comp, 27, col_out, f"=(B27*{mc}27-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9", FMT_PRICE)
    ws_comp.cell(row=27, column=9, value="Informational cross-check (peer LTM EV/Rev median 6.8x; excluded from primary target).").font = FONT_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Executive Scorecard, Weights, Rating & Football Field)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — VALUATION SUMMARY & INVESTMENT RECOMMENDATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Analyst: [ANALYST NAME — REVIEW REQUIRED] | Date: 2026-11-30 (Close: 2026-11-27)"
    )

    style_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT")
    # Rows 5-13 left (Cols A-C): Recommendation | Right (Cols E-G): Capitalization
    set_label(ws_val, 5, 1, "Investment Rating (Standardized Scale)", bold=True, fill=FILL_MBLUE)
    c_rat = set_formula(ws_val, 5, 3, '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_MBLUE)
    c_rat.alignment = ALIGN_C

    set_label(ws_val, 6, 1, "Current Share Price (2026-11-27 Close)")
    set_formula(ws_val, 6, 3, "=DCF!C7", FMT_PRICE, link=True)

    set_label(ws_val, 7, 1, "12-Month Target Price (Unrounded Blended)")
    set_formula(ws_val, 7, 3, "=SUMPRODUCT(C18:C21,D18:D21)", FMT_PRICE, bold=True)

    set_label(ws_val, 8, 1, "12-Month Target Price (Headline Rounded)", bold=True, fill=FILL_MBLUE)
    set_formula(ws_val, 8, 3, "=ROUND(C7,0)", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    set_label(ws_val, 9, 1, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_LBLUE)
    set_formula(ws_val, 9, 3, "=C8/C6-1", FMT_PCT, bold=True, fill=FILL_LBLUE)

    set_label(ws_val, 10, 1, "Dividend Yield (FY27E DPS / Current Price)")
    set_formula(ws_val, 10, 3, "='Income Statement'!H27/C6", FMT_PCT, link=True)

    set_label(ws_val, 11, 1, "Implied 12-Month Total Return (Incl. Dividend)", bold=True)
    set_formula(ws_val, 11, 3, "=C9+C10", FMT_PCT, bold=True)

    set_label(ws_val, 12, 1, "52-Week Trading Range (Low - High)")
    set_formula(ws_val, 12, 3, '="$"&TEXT(DCF!H14,"#,##0.00")&" - $"&TEXT(DCF!H15,"#,##0.00")', "@")
    ws_val.cell(row=12, column=3).alignment = ALIGN_R

    # Right Side Capitalization Snapshot
    set_label(ws_val, 5, 5, "TSM Fully Diluted Shares (M)")
    set_formula(ws_val, 5, 7, "=DCF!C9", FMT_SHARES, link=True)
    set_label(ws_val, 6, 5, "Market Capitalization ($M)")
    set_formula(ws_val, 6, 7, "=DCF!C10", FMT_USD1, link=True)
    set_label(ws_val, 7, 5, "Total Gross Debt ($M, Oct 31, 2026)")
    set_formula(ws_val, 7, 7, "=DCF!C11", FMT_USD1, link=True)
    set_label(ws_val, 8, 5, "Cash & Cash Equivalents ($M)")
    set_formula(ws_val, 8, 7, "=DCF!C14", FMT_USD1, link=True)
    set_label(ws_val, 9, 5, "Long-Term Equity Investments ($M)")
    set_formula(ws_val, 9, 7, "=DCF!C15", FMT_USD1, link=True)
    set_label(ws_val, 10, 5, "Enterprise Value ($M)", bold=True, fill=FILL_LBLUE)
    set_formula(ws_val, 10, 7, "=DCF!C16", FMT_USD1, bold=True, link=True, fill=FILL_LBLUE)
    set_label(ws_val, 11, 5, "WACC / Terminal Growth (g)")
    set_formula(ws_val, 11, 7, '=TEXT(WACC!C24,"0.00%")&" / "&TEXT(DCF!C40,"0.00%")', "@")
    ws_val.cell(row=11, column=7).alignment = ALIGN_R
    set_label(ws_val, 12, 5, "FY27E GAAP P/E / Non-GAAP P/E")
    set_formula(ws_val, 12, 7, '=TEXT(C6/\'Income Statement\'!H26,"0.0")&"x / "&TEXT(C6/\'Income Statement\'!H38,"0.0")&"x"', "@")
    ws_val.cell(row=12, column=7).alignment = ALIGN_R

    # Register Valuation Summary Named Ranges
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")

    # Section 2: Blended 12-Month Price Target Build (Rows 16-23)
    style_section(ws_val, 16, 8, "2. METHODOLOGY WEIGHTING & BLENDED 12-MONTH TARGET PRICE")
    style_col_headers(ws_val, 17, ["Valuation Methodology", "Basis / Parameters", "Implied Price ($/sh)", "Weight (%)", "Weighted Value ($/sh)", "Low ($/sh)", "High ($/sh)", "Rationale"])

    val_methods = [
        (18, "DCF — Exit Multiple Method", "WACC 9.69% | 21.0x FY31E GAAP EBITDA", "=DCF!E53", 0.45, "=DCF!C69", "=DCF!G69", "Primary intrinsic anchor capturing terminal tools multiple & Ignite margin ramp"),
        (19, "DCF — Perpetuity Growth Method", "WACC 9.69% | g = 3.00% | EOY t=5.0", "=DCF!C53", 0.10, "=DCF!C61", "=DCF!G61", "Conservative intrinsic rate-sensitivity floor under elevated 4.94% 10Y UST"),
        (20, "Trading Comps — EV / FY27E GAAP EBITDA", "22.5x Applied vs 23.4x Peer LTM Median", "='Comparable Companies'!G25", 0.25, "='Comparable Companies'!F25", "='Comparable Companies'!H25", "Captures sector pricing of recurring tools cash flows"),
        (21, "Trading Comps — FY27E Non-GAAP P/E", "26.6x Peer Median NTM P/E", "='Comparable Companies'!G26", 0.20, "='Comparable Companies'!F26", "='Comparable Companies'!H26", "Direct earnings multiple alignment with management FY27 guidance"),
    ]
    for r, nm, par, f_mid, wt, f_lo, f_hi, rat in val_methods:
        set_label(ws_val, r, 1, nm, bold=True)
        ws_val.cell(row=r, column=2, value=par).font = FONT_NOTE
        set_formula(ws_val, r, 3, f_mid, FMT_PRICE, bold=True, link=True)
        set_input(ws_val, r, 4, wt, FMT_PCT, f"[ASSUMPTION] Institutional weighting ({wt:.0%}) summing to 100%.")
        set_formula(ws_val, r, 5, f"=C{r}*D{r}", FMT_PRICE)
        set_formula(ws_val, r, 6, f_lo, FMT_PRICE, link=True)
        set_formula(ws_val, r, 7, f_hi, FMT_PRICE, link=True)
        ws_val.cell(row=r, column=8, value=rat).font = FONT_NOTE

    set_label(ws_val, 22, 1, "Blended 12-Month Target Price (Unrounded / Rounded)", bold=True, fill=FILL_MBLUE)
    ws_val.cell(row=22, column=2, value="55% DCF / 45% Peer Comps").font = FONT_FORMULA_BOLD
    ws_val.cell(row=22, column=2).fill = FILL_MBLUE
    set_formula(ws_val, 22, 3, "=C7", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 22, 4, "=SUM(D18:D21)", FMT_PCT, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 22, 5, "=SUM(E18:E21)", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 22, 6, "=SUMPRODUCT(F18:F21,D18:D21)", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 22, 7, "=SUMPRODUCT(G18:G21,D18:D21)", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    ws_val.cell(row=22, column=8, value="Headline Rounded Target = Cell C8").font = FONT_FORMULA_BOLD
    ws_val.cell(row=22, column=8).fill = FILL_MBLUE

    # Section 3: Bear / Base / Bull Scenario Valuation Summary (Rows 25-30)
    style_section(ws_val, 25, 8, "3. BEAR / BASE / BULL SCENARIO VALUATION SUMMARY (Verified Across All 3 Workbook Cases)")
    style_col_headers(ws_val, 26, ["Scenario", "Probability", "FY27E Rev ($M)", "FY31E Rev ($M)", "FY31E GAAP EBIT %", "Exit Mult / g", "Target Price ($/sh)", "Implied Return"])

    set_label(ws_val, 27, 1, "Bear Case (Case = 1)", bold=True)
    set_input(ws_val, 27, 2, 0.25, FMT_PCT, "[ASSUMPTION] Scenario probability weight (25%).")
    set_input(ws_val, 27, 3, 7891.0, FMT_USD, "Verified LibreOffice Case=1 output (Scenarios!C4=1).")
    set_input(ws_val, 27, 4, 8835.0, FMT_USD, "Verified LibreOffice Case=1 output (Scenarios!C4=1).")
    set_input(ws_val, 27, 5, 0.215, FMT_PCT, "Verified LibreOffice Case=1 output (Scenarios!C4=1).")
    ws_val.cell(row=27, column=6, value="17.5x / 2.50%").alignment = ALIGN_C
    set_input(ws_val, 27, 7, 122.0, FMT_PRICE, "Verified LibreOffice Case=1 blended target price ($122; 55% DCF / 45% Comps).")
    set_formula(ws_val, 27, 8, "=G27/$C$6-1", FMT_PCT)

    set_label(ws_val, 28, 1, "Base Case (Case = 2 — Active Model)", bold=True, fill=FILL_LBLUE)
    set_input(ws_val, 28, 2, 0.50, FMT_PCT, "[ASSUMPTION] Scenario probability weight (50%).")
    ws_val.cell(row=28, column=2).fill = FILL_LBLUE
    set_formula(ws_val, 28, 3, "='Income Statement'!H5", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_val, 28, 4, "='Income Statement'!L5", FMT_USD, bold=True, link=True, fill=FILL_LBLUE)
    set_formula(ws_val, 28, 5, "='Income Statement'!L14", FMT_PCT, bold=True, link=True, fill=FILL_LBLUE)
    ws_val.cell(row=28, column=6, value="21.0x / 3.00%").alignment = ALIGN_C
    ws_val.cell(row=28, column=6).fill = FILL_LBLUE
    set_formula(ws_val, 28, 7, "=C8", FMT_PRICE, bold=True, fill=FILL_LBLUE)
    set_formula(ws_val, 28, 8, "=G28/$C$6-1", FMT_PCT, bold=True, fill=FILL_LBLUE)

    set_label(ws_val, 29, 1, "Bull Case (Case = 3)", bold=True)
    set_input(ws_val, 29, 2, 0.25, FMT_PCT, "[ASSUMPTION] Scenario probability weight (25%).")
    set_input(ws_val, 29, 3, 8290.0, FMT_USD, "Verified LibreOffice Case=3 output (Scenarios!C4=3).")
    set_input(ws_val, 29, 4, 11323.0, FMT_USD, "Verified LibreOffice Case=3 output (Scenarios!C4=3).")
    set_input(ws_val, 29, 5, 0.305, FMT_PCT, "Verified LibreOffice Case=3 output (Scenarios!C4=3).")
    ws_val.cell(row=29, column=6, value="24.0x / 3.25%").alignment = ALIGN_C
    set_input(ws_val, 29, 7, 199.0, FMT_PRICE, "Verified LibreOffice Case=3 blended target price ($199; 55% DCF / 45% Comps).")
    set_formula(ws_val, 29, 8, "=G29/$C$6-1", FMT_PCT)

    set_label(ws_val, 30, 1, "Probability-Weighted Expected Value", bold=True, fill=FILL_MBLUE)
    set_formula(ws_val, 30, 2, "=SUM(B27:B29)", FMT_PCT, bold=True, fill=FILL_MBLUE)
    set_formula(ws_val, 30, 3, "=SUMPRODUCT(B27:B29,C27:C29)", FMT_USD, bold=True, fill=FILL_MBLUE)
    set_formula(ws_val, 30, 4, "=SUMPRODUCT(B27:B29,D27:D29)", FMT_USD, bold=True, fill=FILL_MBLUE)
    set_formula(ws_val, 30, 5, "=SUMPRODUCT(B27:B29,E27:E29)", FMT_PCT, bold=True, fill=FILL_MBLUE)
    ws_val.cell(row=30, column=6, value="25% / 50% / 25%").alignment = ALIGN_C
    ws_val.cell(row=30, column=6).fill = FILL_MBLUE
    set_formula(ws_val, 30, 7, "=SUMPRODUCT(B27:B29,G27:G29)", FMT_PRICE, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 30, 8, "=G30/$C$6-1", FMT_PCT, bold=True, fill=FILL_MBLUE, border=BORDER_TOTAL)

    # Section 4: Key Financial Summary Table (Rows 32-41) for clean audit/report extraction
    style_section(ws_val, 32, 8, "4. EXECUTIVE FINANCIAL SUMMARY (GAAP Basis + Non-GAAP EPS Memo, USD Millions)")
    style_col_headers(ws_val, 33, ["Metric", "FY2024A", "FY2025A", "FY2026P", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    fin_sum_rows = [
        (34, "Net Revenue ($M)", "'Income Statement'", 5, FMT_USD),
        (35, "GAAP Gross Margin (%)", "'Income Statement'", 9, FMT_PCT),
        (36, "GAAP Operating Income ($M)", "'Income Statement'", 13, FMT_USD),
        (37, "GAAP Operating Margin (%)", "'Income Statement'", 14, FMT_PCT),
        (38, "GAAP EBITDA ($M)", "'Income Statement'", 31, FMT_USD),
        (39, "GAAP Net Income ($M)", "'Income Statement'", 21, FMT_USD),
        (40, "GAAP Diluted EPS ($)", "'Income Statement'", 26, FMT_EPS),
        (41, "Non-GAAP Diluted EPS ($ — Memo)", "'Income Statement'", 38, FMT_EPS),
        (42, "Free Cash Flow ($M)", "'Cash Flow Statement'", 35, FMT_USD),
    ]
    # Map Summary cols B..H (2..8) to IS/CF cols E..K (5..11 = FY24A..FY30E)
    for r, lbl, sh, src_r, fmt in fin_sum_rows:
        set_label(ws_val, r, 1, lbl, bold=(r in (34, 36, 40, 42)))
        for idx_c, col in enumerate(range(2, 9)):
            src_cl = get_column_letter(5 + idx_c)
            set_formula(ws_val, r, col, f"={sh}!{src_cl}{src_r}", fmt, bold=(r in (34, 36, 40, 42)), link=True)

    # Section 5: Rating Scale & Data Governance Note
    style_section(ws_val, 44, 8, "5. GOVERNANCE, RATING SCALE & SOURCES")
    notes_val = [
        "Standardized Rating Scale: BUY >= +15.0% implied 12M return | HOLD -10.0% to +15.0% | SELL <= -10.0%.",
        "Primary Sources: SEC EDGAR CIK 0001090872 (FY2025 Form 10-K filed 2025-12-22; Q3 FY2026 Form 10-Q filed 2026-09-01; Q4 FY2026 Form 8-K filed 2026-11-23; June 25, 2026 Form 8-K; 2026 DEF 14A); Yahoo Finance (2026-11-27 close).",
        "Accounting Policy: Stock-Based Compensation (SBC) is strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF UFCF. Operating leases are expensed in EBIT and excluded from gross debt.",
        "Draft Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst Sign-Off: [ANALYST NAME — REVIEW REQUIRED].",
    ]
    for i, nt in enumerate(notes_val):
        r = 45 + i
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws_val.cell(row=r, column=1, value=nt)
        c.font = FONT_NOTE
        c.alignment = ALIGN_L

    # Add Active Output Dashboard to Scenarios tab (Rows 71-78)
    style_section(ws_sc, 71, 8, "ACTIVE SCENARIO LIVE OUTPUT SUMMARY (Updates Automatically When Case C4 Changes)")
    style_col_headers(ws_sc, 72, ["Output Metric", "Units", "FY2026P", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    sc_out_rows = [
        (73, "Net Revenue", "$M", "'Income Statement'", 5, FMT_USD),
        (74, "GAAP Operating Income (EBIT)", "$M", "'Income Statement'", 13, FMT_USD),
        (75, "GAAP Operating Margin", "%", "'Income Statement'", 14, FMT_PCT),
        (76, "GAAP Diluted EPS", "$/sh", "'Income Statement'", 26, FMT_EPS),
        (77, "Non-GAAP Diluted EPS (Memo)", "$/sh", "'Income Statement'", 38, FMT_EPS),
        (78, "Free Cash Flow (FCF)", "$M", "'Cash Flow Statement'", 35, FMT_USD),
    ]
    for r, lbl, u, sh, sr, fmt in sc_out_rows:
        set_label(ws_sc, r, 1, lbl, bold=(r in (73, 76, 78)))
        ws_sc.cell(row=r, column=2, value=u).alignment = ALIGN_C
        for ci in range(6):  # Cols C..H -> G..L on IS/CF
            src_cl = get_column_letter(7 + ci)
            set_formula(ws_sc, r, 3 + ci, f"={sh}!{src_cl}{sr}", fmt, bold=(r in (73, 76, 78)), link=True)

    # Set clean column widths across all 9 tabs (no ### truncation)
    col_widths = {
        "Revenue Model": {1: 48, 2: 9, **{c: 13 for c in range(3, 13)}},
        "Income Statement": {1: 48, 2: 9, **{c: 13 for c in range(3, 13)}},
        "Cash Flow Statement": {1: 50, 2: 9, **{c: 13 for c in range(3, 13)}},
        "Balance Sheet": {1: 50, 2: 9, **{c: 13 for c in range(3, 13)}},
        "Scenarios": {1: 44, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 62},
        "WACC": {1: 44, 2: 12, 3: 16, 4: 14, 5: 20, 6: 30},
        "DCF": {1: 48, 2: 14, 3: 16, 4: 14, 5: 16, 6: 26, 7: 15, 8: 15, 9: 18},
        "Comparable Companies": {1: 36, 2: 10, 3: 14, 4: 14, 5: 15, 6: 14, 7: 16, 8: 15, 9: 14, 10: 15, 11: 14, 12: 13, 13: 14, 14: 13},
        "Valuation Summary": {1: 42, 2: 26, 3: 16, 4: 14, 5: 28, 6: 14, 7: 16, 8: 44},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for ci, w in widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = "C4" if sname in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet") else "A4"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved initial workbook to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

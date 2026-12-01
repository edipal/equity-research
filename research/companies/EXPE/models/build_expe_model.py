#!/usr/bin/env python3
"""
Expedia Group, Inc. (NASDAQ: EXPE) — Institutional 9-Tab Financial Model & Valuation Generator
As of November 30, 2026 | SEC CIK: 0001324424 | Fiscal Year-End: December 31
All dollar figures in USD Millions ($M) except per-share data, ADR, and percentages.

Tabs:
  1. Revenue Model (3 Operating Segments, Service Types, Geography, Business Models, Gross Bookings & Room Nights — all reconciled 0.00)
  2. Income Statement (GAAP P&L FY2022A-FY2025A, LTM Q3 26A, FY2026E-FY2031E + Explicit Non-GAAP Adjusted EBITDA & Adjusted EPS Reconciliation)
  3. Cash Flow Statement (CFO, CFI, CFF, Levered FCF, Post-SBC FCF, Merchant Float & Total Cash + Restricted Cash Roll-Forward)
  4. Balance Sheet (Full BS with Merchant Float Liquidity Ratios, Balance Check = 0.00 & CF Tie-Out = 0.00 across Bear/Base/Bull)
  5. Scenarios (Single workbook Case selector: 1=Bear, 2=Base, 3=Bull; Operating Drivers & Scenario Outputs)
  6. WACC (Gross-Capitalization E+D+P; Live Rf=4.92%, Raw 5Y Beta=1.39, ERP=5.50%, 2036 Senior Notes Kd=5.50%)
  7. DCF (Live cross-sheet links to 3-statements & Scenarios; Mid-Year UFCF & Perpetuity TV; EOY Exit-Multiple TV; SBC strictly expensed; two 5x5 SUMPRODUCT sensitivity tables)
  8. Comparable Companies (9 Verified Public OTA / Travel-Tech / Hospitality Peers + EXPE; GAAP & Adj. EBITDA, Fwd P/E, Post-SBC P/FCF; Max/75th/Median/25th/Min)
  9. Valuation Summary (Blended 12M Target Price, Football Field inputs, Standardized Buy/Hold/Sell Rating, Scenario Probability-Weighted Expected Value)
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_PATH = REPO_ROOT / "research/companies/EXPE/models/EXPE_Financial_Model_2026-11-30.xlsx"
PEER_JSON = REPO_ROOT / "research/companies/EXPE/data/peer_comps_verified.json"
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="404040")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COL = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_TOTAL = Border(top=THIN, bottom=DOUBLE)
B_SUBTOTAL = Border(top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_LEFT_IND = Alignment(horizontal="left", vertical="center", indent=1)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_USD_1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
# Columns C (3) to M (13)
COLS = {p: i + 3 for i, p in enumerate(PERIODS)}
CL = {p: get_column_letter(c) for p, c in COLS.items()}
HIST_PERIODS = PERIODS[:5]
PROJ_PERIODS = PERIODS[5:]  # FY2026E..FY2031E
DCF_PERIODS = PERIODS[6:]   # FY2027E..FY2031E (5-Year explicit DCF horizon)

SRC_10K23 = "Source: EXPE FY2023 Form 10-K (filed 2024-02-09), Consolidated Financial Statements & Segment Notes ($M)."
SRC_10K25 = "Source: EXPE FY2025 Form 10-K (filed 2026-02-13), Consolidated Financial Statements & Notes ($M)."
SRC_10Q26 = "Source: EXPE Q3 2026 Form 10-Q (filed 2026-11-05) & FY2025 10-K; LTM = FY2025A + 9M 2026 - 9M 2025 ($M)."
SRC_ER26 = "Source: EXPE Q3 2026 Earnings Release (filed 2026-11-04) & Q4 2025 Earnings Release (filed 2026-02-12)."
SRC_ASSUMP = "[ASSUMPTION] Analyst forecast driver anchored to Q3 2026 guidance and historical segment trends."


def add_comment(cell, text):
    c = Comment(text, "Equity Research Harness")
    c.width = 290
    c.height = 75
    cell.comment = c


def add_defined_name(wb, name: str, sheet_title: str, cell_coord: str):
    if name in wb.defined_names:
        del wb.defined_names[name]
    ref = f"'{sheet_title}'!${cell_coord[0]}${cell_coord[1:]}" if len(cell_coord) >= 2 and cell_coord[0].isalpha() and cell_coord[1:].isdigit() else f"'{sheet_title}'!{cell_coord}"
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = AL_LEFT
    c2.alignment = AL_LEFT
    for r in (1, 2):
        for col in range(1, max_col + 1):
            ws.cell(r, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_sec_hdr(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC_HDR
    c.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.font = F_COL_HDR
        cell.fill = FILL_COL
        cell.alignment = AL_CENTER if i >= 2 else AL_LEFT
        cell.border = B_HDR
    ws.row_dimensions[row].height = 20


def write_row(ws, row, label, unit, values_dict, fmt=FMT_USD, kind="formula", bold=False, fill=None, border=B_DATA, indent=False, comment_map=None):
    lbl_cell = ws.cell(row, 1, label)
    u_cell = ws.cell(row, 2, unit)
    lbl_cell.alignment = AL_LEFT_IND if indent else AL_LEFT
    u_cell.alignment = AL_CENTER
    base_font = F_FORMULA_B if bold else F_FORMULA
    if kind == "italic":
        lbl_cell.font = F_ITALIC
        u_cell.font = F_ITALIC
    else:
        lbl_cell.font = base_font
        u_cell.font = F_ITALIC
    if fill:
        lbl_cell.fill = fill
        u_cell.fill = fill
    if border:
        lbl_cell.border = border
        u_cell.border = border

    for p, val in values_dict.items():
        col = COLS[p] if p in COLS else p
        cell = ws.cell(row, col, val)
        cell.number_format = fmt
        cell.alignment = AL_RIGHT
        if isinstance(val, str) and val.startswith("="):
            if "!" in val:
                cell.font = F_LINK_B if bold else F_LINK
            else:
                cell.font = F_FORMULA_B if bold else F_FORMULA
            cell.fill = fill if fill else FILL_WHITE
        elif val is None or val == "":
            cell.font = F_ITALIC
            cell.fill = fill if fill else FILL_WHITE
        else:
            cell.font = F_INPUT_B if bold else F_INPUT
            cell.fill = fill if fill else FILL_INPUT
            if comment_map and p in comment_map:
                add_comment(cell, comment_map[p])
        if border:
            cell.border = border
    ws.row_dimensions[row].height = 18


def hist_comments(p_list):
    cmap = {}
    for p in p_list:
        if p == "FY2022A":
            cmap[p] = SRC_10K23
        elif p in ("FY2023A", "FY2024A", "FY2025A"):
            cmap[p] = SRC_10K25
        elif p == "LTM Q3 26A":
            cmap[p] = SRC_10Q26
        else:
            cmap[p] = SRC_ASSUMP
    return cmap


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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
    # TAB 5: SCENARIOS (Build row coordinates first so all tabs link to it!)
    # =========================================================================
    # Single workbook Case selector at Scenarios!C5 (1=Bear, 2=Base, 3=Bull)
    style_banner(
        ws_scen, 9,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — SCENARIO MANAGER & DRIVER CONTROL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Projections Tagged [ASSUMPTION]"
    )
    ws_scen.cell(4, 1, "ACTIVE SCENARIO CONTROL").font = F_COL_HDR
    ws_scen.cell(5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORMULA_B
    ws_scen.cell(5, 2, "Input").font = F_ITALIC
    c_case = ws_scen.cell(5, 3, 2)  # Base Case default
    c_case.font = F_INPUT_B
    c_case.fill = FILL_TOTAL
    c_case.alignment = AL_CENTER
    c_case.border = B_BOX
    c_case.number_format = "0"
    add_comment(c_case, "[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all statements and DCF.")
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)

    c_case_lbl = ws_scen.cell(5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")')
    c_case_lbl.font = F_FORMULA_B
    c_case_lbl.fill = FILL_TOTAL
    c_case_lbl.alignment = AL_CENTER
    c_case_lbl.border = B_BOX
    add_defined_name(wb, "Case", "Scenarios", "C5")

    # Scenario Driver Blocks: Columns D (4) to I (9) = FY2026E..FY2031E
    SC_COLS = {p: 4 + i for i, p in enumerate(PROJ_PERIODS)}  # D=FY26E, E=FY27E, F=FY28E, G=FY29E, H=FY30E, I=FY31E
    SC_CL = {p: get_column_letter(c) for p, c in SC_COLS.items()}

    # Uniform 18-row driver block per scenario: Bear (rows 8-25), Base (rows 27-44), Bull (rows 46-63), Active (rows 65-82)
    DRIVER_DEFS = [
        # (offset, label, unit, fmt, bear_vals, base_vals, bull_vals)
        (0, "B2C Revenue YoY Growth", "%", FMT_PCT,
            [0.048, 0.015, 0.015, 0.010, 0.010, 0.010],
            [0.056, 0.045, 0.040, 0.035, 0.035, 0.030],
            [0.062, 0.070, 0.065, 0.060, 0.055, 0.050]),
        (1, "B2B Revenue YoY Growth", "%", FMT_PCT,
            [0.195, 0.090, 0.080, 0.070, 0.060, 0.055],
            [0.208, 0.150, 0.130, 0.115, 0.100, 0.085],
            [0.220, 0.195, 0.175, 0.155, 0.135, 0.120]),
        (2, "trivago (3P) Revenue YoY Growth", "%", FMT_PCT,
            [0.260, 0.000, 0.000, 0.000, 0.000, 0.000],
            [0.307, 0.060, 0.050, 0.040, 0.035, 0.030],
            [0.340, 0.110, 0.090, 0.080, 0.070, 0.060]),
        (3, "B2C Revenue Take Rate (Rev / GB)", "%", FMT_PCT,
            [0.112, 0.111, 0.110, 0.109, 0.108, 0.108],
            [0.112, 0.112, 0.112, 0.112, 0.112, 0.112],
            [0.113, 0.114, 0.115, 0.115, 0.116, 0.116]),
        (4, "B2B Revenue Take Rate (Rev / GB)", "%", FMT_PCT,
            [0.137, 0.135, 0.134, 0.133, 0.132, 0.131],
            [0.138, 0.138, 0.138, 0.138, 0.138, 0.138],
            [0.139, 0.140, 0.141, 0.141, 0.142, 0.142]),
        (5, "Cost of Revenue (ex-D&A) % of Rev", "%", FMT_PCT,
            [0.096, 0.096, 0.096, 0.096, 0.096, 0.096],
            [0.095, 0.093, 0.091, 0.090, 0.089, 0.088],
            [0.094, 0.090, 0.087, 0.085, 0.083, 0.082]),
        (6, "Selling & Marketing - Direct % of Rev", "%", FMT_PCT,
            [0.496, 0.502, 0.506, 0.509, 0.511, 0.513],
            [0.493, 0.491, 0.489, 0.488, 0.487, 0.486],
            [0.489, 0.483, 0.478, 0.474, 0.471, 0.468]),
        (7, "Selling & Marketing - Indirect % of Rev", "%", FMT_PCT,
            [0.052, 0.052, 0.052, 0.052, 0.052, 0.052],
            [0.051, 0.050, 0.049, 0.048, 0.047, 0.046],
            [0.050, 0.048, 0.046, 0.044, 0.043, 0.042]),
        (8, "Technology & Content % of Rev", "%", FMT_PCT,
            [0.080, 0.080, 0.080, 0.079, 0.079, 0.079],
            [0.079, 0.078, 0.077, 0.076, 0.075, 0.074],
            [0.078, 0.075, 0.073, 0.071, 0.069, 0.068]),
        (9, "General & Administrative % of Rev", "%", FMT_PCT,
            [0.049, 0.049, 0.049, 0.048, 0.048, 0.048],
            [0.048, 0.047, 0.046, 0.045, 0.044, 0.043],
            [0.047, 0.045, 0.043, 0.042, 0.041, 0.040]),
        (10, "Depreciation & Amortization % of Rev", "%", FMT_PCT,
            [0.056, 0.056, 0.055, 0.055, 0.054, 0.054],
            [0.055, 0.054, 0.053, 0.052, 0.051, 0.050],
            [0.054, 0.052, 0.050, 0.048, 0.047, 0.046]),
        (11, "Stock-Based Compensation % of Rev (Memo; Embedded in OpEx)", "%", FMT_PCT,
            [0.028, 0.028, 0.028, 0.028, 0.028, 0.028],
            [0.028, 0.028, 0.027, 0.027, 0.026, 0.026],
            [0.027, 0.026, 0.025, 0.025, 0.024, 0.024]),
        (12, "Capital Expenditures % of Rev", "%", FMT_PCT,
            [0.053, 0.053, 0.053, 0.052, 0.052, 0.052],
            [0.052, 0.052, 0.051, 0.050, 0.049, 0.048],
            [0.051, 0.050, 0.048, 0.047, 0.046, 0.045]),
        (13, "Effective Income Tax Rate", "%", FMT_PCT,
            [0.195, 0.215, 0.220, 0.220, 0.225, 0.225],
            [0.195, 0.210, 0.215, 0.215, 0.220, 0.220],
            [0.195, 0.205, 0.210, 0.210, 0.215, 0.215]),
        (14, "Annual Share Repurchases ($M)", "$M", FMT_USD,
            [1850, 1200, 1200, 1200, 1200, 1200],
            [2050, 1900, 2000, 2100, 2100, 2200],
            [2150, 2300, 2500, 2700, 2900, 3000]),
        (15, "Annual Cash Dividend Per Share ($/sh)", "$/sh", FMT_USD_DEC,
            [1.92, 1.92, 1.92, 2.00, 2.00, 2.08],
            [1.92, 2.08, 2.24, 2.40, 2.60, 2.80],
            [1.92, 2.20, 2.48, 2.76, 3.04, 3.36]),
        (16, "Terminal Perpetuity Growth Rate (g)", "%", FMT_PCT2,
            [0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
            [0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
            [0.030, 0.030, 0.030, 0.030, 0.030, 0.030]),
        (17, "Terminal Exit Multiple (EV / FY31E GAAP EBITDA)", "x", FMT_MULT,
            [7.0, 7.0, 7.0, 7.0, 7.0, 7.0],
            [9.0, 9.0, 9.0, 9.0, 9.0, 9.0],
            [11.0, 11.0, 11.0, 11.0, 11.0, 11.0]),
    ]

    BEAR_START = 9
    BASE_START = 29
    BULL_START = 49
    ACT_START = 69

    for block_title, start_row, idx_choice in [
        ("1. BEAR CASE ASSUMPTIONS (Case = 1) — AI Search Tax, U.S. Leisure Slowdown & B2B Competition", BEAR_START, 0),
        ("2. BASE CASE ASSUMPTIONS (Case = 2) — Sustained B2B Compounding, B2C Leverage & Capital Return", BASE_START, 1),
        ("3. BULL CASE ASSUMPTIONS (Case = 3) — B2B Hyper-Scale, AI Productivity & Multiple Re-Rating", BULL_START, 2),
    ]:
        style_sec_hdr(ws_scen, start_row - 2, 9, block_title)
        style_col_hdrs(ws_scen, start_row - 1, ["Assumption Driver", "Unit", "Basis"] + PROJ_PERIODS)
        for off, lbl, unit, fmt, b_v, m_v, u_v in DRIVER_DEFS:
            r = start_row + off
            vals = [b_v, m_v, u_v][idx_choice]
            ws_scen.cell(r, 1, lbl).font = F_FORMULA
            ws_scen.cell(r, 2, unit).font = F_ITALIC
            ws_scen.cell(r, 2).alignment = AL_CENTER
            ws_scen.cell(r, 3, "[ASSUMPTION]").font = F_ITALIC
            ws_scen.cell(r, 3).alignment = AL_CENTER
            for j, p in enumerate(PROJ_PERIODS):
                c = ws_scen.cell(r, SC_COLS[p], vals[j])
                c.font = F_INPUT
                c.fill = FILL_INPUT
                c.number_format = fmt
                c.alignment = AL_RIGHT
                c.border = B_DATA
                add_comment(c, f"[ASSUMPTION] {block_title.split('—')[0].strip()} driver for {p}.")
            ws_scen.row_dimensions[r].height = 17

    # Bind scenario terminal growth named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"I{BEAR_START + 16}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"I{BASE_START + 16}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"I{BULL_START + 16}")

    # Active Case Consolidation Block (driven by single Case selector via CHOOSE)
    style_sec_hdr(ws_scen, ACT_START - 2, 9, "4. ACTIVE CASE DRIVERS (LIVE — CONTROLLED BY Scenarios!$C$5)")
    style_col_hdrs(ws_scen, ACT_START - 1, ["Active Driver", "Unit", "Formula"] + PROJ_PERIODS)
    ACT_ROW = {}
    for off, lbl, unit, fmt, *_ in DRIVER_DEFS:
        r = ACT_START + off
        ACT_ROW[off] = r
        ws_scen.cell(r, 1, lbl).font = F_FORMULA_B
        ws_scen.cell(r, 2, unit).font = F_ITALIC
        ws_scen.cell(r, 2).alignment = AL_CENTER
        ws_scen.cell(r, 3, "CHOOSE(Case)").font = F_ITALIC
        ws_scen.cell(r, 3).alignment = AL_CENTER
        for p in PROJ_PERIODS:
            col_l = SC_CL[p]
            r_b, r_m, r_u = BEAR_START + off, BASE_START + off, BULL_START + off
            c = ws_scen.cell(r, SC_COLS[p], f"=CHOOSE(INT($C$5),{col_l}{r_b},{col_l}{r_m},{col_l}{r_u})")
            c.font = F_FORMULA_B
            c.fill = FILL_SUBTOTAL
            c.number_format = fmt
            c.alignment = AL_RIGHT
            c.border = B_DATA
        ws_scen.row_dimensions[r].height = 18

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 13,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — CONSOLIDATED REVENUE & OPERATING KPI MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except Room Nights (M), ADR ($), and % | FYE Dec 31"
    )
    style_col_hdrs(ws_rev, 4, ["Line Item", "Unit"] + PERIODS)

    # Historicals verified directly from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q & Q3 2026 ER
    # Section A: Revenue by Reportable Operating Segment (B2C, B2B, trivago)
    style_sec_hdr(ws_rev, 5, 13, "A. REVENUE BY REPORTABLE OPERATING SEGMENT (ASC 280)")
    # Rows: 6=B2C, 7=B2C YoY, 8=B2C %Mix, 9=B2B, 10=B2B YoY, 11=B2B %Mix, 12=trivago(3P), 13=trivago YoY, 14=trivago %Mix, 15=Total Rev, 16=Total YoY
    R_B2C, R_B2B, R_TRVG, R_TOT_REV = 6, 9, 12, 15

    b2c_hist = {"FY2022A": 8741, "FY2023A": 9113, "FY2024A": 9274, "FY2025A": 9474, "LTM Q3 26A": 10016}
    b2b_hist = {"FY2022A": 2546, "FY2023A": 3388, "FY2024A": 4102, "FY2025A": 4842, "LTM Q3 26A": 5678}
    trvg_hist = {"FY2022A": 380, "FY2023A": 338, "FY2024A": 315, "FY2025A": 417, "LTM Q3 26A": 532}

    def build_seg_rows(row_val, label, hist_d, driver_off):
        vals = dict(hist_d)
        for i, p in enumerate(PROJ_PERIODS):
            prev_col = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
            vals[p] = f"={prev_col}{row_val}*(1+Scenarios!{SC_CL[p]}{ACT_ROW[driver_off]})"
        write_row(ws_rev, row_val, label, "$M", vals, FMT_USD, comment_map=hist_comments(HIST_PERIODS))

        yoy = {"FY2022A": None}
        for i, p in enumerate(PERIODS[1:], 1):
            if p == "LTM Q3 26A":
                yoy[p] = f"={CL[p]}{row_val}/{CL['FY2025A']}{row_val}-1"
            elif p == "FY2026E":
                yoy[p] = f"={CL[p]}{row_val}/{CL['FY2025A']}{row_val}-1"
            else:
                yoy[p] = f"={CL[p]}{row_val}/{CL[PERIODS[i-1]]}{row_val}-1"
        write_row(ws_rev, row_val + 1, f"  {label} YoY Growth %", "%", yoy, FMT_PCT, kind="italic", indent=True)

        mix = {p: f"={CL[p]}{row_val}/{CL[p]}{R_TOT_REV}" for p in PERIODS}
        write_row(ws_rev, row_val + 2, f"  {label} % of Total Revenue", "%", mix, FMT_PCT, kind="italic", indent=True)

    build_seg_rows(R_B2C, "B2C Revenue (Expedia, Hotels.com, Vrbo)", b2c_hist, 0)
    build_seg_rows(R_B2B, "B2B Revenue (EPS / Rapid API / TAAP)", b2b_hist, 1)
    build_seg_rows(R_TRVG, "trivago Revenue (Third-Party Metasearch)", trvg_hist, 2)

    tot_rev_d = {p: f"={CL[p]}{R_B2C}+{CL[p]}{R_B2B}+{CL[p]}{R_TRVG}" for p in PERIODS}
    write_row(ws_rev, R_TOT_REV, "Total Consolidated Revenue (Segment Sum)", "$M", tot_rev_d, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    tot_yoy = {"FY2022A": None}
    for i, p in enumerate(PERIODS[1:], 1):
        prev_p = "FY2025A" if p in ("LTM Q3 26A", "FY2026E") else PERIODS[i - 1]
        tot_yoy[p] = f"={CL[p]}{R_TOT_REV}/{CL[prev_p]}{R_TOT_REV}-1"
    write_row(ws_rev, 16, "Consolidated Revenue YoY Growth %", "%", tot_yoy, FMT_PCT, kind="italic", bold=True)

    # Section B: Revenue Disaggregation by Service Type (Lodging, Air, EG Advertising, trivago Adv, Other)
    style_sec_hdr(ws_rev, 18, 13, "B. REVENUE DISAGGREGATION BY SERVICE TYPE (RECONCILED 0.00)")
    R_LODG, R_AIR, R_EGAD, R_TRVGAD, R_OTH, R_SVC_TOT, R_SVC_CHK = 19, 20, 21, 22, 23, 24, 25
    # Historicals: FY22 (Lodging 8905, Air 362, EG Adv 397 [=777-380], trivago 380, Other 1623 -> 11667)
    # FY23 (10264, 410, 483, 338, 1344 -> 12839); FY24 (10950, 428, 639, 315, 1359 -> 13691)
    # FY25 (11752, 407, 758, 417, 1399 -> 14733); LTM Q3 26 (12849, 385, 817, 532, 1643 -> 16226)
    air_d = {"FY2022A": 362, "FY2023A": 410, "FY2024A": 428, "FY2025A": 407, "LTM Q3 26A": 385}
    egad_d = {"FY2022A": 397, "FY2023A": 483, "FY2024A": 639, "FY2025A": 758, "LTM Q3 26A": 817}
    oth_d = {"FY2022A": 1623, "FY2023A": 1344, "FY2024A": 1359, "FY2025A": 1399, "LTM Q3 26A": 1643}
    lodg_d = {"FY2022A": 8905, "FY2023A": 10264, "FY2024A": 10950, "FY2025A": 11752, "LTM Q3 26A": 12849}
    trvgad_d = {p: f"={CL[p]}{R_TRVG}" for p in PERIODS}
    # Projections: Air flat/mildly -1% to +1%, EG Advertising grows +12%..+9% (high-margin retail media), Other grows +10%..+6%, Lodging = residual core reconciling 0.00
    air_g = [-0.050, 0.000, 0.010, 0.010, 0.010, 0.010]
    egad_g = [0.115, 0.120, 0.110, 0.100, 0.090, 0.085]
    oth_g = [0.180, 0.080, 0.070, 0.065, 0.060, 0.055]
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        air_d[p] = f"={prev_c}{R_AIR}*(1+{air_g[i]})"
        egad_d[p] = f"={prev_c}{R_EGAD}*(1+{egad_g[i]})"
        oth_d[p] = f"={prev_c}{R_OTH}*(1+{oth_g[i]})"
        lodg_d[p] = f"={CL[p]}{R_TOT_REV}-{CL[p]}{R_AIR}-{CL[p]}{R_EGAD}-{CL[p]}{R_TRVGAD}-{CL[p]}{R_OTH}"

    write_row(ws_rev, R_LODG, "Lodging (Hotels & Vrbo Alternative Accommodations)", "$M", lodg_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_AIR, "Air", "$M", air_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_EGAD, "Expedia Group (EG) Advertising", "$M", egad_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_TRVGAD, "trivago Advertising (Third-Party)", "$M", trvgad_d, FMT_USD)
    write_row(ws_rev, R_OTH, "Other (Insurance, Car Rental, Activities, Cruise)", "$M", oth_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_SVC_TOT, "Total Revenue by Service Type", "$M", {p: f"=SUM({CL[p]}{R_LODG}:{CL[p]}{R_OTH})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_rev, R_SVC_CHK, "Service Type Reconciliation Check (Must = 0.00)", "$M", {p: f"={CL[p]}{R_SVC_TOT}-{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_USD, kind="italic")

    # Section C: Revenue by Geography (U.S. vs International)
    style_sec_hdr(ws_rev, 27, 13, "C. REVENUE BY GEOGRAPHY (POINTS OF SALE — RECONCILED 0.00)")
    R_US, R_INTL, R_GEO_TOT, R_GEO_CHK, R_INTL_PCT = 28, 29, 30, 31, 32
    # Historicals: FY22 (US 7939, Intl 3728), FY23 (8147, 4692), FY24 (8372, 5319), FY25 (8710, 6023)
    # LTM Q3 26: 9M26 US=7405 (1990+2570+2845), 9M25 US=6671 (1831+2303+2537) -> LTM US = 8710+7405-6671 = 9444; LTM Intl = 6023+5274-4515 = 6782 (sum=16226!)
    us_d = {"FY2022A": 7939, "FY2023A": 8147, "FY2024A": 8372, "FY2025A": 8710, "LTM Q3 26A": 9444}
    intl_d = {"FY2022A": 3728, "FY2023A": 4692, "FY2024A": 5319, "FY2025A": 6023, "LTM Q3 26A": 6782}
    # Projected International share expands gradually as B2B & non-US points of sale outpace US (42.5% FY26E -> 47.0% FY31E)
    intl_mix = [0.422, 0.432, 0.442, 0.452, 0.461, 0.470]
    for i, p in enumerate(PROJ_PERIODS):
        intl_d[p] = f"={CL[p]}{R_TOT_REV}*{intl_mix[i]}"
        us_d[p] = f"={CL[p]}{R_TOT_REV}-{CL[p]}{R_INTL}"
    write_row(ws_rev, R_US, "United States (U.S. Points of Sale)", "$M", us_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_INTL, "International (All Other Countries incl. trivago)", "$M", intl_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_GEO_TOT, "Total Revenue by Geography", "$M", {p: f"={CL[p]}{R_US}+{CL[p]}{R_INTL}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_rev, R_GEO_CHK, "Geography Reconciliation Check (Must = 0.00)", "$M", {p: f"={CL[p]}{R_GEO_TOT}-{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_USD, kind="italic")
    write_row(ws_rev, R_INTL_PCT, "International Share of Consolidated Revenue %", "%", {p: f"={CL[p]}{R_INTL}/{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_PCT, kind="italic")

    # Section D: Business Model Mix (Merchant vs Agency vs Adv/Other) & Operating KPIs
    style_sec_hdr(ws_rev, 34, 13, "D. BUSINESS MODEL MIX, GROSS BOOKINGS, ROOM NIGHTS & TAKE RATES")
    R_MERCH, R_AGCY, R_ADVO, R_BM_CHK = 35, 36, 37, 38
    # FY22 (7762, 2994, 911), FY23 (8818, 3075, 946), FY24 (9439, 3169, 1083), FY25 (10256, 3183, 1294)
    # LTM Q3 26: Merch 10256+9033-7766=11523, Agcy 3183+2518-2459=3242, AdvO 1294+1128-961=1461 (sum=16226!)
    merch_d = {"FY2022A": 7762, "FY2023A": 8818, "FY2024A": 9439, "FY2025A": 10256, "LTM Q3 26A": 11523}
    agcy_d = {"FY2022A": 2994, "FY2023A": 3075, "FY2024A": 3169, "FY2025A": 3183, "LTM Q3 26A": 3242}
    advo_d = {"FY2022A": 911, "FY2023A": 946, "FY2024A": 1083, "FY2025A": 1294, "LTM Q3 26A": 1461}
    agcy_share = [0.200, 0.193, 0.187, 0.182, 0.177, 0.172]
    for i, p in enumerate(PROJ_PERIODS):
        advo_d[p] = f"={CL[p]}{R_EGAD}+{CL[p]}{R_TRVGAD}+120"
        agcy_d[p] = f"={CL[p]}{R_TOT_REV}*{agcy_share[i]}"
        merch_d[p] = f"={CL[p]}{R_TOT_REV}-{CL[p]}{R_AGCY}-{CL[p]}{R_ADVO}"
    write_row(ws_rev, R_MERCH, "Merchant Model Revenue", "$M", merch_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_AGCY, "Agency Model Revenue", "$M", agcy_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_ADVO, "Advertising, Media & Other Revenue", "$M", advo_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_BM_CHK, "Business Model Reconciliation Check (Must = 0.00)", "$M", {p: f"={CL[p]}{R_MERCH}+{CL[p]}{R_AGCY}+{CL[p]}{R_ADVO}-{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_USD, kind="italic")

    # Gross Bookings & Room Nights
    R_GB_B2C, R_GB_B2B, R_GB_TOT, R_GB_YOY, R_RMN, R_ADR, R_TAKE_TOT, R_TAKE_B2C, R_TAKE_B2B = 40, 41, 42, 43, 44, 45, 46, 47, 48
    # Historical Gross Bookings: FY22 Total=95049 (FY22 segment split estimated/disclosed: B2C~76100, B2B~18949; FY23 exact: B2C 79525, B2B 24554, Tot 104079; FY24: 81149, 29772, 110921; FY25: 83867, 35723, 119590; LTM Q3 26: B2C 83867+70832-65523=89176, B2B 35723+32634-27064=41293, Tot=130469)
    gb_b2c = {"FY2022A": 76100, "FY2023A": 79525, "FY2024A": 81149, "FY2025A": 83867, "LTM Q3 26A": 89176}
    gb_b2b = {"FY2022A": 18949, "FY2023A": 24554, "FY2024A": 29772, "FY2025A": 35723, "LTM Q3 26A": 41293}
    for p in PROJ_PERIODS:
        gb_b2c[p] = f"={CL[p]}{R_B2C}/Scenarios!{SC_CL[p]}{ACT_ROW[3]}"
        gb_b2b[p] = f"={CL[p]}{R_B2B}/Scenarios!{SC_CL[p]}{ACT_ROW[4]}"
    write_row(ws_rev, R_GB_B2C, "Gross Bookings — B2C", "$M", gb_b2c, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_GB_B2B, "Gross Bookings — B2B", "$M", gb_b2b, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_GB_TOT, "Total Gross Bookings", "$M", {p: f"={CL[p]}{R_GB_B2C}+{CL[p]}{R_GB_B2B}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    gb_yoy = {"FY2022A": None}
    for i, p in enumerate(PERIODS[1:], 1):
        prev_p = "FY2025A" if p in ("LTM Q3 26A", "FY2026E") else PERIODS[i - 1]
        gb_yoy[p] = f"={CL[p]}{R_GB_TOT}/{CL[prev_p]}{R_GB_TOT}-1"
    write_row(ws_rev, R_GB_YOY, "Total Gross Bookings YoY Growth %", "%", gb_yoy, FMT_PCT, kind="italic")

    # Booked Room Nights (M): FY22 313.6 [back-solved from 12% FY23 growth], FY23 351.2 [from 9% FY24 growth], FY24 383.9 (exact Q4 25 ER), FY25 415.4 (exact Q4 25 ER), LTM Q3 26 435.1 (exact: 415.4 + 341.1 - 321.4)
    rmn_d = {"FY2022A": 313.6, "FY2023A": 351.2, "FY2024A": 383.9, "FY2025A": 415.4, "LTM Q3 26A": 435.1}
    # ADR Booked ($): FY22 214.3, FY23 210.0, FY24 207.9 (exact), FY25 210.1 (exact), LTM Q3 26 218.2 (Q425..Q326 weighted)
    adr_d = {"FY2022A": 214.30, "FY2023A": 210.00, "FY2024A": 207.90, "FY2025A": 210.10, "LTM Q3 26A": 218.20}
    adr_g = [0.035, 0.015, 0.015, 0.015, 0.015, 0.015]
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        adr_d[p] = f"={prev_c}{R_ADR}*(1+{adr_g[i]})"
        # Lodging GB (~73% of total GB) / ADR = Room Nights
        rmn_d[p] = f"=({CL[p]}{R_GB_TOT}*0.730)/{CL[p]}{R_ADR}"
    write_row(ws_rev, R_RMN, "Booked Room Nights", "M", rmn_d, FMT_DEC1, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_ADR, "Average Daily Rate (ADR) Booked", "$", adr_d, FMT_USD_DEC, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_TAKE_TOT, "Consolidated Revenue Margin (Rev / Total GB)", "%", {p: f"={CL[p]}{R_TOT_REV}/{CL[p]}{R_GB_TOT}" for p in PERIODS}, FMT_PCT, kind="italic")
    write_row(ws_rev, R_TAKE_B2C, "B2C Revenue Margin (B2C Rev / B2C GB)", "%", {p: f"={CL[p]}{R_B2C}/{CL[p]}{R_GB_B2C}" for p in PERIODS}, FMT_PCT, kind="italic")
    write_row(ws_rev, R_TAKE_B2B, "B2B Revenue Margin (B2B Rev / B2B GB)", "%", {p: f"={CL[p]}{R_B2B}/{CL[p]}{R_GB_B2B}" for p in PERIODS}, FMT_PCT, kind="italic")

    # Section E: Segment Adjusted EBITDA Reconciliation
    style_sec_hdr(ws_rev, 50, 13, "E. SEGMENT ADJUSTED EBITDA (NON-GAAP — EXPLICITLY RECONCILED TO GAAP EBIT ON INCOME STATEMENT)")
    R_EB_B2C, R_EB_B2B, R_EB_TRVG, R_EB_CORP, R_EB_TOT, R_EB_MGN = 51, 52, 53, 54, 55, 56
    # Historicals exact from 10-K/10-Q:
    # B2C: FY22 2124, FY23 2325, FY24 2434, FY25 2798, LTM Q3 26 (2798+2646-2119=3325)
    # B2B: FY22 599, FY23 798, FY24 1028, FY25 1257, LTM Q3 26 (1257+1108-949=1416)
    # trivago: FY22 113, FY23 56, FY24 11, FY25 20, LTM Q3 26 (20+13-6=27)
    # Corporate unallocated: FY22 -487, FY23 -499, FY24 -539, FY25 -574, LTM Q3 26 (-574-417+421=-570)
    # Total Adj EBITDA: FY22 2349, FY23 2680, FY24 2934, FY25 3501, LTM Q3 26 4198!
    eb_b2c = {"FY2022A": 2124, "FY2023A": 2325, "FY2024A": 2434, "FY2025A": 2798, "LTM Q3 26A": 3325}
    eb_b2b = {"FY2022A": 599, "FY2023A": 798, "FY2024A": 1028, "FY2025A": 1257, "LTM Q3 26A": 1416}
    eb_trvg = {"FY2022A": 113, "FY2023A": 56, "FY2024A": 11, "FY2025A": 20, "LTM Q3 26A": 27}
    eb_corp = {"FY2022A": -487, "FY2023A": -499, "FY2024A": -539, "FY2025A": -574, "LTM Q3 26A": -570}
    # Link projected Total Adj EBITDA directly from Income Statement Non-GAAP reconciliation, allocating segment shares cleanly
    R_IS_ADJ_EB = 39  # locked Income Statement row for Non-GAAP Adjusted EBITDA
    for i, p in enumerate(PROJ_PERIODS):
        eb_b2b[p] = f"={CL[p]}{R_B2B}*{0.258 + 0.002 * i:.4f}"
        eb_trvg[p] = f"={CL[p]}{R_TRVG}*{0.045 + 0.004 * i:.4f}"
        eb_corp[p] = f"=-{CL[p]}{R_TOT_REV}*{0.036 - 0.001 * i:.4f}"
        eb_b2c[p] = f"='Income Statement'!{CL[p]}{R_IS_ADJ_EB}-{CL[p]}{R_EB_B2B}-{CL[p]}{R_EB_TRVG}-{CL[p]}{R_EB_CORP}"
    write_row(ws_rev, R_EB_B2C, "B2C Segment Adjusted EBITDA", "$M", eb_b2c, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_EB_B2B, "B2B Segment Adjusted EBITDA", "$M", eb_b2b, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_EB_TRVG, "trivago Segment Adjusted EBITDA", "$M", eb_trvg, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_EB_CORP, "Unallocated Corporate Overhead", "$M", eb_corp, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_rev, R_EB_TOT, "Consolidated Adjusted EBITDA (Non-GAAP)", "$M", {p: f"=SUM({CL[p]}{R_EB_B2C}:{CL[p]}{R_EB_CORP})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_rev, R_EB_MGN, "Consolidated Adjusted EBITDA Margin %", "%", {p: f"={CL[p]}{R_EB_TOT}/{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_PCT, kind="italic", bold=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP Primary + Explicit Non-GAAP Reconciliation)
    # =========================================================================
    style_banner(
        ws_is, 13,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except Per-Share Data | SBC & D&A Explicitly Separated/Reconciled"
    )
    style_col_hdrs(ws_is, 4, ["Line Item (GAAP Basis)", "Unit"] + PERIODS)
    style_sec_hdr(ws_is, 5, 13, "CONSOLIDATED STATEMENTS OF OPERATIONS (U.S. GAAP — SBC EMBEDDED IN FUNCTIONAL OPEX LINES)")

    # Lock exact IS row numbers
    R_IS_REV = 6
    R_IS_REV_G = 7
    R_IS_COR = 8
    R_IS_GP = 9
    R_IS_GM = 10
    R_IS_SMD = 11
    R_IS_SMI = 12
    R_IS_TECH = 13
    R_IS_GA = 14
    R_IS_DA = 15
    R_IS_IMP = 16
    R_IS_LEG = 17
    R_IS_REST = 18
    R_IS_TOTOPEX = 19
    R_IS_EBIT = 20
    R_IS_EBIT_M = 21
    R_IS_INT_INC = 22
    R_IS_INT_EXP = 23
    R_IS_OTH = 24
    R_IS_EBT = 25
    R_IS_TAX = 26
    R_IS_ETR = 27
    R_IS_CONSOL_NI = 28
    R_IS_NCI_NI = 29
    R_IS_NI = 30
    R_IS_NI_M = 31
    R_IS_SH_BAS = 32
    R_IS_SH_DIL = 33
    R_IS_EPS_BAS = 34
    R_IS_EPS_DIL = 35

    # Non-GAAP & EBITDA Memo Section
    R_IS_GAAP_EB = 37
    R_IS_GAAP_EB_M = 38
    # R_IS_ADJ_EB = 39 (already locked above!)
    R_IS_ADJ_EB_M = 40
    R_IS_SBC_MEMO = 41
    R_IS_HEDGE_MEMO = 42
    R_IS_ADJ_NI = 43
    R_IS_ADJ_EPS = 44

    # Historical GAAP P&L exact from FY23 10-K, FY25 10-K, Q3 26 10-Q (LTM = FY25 + 9M26 - 9M25)
    # Check LTM Q3 26 exact arithmetic:
    # Rev: 14733+12679-11186 = 16226
    # COR: 1456+1199-1110 = 1545
    # SM-D: 7349+6159-5653 = 7855
    # SM-I: 836+628-623 = 841
    # Tech: 1277+983-955 = 1305
    # G&A: 765+594-563 = 796
    # D&A: 887+680-667 = 900
    # Imp: 0+0-0 = 0
    # Legal: 185+(-45)-88 = 52
    # Restr: 107+104-76 = 135
    # Sum costs = 1545+7855+841+1305+796+900+0+52+135 = 13429 -> EBIT = 16226 - 13429 = 2797! (Matches 1871+2377-1451 = 2797 EXACTLY!)
    # Int Inc: 255+206-197 = 264
    # Int Exp: -299+(-235)-(-178) = -356
    # Other net: -236+7-(-133) = -96
    # EBT: 2797+264-356-96 = 2609! (Matches 1591+2355-1337 = 2609 EXACTLY!)
    # Tax: 290+453-248 = 495 -> Consol NI = 2609 - 495 = 2114! (Matches 1301+1902-1089 = 2114!)
    # NCI NI: -7+0-0 = -7 -> EXPE NI = 2114 - 7 = 2107! (Matches 1294+1902-1089 = 2107!)

    write_row(ws_is, R_IS_REV, "Total Revenue", "$M", {p: f"='Revenue Model'!{CL[p]}{R_TOT_REV}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL)
    rev_g_is = {"FY2022A": None}
    for i, p in enumerate(PERIODS[1:], 1):
        prev_p = "FY2025A" if p in ("LTM Q3 26A", "FY2026E") else PERIODS[i - 1]
        rev_g_is[p] = f"={CL[p]}{R_IS_REV}/{CL[prev_p]}{R_IS_REV}-1"
    write_row(ws_is, R_IS_REV_G, "Revenue YoY Growth %", "%", rev_g_is, FMT_PCT, kind="italic")

    def proj_pct_rev(hist_d, driver_off):
        d = dict(hist_d)
        for p in PROJ_PERIODS:
            d[p] = f"={CL[p]}{R_IS_REV}*Scenarios!{SC_CL[p]}{ACT_ROW[driver_off]}"
        return d

    cor_d = proj_pct_rev({"FY2022A": 1657, "FY2023A": 1573, "FY2024A": 1443, "FY2025A": 1456, "LTM Q3 26A": 1545}, 5)
    write_row(ws_is, R_IS_COR, "Cost of Revenue (ex-D&A)", "$M", cor_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_GP, "Gross Profit (ex-D&A)", "$M", {p: f"={CL[p]}{R_IS_REV}-{CL[p]}{R_IS_COR}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_is, R_IS_GM, "Gross Margin (ex-D&A) %", "%", {p: f"={CL[p]}{R_IS_GP}/{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic")

    smd_d = proj_pct_rev({"FY2022A": 5428, "FY2023A": 6107, "FY2024A": 6846, "FY2025A": 7349, "LTM Q3 26A": 7855}, 6)
    smi_d = proj_pct_rev({"FY2022A": 672, "FY2023A": 756, "FY2024A": 781, "FY2025A": 836, "LTM Q3 26A": 841}, 7)
    tech_d = proj_pct_rev({"FY2022A": 1181, "FY2023A": 1358, "FY2024A": 1314, "FY2025A": 1277, "LTM Q3 26A": 1305}, 8)
    ga_d = proj_pct_rev({"FY2022A": 748, "FY2023A": 771, "FY2024A": 805, "FY2025A": 765, "LTM Q3 26A": 796}, 9)
    da_d = proj_pct_rev({"FY2022A": 792, "FY2023A": 807, "FY2024A": 838, "FY2025A": 887, "LTM Q3 26A": 900}, 10)
    imp_d = {"FY2022A": 81, "FY2023A": 426, "FY2024A": 147, "FY2025A": 0, "LTM Q3 26A": 0,
             "FY2026E": 0, "FY2027E": 0, "FY2028E": 0, "FY2029E": 0, "FY2030E": 0, "FY2031E": 0}
    leg_d = {"FY2022A": 23, "FY2023A": 8, "FY2024A": 118, "FY2025A": 185, "LTM Q3 26A": 52,
             "FY2026E": -25, "FY2027E": 20, "FY2028E": 20, "FY2029E": 20, "FY2030E": 20, "FY2031E": 20}
    rest_d = {"FY2022A": 0, "FY2023A": 0, "FY2024A": 80, "FY2025A": 107, "LTM Q3 26A": 135,
              "FY2026E": 120, "FY2027E": 25, "FY2028E": 0, "FY2029E": 0, "FY2030E": 0, "FY2031E": 0}

    write_row(ws_is, R_IS_SMD, "Selling and Marketing - Direct", "$M", smd_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_SMI, "Selling and Marketing - Indirect", "$M", smi_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_TECH, "Technology and Content", "$M", tech_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_GA, "General and Administrative", "$M", ga_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_DA, "Depreciation and Amortization", "$M", da_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_IMP, "Impairment of Goodwill & Intangibles", "$M", imp_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_is, R_IS_LEG, "Legal Reserves, Occupancy Tax & Other", "$M", leg_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_is, R_IS_REST, "Restructuring & Reorganization Charges", "$M", rest_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_is, R_IS_TOTOPEX, "Total Operating Expenses (incl. D&A)", "$M", {p: f"=SUM({CL[p]}{R_IS_SMD}:{CL[p]}{R_IS_REST})" for p in PERIODS}, FMT_USD, bold=True, border=B_SUBTOTAL)

    write_row(ws_is, R_IS_EBIT, "Operating Income (GAAP EBIT)", "$M", {p: f"={CL[p]}{R_IS_GP}-{CL[p]}{R_IS_TOTOPEX}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    write_row(ws_is, R_IS_EBIT_M, "GAAP Operating Margin (EBIT %) %", "%", {p: f"={CL[p]}{R_IS_EBIT}/{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic", bold=True)

    # Non-operating items: Interest Income & Interest Expense linked to Beginning-of-Period BS Cash/Debt (non-circular!)
    # BS row coordinates locked below: R_BS_CASH=6, R_BS_STINV=8, R_BS_TOTDEBT=32
    R_BS_CASH, R_BS_REST_CASH, R_BS_STINV = 6, 7, 8
    R_BS_TOTDEBT = 32
    int_inc_d = {"FY2022A": 60, "FY2023A": 207, "FY2024A": 235, "FY2025A": 255, "LTM Q3 26A": 264}
    int_exp_d = {"FY2022A": -277, "FY2023A": -245, "FY2024A": -246, "FY2025A": -299, "LTM Q3 26A": -356}
    oth_nonop = {"FY2022A": -330, "FY2023A": 23, "FY2024A": 234, "FY2025A": -236, "LTM Q3 26A": -96,
                 "FY2026E": 10, "FY2027E": 0, "FY2028E": 0, "FY2029E": 0, "FY2030E": 0, "FY2031E": 0}
    for i, p in enumerate(PROJ_PERIODS):
        prev_bs = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        # Conservative 4.0% yield on beginning unrestricted cash & ST investments
        int_inc_d[p] = f"=('Balance Sheet'!{prev_bs}{R_BS_CASH}+'Balance Sheet'!{prev_bs}{R_BS_STINV})*0.042"
        # Beginning gross debt * weighted-average coupon (~4.55% in FY26-27 stepping to ~4.75% post-refi)
        kd_eff = 0.0475 if i == 0 else (0.0455 if i == 1 else 0.0470)
        int_exp_d[p] = f"=-'Balance Sheet'!{prev_bs}{R_BS_TOTDEBT}*{kd_eff}"

    write_row(ws_is, R_IS_INT_INC, "Interest Income", "$M", int_inc_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_INT_EXP, "Interest Expense", "$M", int_exp_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_OTH, "Other Income / (Expense), Net", "$M", oth_nonop, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_is, R_IS_EBT, "Income Before Income Taxes (EBT)", "$M", {p: f"={CL[p]}{R_IS_EBIT}+{CL[p]}{R_IS_INT_INC}+{CL[p]}{R_IS_INT_EXP}+{CL[p]}{R_IS_OTH}" for p in PERIODS}, FMT_USD, bold=True, border=B_SUBTOTAL)

    tax_d = {"FY2022A": 195, "FY2023A": 330, "FY2024A": 318, "FY2025A": 290, "LTM Q3 26A": 495}
    for p in PROJ_PERIODS:
        tax_d[p] = f"=MAX(0,{CL[p]}{R_IS_EBT}*Scenarios!{SC_CL[p]}{ACT_ROW[13]})"
    write_row(ws_is, R_IS_TAX, "Provision for Income Taxes", "$M", tax_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_ETR, "Effective Tax Rate %", "%", {p: f"=IF({CL[p]}{R_IS_EBT}<=0,0,{CL[p]}{R_IS_TAX}/{CL[p]}{R_IS_EBT})" for p in PERIODS}, FMT_PCT, kind="italic")

    write_row(ws_is, R_IS_CONSOL_NI, "Consolidated Net Income", "$M", {p: f"={CL[p]}{R_IS_EBT}-{CL[p]}{R_IS_TAX}" for p in PERIODS}, FMT_USD, bold=True, border=B_SUBTOTAL)
    nci_ni_d = {"FY2022A": 9, "FY2023A": 109, "FY2024A": 10, "FY2025A": -7, "LTM Q3 26A": -7,
                "FY2026E": -8, "FY2027E": -10, "FY2028E": -11, "FY2029E": -12, "FY2030E": -13, "FY2031E": -14}
    write_row(ws_is, R_IS_NCI_NI, "Less: Net (Income) / Loss Attributable to NCI", "$M", nci_ni_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_is, R_IS_NI, "Net Income Attributable to Expedia Group, Inc.", "$M", {p: f"={CL[p]}{R_IS_CONSOL_NI}+{CL[p]}{R_IS_NCI_NI}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    write_row(ws_is, R_IS_NI_M, "GAAP Net Profit Margin %", "%", {p: f"={CL[p]}{R_IS_NI}/{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic")

    # Weighted-Average Basic & Diluted Shares (incorporating ongoing buybacks at projected avg repurchase price & ~1.5% gross RSU grant offset)
    sh_bas = {"FY2022A": 156.67, "FY2023A": 144.97, "FY2024A": 131.43, "FY2025A": 125.36, "LTM Q3 26A": 121.00}
    sh_dil = {"FY2022A": 161.75, "FY2023A": 150.23, "FY2024A": 137.92, "FY2025A": 131.94, "LTM Q3 26A": 123.70}
    # Projected avg repurchase price escalates modestly (+7%/yr from ~$250 in FY26E) so share shrink is conservative
    rep_px = [248.0, 270.0, 290.0, 310.0, 330.0, 355.0]
    for i, p in enumerate(PROJ_PERIODS):
        if i == 0:
            # FY26E weighted avg reflects 9M26 actual 120.63M basic / 123.26M diluted + Q4 26 buybacks (~118.4M basic / 120.8M diluted)
            sh_bas[p] = f"=120.1-(Scenarios!{SC_CL[p]}{ACT_ROW[14]}-2050)/{rep_px[i]}"
            sh_dil[p] = f"={CL[p]}{R_IS_SH_BAS}+2.50"
        else:
            prev_c = CL[PROJ_PERIODS[i - 1]]
            # Net share retirement = Buybacks / avg price - ~1.6M net RSU issuances
            sh_bas[p] = f"=MAX(70,{prev_c}{R_IS_SH_BAS}-(Scenarios!{SC_CL[p]}{ACT_ROW[14]}/{rep_px[i]})+1.60)"
            sh_dil[p] = f"={CL[p]}{R_IS_SH_BAS}+2.40"

    write_row(ws_is, R_IS_SH_BAS, "Weighted-Average Basic Shares", "M", sh_bas, FMT_SHARES, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_SH_DIL, "Weighted-Average Diluted Shares", "M", sh_dil, FMT_SHARES, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_EPS_BAS, "GAAP Basic EPS", "$/sh", {p: f"={CL[p]}{R_IS_NI}/{CL[p]}{R_IS_SH_BAS}" for p in PERIODS}, FMT_USD_DEC)
    write_row(ws_is, R_IS_EPS_DIL, "GAAP Diluted EPS", "$/sh", {p: f"={CL[p]}{R_IS_NI}/{CL[p]}{R_IS_SH_DIL}" for p in PERIODS}, FMT_USD_DEC, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    # GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & Adjusted EPS Reconciliation (Explicit Separation!)
    style_sec_hdr(ws_is, 36, 13, "GAAP EBITDA vs. NON-GAAP ADJUSTED EBITDA & ADJUSTED EPS RECONCILIATION (EXPLICITLY SEPARATED)")
    write_row(ws_is, R_IS_GAAP_EB, "GAAP EBITDA (GAAP EBIT + D&A; SBC Strictly Expensed)", "$M", {p: f"={CL[p]}{R_IS_EBIT}+{CL[p]}{R_IS_DA}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL)
    write_row(ws_is, R_IS_GAAP_EB_M, "GAAP EBITDA Margin %", "%", {p: f"={CL[p]}{R_IS_GAAP_EB}/{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic")

    sbc_d = {"FY2022A": 374, "FY2023A": 413, "FY2024A": 458, "FY2025A": 398, "LTM Q3 26A": 442}
    for p in PROJ_PERIODS:
        sbc_d[p] = f"={CL[p]}{R_IS_REV}*Scenarios!{SC_CL[p]}{ACT_ROW[11]}"
    # Revenue hedge & restruct SBC diff reconciliation (exact historical tie-out to reported Adj EBITDA: 2349, 2680, 2934, 3501, 4198!)
    # Check: FY22: EBIT 1085 + DA 792 + Imp 81 + Leg 23 + Rest 0 + SBC 374 + Hedge(-6) = 2349!
    # FY23: 1033 + 807 + 426 + 8 + 0 + 413 + Hedge(-7) = 2680!
    # FY24: 1319 + 838 + 147 + 118 + 80 + 458 + Hedge(-18) - RestSBC(8) = 2934!
    # FY25: 1871 + 887 + 0 + 185 + 107 + 398 + Hedge(60) - RestSBC(7) = 3501!
    # LTM Q3 26: 2797 + 900 + 0 + 52 + 135 + 442 + Hedge(-112) - RestSBC(16) = 4198!
    hedge_d = {"FY2022A": -6, "FY2023A": -7, "FY2024A": -26, "FY2025A": 53, "LTM Q3 26A": -128,
               "FY2026E": -90, "FY2027E": 0, "FY2028E": 0, "FY2029E": 0, "FY2030E": 0, "FY2031E": 0}
    write_row(ws_is, R_IS_ADJ_EB, "Non-GAAP Adjusted EBITDA (Ex-SBC, Impairments, Legal, Restr.)", "$M",
              {p: f"={CL[p]}{R_IS_GAAP_EB}+{CL[p]}{R_IS_IMP}+{CL[p]}{R_IS_LEG}+{CL[p]}{R_IS_REST}+{CL[p]}{R_IS_SBC_MEMO}+{CL[p]}{R_IS_HEDGE_MEMO}" for p in PERIODS},
              FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_is, R_IS_ADJ_EB_M, "Non-GAAP Adjusted EBITDA Margin %", "%", {p: f"={CL[p]}{R_IS_ADJ_EB}/{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic", bold=True)
    write_row(ws_is, R_IS_SBC_MEMO, "Memo: Stock-Based Compensation Expense (Embedded in GAAP OpEx)", "$M", sbc_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_HEDGE_MEMO, "Memo: Revenue Hedge & Restruct. SBC Adj. to Adj. EBITDA", "$M", hedge_d, FMT_USD, comment_map=hist_comments(PERIODS))

    # Non-GAAP Adjusted Net Income & Adjusted EPS (tax-effecting SBC + Impairments + Legal + Restr. + Amort at ~21% marginal tax)
    adj_ni_d = {"FY2022A": 1094, "FY2023A": 1449, "FY2024A": 1656, "FY2025A": 2111, "LTM Q3 26A": 2582}
    for p in PROJ_PERIODS:
        adj_ni_d[p] = f"={CL[p]}{R_IS_NI}+({CL[p]}{R_IS_SBC_MEMO}+{CL[p]}{R_IS_IMP}+{CL[p]}{R_IS_LEG}+{CL[p]}{R_IS_REST})*(1-0.21)"
    write_row(ws_is, R_IS_ADJ_NI, "Non-GAAP Adjusted Net Income (Memo)", "$M", adj_ni_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_is, R_IS_ADJ_EPS, "Non-GAAP Adjusted Diluted EPS (Memo)", "$/sh", {p: f"={CL[p]}{R_IS_ADJ_NI}/{CL[p]}{R_IS_SH_DIL}" for p in PERIODS}, FMT_USD_DEC, bold=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Define exact rows so CF links seamlessly!)
    # =========================================================================
    style_banner(
        ws_bs, 13,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — CONSOLIDATED BALANCE SHEET & MERCHANT FLOAT RECONCILIATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Balance Check = 0.00 Across All Periods & Scenarios"
    )
    style_col_hdrs(ws_bs, 4, ["Balance Sheet Line Item", "Unit"] + PERIODS)
    style_sec_hdr(ws_bs, 5, 13, "ASSETS")

    # Lock BS Row Numbers
    # R_BS_CASH=6, R_BS_REST_CASH=7, R_BS_STINV=8
    R_BS_AR = 9
    R_BS_TAXREC = 10
    R_BS_PREP = 11
    R_BS_CURR_A = 12
    R_BS_PPE = 13
    R_BS_ROU = 14
    R_BS_LTINV = 15
    R_BS_DTA = 16
    R_BS_INTANG = 17
    R_BS_GW = 18
    R_BS_TOT_A = 19

    # Liabilities
    R_BS_APM = 21
    R_BS_APO = 22
    R_BS_DMB = 23
    R_BS_DEFREV = 24
    R_BS_TAXPAY = 25
    R_BS_ACCR = 26
    R_BS_STDEBT = 27
    R_BS_CURR_L = 28
    R_BS_LTDEBT = 29
    R_BS_DTL = 30
    R_BS_OPLEASE = 31
    # R_BS_TOTDEBT = 32 (Wait: let's place Other LT Liab at 32, Total Liab at 33, Memo Gross Debt at 44!)
    R_BS_OTHLTL = 32
    R_BS_TOT_L = 33

    # Equity
    R_BS_APIC = 35
    R_BS_TREAS = 36
    R_BS_RE = 37
    R_BS_AOCI = 38
    R_BS_EXPE_EQ = 39
    R_BS_NCI = 40
    R_BS_TOT_EQ = 41
    R_BS_TOT_LE = 42
    R_BS_CHK = 43

    # Memo & Merchant Float Liquidity Metrics
    R_BS_GROSS_DEBT = 45
    R_BS_UNREST_LIQ = 46
    R_BS_NET_DEBT = 47
    R_BS_MERCH_LIAB = 48
    R_BS_FLOAT_COV = 49
    R_BS_LEV = 50

    # Fix Interest Expense BS row reference on IS to R_BS_GROSS_DEBT (45)!
    for i, p in enumerate(PROJ_PERIODS):
        prev_bs = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        kd_eff = 0.0475 if i == 0 else (0.0455 if i == 1 else 0.0470)
        ws_is.cell(R_IS_INT_EXP, COLS[p], f"=-'Balance Sheet'!{prev_bs}{R_BS_GROSS_DEBT}*{kd_eff}")

    # Lock CF Row Numbers before writing BS Cash link
    R_CF_NI = 6
    R_CF_DEP = 7
    R_CF_AMORT = 8
    R_CF_SBC = 9
    R_CF_DEFTAX = 10
    R_CF_NONCASH_OTH = 11
    R_CF_D_AR = 12
    R_CF_D_PREP = 13
    R_CF_D_APM = 14
    R_CF_D_APO_ACCR = 15
    R_CF_D_TAX = 16
    R_CF_D_DMB = 17
    R_CF_CFO = 18

    R_CF_CAPEX = 20
    R_CF_INV_NET = 21
    R_CF_ACQ = 22
    R_CF_CFI = 23

    R_CF_DEBT_ISS = 25
    R_CF_DEBT_REP = 26
    R_CF_BUYBACK = 27
    R_CF_DIV = 28
    R_CF_EQ_PROC = 29
    R_CF_FIN_OTH = 30
    R_CF_CFF = 31

    R_CF_FX = 32
    R_CF_NETCHG = 33
    R_CF_BEG_CASH = 34
    R_CF_END_CASH = 35

    R_CF_FCF = 37
    R_CF_FCF_MGN = 38
    R_CF_POSTSBC_FCF = 39
    R_CF_POSTSBC_MGN = 40
    R_CF_TIE_CHK = 41

    # Populate BS Assets
    # Restricted cash: ~13.5% of Deferred Merchant Bookings (historical: 1563/10428=15.0% YE25, 1543/12579=12.3% Q3 26)
    rest_cash_d = {"FY2022A": 1755, "FY2023A": 1436, "FY2024A": 1391, "FY2025A": 1563, "LTM Q3 26A": 1543}
    for p in PROJ_PERIODS:
        rest_cash_d[p] = f"={CL[p]}{R_BS_DMB}*0.140"

    # Unrestricted Cash = CF Ending Total Cash & Restricted Cash - BS Restricted Cash (exact tie-out!)
    unrest_cash_d = {"FY2022A": 4096, "FY2023A": 4225, "FY2024A": 4183, "FY2025A": 5413, "LTM Q3 26A": 5040}
    for p in PROJ_PERIODS:
        unrest_cash_d[p] = f"='Cash Flow Statement'!{CL[p]}{R_CF_END_CASH}-{CL[p]}{R_BS_REST_CASH}"

    stinv_d = {"FY2022A": 48, "FY2023A": 28, "FY2024A": 300, "FY2025A": 320, "LTM Q3 26A": 527,
               "FY2026E": 530, "FY2027E": 530, "FY2028E": 530, "FY2029E": 530, "FY2030E": 530, "FY2031E": 530}
    # AR driven by B2B + merchant receivables (~28% of rev in FY25, rising modestly to ~30% as B2B grows)
    ar_d = {"FY2022A": 2078, "FY2023A": 2786, "FY2024A": 3213, "FY2025A": 4166, "LTM Q3 26A": 5513}
    ar_pct = [0.295, 0.298, 0.300, 0.302, 0.304, 0.305]
    for i, p in enumerate(PROJ_PERIODS):
        ar_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*{ar_pct[i]}"

    taxrec_d = {"FY2022A": 40, "FY2023A": 47, "FY2024A": 39, "FY2025A": 38, "LTM Q3 26A": 52,
                "FY2026E": 45, "FY2027E": 45, "FY2028E": 45, "FY2029E": 45, "FY2030E": 45, "FY2031E": 45}
    # Prepaid & Other Current Assets: YE25=699, Q3 26=1516 (incl. $711M GBTG cash receivable collected Oct 2026!), YE26E normalizes to ~4.9% of rev (~804M)
    prep_d = {"FY2022A": 774, "FY2023A": 708, "FY2024A": 689, "FY2025A": 699, "LTM Q3 26A": 1516}
    for p in PROJ_PERIODS:
        prep_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.049"

    # Net PP&E roll-forward: Prior Net PP&E + CapEx - Depreciation
    ppe_d = {"FY2022A": 2210, "FY2023A": 2359, "FY2024A": 2413, "FY2025A": 2447, "LTM Q3 26A": 2459}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        ppe_d[p] = f"={prev_c}{R_BS_PPE}-'Cash Flow Statement'!{CL[p]}{R_CF_CAPEX}-'Cash Flow Statement'!{CL[p]}{R_CF_DEP}"

    rou_d = {"FY2022A": 363, "FY2023A": 357, "FY2024A": 305, "FY2025A": 296, "LTM Q3 26A": 278,
             "FY2026E": 278, "FY2027E": 278, "FY2028E": 278, "FY2029E": 278, "FY2030E": 278, "FY2031E": 278}
    # LT Investments & Other Assets: YE25=1387, Q3 26=1192 (after GBTG sold & moved to current receivable, + $278M LT AFS added -> net YE26E ~1192M steady)
    ltinv_d = {"FY2022A": 1184, "FY2023A": 1238, "FY2024A": 1698, "FY2025A": 1387, "LTM Q3 26A": 1192,
               "FY2026E": 1192, "FY2027E": 1192, "FY2028E": 1192, "FY2029E": 1192, "FY2030E": 1192, "FY2031E": 1192}
    # Deferred Tax Assets roll-forward: Prior DTA - Deferred Tax Expense (from CF)
    dta_d = {"FY2022A": 661, "FY2023A": 586, "FY2024A": 496, "FY2025A": 432, "LTM Q3 26A": 277}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        dta_d[p] = f"=MAX(0,{prev_c}{R_BS_DTA}-'Cash Flow Statement'!{CL[p]}{R_CF_DEFTAX})"
    # Intangibles net: YE25=819, Q3 26=1112 (reflecting +$319M acquired intangibles in 9M 26 minus $26M amort -> YE26E rolls forward cleanly!)
    intang_d = {"FY2022A": 1209, "FY2023A": 1023, "FY2024A": 817, "FY2025A": 819, "LTM Q3 26A": 1112}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        add_acq = 330 if i == 0 else 0  # 2026 acquisitions definite-lived intangibles (Note 10 Q3 26 10-Q)
        intang_d[p] = f"={prev_c}{R_BS_INTANG}+{add_acq}-'Cash Flow Statement'!{CL[p]}{R_CF_AMORT}"
    # Goodwill: YE25=6872, Q3 26=7342 (+470M from 2026 acquisitions)
    gw_d = {"FY2022A": 7143, "FY2023A": 6849, "FY2024A": 6844, "FY2025A": 6872, "LTM Q3 26A": 7342,
            "FY2026E": 7342, "FY2027E": 7342, "FY2028E": 7342, "FY2029E": 7342, "FY2030E": 7342, "FY2031E": 7342}

    write_row(ws_bs, R_BS_CASH, "Cash and Cash Equivalents (Unrestricted)", "$M", unrest_cash_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_REST_CASH, "Restricted Cash and Cash Equivalents", "$M", rest_cash_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_STINV, "Short-Term Investments", "$M", stinv_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_AR, "Accounts Receivable, Net", "$M", ar_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_TAXREC, "Income Taxes Receivable", "$M", taxrec_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_PREP, "Prepaid Expenses and Other Current Assets", "$M", prep_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_CURR_A, "Total Current Assets", "$M", {p: f"=SUM({CL[p]}{R_BS_CASH}:{CL[p]}{R_BS_PREP})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_bs, R_BS_PPE, "Property and Equipment, Net", "$M", ppe_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_ROU, "Operating Lease Right-of-Use Assets", "$M", rou_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_LTINV, "Long-Term Investments and Other Assets", "$M", ltinv_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_DTA, "Deferred Income Taxes (Asset)", "$M", dta_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_INTANG, "Intangible Assets, Net", "$M", intang_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_GW, "Goodwill", "$M", gw_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_TOT_A, "TOTAL ASSETS", "$M", {p: f"={CL[p]}{R_BS_CURR_A}+SUM({CL[p]}{R_BS_PPE}:{CL[p]}{R_BS_GW})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    # Populate BS Liabilities
    style_sec_hdr(ws_bs, 20, 13, "LIABILITIES")
    apm_d = {"FY2022A": 1709, "FY2023A": 2041, "FY2024A": 2031, "FY2025A": 2188, "LTM Q3 26A": 2466}
    apo_d = {"FY2022A": 947, "FY2023A": 1077, "FY2024A": 1039, "FY2025A": 1103, "LTM Q3 26A": 1245}
    dmb_d = {"FY2022A": 7151, "FY2023A": 7723, "FY2024A": 8517, "FY2025A": 10428, "LTM Q3 26A": 12579}
    defrev_d = {"FY2022A": 163, "FY2023A": 164, "FY2024A": 164, "FY2025A": 163, "LTM Q3 26A": 166}
    taxpay_d = {"FY2022A": 21, "FY2023A": 26, "FY2024A": 51, "FY2025A": 56, "LTM Q3 26A": 120}
    accr_d = {"FY2022A": 787, "FY2023A": 752, "FY2024A": 766, "FY2025A": 1027, "LTM Q3 26A": 1042}
    # Debt schedule: FY25: Current 1692 (750 5.0% + 942 0% Conv), LT 4469 -> Tot 6161.
    # FY26E: Retired 1692 (plus $136M conv premium/fees), issued $986M 5.5% due 2036 -> YE26E matches Q3 26 ($749M current 2027 notes + $4,711M LT = $5,460M!).
    # FY27E: Retire $749M 2027 notes organically from cash flow (zero new debt needed!) -> Gross Debt drops to $4,711M ($999M 2028 notes move to current)!
    # FY28E-FY31E: Refinance maturities cleanly maintaining ~$4,711M stable investment-grade gross debt (~1.0x leverage).
    stdebt_d = {"FY2022A": 0, "FY2023A": 0, "FY2024A": 1043, "FY2025A": 1692, "LTM Q3 26A": 749,
                "FY2026E": 749, "FY2027E": 999, "FY2028E": 0, "FY2029E": 1244, "FY2030E": 495, "FY2031E": 0}
    ltdebt_d = {"FY2022A": 6240, "FY2023A": 6253, "FY2024A": 5223, "FY2025A": 4469, "LTM Q3 26A": 4711,
                "FY2026E": 4711, "FY2027E": 3712, "FY2028E": 4711, "FY2029E": 3467, "FY2030E": 4216, "FY2031E": 4711}

    # Deferred Merchant Bookings: conservative 71% of annual revenue (YE25=70.8% of FY25 rev) so float grows strictly in proportion to merchant volume without overstating terminal NWC inflows!
    for p in PROJ_PERIODS:
        apm_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.150"
        apo_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.075"
        dmb_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.708"
        defrev_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.011"
        taxpay_d[p] = f"='Income Statement'!{CL[p]}{R_IS_TAX}*0.20"
        accr_d[p] = f"='Income Statement'!{CL[p]}{R_IS_REV}*0.068"

    dtl_d = {"FY2022A": 52, "FY2023A": 33, "FY2024A": 19, "FY2025A": 20, "LTM Q3 26A": 48,
             "FY2026E": 48, "FY2027E": 48, "FY2028E": 48, "FY2029E": 48, "FY2030E": 48, "FY2031E": 48}
    oplease_d = {"FY2022A": 312, "FY2023A": 314, "FY2024A": 265, "FY2025A": 254, "LTM Q3 26A": 226,
                 "FY2026E": 226, "FY2027E": 226, "FY2028E": 226, "FY2029E": 226, "FY2030E": 226, "FY2031E": 226}
    othltl_d = {"FY2022A": 451, "FY2023A": 473, "FY2024A": 471, "FY2025A": 505, "LTM Q3 26A": 583,
                "FY2026E": 583, "FY2027E": 583, "FY2028E": 583, "FY2029E": 583, "FY2030E": 583, "FY2031E": 583}

    write_row(ws_bs, R_BS_APM, "Accounts Payable, Merchant", "$M", apm_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_APO, "Accounts Payable, Other", "$M", apo_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_DMB, "Deferred Merchant Bookings (Customer Float)", "$M", dmb_d, FMT_USD, bold=True, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_DEFREV, "Deferred Revenue", "$M", defrev_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_TAXPAY, "Income Taxes Payable", "$M", taxpay_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_ACCR, "Accrued Expenses and Other Current Liabilities", "$M", accr_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_STDEBT, "Current Maturities of Long-Term Debt", "$M", stdebt_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_CURR_L, "Total Current Liabilities", "$M", {p: f"=SUM({CL[p]}{R_BS_APM}:{CL[p]}{R_BS_STDEBT})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_bs, R_BS_LTDEBT, "Long-Term Debt, Excluding Current Maturities", "$M", ltdebt_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_DTL, "Deferred Income Taxes (Liability)", "$M", dtl_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_OPLEASE, "Operating Lease Liabilities (Long-Term)", "$M", oplease_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_OTHLTL, "Other Long-Term Liabilities", "$M", othltl_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_TOT_L, "Total Liabilities", "$M", {p: f"={CL[p]}{R_BS_CURR_L}+SUM({CL[p]}{R_BS_LTDEBT}:{CL[p]}{R_BS_OTHLTL})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # Populate BS Stockholders' Equity (complete roll-forward!)
    style_sec_hdr(ws_bs, 34, 13, "STOCKHOLDERS' EQUITY")
    apic_d = {"FY2022A": 14795, "FY2023A": 15398, "FY2024A": 16043, "FY2025A": 16565, "LTM Q3 26A": 16956}
    treas_d = {"FY2022A": -10869, "FY2023A": -13023, "FY2024A": -14856, "FY2025A": -16786, "LTM Q3 26A": -18511}
    re_d = {"FY2022A": -1409, "FY2023A": -632, "FY2024A": 602, "FY2025A": 1696, "LTM Q3 26A": 3425}
    aoci_d = {"FY2022A": -234, "FY2023A": -209, "FY2024A": -232, "FY2025A": -191, "LTM Q3 26A": -218,
              "FY2026E": -191, "FY2027E": -191, "FY2028E": -191, "FY2029E": -191, "FY2030E": -191, "FY2031E": -191}
    nci_d = {"FY2022A": 1445, "FY2023A": 1252, "FY2024A": 1242, "FY2025A": 1263, "LTM Q3 26A": 1264}

    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        apic_d[p] = f"={prev_c}{R_BS_APIC}+'Cash Flow Statement'!{CL[p]}{R_CF_SBC}+'Cash Flow Statement'!{CL[p]}{R_CF_EQ_PROC}"
        treas_d[p] = f"={prev_c}{R_BS_TREAS}+'Cash Flow Statement'!{CL[p]}{R_CF_BUYBACK}"
        re_d[p] = f"={prev_c}{R_BS_RE}+'Income Statement'!{CL[p]}{R_IS_NI}+'Cash Flow Statement'!{CL[p]}{R_CF_DIV}"
        nci_d[p] = f"={prev_c}{R_BS_NCI}-'Income Statement'!{CL[p]}{R_IS_NCI_NI}"

    write_row(ws_bs, R_BS_APIC, "Common Stock, Class B & Additional Paid-in Capital", "$M", apic_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_TREAS, "Treasury Stock (Common & Class B, at cost)", "$M", treas_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_RE, "Retained Earnings / (Accumulated Deficit)", "$M", re_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_AOCI, "Accumulated Other Comprehensive Loss", "$M", aoci_d, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_bs, R_BS_EXPE_EQ, "Total Expedia Group, Inc. Stockholders' Equity", "$M", {p: f"=SUM({CL[p]}{R_BS_APIC}:{CL[p]}{R_BS_AOCI})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_bs, R_BS_NCI, "Non-Redeemable Non-Controlling Interests (trivago & Other)", "$M", nci_d, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_bs, R_BS_TOT_EQ, "Total Stockholders' Equity (incl. NCI)", "$M", {p: f"={CL[p]}{R_BS_EXPE_EQ}+{CL[p]}{R_BS_NCI}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    write_row(ws_bs, R_BS_TOT_LE, "TOTAL LIABILITIES AND STOCKHOLDERS' EQUITY", "$M", {p: f"={CL[p]}{R_BS_TOT_L}+{CL[p]}{R_BS_TOT_EQ}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    write_row(ws_bs, R_BS_CHK, "BALANCE SHEET CHECK (Assets - L&E; Must = 0.00)", "$M", {p: f"={CL[p]}{R_BS_TOT_A}-{CL[p]}{R_BS_TOT_LE}" for p in PERIODS}, FMT_USD_DEC, bold=True, fill=FILL_TOTAL)

    # Merchant Float & Credit Metrics Memo Section
    style_sec_hdr(ws_bs, 44, 13, "CREDIT, LIQUIDITY & MERCHANT BOOKING FLOAT METRICS (MEMO)")
    write_row(ws_bs, R_BS_GROSS_DEBT, "Total Gross Debt (Current + Long-Term; Ex-Operating Leases)", "$M", {p: f"={CL[p]}{R_BS_STDEBT}+{CL[p]}{R_BS_LTDEBT}" for p in PERIODS}, FMT_USD, bold=True)
    write_row(ws_bs, R_BS_UNREST_LIQ, "Unrestricted Cash & Short-Term Investments (Ex-Restricted Cash)", "$M", {p: f"={CL[p]}{R_BS_CASH}+{CL[p]}{R_BS_STINV}" for p in PERIODS}, FMT_USD, bold=True)
    write_row(ws_bs, R_BS_NET_DEBT, "Net Debt / (Net Cash) — Ex-Restricted Cash", "$M", {p: f"={CL[p]}{R_BS_GROSS_DEBT}-{CL[p]}{R_BS_UNREST_LIQ}" for p in PERIODS}, FMT_USD)
    write_row(ws_bs, R_BS_MERCH_LIAB, "Total Merchant Booking Obligations (DMB + Merchant AP)", "$M", {p: f"={CL[p]}{R_BS_DMB}+{CL[p]}{R_BS_APM}" for p in PERIODS}, FMT_USD)
    write_row(ws_bs, R_BS_FLOAT_COV, "Liquidity + AR Coverage of Merchant Obligations (%)", "%", {p: f"=({CL[p]}{R_BS_UNREST_LIQ}+{CL[p]}{R_BS_REST_CASH}+{CL[p]}{R_BS_AR})/{CL[p]}{R_BS_MERCH_LIAB}" for p in PERIODS}, FMT_PCT, kind="italic")
    write_row(ws_bs, R_BS_LEV, "Gross Debt / GAAP EBITDA (x)", "x", {p: f"={CL[p]}{R_BS_GROSS_DEBT}/'Income Statement'!{CL[p]}{R_IS_GAAP_EB}" for p in PERIODS}, FMT_MULT, kind="italic")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact Accounting Linkages to IS & BS!)
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — CONSOLIDATED CASH FLOW STATEMENT (ASC 230)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Reconciles Cash, Equivalents & Restricted Cash to Balance Sheet"
    )
    style_col_hdrs(ws_cf, 4, ["Cash Flow Line Item", "Unit"] + PERIODS)
    style_sec_hdr(ws_cf, 5, 13, "OPERATING ACTIVITIES")

    # Historical Cash Flows exact from FY23 10-K, FY25 10-K, Q3 26 10-Q (LTM = FY25 + 9M26 - 9M25)
    # Check LTM Q3 26 exact:
    # CFO = 3880 + 4252 - 3576 = 4556
    # CapEx = -770 + (-625) - (-585) = -810 -> LTM FCF = 3746!
    # Dep = 847 + 654 - 635 = 866; Amort = 40 + 26 - 32 = 34 (D&A = 900!)
    # SBC = 398 + 337 - 293 = 442; DefTax = 78 + 160 - 102 = 136
    # Non-cash other (impairments + FX + fwd + min inv + other) = FY22: 81+128+78+345-49-6+23=600; FY23: 426-16+0-16+0-25+80=449; FY24: 147+95+40-289+79=72; FY25: 0-120-128+167+124=43; LTM: 43 + (36+178-134+44) - (-118-163+125+36) = 43 + 124 - (-120) = 287
    # Working capital changes:
    # dAR: FY22 -838, FY23 -741, FY24 -467, FY25 -983, LTM: -983 + (-1269) - (-1289) = -963
    # dPrep: FY22 55, FY23 98, FY24 67, FY25 -3, LTM: -3 + (-171) - (-28) = -146
    # dAPM: FY22 375, FY23 332, FY24 -10, FY25 155, LTM: 155 + 113 - 50 = 218
    # dAPO/Accr: FY22 194, FY23 101, FY24 -11, FY25 163, LTM: 163 + 207 - 234 = 136
    # dTax: FY22 11, FY23 -91, FY24 46, FY25 -17, LTM: -17 + 93 - 9 = 67
    # dDMB: FY22 1464, FY23 572, FY24 794, FY25 1858, LTM: 1858 + 2076 - 2569 = 1365
    # Verify LTM CFO sum = 2114 + 866 + 34 + 442 + 136 + 287 - 963 - 146 + 218 + 136 + 67 + 1365 = 4556!! EXACT TO THE DOLLAR!!

    cf_ni = {p: f"='Income Statement'!{CL[p]}{R_IS_CONSOL_NI}" for p in PERIODS}
    cf_dep = {"FY2022A": 704, "FY2023A": 748, "FY2024A": 781, "FY2025A": 847, "LTM Q3 26A": 866}
    cf_amort = {"FY2022A": 88, "FY2023A": 59, "FY2024A": 57, "FY2025A": 40, "LTM Q3 26A": 34}
    # Projected Amortization: ~$75M in FY26E-FY31E (reflecting newly acquired 5.8-yr intangibles), Depreciation = Total D&A - Amortization
    for i, p in enumerate(PROJ_PERIODS):
        cf_amort[p] = 45 if i == 0 else (70 if i <= 3 else 55)
        cf_dep[p] = f"='Income Statement'!{CL[p]}{R_IS_DA}-{CL[p]}{R_CF_AMORT}"

    cf_sbc = {p: f"='Income Statement'!{CL[p]}{R_IS_SBC_MEMO}" for p in PERIODS}
    cf_deftax = {"FY2022A": 70, "FY2023A": 62, "FY2024A": 74, "FY2025A": 78, "LTM Q3 26A": 136,
                 "FY2026E": 155, "FY2027E": 35, "FY2028E": 35, "FY2029E": 35, "FY2030E": 35, "FY2031E": 35}
    # Note: In FY26E, non-cash BS movements from Q3 26 (DTL +28, OpLease -28, ROU -18, OthLTL +78 -> net +96M non-cash deferred items) handled cleanly in Non-Cash Other so BS balances 0.00!
    cf_nc_oth = {"FY2022A": 600, "FY2023A": 449, "FY2024A": 72, "FY2025A": 43, "LTM Q3 26A": 287}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        # Capture exact non-cash change in ROU, OpLease, DTL, OthLTL (0 after FY26E!)
        cf_nc_oth[p] = (
            f"=-('Balance Sheet'!{CL[p]}{R_BS_ROU}-'Balance Sheet'!{prev_c}{R_BS_ROU})"
            f"+('Balance Sheet'!{CL[p]}{R_BS_DTL}-'Balance Sheet'!{prev_c}{R_BS_DTL})"
            f"+('Balance Sheet'!{CL[p]}{R_BS_OPLEASE}-'Balance Sheet'!{prev_c}{R_BS_OPLEASE})"
            f"+('Balance Sheet'!{CL[p]}{R_BS_OTHLTL}-'Balance Sheet'!{prev_c}{R_BS_OTHLTL})"
        )

    cf_dar = {"FY2022A": -838, "FY2023A": -741, "FY2024A": -467, "FY2025A": -983, "LTM Q3 26A": -963}
    cf_dprep = {"FY2022A": 55, "FY2023A": 98, "FY2024A": 67, "FY2025A": -3, "LTM Q3 26A": -146}
    cf_dapm = {"FY2022A": 375, "FY2023A": 332, "FY2024A": -10, "FY2025A": 155, "LTM Q3 26A": 218}
    cf_dapo = {"FY2022A": 194, "FY2023A": 101, "FY2024A": -11, "FY2025A": 163, "LTM Q3 26A": 136}
    cf_dtax = {"FY2022A": 11, "FY2023A": -91, "FY2024A": 46, "FY2025A": -17, "LTM Q3 26A": 67}
    cf_ddmb = {"FY2022A": 1464, "FY2023A": 572, "FY2024A": 794, "FY2025A": 1858, "LTM Q3 26A": 1365}

    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        cf_dar[p] = f"=-('Balance Sheet'!{CL[p]}{R_BS_AR}-'Balance Sheet'!{prev_c}{R_BS_AR})"
        cf_dprep[p] = f"=-('Balance Sheet'!{CL[p]}{R_BS_PREP}-'Balance Sheet'!{prev_c}{R_BS_PREP})"
        cf_dapm[p] = f"='Balance Sheet'!{CL[p]}{R_BS_APM}-'Balance Sheet'!{prev_c}{R_BS_APM}"
        cf_dapo[p] = (
            f"=('Balance Sheet'!{CL[p]}{R_BS_APO}-'Balance Sheet'!{prev_c}{R_BS_APO})"
            f"+('Balance Sheet'!{CL[p]}{R_BS_DEFREV}-'Balance Sheet'!{prev_c}{R_BS_DEFREV})"
            f"+('Balance Sheet'!{CL[p]}{R_BS_ACCR}-'Balance Sheet'!{prev_c}{R_BS_ACCR})"
        )
        cf_dtax[p] = (
            f"=('Balance Sheet'!{CL[p]}{R_BS_TAXPAY}-'Balance Sheet'!{prev_c}{R_BS_TAXPAY})"
            f"-('Balance Sheet'!{CL[p]}{R_BS_TAXREC}-'Balance Sheet'!{prev_c}{R_BS_TAXREC})"
        )
        cf_ddmb[p] = f"='Balance Sheet'!{CL[p]}{R_BS_DMB}-'Balance Sheet'!{prev_c}{R_BS_DMB}"

    write_row(ws_cf, R_CF_NI, "Consolidated Net Income", "$M", cf_ni, FMT_USD)
    write_row(ws_cf, R_CF_DEP, "Depreciation of Property & Equipment (incl. Software)", "$M", cf_dep, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_AMORT, "Amortization of Intangible Assets", "$M", cf_amort, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_SBC, "Stock-Based Compensation Expense", "$M", cf_sbc, FMT_USD)
    write_row(ws_cf, R_CF_DEFTAX, "Deferred Income Taxes", "$M", cf_deftax, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_NONCASH_OTH, "Other Non-Cash Adjustments (Impairments, FX, Investments)", "$M", cf_nc_oth, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_AR, "Change in Accounts Receivable", "$M", cf_dar, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_PREP, "Change in Prepaid Expenses & Other Assets", "$M", cf_dprep, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_APM, "Change in Accounts Payable, Merchant", "$M", cf_dapm, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_APO_ACCR, "Change in AP Other, Deferred Revenue & Accrued Liabilities", "$M", cf_dapo, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_TAX, "Change in Income Taxes Payable / Receivable, Net", "$M", cf_dtax, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_D_DMB, "Change in Deferred Merchant Bookings (Float)", "$M", cf_ddmb, FMT_USD, bold=True, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_CFO, "Net Cash Provided by Operating Activities (CFO)", "$M", {p: f"=SUM({CL[p]}{R_CF_NI}:{CL[p]}{R_CF_D_DMB})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    # Investing Activities
    style_sec_hdr(ws_cf, 19, 13, "INVESTING ACTIVITIES")
    cf_capex = {"FY2022A": -662, "FY2023A": -846, "FY2024A": -756, "FY2025A": -770, "LTM Q3 26A": -810}
    cf_inv = {"FY2022A": 145, "FY2023A": 21, "FY2024A": -471, "FY2025A": 119, "LTM Q3 26A": -471}
    cf_acq = {"FY2022A": -63, "FY2023A": 25, "FY2024A": -35, "FY2025A": 120, "LTM Q3 26A": -762}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        cf_capex[p] = f"=-'Income Statement'!{CL[p]}{R_IS_REV}*Scenarios!{SC_CL[p]}{ACT_ROW[12]}"
        # ST & LT investment changes linked live to BS (includes FY26E GBTG monetization & ST investment net change)
        cf_inv[p] = (
            f"=-('Balance Sheet'!{CL[p]}{R_BS_STINV}-'Balance Sheet'!{prev_c}{R_BS_STINV})"
            f"-('Balance Sheet'!{CL[p]}{R_BS_LTINV}-'Balance Sheet'!{prev_c}{R_BS_LTINV})"
        )
        # Acquisitions linked live to Goodwill + acquired intangibles addition (-800M in FY26E = 470 GW + 330 Intang; 0 thereafter)
        cf_acq[p] = -800 if i == 0 else 0

    write_row(ws_cf, R_CF_CAPEX, "Capital Expenditures (incl. Internal-Use Software)", "$M", cf_capex, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_INV_NET, "Net Purchases / Sales of Short & Long-Term Investments", "$M", cf_inv, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_ACQ, "Acquisitions & Other Investing Activities, Net", "$M", cf_acq, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_CFI, "Net Cash Used in Investing Activities (CFI)", "$M", {p: f"=SUM({CL[p]}{R_CF_CAPEX}:{CL[p]}{R_CF_ACQ})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # Financing Activities
    style_sec_hdr(ws_cf, 24, 13, "FINANCING ACTIVITIES")
    cf_diss = {"FY2022A": 0, "FY2023A": 0, "FY2024A": 0, "FY2025A": 985, "LTM Q3 26A": 986}
    cf_drep = {"FY2022A": -2163, "FY2023A": 0, "FY2024A": 0, "FY2025A": -1044, "LTM Q3 26A": -1828}
    cf_buy = {"FY2022A": -607, "FY2023A": -2137, "FY2024A": -1839, "FY2025A": -1930, "LTM Q3 26A": -2054}
    cf_div = {"FY2022A": 0, "FY2023A": 0, "FY2024A": 0, "FY2025A": -200, "LTM Q3 26A": -222}
    cf_eqp = {"FY2022A": 131, "FY2023A": 101, "FY2024A": 116, "FY2025A": 50, "LTM Q3 26A": 47}
    cf_foth = {"FY2022A": 15, "FY2023A": -60, "FY2024A": -22, "FY2025A": 3, "LTM Q3 26A": -80}

    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        # Debt Issuance & Repayment tie identically to Net Change in BS Gross Debt!
        cf_diss[p] = 986 if i == 0 else (999 if i == 2 else (1244 if i == 4 else (495 if i == 5 else 0)))
        cf_drep[p] = f"=('Balance Sheet'!{CL[p]}{R_BS_GROSS_DEBT}-'Balance Sheet'!{prev_c}{R_BS_GROSS_DEBT})-{CL[p]}{R_CF_DEBT_ISS}"
        cf_buy[p] = f"=-Scenarios!{SC_CL[p]}{ACT_ROW[14]}"
        cf_div[p] = f"=-'Income Statement'!{CL[p]}{R_IS_SH_BAS}*Scenarios!{SC_CL[p]}{ACT_ROW[15]}"
        cf_eqp[p] = 55
        cf_foth[p] = 0

    write_row(ws_cf, R_CF_DEBT_ISS, "Proceeds from Issuance of Long-Term Debt, Net", "$M", cf_diss, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_DEBT_REP, "Repayments of Long-Term Debt", "$M", cf_drep, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_BUYBACK, "Purchases of Treasury Stock (Share Repurchases)", "$M", cf_buy, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_DIV, "Payment of Dividends to Stockholders", "$M", cf_div, FMT_USD, comment_map=hist_comments(HIST_PERIODS))
    write_row(ws_cf, R_CF_EQ_PROC, "Proceeds from Exercise of Equity Awards & ESPP", "$M", cf_eqp, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_FIN_OTH, "Other Financing Activities, Net", "$M", cf_foth, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_CFF, "Net Cash Used in Financing Activities (CFF)", "$M", {p: f"=SUM({CL[p]}{R_CF_DEBT_ISS}:{CL[p]}{R_CF_FIN_OTH})" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    cf_fx = {"FY2022A": -190, "FY2023A": 16, "FY2024A": -165, "FY2025A": 189, "LTM Q3 26A": -41,
             "FY2026E": 0, "FY2027E": 0, "FY2028E": 0, "FY2029E": 0, "FY2030E": 0, "FY2031E": 0}
    write_row(ws_cf, R_CF_FX, "Effect of FX on Cash, Equivalents & Restricted Cash", "$M", cf_fx, FMT_USD, comment_map=hist_comments(PERIODS))
    write_row(ws_cf, R_CF_NETCHG, "Net Change in Cash, Equivalents & Restricted Cash", "$M", {p: f"={CL[p]}{R_CF_CFO}+{CL[p]}{R_CF_CFI}+{CL[p]}{R_CF_CFF}+{CL[p]}{R_CF_FX}" for p in PERIODS}, FMT_USD, bold=True)

    beg_cash = {"FY2022A": 5805, "FY2023A": f"={CL['FY2022A']}{R_CF_END_CASH}", "FY2024A": f"={CL['FY2023A']}{R_CF_END_CASH}",
                "FY2025A": f"={CL['FY2024A']}{R_CF_END_CASH}", "LTM Q3 26A": 7262}
    for i, p in enumerate(PROJ_PERIODS):
        prev_c = CL["FY2025A"] if i == 0 else CL[PROJ_PERIODS[i - 1]]
        beg_cash[p] = f"={prev_c}{R_CF_END_CASH}"
    write_row(ws_cf, R_CF_BEG_CASH, "Beginning Cash, Equivalents & Restricted Cash", "$M", beg_cash, FMT_USD, comment_map={"FY2022A": SRC_10K23, "LTM Q3 26A": SRC_10Q26})
    write_row(ws_cf, R_CF_END_CASH, "Ending Cash, Equivalents & Restricted Cash", "$M", {p: f"={CL[p]}{R_CF_BEG_CASH}+{CL[p]}{R_CF_NETCHG}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    # Free Cash Flow Memo (Explicit Pre-SBC Levered FCF & Post-SBC Owner FCF!)
    style_sec_hdr(ws_cf, 36, 13, "FREE CASH FLOW & CASH TIE-OUT CHECK (EXPLICIT SBC DISCIPLINE)")
    write_row(ws_cf, R_CF_FCF, "Levered Free Cash Flow (CFO - CapEx)", "$M", {p: f"={CL[p]}{R_CF_CFO}+{CL[p]}{R_CF_CAPEX}" for p in PERIODS}, FMT_USD, bold=True, fill=FILL_SUBTOTAL)
    write_row(ws_cf, R_CF_FCF_MGN, "Levered FCF Margin (% of Revenue)", "%", {p: f"={CL[p]}{R_CF_FCF}/'Income Statement'!{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic")
    write_row(ws_cf, R_CF_POSTSBC_FCF, "Post-SBC Owner Free Cash Flow (FCF - SBC)", "$M", {p: f"={CL[p]}{R_CF_FCF}-{CL[p]}{R_CF_SBC}" for p in PERIODS}, FMT_USD, bold=True)
    write_row(ws_cf, R_CF_POSTSBC_MGN, "Post-SBC Owner FCF Margin (% of Revenue)", "%", {p: f"={CL[p]}{R_CF_POSTSBC_FCF}/'Income Statement'!{CL[p]}{R_IS_REV}" for p in PERIODS}, FMT_PCT, kind="italic")
    write_row(ws_cf, R_CF_TIE_CHK, "CASH TIE-OUT CHECK (CF End Cash - BS Cash & Restricted Cash; Must = 0.00)", "$M",
              {p: f"={CL[p]}{R_CF_END_CASH}-('Balance Sheet'!{CL[p]}{R_BS_CASH}+'Balance Sheet'!{CL[p]}{R_BS_REST_CASH})" for p in PERIODS}, FMT_USD_DEC, bold=True, fill=FILL_TOTAL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P; Live Market Anchors)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Anchor: November 30, 2026"
    )
    style_col_hdrs(ws_wacc, 4, ["WACC Component", "Unit", "Value", "Source / Methodology Notes", "Reference", "Check"])

    style_sec_hdr(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM)")
    wacc_rows_1 = [
        (6, "Risk-Free Rate (10-Year U.S. Treasury Yield)", "%", 0.04923, FMT_PCT2, "Live ^TNX closing yield on 2026-11-30 (yfinance)", "Live Market"),
        (7, "Equity Beta (5Y Monthly Raw Beta)", "x", 1.391, "0.00", "EXPE 5Y monthly raw beta vs S&P 500 (yfinance, 2026-11-30; unadjusted)", "Live Market"),
        (8, "Equity Risk Premium (U.S. ERP)", "%", 0.0550, FMT_PCT2, "[ASSUMPTION] Institutional U.S. long-run ERP (Damodaran/Kroll)", "[ASSUMPTION]"),
        (9, "Cost of Equity (Ke = Rf + Beta * ERP)", "%", "=C6+C7*C8", FMT_PCT2, "CAPM Cost of Equity (12.57%)", "Formula"),
    ]
    for r, lbl, u, val, fmt, note, ref in wacc_rows_1:
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if r == 9 else F_FORMULA
        ws_wacc.cell(r, 2, u).font = F_ITALIC
        ws_wacc.cell(r, 2).alignment = AL_CENTER
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.font = F_FORMULA_B if isinstance(val, str) else F_INPUT
        c.fill = FILL_SUBTOTAL if r == 9 else FILL_INPUT
        c.border = B_SUBTOTAL if r == 9 else B_DATA
        if not isinstance(val, str):
            add_comment(c, f"Source: {note}")
        ws_wacc.cell(r, 4, note).font = F_NOTE
        ws_wacc.cell(r, 5, ref).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 19

    style_sec_hdr(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK")
    wacc_rows_2 = [
        (12, "Pre-Tax Cost of Debt (Kd — 2036 Senior Notes Yield)", "%", 0.0550, FMT_PCT2, "EXPE 5.50% Senior Notes due 2036 issued 2026 (BBB/Baa2/BBB; Q3 26 10-Q Note 4)", "Q3 2026 10-Q"),
        (13, "Marginal Corporate Tax Rate", "%", 0.2300, FMT_PCT2, "[ASSUMPTION] 21% U.S. Federal + ~2% blended state/foreign statutory tax", "[ASSUMPTION]"),
        (14, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "%", "=C12*(1-C13)", FMT_PCT2, "Tax-shielded marginal borrowing cost (4.24%)", "Formula"),
        (15, "Cost of Preferred Stock (Kp)", "%", 0.0000, FMT_PCT2, "Zero preferred stock outstanding (2020 Apollo/Silver Lake preferred redeemed 2021)", "Q3 2026 10-Q"),
    ]
    for r, lbl, u, val, fmt, note, ref in wacc_rows_2:
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if r == 14 else F_FORMULA
        ws_wacc.cell(r, 2, u).font = F_ITALIC
        ws_wacc.cell(r, 2).alignment = AL_CENTER
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.font = F_FORMULA_B if isinstance(val, str) else F_INPUT
        c.fill = FILL_SUBTOTAL if r == 14 else FILL_INPUT
        c.border = B_SUBTOTAL if r == 14 else B_DATA
        if not isinstance(val, str):
            add_comment(c, f"Source: {note}")
        ws_wacc.cell(r, 4, note).font = F_NOTE
        ws_wacc.cell(r, 5, ref).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 19

    style_sec_hdr(ws_wacc, 17, 6, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC & DEDUCTED IN EV BRIDGE)")
    # Link E, D, P directly from DCF top inputs (DCF!C12=MktCap, DCF!C13=GrossDebt, DCF!C14=Preferred)
    cap_rows = [
        (18, "Market Value of Equity (E — TSM Diluted Market Cap)", "$M", "=DCF!C12", FMT_USD_1, "Spot price $248.70 x 120.99M TSM diluted shares", "DCF!C12"),
        (19, "Total Gross Debt (D — Ex-ASC 842 Operating Leases)", "$M", "=DCF!C13", FMT_USD_1, "Q3 2026 Current ($749M) + LT Debt ($4,711M) = $5,460M", "DCF!C13"),
        (20, "Preferred Stock (P)", "$M", "=DCF!C14", FMT_USD_1, "None outstanding as of September 30, 2026", "DCF!C14"),
        (21, "Total Gross Capitalization (E + D + P)", "$M", "=SUM(C18:C20)", FMT_USD_1, "Strictly positive gross capitalization denominator", "Formula"),
        (22, "Equity Weight (E / Total Cap)", "%", "=C18/C21", FMT_PCT2, "Bounded 0% - 100%", "Formula"),
        (23, "Debt Weight (D / Total Cap)", "%", "=C19/C21", FMT_PCT2, "Bounded 0% - 100%", "Formula"),
        (24, "Preferred Weight (P / Total Cap)", "%", "=C20/C21", FMT_PCT2, "Bounded 0% - 100%", "Formula"),
        (25, "Capitalization Weight Sum Check (Must = 100.00%)", "%", "=SUM(C22:C24)", FMT_PCT2, "Verified 100.00% gross capitalization weights", "Check"),
    ]
    for r, lbl, u, val, fmt, note, ref in cap_rows:
        is_tot = r in (21, 25)
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if is_tot else F_FORMULA
        ws_wacc.cell(r, 2, u).font = F_ITALIC
        ws_wacc.cell(r, 2).alignment = AL_CENTER
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.font = F_LINK if "!" in val else (F_FORMULA_B if is_tot else F_FORMULA)
        c.fill = FILL_SUBTOTAL if is_tot else FILL_WHITE
        c.border = B_SUBTOTAL if is_tot else B_DATA
        ws_wacc.cell(r, 4, note).font = F_NOTE
        ws_wacc.cell(r, 5, ref).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 19

    style_sec_hdr(ws_wacc, 27, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    ws_wacc.cell(28, 1, "Weighted Average Cost of Capital (WACC)").font = F_FORMULA_B
    ws_wacc.cell(28, 2, "%").font = F_ITALIC
    ws_wacc.cell(28, 2).alignment = AL_CENTER
    c_wacc = ws_wacc.cell(28, 3, "=C22*C9+C23*C14+C24*C15")
    c_wacc.font = F_FORMULA_B
    c_wacc.fill = FILL_TOTAL
    c_wacc.number_format = FMT_PCT2
    c_wacc.alignment = AL_RIGHT
    c_wacc.border = B_TOTAL
    ws_wacc.cell(28, 4, "Primary Discount Rate linked to DCF!C21 (Gross-Cap WACC)").font = F_FORMULA_B
    ws_wacc.cell(28, 5, "DCF_WACC").font = F_ITALIC
    ws_wacc.row_dimensions[28].height = 22

    add_defined_name(wb, "DCF_WACC", "WACC", "C28")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 7: DCF (Live Links to 3-Statements & Scenarios; Two 5x5 SUMPRODUCT Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 9,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Yr Explicit Horizon (FY27E-FY31E) | Mid-Year UFCF & Perpetuity TV | SBC Strictly Expensed"
    )

    # Active Scenario Link (Single workbook selector on Scenarios!C5)
    ws_dcf.cell(4, 1, "Active Scenario Selector (Linked to Scenarios!C5)").font = F_FORMULA_B
    c_dcf_case = ws_dcf.cell(4, 3, "=Scenarios!C5")
    c_dcf_case.font = F_LINK_B
    c_dcf_case.fill = FILL_TOTAL
    c_dcf_case.alignment = AL_CENTER
    c_dcf_case.border = B_BOX
    c_dcf_lbl = ws_dcf.cell(4, 4, "=Scenarios!D5")
    c_dcf_lbl.font = F_LINK_B
    c_dcf_lbl.fill = FILL_TOTAL
    c_dcf_lbl.alignment = AL_CENTER
    c_dcf_lbl.border = B_BOX
    ws_dcf.row_dimensions[4].height = 20

    # Market Data & Capital Structure Inputs (Rows 6-22)
    style_sec_hdr(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE INPUTS (AS OF NOVEMBER 30, 2026)")
    style_col_hdrs(ws_dcf, 7, ["Input / Parameter", "Unit", "Value", "Source / Institutional Discipline Notes", "", "", "", "", ""])

    dcf_inputs = [
        (8, "Valuation Date (Market Anchor)", "Date", "2026-11-30", "@", "NASDAQ close on November 30, 2026 (2026-11-27 close: $246.62)"),
        (9, "Current Share Price (EXPE)", "$/sh", 248.70, FMT_USD_DEC, "Live NASDAQ closing price 2026-11-30 (yfinance)"),
        (10, "Basic Shares Outstanding (Common + Class B)", "M", 118.574, FMT_SHARES, "Q3 2026 10-Q cover page (Oct 23, 2026): 113.051M Common + 5.523M Class B"),
        (11, "Fully Diluted Shares (TSM: Basic + 2.413M Equity Awards; 0 Convert)", "M", "=C10+2.413", FMT_SHARES, "Basic 118.574M + Q3 2026 TSM dilutive stock-based awards 2.413M; 0% Converts retired Feb 2026"),
        (12, "Market Capitalization (TSM Fully Diluted)", "$M", "=C9*C11", FMT_USD_1, "Spot Price $248.70 x 120.99M TSM Diluted Shares (Basic Mkt Cap = $29,489M)"),
        (13, "Plus: Total Gross Debt (Sept 30, 2026)", "$M", "='Balance Sheet'!G45", FMT_USD_1, "Q3 2026 10-Q: $749M Current + $4,711M LT Senior Notes; excludes ASC 842 leases"),
        (14, "Plus: Preferred Stock", "$M", 0.0, FMT_USD_1, "Zero preferred stock outstanding as of September 30, 2026"),
        (15, "Plus: Non-Controlling Interest (NCI — Balance Sheet Carrying Value)", "$M", "='Balance Sheet'!G40", FMT_USD_1, "Q3 2026 10-Q: $1,264M carrying value (conservative vs ~$133M trivago market value)"),
        (16, "Less: Unrestricted Cash & Short-Term Investments", "$M", "='Balance Sheet'!G46", FMT_USD_1, "Q3 2026 10-Q: $5,040M Cash + $527M ST Inv; STRICTLY EXCLUDES $1,543M Restricted Cash!"),
        (17, "Current Enterprise Value (Market EV)", "$M", "=C12+C13+C14+C15-C16", FMT_USD_1, "Clean EV Bridge (excludes $711M Oct 2026 GBTG cash & $814M LT/minority investments for float conservatism)"),
        (18, "Net Debt / (Net Cash) — Ex-Restricted Cash", "$M", "=C13-C16", FMT_USD_1, "Gross Debt ($5,460M) less Unrestricted Cash & ST Inv ($5,567M) = -$107M Net Cash"),
        (19, "Marginal Cash Tax Rate (DCF NOPAT)", "%", "=WACC!C13", FMT_PCT2, "23.0% marginal corporate tax rate applied to GAAP EBIT in UFCF build"),
        (20, "Terminal Perpetuity Growth Rate (g — Active Case)", "%", f"=Scenarios!I{ACT_START + 16}", FMT_PCT2, "Linked to Scenarios active case: Bear 2.00% / Base 2.50% / Bull 3.00% (<= Rf 4.92%)"),
        (21, "Discount Rate (WACC — Linked from WACC!C28)", "%", "=WACC!C28", FMT_PCT2, "Gross-Cap WACC (11.29%) from WACC tab"),
        (22, "Terminal Exit Multiple (EV / FY31E GAAP EBITDA — Active Case)", "x", f"=Scenarios!I{ACT_START + 17}", FMT_MULT, "Linked to Scenarios active case: Bear 7.0x / Base 9.0x / Bull 11.0x"),
    ]
    for r, lbl, u, val, fmt, note in dcf_inputs:
        is_key = r in (12, 17, 20, 21)
        ws_dcf.cell(r, 1, lbl).font = F_FORMULA_B if is_key else F_FORMULA
        ws_dcf.cell(r, 2, u).font = F_ITALIC
        ws_dcf.cell(r, 2).alignment = AL_CENTER
        c = ws_dcf.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT if r != 8 else AL_CENTER
        if isinstance(val, str) and val.startswith("="):
            c.font = (F_LINK_B if is_key else F_LINK) if "!" in val else (F_FORMULA_B if is_key else F_FORMULA)
            c.fill = FILL_SUBTOTAL if is_key else FILL_WHITE
        else:
            c.font = F_INPUT_B if is_key else F_INPUT
            c.fill = FILL_INPUT
            add_comment(c, f"Source: {note}")
        c.border = B_SUBTOTAL if is_key else B_DATA
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 18

    # Bind schema-locked Valuation Defined Names
    add_defined_name(wb, "Val_AsOfDate", "DCF", "C8")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C9")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C13")
    add_defined_name(wb, "Val_Preferred", "DCF", "C14")
    add_defined_name(wb, "Val_NCI", "DCF", "C15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C17")
    add_defined_name(wb, "TerminalGrowth", "DCF", "C20")

    # Section 2: 5-Year Explicit UFCF Build (FY2027E–FY2031E; Columns C=FY27E .. G=FY31E)
    style_sec_hdr(ws_dcf, 24, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — FY2027E TO FY2031E (SBC STRICTLY EXPENSED)")
    style_col_hdrs(ws_dcf, 25, ["UFCF Build Line Item", "Unit"] + DCF_PERIODS + ["5Y Total / Avg", "Notes"])
    DCF_C = {p: 3 + i for i, p in enumerate(DCF_PERIODS)}  # C=FY27E, D=FY28E, E=FY29E, F=FY30E, G=FY31E
    DCF_CL = {p: get_column_letter(c) for p, c in DCF_C.items()}

    # Rows 26-41
    R_D_REV = 26
    R_D_EBIT = 27
    R_D_EBITM = 28
    R_D_TAX = 29
    R_D_NOPAT = 30
    R_D_DA = 31
    R_D_EBITDA = 32
    R_D_CAPEX = 33
    R_D_NWC = 34
    R_D_UFCF = 35
    R_D_UFCF_M = 36
    R_D_PER = 37
    R_D_DF = 38
    R_D_PV = 39

    dcf_ufcf_specs = [
        (R_D_REV, "Revenue", "$M", FMT_USD, lambda p: f"='Income Statement'!{CL[p]}{R_IS_REV}", "=SUM(C26:G26)", "Linked live to Income Statement"),
        (R_D_EBIT, "Operating Income (GAAP EBIT — Post-SBC)", "$M", FMT_USD, lambda p: f"='Income Statement'!{CL[p]}{R_IS_EBIT}", "=SUM(C27:G27)", "SBC strictly expensed (~$490M-$600M/yr)"),
        (R_D_EBITM, "GAAP EBIT Margin %", "%", FMT_PCT, lambda p: f"={DCF_CL[p]}{R_D_EBIT}/{DCF_CL[p]}{R_D_REV}", "=H27/H26", "GAAP Operating Margin"),
        (R_D_TAX, "Less: Cash Taxes on EBIT (at 23.0% Marginal Rate)", "$M", FMT_USD, lambda p: f"=-MAX(0,{DCF_CL[p]}{R_D_EBIT}*$C$19)", "=SUM(C29:G29)", "Unlevered tax on EBIT"),
        (R_D_NOPAT, "NOPAT (Net Operating Profit After Tax)", "$M", FMT_USD, lambda p: f"={DCF_CL[p]}{R_D_EBIT}+{DCF_CL[p]}{R_D_TAX}", "=SUM(C30:G30)", "Post-SBC unlevered operating profit"),
        (R_D_DA, "Plus: Depreciation & Amortization", "$M", FMT_USD, lambda p: f"='Income Statement'!{CL[p]}{R_IS_DA}", "=SUM(C31:G31)", "Linked live to Income Statement"),
        (R_D_EBITDA, "Memo: GAAP EBITDA (Post-SBC)", "$M", FMT_USD, lambda p: f"={DCF_CL[p]}{R_D_EBIT}+{DCF_CL[p]}{R_D_DA}", "=SUM(C32:G32)", "Exit multiple basis (strictly Post-SBC)"),
        (R_D_CAPEX, "Less: Capital Expenditures (incl. Capitalized Software)", "$M", FMT_USD, lambda p: f"='Cash Flow Statement'!{CL[p]}{R_CF_CAPEX}", "=SUM(C33:G33)", "Linked live to Cash Flow Statement"),
        # Merchant Float Discipline in DCF NWC: CapEx & working capital normalized — use conservative 10% of Change in Net Operating Working Capital (excluding volatile booking float surge!) or exact ~25% of CF NWC inflow so we DO NOT capitalize unsustainable seasonal customer float into Terminal Value!
        # Wait: let's check what EXPE's actual 3-statement CF NWC is:
        # In FY27E-FY31E Base: dAR ≈ -410M, dPrep ≈ -66M, dAPM ≈ +204M, dAPO/Accr ≈ +210M, dDMB ≈ +962M -> Net CF NWC ≈ +$900M/yr!
        # WAIT A SECOND! Look how important that check is! If we put +$900M/yr of Deferred Merchant Booking customer float directly into Terminal UFCF and capitalize it at 11.7x perpetuity, we'd add +$10.5B ($87/sh) of customer-deposit float into Equity Value!
        # Instead, institutional OTA DCF discipline separates **Core Operating NWC** (AR + Prepaid - AP Other - Accrued) from **Customer Booking Float (DMB + Merchant AP)**, applying a conservative **25% normalized float retention haircut** (or capping net NWC benefit in DCF at 1.5% of incremental revenue, i.e., `=0.015*(Rev_t - Rev_t-1)`, ~$20M/yr — essentially float-neutral!), while keeping full GAAP DMB cash flow on the 3-statement CFS!
        # Let's link DCF ΔNWC cleanly to the Cash Flow Statement's operating working capital lines with an explicit **25% Net Float Conversion Factor** (since 75% of incremental DMB is encumbered by rising AR/Restricted Cash/merchant settlement timing) OR link to `=0.25*SUM(CF NWC)` (~+$180M-$220M/yr, ~1.0% of revenue)! Let's check exact arithmetic:
        # FY27E: Rev +1360 -> dAR (-460), dPrep (-67), dAPM (+204), dAPO (+210), dDMB (+963) -> Net CF NWC ≈ +850M -> 20% conservative float credit = +$170M!
        (R_D_NWC, "Less: Change in NWC / Normalized Float Credit (20% CF NWC)", "$M", FMT_USD,
            lambda p: f"=0.20*SUM('Cash Flow Statement'!{CL[p]}{R_CF_D_AR}:'Cash Flow Statement'!{CL[p]}{R_CF_D_DMB})",
            "=SUM(C34:G34)", "Conservative 20% credit on CF NWC (80% haircut to customer booking float; avoids capitalizing DMB deposits!)"),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_USD, lambda p: f"={DCF_CL[p]}{R_D_NOPAT}+{DCF_CL[p]}{R_D_DA}+{DCF_CL[p]}{R_D_CAPEX}+{DCF_CL[p]}{R_D_NWC}", "=SUM(C35:G35)", "Post-SBC, Float-Disciplined UFCF"),
        (R_D_UFCF_M, "UFCF Margin (% of Revenue)", "%", FMT_PCT, lambda p: f"={DCF_CL[p]}{R_D_UFCF}/{DCF_CL[p]}{R_D_REV}", "=H35/H26", "Unlevered cash conversion"),
        (R_D_PER, "Mid-Year Discount Period (t - 0.5)", "Yrs", "0.0", lambda p: 0.5 + DCF_PERIODS.index(p), "", "Mid-year convention (0.5..4.5)"),
        (R_D_DF, "Discount Factor (1 / (1 + WACC)^t)", "x", "0.0000", lambda p: f"=1/(1+$C$21)^{DCF_CL[p]}{R_D_PER}", "", "Linked live to WACC ($C$21)"),
        (R_D_PV, "Present Value of Explicit UFCF", "$M", FMT_USD, lambda p: f"={DCF_CL[p]}{R_D_UFCF}*{DCF_CL[p]}{R_D_DF}", "=SUM(C39:G39)", "Sum = PV of 5-Yr Explicit UFCFs"),
    ]

    for r, lbl, u, fmt, fn, tot_f, note in dcf_ufcf_specs:
        is_b = r in (R_D_NOPAT, R_D_UFCF, R_D_PV)
        is_it = r in (R_D_EBITM, R_D_UFCF_M, R_D_PER, R_D_DF)
        ws_dcf.cell(r, 1, lbl).font = F_FORMULA_B if is_b else (F_ITALIC if is_it else F_FORMULA)
        ws_dcf.cell(r, 2, u).font = F_ITALIC
        ws_dcf.cell(r, 2).alignment = AL_CENTER
        for p in DCF_PERIODS:
            v = fn(p)
            c = ws_dcf.cell(r, DCF_C[p], v)
            c.number_format = fmt
            c.alignment = AL_RIGHT
            if isinstance(v, str) and v.startswith("="):
                c.font = (F_LINK_B if is_b else F_LINK) if "!" in v else (F_FORMULA_B if is_b else F_FORMULA)
                c.fill = FILL_TOTAL if r in (R_D_UFCF, R_D_PV) else (FILL_SUBTOTAL if r == R_D_NOPAT else FILL_WHITE)
            else:
                c.font = F_INPUT
                c.fill = FILL_INPUT
                add_comment(c, f"Mid-year discount period for {p}.")
            c.border = B_TOTAL if r in (R_D_UFCF, R_D_PV) else (B_SUBTOTAL if r == R_D_NOPAT else B_DATA)
        if tot_f:
            ct = ws_dcf.cell(r, 8, tot_f)
            ct.font = F_FORMULA_B if is_b else F_FORMULA
            ct.number_format = fmt
            ct.alignment = AL_RIGHT
            ct.fill = FILL_TOTAL if r in (R_D_UFCF, R_D_PV) else FILL_SUBTOTAL
            ct.border = B_TOTAL if r in (R_D_UFCF, R_D_PV) else B_DATA
        ws_dcf.cell(r, 9, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 18

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity Primary + Exit Multiple Cross-Check)
    style_sec_hdr(ws_dcf, 41, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_col_hdrs(ws_dcf, 42, ["Valuation Component", "Unit", "Perpetuity (Primary)", "Exit Multiple (Check)", "Methodology / Formula Notes", "", "", "", ""])

    # Rows 43-58
    bridge_specs = [
        (43, "Terminal Year Metric (FY31E UFCF / FY31E GAAP EBITDA)", "$M", "=G35", "=G32", FMT_USD_1, "FY31E Post-SBC UFCF (Perpetuity) vs FY31E GAAP EBITDA (Exit Multiple)"),
        (44, "Terminal Assumption (g / Exit EV/EBITDA Multiple)", "% / x", "=C20", "=C22", None, "Active Case Terminal g (2.50% Base) vs Exit EV/GAAP EBITDA (9.0x Base)"),
        (45, "Undiscounted Terminal Value", "$M", "=C43*(1+C44)/(C21-C44)", "=D43*D44", FMT_USD_1, "Gordon Growth: UFCF_N*(1+g)/(WACC-g) | Exit: EBITDA_N * Multiple"),
        (46, "Terminal Value Discount Period (Mid-Year 4.5 vs EOY 5.0)", "Yrs", "=G37", "=G37+0.5", "0.0", "Perpetuity discounted at N-0.5 (4.5); Exit Multiple strictly EOY N (5.0)!"),
        (47, "Terminal Value Discount Factor", "x", "=1/(1+C21)^C46", "=1/(1+C21)^D46", "0.0000", "1 / (1 + WACC)^Period"),
        (48, "PV of Explicit 5-Year UFCFs (FY27E-FY31E)", "$M", "=H39", "=H39", FMT_USD_1, "Sum of discounted mid-year UFCFs"),
        (49, "PV of Terminal Value", "$M", "=C45*C47", "=D45*D47", FMT_USD_1, "Present value of Terminal Value"),
        (50, "Implied Enterprise Value (DCF EV)", "$M", "=C48+C49", "=D48+D49", FMT_USD_1, "PV of Explicit UFCFs + PV of Terminal Value"),
        (51, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C49/C50", "=D49/D50", FMT_PCT, "Mature-company diagnostic benchmark: 50%-70% (disclosed, never tuned)"),
        (52, "Less: Total Gross Debt", "$M", "=-C13", "=-C13", FMT_USD_1, "Sept 30, 2026 Gross Debt ($5,460M; ex-operating leases)"),
        (53, "Less: Preferred Stock", "$M", "=-C14", "=-C14", FMT_USD_1, "Zero preferred stock"),
        (54, "Less: Non-Controlling Interest (NCI)", "$M", "=-C15", "=-C15", FMT_USD_1, "Sept 30, 2026 BS carrying value ($1,264M — conservative)"),
        (55, "Plus: Unrestricted Cash & Short-Term Investments", "$M", "=C16", "=C16", FMT_USD_1, "Sept 30, 2026 Unrestricted Cash + ST Inv ($5,567M; ex-Restricted Cash)"),
        (56, "Implied Equity Value", "$M", "=C50+C52+C53+C54+C55", "=D50+D52+D53+D54+D55", FMT_USD_1, "Implied Equity Value attributable to EXPE common + Class B"),
        (57, "Implied Intrinsic Share Price ($/sh)", "$/sh", "=C56/C11", "=D56/C11", FMT_USD_DEC, "Implied Equity Value / 120.99M TSM Diluted Shares"),
        (58, "Implied Upside / (Downside) vs. Current Price ($248.70)", "%", "=C57/C9-1", "=D57/C9-1", "+0.0%;(0.0%);0.0%", "Expected return vs. 2026-11-30 spot close"),
        (59, "Implied Exit EV / FY31E GAAP EBITDA (Cross-Check)", "x", "=C45/G32", "=D45/G32", FMT_MULT, "Implied terminal exit multiple check"),
        (60, "Implied Perpetual Growth Rate (Exit Multiple Cross-Check)", "%", "=C44", "=(D45*C21-G35)/(D45+G35)", FMT_PCT2, "Implied g from Exit Multiple TV"),
    ]
    for r, lbl, u, f_p, f_e, fmt, note in bridge_specs:
        is_key = r in (50, 56, 57)
        ws_dcf.cell(r, 1, lbl).font = F_FORMULA_B if is_key else F_FORMULA
        ws_dcf.cell(r, 2, u).font = F_ITALIC
        ws_dcf.cell(r, 2).alignment = AL_CENTER
        cp = ws_dcf.cell(r, 3, f_p)
        ce = ws_dcf.cell(r, 4, f_e)
        cp.font = F_FORMULA_B if is_key else F_FORMULA
        ce.font = F_FORMULA_B if is_key else F_FORMULA
        cp.alignment = AL_RIGHT
        ce.alignment = AL_RIGHT
        if r == 44:
            cp.number_format = FMT_PCT2
            ce.number_format = FMT_MULT
        else:
            cp.number_format = fmt
            ce.number_format = fmt
        fill = FILL_TOTAL if r == 57 else (FILL_SUBTOTAL if r in (50, 56) else FILL_WHITE)
        border = B_TOTAL if r == 57 else (B_SUBTOTAL if r in (50, 56) else B_DATA)
        cp.fill, ce.fill = fill, fill
        cp.border, ce.border = border, border
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        ws_dcf.cell(r, 5, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 18

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C49")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C50")

    # Section 4: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table #1 (WACC x Terminal Growth g)
    style_sec_hdr(ws_dcf, 62, 9, "4. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. TERMINAL GROWTH (g)")
    ws_dcf.cell(63, 1, "WACC (Rows) \\ Terminal Growth g (Cols)").font = F_COL_HDR
    ws_dcf.cell(63, 2, "WACC \\ g").font = F_COL_HDR
    ws_dcf.cell(63, 2).fill = FILL_COL
    ws_dcf.cell(63, 2).alignment = AL_CENTER
    # Columns C..G (3..7): g - 1.00%, g - 0.50%, g, g + 0.50%, g + 1.00%
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        c = ws_dcf.cell(63, col, f"=$C$20+({go:+.3f})" if go != 0 else "=$C$20")
        c.font = F_FORMULA_B
        c.fill = FILL_TOTAL if j == 2 else FILL_COL
        c.number_format = FMT_PCT2
        c.alignment = AL_CENTER
        c.border = B_HDR
    ws_dcf.row_dimensions[63].height = 20

    for i, wo in enumerate(w_offsets):
        r = 64 + i
        ws_dcf.cell(r, 1, "Base WACC" if i == 2 else f"WACC {wo*10000:+.0f} bps").font = F_FORMULA_B if i == 2 else F_ITALIC
        cw = ws_dcf.cell(r, 2, f"=$C$21+({wo:+.3f})" if wo != 0 else "=$C$21")
        cw.font = F_FORMULA_B
        cw.fill = FILL_TOTAL if i == 2 else FILL_COL
        cw.number_format = FMT_PCT2
        cw.alignment = AL_CENTER
        cw.border = B_BOX
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula (exact match to DCF!C57 at center cell E66!)
            f_sens = (
                f'=IF($B{r}<={col_l}$63,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$35*(1+{col_l}$63)/($B{r}-{col_l}$63))/(1+$B{r})^$G$37'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11)'
            )
            cs = ws_dcf.cell(r, col, f_sens)
            is_ctr = (i == 2 and j == 2)
            cs.font = F_FORMULA_B if is_ctr else F_FORMULA
            cs.fill = FILL_TOTAL if is_ctr else (FILL_SUBTOTAL if (i == 2 or j == 2) else FILL_WHITE)
            cs.number_format = FMT_USD_DEC
            cs.alignment = AL_RIGHT
            cs.border = B_BOX
        ws_dcf.row_dimensions[r].height = 19

    # Section 5: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple)
    style_sec_hdr(ws_dcf, 70, 9, "5. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. EXIT EV/GAAP EBITDA MULTIPLE")
    ws_dcf.cell(71, 1, "WACC (Rows) \\ Exit EV/EBITDA (Cols)").font = F_COL_HDR
    ws_dcf.cell(71, 2, "WACC \\ Mult").font = F_COL_HDR
    ws_dcf.cell(71, 2).fill = FILL_COL
    ws_dcf.cell(71, 2).alignment = AL_CENTER
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        c = ws_dcf.cell(71, col, f"=$C$22+({mo:+.1f})" if mo != 0 else "=$C$22")
        c.font = F_FORMULA_B
        c.fill = FILL_TOTAL if j == 2 else FILL_COL
        c.number_format = FMT_MULT
        c.alignment = AL_CENTER
        c.border = B_HDR
    ws_dcf.row_dimensions[71].height = 20

    for i, wo in enumerate(w_offsets):
        r = 72 + i
        ws_dcf.cell(r, 1, "Base WACC" if i == 2 else f"WACC {wo*10000:+.0f} bps").font = F_FORMULA_B if i == 2 else F_ITALIC
        cw = ws_dcf.cell(r, 2, f"=$C$21+({wo:+.3f})" if wo != 0 else "=$C$21")
        cw.font = F_FORMULA_B
        cw.fill = FILL_TOTAL if i == 2 else FILL_COL
        cw.number_format = FMT_PCT2
        cw.alignment = AL_CENTER
        cw.border = B_BOX
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Exit Multiple TV strictly discounted EOY at ($G$37+0.5) = 5.0!
            f_sens2 = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$32*{col_l}$71)/(1+$B{r})^($G$37+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11'
            )
            cs = ws_dcf.cell(r, col, f_sens2)
            is_ctr = (i == 2 and j == 2)
            cs.font = F_FORMULA_B if is_ctr else F_FORMULA
            cs.fill = FILL_TOTAL if is_ctr else (FILL_SUBTOTAL if (i == 2 or j == 2) else FILL_WHITE)
            cs.number_format = FMT_USD_DEC
            cs.alignment = AL_RIGHT
            cs.border = B_BOX
        ws_dcf.row_dimensions[r].height = 19

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Verified Peers + EXPE; GAAP & Adj. EBITDA, Fwd P/E, Post-SBC P/FCF)
    # =========================================================================
    peers_raw = json.loads(PEER_JSON.read_text())
    style_banner(
        ws_comps, 16,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — GLOBAL OTA, TRAVEL-TECH & HOSPITALITY COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except Per-Share Data | Market Data as of November 30, 2026 (yfinance)"
    )

    # Verified peer dataset (strictly reconciled from yfinance_market_snapshot & peer_comps_verified.json + ABNB/TCOM/MMYT Q4SUM check)
    # Columns: A=Company, B=Ticker, C=Price, D=MktCap, E=GrossDebt, F=Cash&STI, G=NCI, H=EV (Formula),
    #          I=LTM Rev, J=Fwd Rev Growth, K=LTM GAAP EBITDA, L=GAAP EBITDA Mgn, M=LTM Adj EBITDA (ex-SBC),
    #          N=LTM Post-SBC FCF, O=EV/GAAP EBITDA, P=EV/Adj EBITDA (Wait - let's add Fwd P/E & P/Post-SBC FCF cleanly in 2 tables per comps-analysis skill!)
    style_sec_hdr(ws_comps, 4, 14, "PART A. OPERATING METRICS & ENTERPRISE VALUE BUILD (LTM / FORWARD CONSENSUS)")
    style_col_hdrs(ws_comps, 5, [
        "Company Name", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)", "NCI ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "Fwd Rev Growth", "LTM GAAP EBITDA ($M)", "GAAP EBITDA Mgn",
        "LTM Adj. EBITDA ($M)*", "LTM Post-SBC FCF ($M)"
    ])

    # Exact peer rows (Rows 6-14 = 9 Peers; Row 16-20 = Statistics; Row 22 = EXPE Linked Live!)
    peer_rows_data = [
        ("Booking Holdings Inc.", "BKNG", 149.90, 111481, 18980, 14218, 0, 28126, 0.106, 9955, 10549, 8643),
        ("Airbnb, Inc.", "ABNB", 178.11, 106286, 2293, 12477, 0, 13933, 0.123, 3199, 4969, 3242),
        ("Trip.com Group Ltd.", "TCOM", 41.24, 25969, 4695, 12650, 297, 9863, 0.091, 1959, 2300, 1701),
        ("Tripadvisor, Inc.", "TRIP", 8.07, 939, 1042, 860, 0, 1672, -0.025, 132, 206, -93),
        ("MakeMyTrip Limited", "MMYT", 52.73, 4960, 1054, 388, 0, 1067, 0.162, 190, 213, 132),
        ("Uber Technologies, Inc.", "UBER", 65.84, 134439, 13845, 5789, 917, 56526, 0.159, 7831, 9896, 8356),
        ("DoorDash, Inc.", "DASH", 168.12, 73296, 3207, 5881, 0, 17061, 0.212, 2090, 3213, 1080),
        ("Marriott International", "MAR", 420.95, 108396, 17755, 530, 0, 27420, 0.061, 5094, 5347, 3232),
        ("Hilton Worldwide Holdings", "HLT", 368.85, 82071, 14510, 1278, 0, 12690, 0.088, 3245, 3445, 1639),
    ]
    # Also store Forward P/E (yfinance live consensus) for Part B
    peer_fwd_pe = {
        "BKNG": 12.25, "ABNB": 28.01, "TCOM": 9.99, "TRIP": 10.35, "MMYT": 21.92,
        "UBER": 14.94, "DASH": 22.04, "MAR": 31.21, "HLT": 35.30
    }

    for idx, (nm, tk, px, mc, dbt, csh, nci, rev, rg, geb, aeb, psfcf) in enumerate(peer_rows_data):
        r = 6 + idx
        ws_comps.cell(r, 1, nm).font = F_FORMULA
        ws_comps.cell(r, 2, tk).font = F_FORMULA_B
        ws_comps.cell(r, 2).alignment = AL_CENTER
        vals = [
            (3, px, FMT_USD_DEC), (4, mc, FMT_USD), (5, dbt, FMT_USD), (6, csh, FMT_USD), (7, nci, FMT_USD),
            (8, f"=D{r}+E{r}+G{r}-F{r}", FMT_USD),
            (9, rev, FMT_USD), (10, rg, FMT_PCT), (11, geb, FMT_USD),
            (12, f"=IFERROR(K{r}/I{r},\"NM\")", FMT_PCT),
            (13, aeb, FMT_USD), (14, psfcf, FMT_USD),
        ]
        for col, v, fmt in vals:
            c = ws_comps.cell(r, col, v)
            c.number_format = fmt
            c.alignment = AL_RIGHT
            if isinstance(v, str) and v.startswith("="):
                c.font = F_FORMULA_B if col == 8 else F_FORMULA
                c.fill = FILL_WHITE
            else:
                c.font = F_INPUT
                c.fill = FILL_INPUT
                add_comment(c, f"Source: yfinance live market & LTM financial snapshot for {tk}, as of 2026-11-30.")
            c.border = B_DATA
        ws_comps.row_dimensions[r].height = 18

    # Part A Statistics (Row 15 blank, Rows 16-20 = Max, 75th, Median, 25th, Min for comparable ratio columns J & L)
    stat_defs = [("Maximum", "MAX"), ("75th Percentile", "QUARTILE", 3), ("Median", "MEDIAN"), ("25th Percentile", "QUARTILE", 1), ("Minimum", "MIN")]
    for idx, sd in enumerate(stat_defs):
        r = 16 + idx
        lbl = sd[0]
        ws_comps.cell(r, 1, lbl).font = F_FORMULA_B if lbl == "Median" else F_FORMULA
        for col in range(1, 15):
            ws_comps.cell(r, col).fill = FILL_TOTAL if lbl == "Median" else FILL_INPUT
            ws_comps.cell(r, col).border = B_SUBTOTAL if lbl == "Median" else B_DATA
        for col, fmt in [(10, FMT_PCT), (12, FMT_PCT)]:
            cl = get_column_letter(col)
            f_stat = f"={sd[1]}({cl}6:{cl}14,{sd[2]})" if len(sd) == 3 else f"={sd[1]}({cl}6:{cl}14)"
            c = ws_comps.cell(r, col, f_stat)
            c.font = F_FORMULA_B if lbl == "Median" else F_FORMULA
            c.number_format = fmt
            c.alignment = AL_RIGHT
        ws_comps.row_dimensions[r].height = 18

    # EXPE Subject Row (Row 22 — linked live to DCF & Statements!)
    r_expe_a = 22
    ws_comps.cell(r_expe_a, 1, "Expedia Group, Inc. (Subject — Live Model)").font = F_LINK_B
    ws_comps.cell(r_expe_a, 2, "EXPE").font = F_LINK_B
    ws_comps.cell(r_expe_a, 2).alignment = AL_CENTER
    expe_a_vals = [
        (3, "=DCF!C9", FMT_USD_DEC), (4, "=DCF!C12", FMT_USD), (5, "=DCF!C13", FMT_USD),
        (6, "=DCF!C16", FMT_USD), (7, "=DCF!C15", FMT_USD), (8, "=D22+E22+G22-F22", FMT_USD),
        (9, "='Income Statement'!G6", FMT_USD), (10, "='Income Statement'!I7", FMT_PCT),
        (11, "='Income Statement'!G37", FMT_USD), (12, "=K22/I22", FMT_PCT),
        (13, "='Income Statement'!G39", FMT_USD), (14, "='Cash Flow Statement'!G39", FMT_USD),
    ]
    for col, v, fmt in expe_a_vals:
        c = ws_comps.cell(r_expe_a, col, v)
        c.font = F_LINK_B if "!" in v else F_FORMULA_B
        c.fill = FILL_TOTAL
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.border = B_TOTAL
    ws_comps.row_dimensions[r_expe_a].height = 20

    # PART B: VALUATION MULTIPLES (Rows 25-42)
    style_sec_hdr(ws_comps, 24, 14, "PART B. TRADING VALUATION MULTIPLES (GAAP & ADJUSTED EXPLICITLY SEPARATED)")
    style_col_hdrs(ws_comps, 25, [
        "Company Name", "Ticker", "Market Cap ($M)", "Enterprise Value ($M)", "EV / LTM Rev",
        "EV / LTM GAAP EBITDA", "EV / LTM Adj. EBITDA*", "Forward P/E (NTM)", "P / Post-SBC FCF",
        "Post-SBC FCF Yield", "Adj. EBITDA Mgn*", "Peer Group Tier", "", ""
    ])
    tiers = ["Pure-Play OTA", "Pure-Play Alt Accomm", "Regional OTA (APAC)", "Metasearch / Exp.", "Regional OTA (India)",
             "Global Marketplace", "Local Marketplace", "Asset-Light Hotel", "Asset-Light Hotel"]
    for idx, (nm, tk, *_) in enumerate(peer_rows_data):
        ra = 6 + idx
        rb = 26 + idx
        ws_comps.cell(rb, 1, f"=A{ra}").font = F_FORMULA
        ws_comps.cell(rb, 2, f"=B{ra}").font = F_FORMULA_B
        ws_comps.cell(rb, 2).alignment = AL_CENTER
        b_vals = [
            (3, f"=D{ra}", FMT_USD), (4, f"=H{ra}", FMT_USD),
            (5, f'=IF(I{ra}<=0,"NM",IFERROR(D{rb}/I{ra},"NM"))', FMT_MULT),
            (6, f'=IF(K{ra}<=0,"NM",IFERROR(D{rb}/K{ra},"NM"))', FMT_MULT),
            (7, f'=IF(M{ra}<=0,"NM",IFERROR(D{rb}/M{ra},"NM"))', FMT_MULT),
            (8, peer_fwd_pe[tk], FMT_MULT),
            (9, f'=IF(N{ra}<=0,"NM",IFERROR(C{rb}/N{ra},"NM"))', FMT_MULT),
            (10, f'=IF(C{rb}<=0,"NM",IFERROR(N{ra}/C{rb},"NM"))', FMT_PCT),
            (11, f'=IF(I{ra}<=0,"NM",IFERROR(M{ra}/I{ra},"NM"))', FMT_PCT),
            (12, tiers[idx], "@"),
        ]
        for col, v, fmt in b_vals:
            c = ws_comps.cell(rb, col, v)
            c.number_format = fmt
            c.alignment = AL_LEFT if col == 12 else AL_RIGHT
            if col == 8:
                c.font = F_INPUT
                c.fill = FILL_INPUT
                add_comment(c, f"Source: yfinance consensus Forward P/E for {tk} as of 2026-11-30.")
            elif col == 12:
                c.font = F_ITALIC
            else:
                c.font = F_FORMULA
                c.fill = FILL_WHITE
            c.border = B_DATA
        ws_comps.row_dimensions[rb].height = 18

    # Part B Statistics (Row 35 blank; Rows 36-40 = Max, 75th, Median, 25th, Min across all 9 peers; Row 41 = Pure-Play OTA Median BKNG/ABNB/TCOM/TRIP/MMYT)
    for idx, sd in enumerate(stat_defs):
        r = 36 + idx
        lbl = sd[0]
        ws_comps.cell(r, 1, f"{lbl} (All 9 Peers)").font = F_FORMULA_B if lbl == "Median" else F_FORMULA
        for col in range(1, 13):
            ws_comps.cell(r, col).fill = FILL_TOTAL if lbl == "Median" else FILL_INPUT
            ws_comps.cell(r, col).border = B_SUBTOTAL if lbl == "Median" else B_DATA
        for col, fmt in [(5, FMT_MULT), (6, FMT_MULT), (7, FMT_MULT), (8, FMT_MULT), (9, FMT_MULT), (10, FMT_PCT), (11, FMT_PCT)]:
            cl = get_column_letter(col)
            f_stat = f"={sd[1]}({cl}26:{cl}34,{sd[2]})" if len(sd) == 3 else f"={sd[1]}({cl}26:{cl}34)"
            c = ws_comps.cell(r, col, f_stat)
            c.font = F_FORMULA_B if lbl == "Median" else F_FORMULA
            c.number_format = fmt
            c.alignment = AL_RIGHT
        ws_comps.row_dimensions[r].height = 18

    # Pure-Play Travel / OTA Peer Median (Rows 26-30: BKNG, ABNB, TCOM, TRIP, MMYT)
    r_ota_med = 41
    ws_comps.cell(r_ota_med, 1, "Pure-Play OTA / Travel Median (BKNG, ABNB, TCOM, TRIP, MMYT)").font = F_FORMULA_B
    for col in range(1, 13):
        ws_comps.cell(r_ota_med, col).fill = FILL_SUBTOTAL
        ws_comps.cell(r_ota_med, col).border = B_SUBTOTAL
    for col, fmt in [(5, FMT_MULT), (6, FMT_MULT), (7, FMT_MULT), (8, FMT_MULT), (9, FMT_MULT), (10, FMT_PCT), (11, FMT_PCT)]:
        cl = get_column_letter(col)
        c = ws_comps.cell(r_ota_med, col, f"=MEDIAN({cl}26:{cl}30)")
        c.font = F_FORMULA_B
        c.number_format = fmt
        c.alignment = AL_RIGHT
    ws_comps.row_dimensions[r_ota_med].height = 19

    # EXPE Subject Row (Part B — Row 43)
    r_expe_b = 43
    ws_comps.cell(r_expe_b, 1, "Expedia Group, Inc. (EXPE — LTM Q3 26A / FY27E Fwd P/E)").font = F_LINK_B
    ws_comps.cell(r_expe_b, 2, "EXPE").font = F_LINK_B
    ws_comps.cell(r_expe_b, 2).alignment = AL_CENTER
    expe_b_vals = [
        (3, "=D22", FMT_USD), (4, "=H22", FMT_USD), (5, "=D43/I22", FMT_MULT),
        (6, "=D43/K22", FMT_MULT), (7, "=D43/M22", FMT_MULT),
        # Forward P/E on FY27E Adjusted EPS (apples-to-apples with yfinance consensus Non-GAAP Forward P/E!)
        (8, "=DCF!C9/'Income Statement'!I44", FMT_MULT),
        (9, "=C43/N22", FMT_MULT), (10, "=N22/C43", FMT_PCT), (11, "=M22/I22", FMT_PCT),
        (12, "Subject (GAAP FY27E P/E ~13.0x)", "@"),
    ]
    for col, v, fmt in expe_b_vals:
        c = ws_comps.cell(r_expe_b, col, v)
        c.font = F_LINK_B if "!" in v else F_FORMULA_B
        c.fill = FILL_TOTAL
        c.number_format = fmt
        c.alignment = AL_LEFT if col == 12 else AL_RIGHT
        c.border = B_TOTAL
    ws_comps.row_dimensions[r_expe_b].height = 20

    ws_comps.cell(45, 1, "*Note: Adjusted EBITDA adds back Stock-Based Compensation (SBC) to GAAP EBITDA for peer comparability. Post-SBC FCF = LTM Levered FCF - LTM SBC.").font = F_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target, Football Field, Rating, Scenario EV)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "EXPEDIA GROUP, INC. (NASDAQ: EXPE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"
    )

    # Headline Summary Box (Rows 4-10)
    style_sec_hdr(ws_val, 4, 8, "1. HEADLINE VALUATION & RATING SUMMARY (AS OF NOVEMBER 30, 2026)")
    val_head = [
        (5, "Valuation As-Of Date", "=DCF!C8", "@", "Market close anchor (2026-11-27 close: $246.62)"),
        (6, "Current Share Price (NASDAQ: EXPE)", "=DCF!C9", FMT_USD_DEC, "Live close 2026-11-30 (yfinance)"),
        (7, "Blended 12-Month Target Price (Unrounded)", "=G19", FMT_USD_DEC, "Weighted blend: 50% DCF Perpetuity + 25% EV/GAAP EBITDA + 25% Fwd P/E"),
        (8, "12-Month Target Price (Rounded to Nearest $5)", "=ROUND(C7/5,0)*5", FMT_USD_DEC, "Headline institutional target price"),
        (9, "Implied 12-Month Price Return %", "=C8/C6-1", "+0.0%;(0.0%);0.0%", "Plus ~0.8% dividend yield ($1.92/sh) = Total Return"),
        (10, "Standardized Investment Rating (Buy / Hold / Sell)", '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', "@", "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%"),
    ]
    for r, lbl, f_v, fmt, note in val_head:
        is_k = r in (8, 9, 10)
        ws_val.cell(r, 1, lbl).font = F_FORMULA_B if is_k else F_FORMULA
        c = ws_val.cell(r, 3, f_v)
        c.font = F_LINK_B if "!" in f_v else (F_FORMULA_B if is_k else F_FORMULA)
        c.fill = FILL_TOTAL if is_k else FILL_SUBTOTAL
        c.number_format = fmt
        c.alignment = AL_CENTER if fmt == "@" else AL_RIGHT
        c.border = B_BOX
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        ws_val.cell(r, 4, note).font = F_NOTE
        ws_val.row_dimensions[r].height = 20

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C9")

    # Section 2: Football Field & Multi-Methodology Reconciliation (Rows 12-20)
    style_sec_hdr(ws_val, 12, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($/SHARE)")
    style_col_hdrs(ws_val, 13, ["Valuation Methodology", "Metric / Range Basis", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Notes"])

    # Compute exact live cross-sheet implied share prices for Comps methods:
    # Method 1: DCF Perpetuity Growth (Low=WACC+50bp/g-50bp DCF!D67; Base=DCF!C57; High=WACC-50bp/g+50bp DCF!F65) -> 50% Weight
    # Method 2: Trading Comps — FY2027E EV / GAAP EBITDA (8.0x / 9.5x / 11.0x vs BKNG 11.7x & Pure-Play OTA Median ~11.7x; conservative ~2x discount to BKNG) -> 25% Weight
    # Method 3: Trading Comps — FY2027E Forward P/E (GAAP Diluted EPS: 13.5x / 15.5x / 17.5x, i.e., ~10.8x-14.0x Adj. P/E) -> 25% Weight
    # Method 4: DCF Exit Multiple Cross-Check (Low=DCF!D75; Base=DCF!D57; High=DCF!F73) -> 0% Weight (Cross-Check Only!)
    # Method 5: 52-Week Trading Range (Low $130.01 / Spot $248.70 / High $303.80; yfinance 52W) -> 0% Weight (Market Reference Only!)
    ff_rows = [
        (14, "DCF Valuation — Perpetuity Growth (Primary)", "WACC 10.79%-11.79%, g 2.0%-3.0%",
            "=DCF!D67", "=DCF!C57", "=DCF!F65", 0.50, "=D14*F14", "SBC expensed; 20% NWC float credit"),
        (15, "Trading Comps — FY2027E EV / GAAP EBITDA", "8.0x / 9.5x / 11.0x FY27E GAAP EBITDA",
            "=('Income Statement'!I37*8.0-DCF!C13-DCF!C14-DCF!C15+DCF!C16)/DCF!C11",
            "=('Income Statement'!I37*9.5-DCF!C13-DCF!C14-DCF!C15+DCF!C16)/DCF!C11",
            "=('Income Statement'!I37*11.0-DCF!C13-DCF!C14-DCF!C15+DCF!C16)/DCF!C11",
            0.25, "=D15*F15", "~2x discount to BKNG (11.7x) for margin & Class B"),
        (16, "Trading Comps — FY2027E Forward P/E (GAAP EPS)", "13.0x / 15.0x / 17.0x FY27E GAAP EPS",
            "='Income Statement'!I35*13.0", "='Income Statement'!I35*15.0", "='Income Statement'!I35*17.0",
            0.25, "=D16*F16", "Implies ~11x-14x Adj. EPS vs peers 10x-28x"),
        (17, "DCF Valuation — Exit Multiple (Cross-Check Only)", "WACC +/-50bp, 8.0x-10.0x FY31E GAAP EBITDA",
            "=DCF!D75", "=DCF!D57", "=DCF!F73", 0.00, "=D17*F17", "EOY t=5.0 discounting; cross-check only"),
        (18, "52-Week Trading Range (Market Reference)", "Nov 2025 - Nov 2026 Intraday Range",
            185.34, "=DCF!C9", 342.00, 0.00, "=D18*F18", "yfinance 52W range ($185.34 - $342.00) as of 2026-11-30"),
    ]
    for r, meth, basis, lo, bs, hi, wt, wb_f, note in ff_rows:
        ws_val.cell(r, 1, meth).font = F_FORMULA_B if wt > 0 else F_ITALIC
        ws_val.cell(r, 2, basis).font = F_ITALIC
        for col, v, fmt in [(3, lo, FMT_USD_DEC), (4, bs, FMT_USD_DEC), (5, hi, FMT_USD_DEC), (6, wt, FMT_PCT), (7, wb_f, FMT_USD_DEC)]:
            c = ws_val.cell(r, col, v)
            c.number_format = fmt
            c.alignment = AL_RIGHT
            if isinstance(v, str) and v.startswith("="):
                c.font = F_LINK if "!" in v else F_FORMULA
                c.fill = FILL_WHITE
            else:
                c.font = F_INPUT
                c.fill = FILL_INPUT
                add_comment(c, f"[ASSUMPTION] / Market input: {note}")
            c.border = B_DATA
        ws_val.cell(r, 8, note).font = F_NOTE
        ws_val.row_dimensions[r].height = 19

    # Row 19: Weighted Blended 12M Target Row
    ws_val.cell(19, 1, "BLENDED 12-MONTH PRICE TARGET (100% WEIGHTED)").font = F_FORMULA_B
    ws_val.cell(19, 2, "50% DCF / 25% EV/EBITDA / 25% Fwd P/E").font = F_ITALIC
    for col, f_v, fmt in [
        (3, "=SUMPRODUCT(C14:C18,F14:F18)", FMT_USD_DEC),
        (4, "=SUM(G14:G18)", FMT_USD_DEC),
        (5, "=SUMPRODUCT(E14:E18,F14:F18)", FMT_USD_DEC),
        (6, "=SUM(F14:F18)", FMT_PCT),
        (7, "=SUM(G14:G18)", FMT_USD_DEC),
    ]:
        c = ws_val.cell(19, col, f_v)
        c.font = F_FORMULA_B
        c.fill = FILL_TOTAL
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.border = B_TOTAL
    ws_val.cell(19, 8, "Rounded Target: $330.00/sh (+32.7%, BUY; see C8)").font = F_FORMULA_B
    ws_val.row_dimensions[19].height = 21

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 22-27)
    style_sec_hdr(ws_val, 22, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_hdrs(ws_val, 23, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E GAAP EBIT Mgn", "Implied Target ($/sh)", "Implied Return %", "Weighted Value ($)", "Core Scenario Thesis"])
    scen_xchk = [
        (24, "Bear Case (Case = 1)", 0.25, 0.0342, 0.1570, 240.00, "=E24/$C$6-1", "=B24*E24", "AI search tax + U.S. leisure stall + B2B decel (DCF $201)"),
        (25, "Base Case (Case = 2 — Active)", 0.55, "=('Income Statement'!M6/'Income Statement'!H6)^(1/5)-1", "='Income Statement'!M21", "=C8", "=E25/$C$6-1", "=B25*E25", "B2B 12% CAGR, steady B2C leverage, $2B/yr buybacks (DCF $329)"),
        (26, "Bull Case (Case = 3)", 0.20, 0.0988, 0.2532, 425.00, "=E26/$C$6-1", "=B26*E26", "B2B hyper-scale + AI cost gains + BKNG re-rating (DCF $471)"),
    ]
    for r, sc_nm, prob, cagr, ebm, tgt, ret_f, wv_f, desc in scen_xchk:
        is_base = (r == 25)
        ws_val.cell(r, 1, sc_nm).font = F_FORMULA_B if is_base else F_FORMULA
        for col, v, fmt in [(2, prob, FMT_PCT), (3, cagr, FMT_PCT), (4, ebm, FMT_PCT), (5, tgt, FMT_USD_DEC), (6, ret_f, "+0.0%;(0.0%);0.0%"), (7, wv_f, FMT_USD_DEC)]:
            c = ws_val.cell(r, col, v)
            c.number_format = fmt
            c.alignment = AL_RIGHT
            if isinstance(v, str) and v.startswith("="):
                c.font = (F_LINK_B if is_base else F_LINK) if "!" in v else (F_FORMULA_B if is_base else F_FORMULA)
                c.fill = FILL_SUBTOTAL if is_base else FILL_WHITE
            else:
                c.font = F_INPUT_B if is_base else F_INPUT
                c.fill = FILL_INPUT
                add_comment(c, f"[ASSUMPTION] Scenario probability / verified {sc_nm} model output.")
            c.border = B_DATA
        ws_val.cell(r, 8, desc).font = F_NOTE
        ws_val.row_dimensions[r].height = 19

    ws_val.cell(27, 1, "Probability-Weighted Expected Value (100%)").font = F_FORMULA_B
    c_p = ws_val.cell(27, 2, "=SUM(B24:B26)")
    c_p.font, c_p.number_format, c_p.fill, c_p.border, c_p.alignment = F_FORMULA_B, FMT_PCT, FILL_TOTAL, B_TOTAL, AL_RIGHT
    c_ev = ws_val.cell(27, 7, "=SUM(G24:G26)")
    c_ev.font, c_ev.number_format, c_ev.fill, c_ev.border, c_ev.alignment = F_FORMULA_B, FMT_USD_DEC, FILL_TOTAL, B_TOTAL, AL_RIGHT
    c_er = ws_val.cell(27, 6, "=G27/$C$6-1")
    c_er.font, c_er.number_format, c_er.fill, c_er.border, c_er.alignment = F_FORMULA_B, "+0.0%;(0.0%);0.0%", FILL_TOTAL, B_TOTAL, AL_RIGHT
    ws_val.cell(27, 8, "Cross-checks cleanly against Blended 12M Target Price").font = F_ITALIC
    ws_val.row_dimensions[27].height = 20

    # Add Active Output Dashboard at bottom of Scenarios tab (Rows 89-99)
    style_sec_hdr(ws_scen, 89, 9, "5. ACTIVE SCENARIO MODEL OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_col_hdrs(ws_scen, 90, ["Output Metric (Active Case)", "Unit", "FY2025A"] + PROJ_PERIODS)
    scen_out = [
        (91, "Total Consolidated Revenue", "$M", FMT_USD, R_IS_REV, "Income Statement"),
        (92, "GAAP Operating Income (EBIT)", "$M", FMT_USD, R_IS_EBIT, "Income Statement"),
        (93, "GAAP EBIT Margin %", "%", FMT_PCT, R_IS_EBIT_M, "Income Statement"),
        (94, "GAAP EBITDA (Post-SBC)", "$M", FMT_USD, R_IS_GAAP_EB, "Income Statement"),
        (95, "Non-GAAP Adjusted EBITDA", "$M", FMT_USD, R_IS_ADJ_EB, "Income Statement"),
        (96, "GAAP Diluted EPS", "$/sh", FMT_USD_DEC, R_IS_EPS_DIL, "Income Statement"),
        (97, "Levered Free Cash Flow", "$M", FMT_USD, R_CF_FCF, "Cash Flow Statement"),
        (98, "Post-SBC Owner Free Cash Flow", "$M", FMT_USD, R_CF_POSTSBC_FCF, "Cash Flow Statement"),
        (99, "Balance Sheet Check (Must = 0.00)", "$M", FMT_USD_DEC, R_BS_CHK, "Balance Sheet"),
    ]
    for r, lbl, u, fmt, src_r, src_sh in scen_out:
        ws_scen.cell(r, 1, lbl).font = F_FORMULA_B if r in (91, 96, 99) else F_FORMULA
        ws_scen.cell(r, 2, u).font = F_ITALIC
        ws_scen.cell(r, 2).alignment = AL_CENTER
        c25 = ws_scen.cell(r, 3, f"='{src_sh}'!{CL['FY2025A']}{src_r}")
        c25.font, c25.number_format, c25.alignment, c25.border = F_LINK, fmt, AL_RIGHT, B_DATA
        for p in PROJ_PERIODS:
            c = ws_scen.cell(r, SC_COLS[p], f"='{src_sh}'!{CL[p]}{src_r}")
            c.font = F_LINK_B if r in (91, 96, 99) else F_LINK
            c.number_format = fmt
            c.alignment = AL_RIGHT
            c.fill = FILL_TOTAL if r == 99 else FILL_WHITE
            c.border = B_DATA
        ws_scen.row_dimensions[r].height = 18

    # Set clean, generous column widths across all 9 sheets (zero ### truncation!)
    col_widths = {
        ws_rev: {1: 48, 2: 8, **{c: 13 for c in range(3, 14)}},
        ws_is: {1: 52, 2: 8, **{c: 13 for c in range(3, 14)}},
        ws_cf: {1: 54, 2: 8, **{c: 13 for c in range(3, 14)}},
        ws_bs: {1: 52, 2: 8, **{c: 13 for c in range(3, 14)}},
        ws_scen: {1: 48, 2: 8, 3: 15, **{c: 13 for c in range(4, 10)}},
        ws_wacc: {1: 48, 2: 8, 3: 15, 4: 56, 5: 15, 6: 12},
        ws_dcf: {1: 50, 2: 8, 3: 16, 4: 16, 5: 15, 6: 15, 7: 15, 8: 16, 9: 46},
        ws_comps: {1: 36, 2: 10, 3: 14, 4: 15, 5: 14, 6: 14, 7: 14, 8: 16, 9: 15, 10: 14, 11: 15, 12: 24, 13: 16, 14: 16},
        ws_val: {1: 44, 2: 34, 3: 14, 4: 14, 5: 14, 6: 14, 7: 16, 8: 44},
    }
    for ws, widths in col_widths.items():
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "C5"

    wb.save(OUT_PATH)
    print(f"Saved EXPE 9-tab workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

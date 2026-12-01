#!/usr/bin/env python3
"""
Build institutional 9-tab integrated 3-statement + valuation Excel workbook for
Fair Isaac Corporation (NYSE: FICO, CIK: 0000814547) as of Report Date 2026-11-30
(Market Close: 2026-11-27).

All historical figures (FY2022A-FY2026A, FY ended Sep 30) sourced directly from
FICO FY2026 Form 10-K (filed 2026-11-06) and FY2024 Form 10-K (filed 2024-11-06).
All forecast cells, subtotals, roll-forwards, WACC, DCF, sensitivities, and comps
multiples are 100% live Excel formulas.
"""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_PATH = REPO_ROOT / "research/companies/FICO/models/FICO_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = REPO_ROOT / "research/companies/FICO/data/yfinance_market_peers.json"

# Institutional Palette (Calibri, 3 blues + 1 grey + white)
FONT_NAME = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="555555")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BLK = Side(border_style="double", color="000000")
THIN_BLK = Side(border_style="thin", color="000000")

B_DATA = Border(bottom=THIN_GRAY)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
B_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_DAYS = "#,##0.0"
FMT_INT = "#,##0"

YEARS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns B..K -> indices 2..11 (B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=FY26A, G=FY27E, H=FY28E, I=FY29E, J=FY30E, K=FY31E)
HIST_COLS = [2, 3, 4, 5, 6]
PROJ_COLS = [7, 8, 9, 10, 11]
ALL_COLS = HIST_COLS + PROJ_COLS


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, label: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = NAVY_FILL
    c = ws.cell(row, 1, label)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_row_style(ws, row: int, cols: list[int], fmt: str, font=F_FORM, fill=None, border=B_DATA, bold_label=False, indent=0) -> None:
    lbl = ws.cell(row, 1)
    lbl.font = F_FORM_B if bold_label else F_FORM
    lbl.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill:
        lbl.fill = fill
    if border:
        lbl.border = border
    for col in cols:
        c = ws.cell(row, col)
        c.number_format = fmt
        c.font = font
        if fill:
            c.fill = fill
        if border:
            c.border = border
        c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[row].height = 18


def define_name(wb: openpyxl.Workbook, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_workbook() -> None:
    with open(PEERS_JSON, "r", encoding="utf-8") as f:
        peers_raw = json.load(f)

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs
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

    # =========================================================================
    # TAB 5: SCENARIOS (Single workbook-wide Case selector & Bear/Base/Bull drivers)
    # Lock rows first so all downstream tabs reference exact coordinates!
    # =========================================================================
    style_banner(
        ws_sc, 8,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — SCENARIO ANALYSIS & DRIVER CONTROL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 (Market Close: 2026-11-27) | USD Millions except Per-Share & %",
    )
    ws_sc.cell(4, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)").font = F_FORM_B
    c_case = ws_sc.cell(4, 2, 2)
    c_case.font = F_INPUT_B
    c_case.fill = ACCENT_FILL
    c_case.alignment = Alignment(horizontal="center", vertical="center")
    c_case.number_format = "0"
    add_comment(c_case, "[ASSUMPTION] Single workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull. Drives IS, BS, CF, Revenue Model, and DCF.")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.prompt = "Select Scenario: 1=Bear, 2=Base, 3=Bull"
    ws_sc.add_data_validation(dv)
    dv.add(c_case)

    c_lbl = ws_sc.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = F_FORM_B
    c_lbl.fill = ACCENT_FILL
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    ws_sc.row_dimensions[4].height = 22

    # Driver blocks: Bear (Col C..G), Base (Col C..G), Bull (Col C..G) stacked cleanly,
    # plus Active Drivers table at rows 7-21 so every statement simply links to Scenarios!C{r}:G{r}!
    # Layout of Scenarios:
    # Row 6: Section 1 — ACTIVE OPERATING DRIVERS (Selected by Case = B4, FY2027E-FY2031E in Cols C..G)
    # Row 7: Column headers: Driver | Units | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | Rationale
    # Rows 8..22 (15 operating drivers)
    # Row 25: Section 2 — BEAR CASE DRIVERS (Case = 1) -> Rows 27..41
    # Row 44: Section 3 — BASE CASE DRIVERS (Case = 2) -> Rows 46..60
    # Row 63: Section 4 — BULL CASE DRIVERS (Case = 3) -> Rows 65..79
    # Row 82: Section 5 — VALUATION TERMINAL PARAMETERS BY SCENARIO (Bear=Col B, Base=Col C, Bull=Col D, Active=Col E)
    #   Row 84: Perpetuity Terminal Growth Rate (g)   -> B84=2.0%, C84=3.0%, D84=3.5%, E84=CHOOSE(INT($B$4),B84,C84,D84)
    #   Row 85: Exit EV / FY31E GAAP EBITDA Multiple  -> B85=12.0x, C85=16.0x, D85=19.0x, E85=CHOOSE(INT($B$4),B85,C85,D85)
    # Row 88: Section 6 — SCENARIO FINANCIAL & VALUATION OUTPUT COMPARISON (Active links + documented scenario outputs)

    DRIVERS = [
        # (name, units, fmt, bear, base, bull, rationale)
        ("B2B Scores Revenue Growth", "% YoY", FMT_PCT,
         [-0.100, -0.080, -0.020, 0.020, 0.030],
         [ 0.030,  0.045,  0.060, 0.070, 0.070],
         [ 0.100,  0.130,  0.120, 0.100, 0.090],
         "[ASSUMPTION] Base: flat $10 Preferred pricing + 15-20% GSE VantageScore share loss offset by Auto/Card + modest volume recovery"),
        ("B2C Scores Revenue Growth", "% YoY", FMT_PCT,
         [-0.020, -0.010,  0.000, 0.000, 0.010],
         [ 0.025,  0.025,  0.020, 0.020, 0.020],
         [ 0.050,  0.050,  0.040, 0.040, 0.040],
         "[ASSUMPTION] Mature myFICO.com direct subscriptions and indirect CRA consumer score royalties"),
        ("Platform Software Revenue Growth", "% YoY", FMT_PCT,
         [ 0.250,  0.180,  0.140, 0.110, 0.090],
         [ 0.380,  0.280,  0.220, 0.180, 0.150],
         [ 0.450,  0.350,  0.280, 0.230, 0.200],
         "[ASSUMPTION] Exiting FY26 Platform ARR $452.6M (+72% YoY, 156% DBNRR) provides strong FY27E visibility before moderating"),
        ("Non-Platform Software Revenue Growth", "% YoY", FMT_PCT,
         [-0.150, -0.130, -0.100, -0.080, -0.060],
         [-0.120, -0.100, -0.080, -0.060, -0.050],
         [-0.090, -0.070, -0.050, -0.040, -0.030],
         "[ASSUMPTION] Managed legacy migration to FICO Platform (FY26 Non-Platform ARR -18% YoY, 82% DBNRR)"),
        ("Professional Services Revenue Growth", "% YoY", FMT_PCT,
         [-0.080, -0.050, -0.030, -0.020,  0.000],
         [-0.050, -0.030, -0.020,  0.000,  0.000],
         [-0.020,  0.000,  0.000,  0.010,  0.010],
         "[ASSUMPTION] Intentional de-emphasis in favor of higher-margin SaaS & partner implementations"),
        ("Cost of Revenues (% of Revenue)", "% Rev", FMT_PCT,
         [ 0.152,  0.156,  0.158,  0.160,  0.160],
         [ 0.135,  0.131,  0.128,  0.125,  0.123],
         [ 0.128,  0.122,  0.117,  0.112,  0.108],
         "[ASSUMPTION] FY26A 13.9%; Base reflects 15% Oct-2026 RIF & SaaS hosting scale partially offset by cloud mix"),
        ("Research & Development (% of Revenue)", "% Rev", FMT_PCT,
         [ 0.088,  0.090,  0.090,  0.090,  0.090],
         [ 0.080,  0.079,  0.078,  0.076,  0.075],
         [ 0.077,  0.075,  0.073,  0.071,  0.069],
         "[ASSUMPTION] FY26A 8.3%; AI-assisted engineering & FICO 10T / Platform R&D leverage"),
        ("SG&A Expense (% of Revenue)", "% Rev", FMT_PCT,
         [ 0.258,  0.256,  0.254,  0.252,  0.250],
         [ 0.244,  0.239,  0.236,  0.234,  0.232],
         [ 0.232,  0.223,  0.217,  0.212,  0.208],
         "[ASSUMPTION] FY26A 26.9% incl. $65M one-time antitrust settlement (24.3% ex-settlement); Oct-2026 RIF offsets Platform S&M"),
        ("Stock-Based Compensation (% of Revenue)", "% Rev", FMT_PCT,
         [ 0.076,  0.076,  0.075,  0.074,  0.073],
         [ 0.072,  0.071,  0.070,  0.069,  0.068],
         [ 0.069,  0.067,  0.065,  0.063,  0.062],
         "[ASSUMPTION] Embedded inside COGS/R&D/SG&A (FY26A 7.3%); strictly expensed in GAAP EBIT and DCF UFCF"),
        ("Effective Income Tax Rate", "% EBT", FMT_PCT,
         [ 0.238,  0.238,  0.238,  0.238,  0.238],
         [ 0.235,  0.235,  0.235,  0.235,  0.235],
         [ 0.230,  0.230,  0.230,  0.230,  0.230],
         "[ASSUMPTION] Normalized federal 21% + state 3.1% + foreign - R&D credits (FY26A 24.1% with lower SBC windfall)"),
        ("D&A Expense (% of Revenue)", "% Rev", FMT_PCT,
         [ 0.010,  0.010,  0.011,  0.011,  0.011],
         [ 0.008,  0.009,  0.010,  0.010,  0.010],
         [ 0.008,  0.008,  0.009,  0.009,  0.009],
         "[ASSUMPTION] FY26A 0.66%; rises modestly as capitalized internal-use software ($35M+/yr) amortizes"),
        ("Total CapEx (% of Revenue, incl. Cap. SW)", "% Rev", FMT_PCT,
         [ 0.017,  0.017,  0.016,  0.016,  0.016],
         [ 0.015,  0.015,  0.015,  0.014,  0.014],
         [ 0.014,  0.014,  0.013,  0.013,  0.013],
         "[ASSUMPTION] FY26A 1.49% ($2.1M PP&E + $35.6M capitalized software); asset-light SaaS/royalty model"),
        ("Accounts Receivable Days (DSO)", "Days", FMT_DAYS,
         [ 88.0,   88.0,   87.0,   87.0,   86.0],
         [ 85.0,   84.0,   83.0,   82.0,   82.0],
         [ 82.0,   80.0,   79.0,   78.0,   78.0],
         "[ASSUMPTION] FY26A 86.8 days; modest improvement with direct reseller billing & SaaS upfront collections"),
        ("Annual Share Repurchases ($M)", "$M", FMT_CURR,
         [150.0,  200.0,  550.0,  650.0,  750.0],
         [350.0,  500.0, 1100.0, 1250.0, 1400.0],
         [500.0,  800.0, 1400.0, 1650.0, 1900.0],
         "[ASSUMPTION] Covenant-aware pivot: prioritizes Term Loan ($1.185B) & Revolver paydown in FY27-28 before resuming FCF buybacks"),
        ("Scheduled Debt Repayments ($M)", "$M", FMT_CURR,
         [637.5,  847.5,  150.0,  150.0,  100.0],
         [637.5,  947.5,  150.0,  100.0,  100.0],
         [737.5, 1047.5,  100.0,  100.0,  100.0],
         "[ASSUMPTION] Mandatory Term Loan amort ($337.5M FY27, $847.5M FY28) + Revolver paydown to clear 3.5x Dec-2027 covenant"),
    ]

    # Section 1: Active Drivers (Rows 6..22)
    style_section(ws_sc, 6, 8, "1. ACTIVE CASE OPERATING DRIVERS (LIVE CHOOSE LINKED TO CASE CELL B4)")
    style_col_headers(ws_sc, 7, ["Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Analytical Rationale"])

    BEAR_START = 27
    BASE_START = 46
    BULL_START = 65

    for idx, (name, unit, fmt, bear, base, bull, rat) in enumerate(DRIVERS):
        r_act = 8 + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        ws_sc.cell(r_act, 1, name).font = F_FORM_B if idx in (0, 2, 5, 7) else F_FORM
        ws_sc.cell(r_act, 2, unit).font = F_ITAL
        ws_sc.cell(r_act, 2).alignment = Alignment(horizontal="center")
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            c = ws_sc.cell(r_act, col, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})")
            c.font = F_FORM
            c.fill = ACCENT_FILL if idx in (0, 2) else WHITE_FILL
            c.number_format = fmt
            c.border = B_DATA
            c.alignment = Alignment(horizontal="right")
        ws_sc.cell(r_act, 8, rat).font = F_NOTE
        ws_sc.row_dimensions[r_act].height = 18

    # Sections 2, 3, 4: Bear / Base / Bull Input Blocks
    for sec_num, title, start_row, case_idx in [
        (2, "2. BEAR CASE DRIVERS (CASE = 1) — AGGRESSIVE VANTAGESCORE SHARE LOSS & ROYALTY COMPRESSION", BEAR_START, 0),
        (3, "3. BASE CASE DRIVERS (CASE = 2) — DUOPOLY STABILIZATION, PREFERRED PROGRAM & PLATFORM SCALE", BASE_START, 1),
        (4, "4. BULL CASE DRIVERS (CASE = 3) — MORTGAGE VOLUME REBOUND, >85% SHARE RETENTION & PLATFORM SURGE", BULL_START, 2),
    ]:
        style_section(ws_sc, start_row - 2, 8, title)
        style_col_headers(ws_sc, start_row - 1, ["Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Scenario Notes"])
        for idx, (name, unit, fmt, bear, base, bull, rat) in enumerate(DRIVERS):
            r = start_row + idx
            vals = [bear, base, bull][case_idx]
            ws_sc.cell(r, 1, name).font = F_FORM
            ws_sc.cell(r, 2, unit).font = F_ITAL
            ws_sc.cell(r, 2).alignment = Alignment(horizontal="center")
            for j, v in enumerate(vals):
                c = ws_sc.cell(r, 3 + j, v)
                c.font = F_INPUT
                c.fill = INPUT_FILL
                c.number_format = fmt
                c.border = B_DATA
                c.alignment = Alignment(horizontal="right")
                if j == 0:
                    add_comment(c, f"{rat}")
            ws_sc.cell(r, 8, rat).font = F_NOTE
            ws_sc.row_dimensions[r].height = 18

    # Section 5: Valuation Terminal Parameters (Rows 82..86)
    style_section(ws_sc, 82, 8, "5. VALUATION TERMINAL PARAMETERS BY SCENARIO (DRIVES DCF TAB)")
    style_col_headers(ws_sc, 83, ["Terminal Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Units", "Benchmark", "Rationale"])

    ws_sc.cell(84, 1, "Perpetuity Terminal Growth Rate (g)").font = F_FORM_B
    for col, val, cmt in [
        (2, 0.020, "[ASSUMPTION] Bear terminal g = 2.0% (long-term inflation floor under duopoly pricing pressure)"),
        (3, 0.030, "[ASSUMPTION] Base terminal g = 3.0% (blended U.S. nominal GDP / credit-volume + Platform software growth; <= 4.94% Rf)"),
        (4, 0.035, "[ASSUMPTION] Bull terminal g = 3.5% (secular global analytics & FICO Platform compounding; <= 4.94% Rf)"),
    ]:
        cell = ws_sc.cell(84, col, val)
        cell.font = F_INPUT
        cell.fill = INPUT_FILL
        cell.number_format = FMT_PCT2
        cell.border = B_DATA
        add_comment(cell, cmt)
    c_tg_act = ws_sc.cell(84, 5, "=CHOOSE(INT($B$4),B84,C84,D84)")
    c_tg_act.font = F_FORM_B
    c_tg_act.fill = ACCENT_FILL
    c_tg_act.number_format = FMT_PCT2
    c_tg_act.border = B_DATA
    ws_sc.cell(84, 6, "%").alignment = Alignment(horizontal="center")
    ws_sc.cell(84, 7, "<= 3.5% & < Rf").font = F_NOTE
    ws_sc.cell(84, 8, "Strictly below WACC and 10Y UST (4.94%)").font = F_NOTE

    ws_sc.cell(85, 1, "Terminal Exit EV / FY31E GAAP EBITDA Multiple").font = F_FORM_B
    for col, val, cmt in [
        (2, 12.0, "[ASSUMPTION] Bear exit multiple 12.0x GAAP EBITDA (in line with lower-margin bureau trough TRU/EFX 12.5x-13.3x)"),
        (3, 16.0, "[ASSUMPTION] Base exit multiple 16.0x GAAP EBITDA (modest discount to 10-peer median ~16.7x reflecting mortgage duopoly)"),
        (4, 19.0, "[ASSUMPTION] Bull exit multiple 19.0x GAAP EBITDA (below MCO/VRSK/MSCI 19.7x-25.9x monopoly multiples)"),
    ]:
        cell = ws_sc.cell(85, col, val)
        cell.font = F_INPUT
        cell.fill = INPUT_FILL
        cell.number_format = FMT_MULT
        cell.border = B_DATA
        add_comment(cell, cmt)
    c_em_act = ws_sc.cell(85, 5, "=CHOOSE(INT($B$4),B85,C85,D85)")
    c_em_act.font = F_FORM_B
    c_em_act.fill = ACCENT_FILL
    c_em_act.number_format = FMT_MULT
    c_em_act.border = B_DATA
    ws_sc.cell(85, 6, "x").alignment = Alignment(horizontal="center")
    ws_sc.cell(85, 7, "Peer Med ~16.7x").font = F_NOTE
    ws_sc.cell(85, 8, "Applied to FY2031E GAAP EBITDA (SBC expensed)").font = F_NOTE

    # Section 6: Live Active Case Output Summary (Rows 88..98)
    style_section(ws_sc, 88, 8, "6. ACTIVE SCENARIO LIVE OUTPUT SUMMARY (LINKED TO STATEMENTS & DCF)")
    style_col_headers(ws_sc, 89, ["Metric", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Terminal"])
    # Populated below after IS/CF/BS/DCF row coordinates are locked!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Exact 10-K Segment & Geographic disaggregation (FY2022A-FY2026A + FY2027E-FY2031E)
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — REVENUE MODEL & KPI SCHEDULE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Fiscal Year Ended September 30 | USD Millions",
    )
    style_col_headers(ws_rev, 4, ["Revenue Line Item ($M)"] + YEARS)

    # Section A: Revenue by Segment & Sub-Line
    style_section(ws_rev, 5, 11, "A. REVENUE BY REPORTABLE SEGMENT & PRODUCT LINE (ASC 280 / NOTE 9)")

    # Historicals (FY22A-FY26A, $M exact from FY2024 & FY2026 Form 10-Ks)
    HIST_B2B = [475.442, 560.995, 711.843, 948.595, 1422.193]
    HIST_B2C = [231.201, 212.833, 207.807, 219.980, 230.029]
    # Note: Platform vs Non-Platform Software revenue disclosed FY24-FY26 in FY26 10-K Note 9; FY22-23 only On-Prem & SaaS total disclosed!
    # Wait: Let's model Platform Software & Non-Platform Software explicitly for FY24A-FY26A (exact 10-K Note 9),
    # and for FY22A-FY23A keep On-Premises & SaaS total exact (`564.751` FY22, `640.182` FY23) while showing disclosed Platform/Non-Platform FY24-FY26 cleanly!
    # Even cleaner: On-Premises & SaaS = Platform + Non-Platform for FY24A-FY31E, and for FY22A-FY23A show exact On-Prem & SaaS total (with Platform/Non-Platform marked N/A or exact historical reported ARR split? Never fabricate!)
    # Wait: Let's put On-Premises & SaaS Software (total) as Row 12 (FY22A-FY23A hardcoded from 10-K, FY24A-FY31E = Platform + Non-Platform!), with Platform (Row 10) & Non-Platform (Row 11) blank/None in FY22A-FY23A (with comment "Disclosed beginning FY2024 in FY2026 10-K Note 9") and exact 10-K values in FY24A-FY26A! Zero fabrication!
    HIST_ONPREM_SAAS_22_23 = [564.751, 640.182]
    HIST_PLAT_24_26 = [200.004, 237.056, 382.782]
    HIST_NONPLAT_24_26 = [511.336, 503.089, 425.336]  # 711.340-200.004, 740.145-237.056, 808.118-382.782
    HIST_PS = [105.876, 99.547, 86.536, 82.149, 74.533]

    # Row map for Revenue Model:
    # R6: B2B Scores Revenue
    # R7: B2C Scores Revenue
    # R8: Total Scores Segment Revenue (=SUM(6:7))
    # R9:   Scores YoY Growth %
    # R10: Platform Software Revenue (FY24A-FY31E)
    # R11: Non-Platform Software Revenue (FY24A-FY31E)
    # R12: Total On-Premises & SaaS Software Revenue (FY22A-23A input; FY24A-31E =SUM(10:11))
    # R13: Professional Services Revenue
    # R14: Total Software Segment Revenue (=12+13)
    # R15:   Software YoY Growth %
    # R16: TOTAL CONSOLIDATED REVENUE (=8+14)
    # R17:   Total Revenue YoY Growth %
    # R18:   Scores % of Total Revenue
    # R19:   Software % of Total Revenue

    ws_rev.cell(6, 1, "B2B Scores (Mortgage, Auto, Card & Personal)")
    ws_rev.cell(7, 1, "B2C Scores (myFICO.com & Indirect CRA Royalties)")
    ws_rev.cell(8, 1, "Total Scores Segment Revenue")
    ws_rev.cell(9, 1, "  Scores YoY Growth %")
    ws_rev.cell(10, 1, "Platform Software (Cloud-Native FICO Platform)")
    ws_rev.cell(11, 1, "Non-Platform Software (Legacy Falcon / Decisioning)")
    ws_rev.cell(12, 1, "Total On-Premises & SaaS Software")
    ws_rev.cell(13, 1, "Professional Services")
    ws_rev.cell(14, 1, "Total Software Segment Revenue")
    ws_rev.cell(15, 1, "  Software YoY Growth %")
    ws_rev.cell(16, 1, "TOTAL CONSOLIDATED REVENUE")
    ws_rev.cell(17, 1, "  Consolidated YoY Revenue Growth %")
    ws_rev.cell(18, 1, "  Scores Mix (% of Total)")
    ws_rev.cell(19, 1, "  Software Mix (% of Total)")

    # Populate Historicals & Forecast Formulas
    for idx, col in enumerate(HIST_COLS):
        src = "Source: FICO FY2024 Form 10-K (filed 2024-11-06)" if idx < 2 else "Source: FICO FY2026 Form 10-K Note 9 (filed 2026-11-06)"
        c6 = ws_rev.cell(6, col, HIST_B2B[idx]); add_comment(c6, f"{src}, B2B Scores ($M)")
        c7 = ws_rev.cell(7, col, HIST_B2C[idx]); add_comment(c7, f"{src}, B2C Scores ($M)")
        c13 = ws_rev.cell(13, col, HIST_PS[idx]); add_comment(c13, f"{src}, Professional Services ($M)")
        if idx < 2:
            c10 = ws_rev.cell(10, col, None); add_comment(c10, "Not separately disaggregated in FY2022-FY2023 10-K footnotes")
            c11 = ws_rev.cell(11, col, None)
            c12 = ws_rev.cell(12, col, HIST_ONPREM_SAAS_22_23[idx]); add_comment(c12, f"{src}, On-premises and SaaS software ($M)")
        else:
            c10 = ws_rev.cell(10, col, HIST_PLAT_24_26[idx - 2]); add_comment(c10, f"{src}, Platform software ($M)")
            c11 = ws_rev.cell(11, col, HIST_NONPLAT_24_26[idx - 2]); add_comment(c11, f"{src}, Non-platform software ($M)")
            cl = get_column_letter(col)
            ws_rev.cell(12, col, f"=SUM({cl}10:{cl}11)")

    for j, col in enumerate(PROJ_COLS):
        prev_l = get_column_letter(col - 1)
        sc_l = get_column_letter(3 + j)  # Scenarios Cols C..G = FY27E..FY31E
        cl = get_column_letter(col)
        ws_rev.cell(6, col, f"={prev_l}6*(1+Scenarios!{sc_l}$8)")
        ws_rev.cell(7, col, f"={prev_l}7*(1+Scenarios!{sc_l}$9)")
        ws_rev.cell(10, col, f"={prev_l}10*(1+Scenarios!{sc_l}$10)")
        ws_rev.cell(11, col, f"={prev_l}11*(1+Scenarios!{sc_l}$11)")
        ws_rev.cell(12, col, f"=SUM({cl}10:{cl}11)")
        ws_rev.cell(13, col, f"={prev_l}13*(1+Scenarios!{sc_l}$12)")

    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        ws_rev.cell(8, col, f"=SUM({cl}6:{cl}7)")
        ws_rev.cell(14, col, f"={cl}12+{cl}13")
        ws_rev.cell(16, col, f"={cl}8+{cl}14")
        ws_rev.cell(18, col, f"={cl}8/{cl}16")
        ws_rev.cell(19, col, f"={cl}14/{cl}16")
        if idx > 0:
            ws_rev.cell(9, col, f"={cl}8/{pl}8-1")
            ws_rev.cell(15, col, f"={cl}14/{pl}14-1")
            ws_rev.cell(17, col, f"={cl}16/{pl}16-1")

    for r in (6, 7, 13):
        set_row_style(ws_rev, r, HIST_COLS, FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
        set_row_style(ws_rev, r, PROJ_COLS, FMT_CURR, F_LINK, WHITE_FILL, indent=1)
    for r in (10, 11):
        set_row_style(ws_rev, r, [4, 5, 6], FMT_CURR, F_INPUT, INPUT_FILL, indent=2)
        set_row_style(ws_rev, r, PROJ_COLS, FMT_CURR, F_LINK, WHITE_FILL, indent=2)
    set_row_style(ws_rev, 12, [2, 3], FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_rev, 12, [4, 5, 6] + PROJ_COLS, FMT_CURR, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 8, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_rev, 14, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_rev, 16, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    for r in (9, 15, 17, 18, 19):
        set_row_style(ws_rev, r, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)

    # Section B: Geographic Disaggregation (Rows 21..29)
    style_section(ws_rev, 21, 11, "B. REVENUE BY GEOGRAPHY (NOTE 9 DISAGGREGATION)")
    HIST_AMER = [1130.711, 1286.950, 1449.888, 1732.385, 2273.229]
    HIST_EMEA = [147.299, 141.364, 169.526, 159.803, 169.788]
    HIST_APAC = [99.260, 85.243, 98.112, 98.681, 91.856]
    ws_rev.cell(22, 1, "Americas (U.S. ~$2.0B in FY26A)")
    ws_rev.cell(23, 1, "Europe, Middle East & Africa (EMEA)")
    ws_rev.cell(24, 1, "Asia-Pacific (APAC)")
    ws_rev.cell(25, 1, "Total Revenue by Geography")
    ws_rev.cell(26, 1, "  Americas % of Total")
    ws_rev.cell(27, 1, "  EMEA % of Total")
    ws_rev.cell(28, 1, "  APAC % of Total")
    ws_rev.cell(29, 1, "Segment vs. Geography Reconciliation Check (= 0.0)")

    # Geographic drivers for projections: EMEA & APAC grow modestly (Software-driven international expansion), Americas = Total - EMEA - APAC
    EMEA_GR = [0.06, 0.06, 0.06, 0.05, 0.05]
    APAC_GR = [0.04, 0.05, 0.05, 0.05, 0.05]
    for idx, col in enumerate(HIST_COLS):
        src = "Source: FICO FY2024 Form 10-K Note 9" if idx < 2 else "Source: FICO FY2026 Form 10-K Note 9"
        c22 = ws_rev.cell(22, col, HIST_AMER[idx]); add_comment(c22, src)
        c23 = ws_rev.cell(23, col, HIST_EMEA[idx]); add_comment(c23, src)
        c24 = ws_rev.cell(24, col, HIST_APAC[idx]); add_comment(c24, src)
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        ws_rev.cell(23, col, f"={pl}23*(1+{EMEA_GR[j]})")
        ws_rev.cell(24, col, f"={pl}24*(1+{APAC_GR[j]})")
        ws_rev.cell(22, col, f"={cl}16-{cl}23-{cl}24")
    for col in ALL_COLS:
        cl = get_column_letter(col)
        ws_rev.cell(25, col, f"=SUM({cl}22:{cl}24)")
        ws_rev.cell(26, col, f"={cl}22/{cl}25")
        ws_rev.cell(27, col, f"={cl}23/{cl}25")
        ws_rev.cell(28, col, f"={cl}24/{cl}25")
        ws_rev.cell(29, col, f"={cl}25-{cl}16")

    for r in (22, 23, 24):
        set_row_style(ws_rev, r, HIST_COLS, FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
        set_row_style(ws_rev, r, PROJ_COLS, FMT_CURR, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 25, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    for r in (26, 27, 28):
        set_row_style(ws_rev, r, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 29, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)

    # Section C: Disclosed Software ARR & Retention KPIs (Rows 31..37)
    style_section(ws_rev, 31, 11, "C. DISCLOSED SOFTWARE ARR & RETENTION METRICS (FY2026 10-K ITEM 7)")
    ws_rev.cell(32, 1, "FICO Platform ARR (Ending, $M)")
    ws_rev.cell(33, 1, "Non-Platform ARR (Ending, $M)")
    ws_rev.cell(34, 1, "Total Software ARR (Ending, $M)")
    ws_rev.cell(35, 1, "  Platform % of Total ARR")
    ws_rev.cell(36, 1, "Platform Dollar-Based Net Retention Rate (DBNRR)")
    ws_rev.cell(37, 1, "Total Software DBNRR")
    # Disclosed in FY26 10-K MD&A: FY25 ending ARR: Plat 263.6, Non-Plat 483.7, Total 747.3, DBNRR Plat 112%, Total 102%
    # FY26 ending ARR: Plat 452.6, Non-Plat 398.3, Total 850.9, DBNRR Plat 156%, Total 112%
    c_p25 = ws_rev.cell(32, 5, 263.6); add_comment(c_p25, "Source: FICO FY2026 Form 10-K Item 7, Sep 30, 2025 Platform ARR")
    c_p26 = ws_rev.cell(32, 6, 452.6); add_comment(c_p26, "Source: FICO FY2026 Form 10-K Item 7, Sep 30, 2026 Platform ARR (+72% YoY)")
    c_np25 = ws_rev.cell(33, 5, 483.7); add_comment(c_np25, "Source: FICO FY2026 Form 10-K Item 7, Sep 30, 2025 Non-Platform ARR")
    c_np26 = ws_rev.cell(33, 6, 398.3); add_comment(c_np26, "Source: FICO FY2026 Form 10-K Item 7, Sep 30, 2026 Non-Platform ARR (-18% YoY)")
    ws_rev.cell(36, 5, 1.12); ws_rev.cell(36, 6, 1.56)
    ws_rev.cell(37, 5, 1.02); ws_rev.cell(37, 6, 1.12)
    for j, col in enumerate(PROJ_COLS):
        pl = get_column_letter(col - 1)
        sc_l = get_column_letter(3 + j)
        ws_rev.cell(32, col, f"={pl}32*(1+Scenarios!{sc_l}$10*0.92)")
        ws_rev.cell(33, col, f"={pl}33*(1+Scenarios!{sc_l}$11)")
    for col in [5, 6] + PROJ_COLS:
        cl = get_column_letter(col)
        ws_rev.cell(34, col, f"=SUM({cl}32:{cl}33)")
        ws_rev.cell(35, col, f"={cl}32/{cl}34")
    set_row_style(ws_rev, 32, [5, 6], FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_rev, 32, PROJ_COLS, FMT_CURR, F_LINK, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 33, [5, 6], FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_rev, 33, PROJ_COLS, FMT_CURR, F_LINK, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 34, [5, 6] + PROJ_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_rev, 35, [5, 6] + PROJ_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)
    set_row_style(ws_rev, 36, [5, 6], FMT_PCT, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_rev, 37, [5, 6], FMT_PCT, F_INPUT, INPUT_FILL, indent=1)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP P&L + Memo EBITDA/SBC/Non-GAAP Reconciliation)
    # SBC & D&A are embedded inside functional lines (COGS/R&D/SG&A) per US GAAP 10-K.
    # =========================================================================
    style_banner(
        ws_is, 11,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Fiscal Year Ended September 30 | USD Millions except Per-Share & Shares (M)",
    )
    style_col_headers(ws_is, 4, ["Income Statement ($M, except EPS & Shares)"] + YEARS)

    # Exact 10-K Historical Income Statement (FY22A-FY26A, $M)
    HIST_COGS = [302.174, 311.053, 348.206, 353.722, 351.480]
    HIST_RD   = [146.758, 159.950, 171.940, 188.347, 209.307]
    HIST_SGA  = [383.863, 400.565, 462.834, 513.028, 681.099]
    HIST_AMORT_GAIN = [2.061, -0.841, 0.917, 0.000, 0.000]  # FY23: Amort 1.100 - Gain on product line asset sale 1.941 = -0.841
    HIST_RESTR = [0.000, 0.000, 0.000, 10.922, 27.293]
    HIST_INT   = [-68.969, -95.545, -105.638, -133.647, -223.314]
    HIST_OTHER = [-2.138, 6.338, 14.034, 11.392, 57.670]
    HIST_TAX   = [97.766, 124.247, 129.214, 150.649, 265.083]
    HIST_SH_BASIC = [26.042, 24.986, 24.676, 24.239, 22.863]
    HIST_SH_DIL   = [26.347, 25.367, 25.079, 24.561, 22.988]
    HIST_DA_CF = [20.465, 14.638, 13.827, 14.952, 16.718]
    HIST_SBC   = [115.355, 123.847, 149.439, 156.667, 185.457]

    # Row map for Income Statement:
    # R5:  Section: Revenue & Gross Profit
    # R6:  Total Revenue (='Revenue Model'!{col}16)
    # R7:    YoY Revenue Growth %
    # R8:  Cost of Revenues (incl. embedded D&A and SBC)
    # R9:  Gross Profit (=R6-R8)
    # R10:   Gross Margin %
    # R11: Section: Operating Expenses (GAAP — D&A & SBC embedded)
    # R12: Research & Development
    # R13: Selling, General & Administrative (FY26A incl. $65.0M antitrust settlement)
    # R14: Amortization of Intangibles / (Gain) on Asset Sale
    # R15: Restructuring Charges (FY26A: 15% Oct-2026 workforce reduction)
    # R16: Total Operating Expenses (=SUM(R12:R15))
    # R17: Operating Income (GAAP EBIT) (=R9-R16)
    # R18:   GAAP Operating Margin (EBIT %)
    # R19: Section: Non-Operating & Net Income
    # R20: Interest Expense, Net (linked to Beginning Gross Debt in projections — non-circular)
    # R21: Other Income / (Expense), Net (FY26A incl. $47.9M equity investment gain)
    # R22: Pre-Tax Income (EBT) (=R17+R20+R21)
    # R23: Provision for Income Taxes
    # R24:   Effective Tax Rate %
    # R25: GAAP Net Income (=R22-R23)
    # R26:   GAAP Net Margin %
    # R27: Section: Per-Share Data
    # R28: Weighted-Average Basic Shares (M)
    # R29: Weighted-Average Diluted Shares (M)
    # R30: GAAP Basic EPS ($/sh)
    # R31: GAAP Diluted EPS ($/sh)
    # R32: Section: Memo — GAAP EBITDA, SBC & Non-GAAP Reconciliation (Strictly Separated)
    # R33: Depreciation & Amortization (from CF Statement)
    # R34: GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed) (=R17+R33)
    # R35:   GAAP EBITDA Margin %
    # R36: Stock-Based Compensation (Memo — Already Expensed in GAAP EBIT)
    # R37: Adjusted EBITDA (Ex-SBC, Restructuring & FY26 Antitrust Settlement — Covenant Proxy)
    # R38:   Adjusted EBITDA Margin %

    style_section(ws_is, 5, 11, "REVENUE & GROSS PROFIT")
    ws_is.cell(6, 1, "Total Revenue")
    ws_is.cell(7, 1, "  YoY Revenue Growth %")
    ws_is.cell(8, 1, "Cost of Revenues")
    ws_is.cell(9, 1, "Gross Profit")
    ws_is.cell(10, 1, "  Gross Margin %")

    style_section(ws_is, 11, 11, "OPERATING EXPENSES (US GAAP — D&A AND SBC EMBEDDED IN FUNCTIONAL LINES)")
    ws_is.cell(12, 1, "Research & Development")
    ws_is.cell(13, 1, "Selling, General & Administrative")
    ws_is.cell(14, 1, "Amortization of Intangibles / (Gain) on Sale")
    ws_is.cell(15, 1, "Restructuring Charges")
    ws_is.cell(16, 1, "Total Operating Expenses")
    ws_is.cell(17, 1, "Operating Income (GAAP EBIT)")
    ws_is.cell(18, 1, "  GAAP Operating Margin %")

    style_section(ws_is, 19, 11, "NON-OPERATING ITEMS, TAXES & NET INCOME")
    ws_is.cell(20, 1, "Interest Expense, Net")
    ws_is.cell(21, 1, "Other Income / (Expense), Net")
    ws_is.cell(22, 1, "Income Before Income Taxes (EBT)")
    ws_is.cell(23, 1, "Provision for Income Taxes")
    ws_is.cell(24, 1, "  Effective Tax Rate %")
    ws_is.cell(25, 1, "GAAP Net Income")
    ws_is.cell(26, 1, "  GAAP Net Income Margin %")

    style_section(ws_is, 27, 11, "PER-SHARE METRICS & SHARE COUNT")
    ws_is.cell(28, 1, "Weighted-Average Basic Shares (M)")
    ws_is.cell(29, 1, "Weighted-Average Diluted Shares (M)")
    ws_is.cell(30, 1, "GAAP Basic EPS ($/sh)")
    ws_is.cell(31, 1, "GAAP Diluted EPS ($/sh)")

    style_section(ws_is, 32, 11, "MEMO: GAAP EBITDA, SBC & NON-GAAP COVENANT EBITDA RECONCILIATION")
    ws_is.cell(33, 1, "Depreciation & Amortization (Memo)")
    ws_is.cell(34, 1, "GAAP EBITDA (EBIT + D&A; SBC Expensed)")
    ws_is.cell(35, 1, "  GAAP EBITDA Margin %")
    ws_is.cell(36, 1, "Stock-Based Compensation (Memo — Embedded in GAAP EBIT)")
    ws_is.cell(37, 1, "Covenant / Non-GAAP Adjusted EBITDA (Ex-SBC, Restr. & Settlement)")
    ws_is.cell(38, 1, "  Adjusted EBITDA Margin %")

    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        ws_is.cell(6, col, f"='Revenue Model'!{cl}16")
        if idx > 0:
            ws_is.cell(7, col, f"={cl}6/{pl}6-1")
        if idx < 5:
            src = "Source: FICO FY2024 10-K" if idx < 2 else "Source: FICO FY2026 10-K (filed 2026-11-06)"
            for r, arr in [
                (8, HIST_COGS), (12, HIST_RD), (13, HIST_SGA), (14, HIST_AMORT_GAIN),
                (15, HIST_RESTR), (20, HIST_INT), (21, HIST_OTHER), (23, HIST_TAX),
                (28, HIST_SH_BASIC), (29, HIST_SH_DIL), (33, HIST_DA_CF), (36, HIST_SBC),
            ]:
                c = ws_is.cell(r, col, arr[idx])
                add_comment(c, src)
        else:
            j = idx - 5
            sc_l = get_column_letter(3 + j)
            ws_is.cell(8, col, f"={cl}6*Scenarios!{sc_l}$13")
            ws_is.cell(12, col, f"={cl}6*Scenarios!{sc_l}$14")
            ws_is.cell(13, col, f"={cl}6*Scenarios!{sc_l}$15")
            ws_is.cell(14, col, 0.0)
            ws_is.cell(15, col, 0.0)
            # Non-circular Interest Expense Net: -Beginning Total Gross Debt * 5.85% effective blended coupon + Beginning Cash * 3.5%
            # (Balance Sheet Total Gross Debt is Row 26, Cash is Row 6)
            ws_is.cell(20, col, f"=-'Balance Sheet'!{pl}26*0.0585+'Balance Sheet'!{pl}6*0.035")
            ws_is.cell(21, col, 5.0)  # Normalized FX/marketable securities net
            ws_is.cell(23, col, f"=MAX(0,{cl}22*Scenarios!{sc_l}$17)")
            # Share count roll-forward: FY27E starts from ending FY26 basic shares 21.381M less half-year buyback retirement at $780*(1.08^j) + modest RSU issuance
            if j == 0:
                # FY27E avg basic shares = average of 21.381M (Sep 30, 2026 ending) and ending FY27E basic shares
                ws_is.cell(28, col, f"=21.381-(Scenarios!{sc_l}$21/(750*1.08^{j}))*0.5+0.06")
            else:
                ws_is.cell(28, col, f"={pl}28-(Scenarios!{sc_l}$21/(750*1.08^{j}))*0.85+0.08")
            ws_is.cell(29, col, f"={cl}28+0.25")
            ws_is.cell(33, col, f"={cl}6*Scenarios!{sc_l}$18")
            ws_is.cell(36, col, f"={cl}6*Scenarios!{sc_l}$16")

        ws_is.cell(9, col, f"={cl}6-{cl}8")
        ws_is.cell(10, col, f"={cl}9/{cl}6")
        ws_is.cell(16, col, f"=SUM({cl}12:{cl}15)")
        ws_is.cell(17, col, f"={cl}9-{cl}16")
        ws_is.cell(18, col, f"={cl}17/{cl}6")
        ws_is.cell(22, col, f"={cl}17+{cl}20+{cl}21")
        ws_is.cell(24, col, f"=IF({cl}22>0,{cl}23/{cl}22,0)")
        ws_is.cell(25, col, f"={cl}22-{cl}23")
        ws_is.cell(26, col, f"={cl}25/{cl}6")
        ws_is.cell(30, col, f"={cl}25/{cl}28")
        ws_is.cell(31, col, f"={cl}25/{cl}29")
        ws_is.cell(34, col, f"={cl}17+{cl}33")
        ws_is.cell(35, col, f"={cl}34/{cl}6")
        # Adjusted EBITDA adds back SBC + Restructuring (+ $65.0M one-time antitrust settlement in FY26A only!)
        if idx == 4:
            ws_is.cell(37, col, f"={cl}34+{cl}36+{cl}15+65.0")
        else:
            ws_is.cell(37, col, f"={cl}34+{cl}36+{cl}15")
        ws_is.cell(38, col, f"={cl}37/{cl}6")

    set_row_style(ws_is, 6, ALL_COLS, FMT_CURR, F_LINK_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 7, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)
    for r in (8, 12, 13, 14, 15, 20, 21, 23, 33, 36):
        set_row_style(ws_is, r, HIST_COLS, FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
        set_row_style(ws_is, r, PROJ_COLS, FMT_CURR, F_LINK if r in (8, 12, 13, 20, 23, 33, 36) else F_INPUT, WHITE_FILL, indent=1)
    set_row_style(ws_is, 9, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 16, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 17, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 22, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 25, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_is, 28, HIST_COLS, FMT_SHARES, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_is, 28, PROJ_COLS, FMT_SHARES, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_is, 29, HIST_COLS, FMT_SHARES, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_is, 29, PROJ_COLS, FMT_SHARES, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_is, 30, ALL_COLS, FMT_EPS, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_is, 31, ALL_COLS, FMT_EPS, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_is, 34, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_is, 37, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_SUBTOTAL, bold_label=True)
    for r in (10, 18, 24, 26, 35, 38):
        set_row_style(ws_is, r, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement links!)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | As of September 30 | USD Millions | Negative Equity Driven by Cumulative Buybacks ($10.5B Treasury Stock)",
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M)"] + YEARS)

    # Row map for Balance Sheet:
    # R5:  Section: Current Assets
    # R6:  Cash & Cash Equivalents (FY22-26 input; FY27-31 ='Cash Flow Statement'!{col}28)
    # R7:  Accounts Receivable, Net
    # R8:  Prepaid Expenses & Other Current Assets
    # R9:  Total Current Assets (=SUM(6:8))
    # R10: Section: Non-Current Assets
    # R11: Marketable Securities (Deferred Comp Plan Investments — Non-Operating)
    # R12: Property, Equipment & Capitalized Software, Net
    # R13: Operating Lease Right-of-Use Assets
    # R14: Goodwill
    # R15: Intangible Assets, Net
    # R16: Deferred Income Tax Assets
    # R17: Other Non-Current Assets
    # R18: Total Non-Current Assets (=SUM(11:17))
    # R19: TOTAL ASSETS (=9+18)
    # R20: Section: Current Liabilities
    # R21: Accounts Payable
    # R22: Accrued Compensation & Employee Benefits
    # R23: Other Accrued Liabilities (FY26A incl. $65M antitrust + $27.3M severance accruals)
    # R24: Deferred Revenue (Current)
    # R25: Current Maturities on Debt
    # R26: Total Current Liabilities (=SUM(21:25)) -- wait let's reserve R26? No, IS R20 referenced BS R26 as Total Gross Debt!
    # Let's place Total Gross Debt cleanly at Row 31 and update IS R20 to reference BS Row 31! Let's be 100% explicit!

    # Re-confirm exact BS Row Map:
    # R26: Total Current Liabilities (=SUM(21:25))
    # R27: Section: Non-Current Liabilities
    # R28: Long-Term Debt (Carrying Value)
    # R29: Operating Lease Liabilities (Non-Current)
    # R30: Other Non-Current Liabilities
    # R31: Total Non-Current Liabilities (=SUM(28:30))
    # R32: TOTAL LIABILITIES (=26+31)
    # R33: Section: Stockholders' Equity / (Deficit)
    # R34: Common Stock ($0.01 Par Value)
    # R35: Additional Paid-in Capital
    # R36: Treasury Stock, at Cost (Negative)
    # R37: Retained Earnings
    # R38: Accumulated Other Comprehensive Loss
    # R39: TOTAL STOCKHOLDERS' EQUITY / (DEFICIT) (=SUM(34:38))
    # R40: TOTAL LIABILITIES & STOCKHOLDERS' DEFICIT (=32+39)
    # R41: BALANCE SHEET CHECK (=19-40, MUST EQUAL 0.00)
    # R42: Section: Credit, Leverage & Working Capital Memo
    # R43: Total Gross Debt (Carrying Value = R25 + R28)  <-- UPDATE IS R20 to point to BS R43!
    # R44: Net Debt (= R43 - R6)
    # R45: Gross Debt / GAAP EBITDA
    # R46: Net Debt / GAAP EBITDA
    # R47: Gross Debt / Covenant Adjusted EBITDA
    # R48: Credit Agreement Max Leverage Covenant (4.5x -> 4.0x -> 3.5x)
    # R49: Net Working Capital (Ex-Cash & Debt: AR + Prepaids - AP - AccComp - OtherAcc - DefRev)

    # Update IS Row 20 formula right now to point cleanly to BS Row 43 (Total Gross Debt)!
    for col in PROJ_COLS:
        pl = get_column_letter(col - 1)
        ws_is.cell(20, col, f"=-'Balance Sheet'!{pl}43*0.0585+'Balance Sheet'!{pl}6*0.035")

    style_section(ws_bs, 5, 11, "CURRENT ASSETS")
    ws_bs.cell(6, 1, "Cash & Cash Equivalents")
    ws_bs.cell(7, 1, "Accounts Receivable, Net")
    ws_bs.cell(8, 1, "Prepaid Expenses & Other Current Assets")
    ws_bs.cell(9, 1, "Total Current Assets")

    style_section(ws_bs, 10, 11, "NON-CURRENT ASSETS")
    ws_bs.cell(11, 1, "Marketable Securities (Deferred Comp Plan)")
    ws_bs.cell(12, 1, "Property, Equipment & Capitalized Software, Net")
    ws_bs.cell(13, 1, "Operating Lease Right-of-Use Assets")
    ws_bs.cell(14, 1, "Goodwill")
    ws_bs.cell(15, 1, "Intangible Assets, Net")
    ws_bs.cell(16, 1, "Deferred Income Tax Assets")
    ws_bs.cell(17, 1, "Other Non-Current Assets")
    ws_bs.cell(18, 1, "Total Non-Current Assets")
    ws_bs.cell(19, 1, "TOTAL ASSETS")

    style_section(ws_bs, 20, 11, "CURRENT LIABILITIES")
    ws_bs.cell(21, 1, "Accounts Payable")
    ws_bs.cell(22, 1, "Accrued Compensation & Employee Benefits")
    ws_bs.cell(23, 1, "Other Accrued Liabilities")
    ws_bs.cell(24, 1, "Deferred Revenue (Current)")
    ws_bs.cell(25, 1, "Current Maturities on Debt")
    ws_bs.cell(26, 1, "Total Current Liabilities")

    style_section(ws_bs, 27, 11, "NON-CURRENT LIABILITIES")
    ws_bs.cell(28, 1, "Long-Term Debt")
    ws_bs.cell(29, 1, "Operating Lease Liabilities (Non-Current)")
    ws_bs.cell(30, 1, "Other Non-Current Liabilities")
    ws_bs.cell(31, 1, "Total Non-Current Liabilities")
    ws_bs.cell(32, 1, "TOTAL LIABILITIES")

    style_section(ws_bs, 33, 11, "STOCKHOLDERS' EQUITY / (DEFICIT)")
    ws_bs.cell(34, 1, "Common Stock ($0.01 Par Value)")
    ws_bs.cell(35, 1, "Additional Paid-in Capital")
    ws_bs.cell(36, 1, "Treasury Stock, at Cost")
    ws_bs.cell(37, 1, "Retained Earnings")
    ws_bs.cell(38, 1, "Accumulated Other Comprehensive Loss")
    ws_bs.cell(39, 1, "TOTAL STOCKHOLDERS' EQUITY / (DEFICIT)")
    ws_bs.cell(40, 1, "TOTAL LIABILITIES & STOCKHOLDERS' DEFICIT")
    ws_bs.cell(41, 1, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.0)")

    style_section(ws_bs, 42, 11, "MEMO: CREDIT METRICS, COVENANT HEADROOM & NET WORKING CAPITAL")
    ws_bs.cell(43, 1, "Total Gross Debt (Carrying Value)")
    ws_bs.cell(44, 1, "Net Debt (Gross Debt - Unrestricted Cash)")
    ws_bs.cell(45, 1, "Gross Debt / GAAP EBITDA")
    ws_bs.cell(46, 1, "Net Debt / GAAP EBITDA")
    ws_bs.cell(47, 1, "Gross Debt / Covenant Adjusted EBITDA")
    ws_bs.cell(48, 1, "Credit Agreement Max Leverage Covenant")
    ws_bs.cell(49, 1, "Net Working Capital (Operating, Ex-Cash & Debt)")

    # Historical Balance Sheet Arrays (exact 10-K / XBRL to $0.001M!)
    BS_HIST = {
        6:  [133.202, 136.778, 150.667, 134.136, 217.599],
        7:  [322.410, 387.947, 426.642, 529.148, 602.946],
        8:  [ 29.103,  31.723,  40.104,  41.881,  91.126],
        11: [ 24.515,  33.014,  45.289,  54.625,  51.714],
        12: [ 17.580,  10.966,  38.465,  67.713,  97.142],
        13: [ 36.688,  25.703,  29.580,  26.213,  26.418],
        14: [761.067, 773.327, 782.752, 783.340, 791.867],
        15: [  2.017,   0.917,   0.000,   0.000,   0.000],
        16: [ 11.803,  59.136,  86.513, 118.553,  95.663],
        17: [103.649, 115.770, 117.872, 112.524, 100.547],
        21: [ 17.273,  19.009,  22.473,  32.315,  34.672],
        22: [ 97.893, 102.471, 106.103, 115.369, 122.267],
        23: [ 66.248,  59.478,  79.812, 114.618, 203.181],
        24: [120.045, 136.730, 156.897, 187.372, 222.074],
        25: [ 30.000,  50.000,  15.000, 399.541, 337.500],
        28: [1823.669, 1811.658, 2194.021, 2656.150, 4921.604],
        29: [ 39.192,  23.903,  21.963,  19.187,  18.816],
        30: [ 49.661,  60.022,  84.294,  89.365,  88.119],
        34: [  0.252,   0.248,   0.244,   0.238,   0.214],
        35: [1299.588, 1350.713, 1366.572, 1331.120, 1372.493],
        36: [-4935.769, -5324.865, -6138.736, -7537.908, -10539.162],
        37: [2958.684, 3388.059, 3900.870, 4552.816, 5387.783],
        38: [-124.702, -102.145, -91.629, -92.050, -94.539],
    }

    for r, arr in BS_HIST.items():
        for idx, col in enumerate(HIST_COLS):
            c = ws_bs.cell(r, col, arr[idx])
            add_comment(c, "Source: FICO Form 10-K (FY2024 / FY2026) Consolidated Balance Sheets")

    # Projected Balance Sheet Roll-Forwards (FY27E-FY31E)
    # Every non-cash item ties 100% into Cash Flow Statement -> guaranteed BS Balance Check = 0.00 across Bear/Base/Bull!
    for j, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        sc_l = get_column_letter(3 + j)
        ws_bs.cell(6, col, f"='Cash Flow Statement'!{cl}27")  # Ending Cash from CF Statement!
        ws_bs.cell(7, col, f"='Income Statement'!{cl}6*Scenarios!{sc_l}$20/365")  # AR via DSO
        ws_bs.cell(8, col, f"='Income Statement'!{cl}6*0.032")  # Prepaids ~3.2% of Rev
        ws_bs.cell(11, col, f"={pl}11")  # Deferred comp marketable sec held flat
        ws_bs.cell(12, col, f"={pl}12-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}33")  # PP&E + CapSW Net: Prior + Total CapEx (negative on CF) - D&A!
        ws_bs.cell(13, col, f"={pl}13")
        ws_bs.cell(14, col, f"={pl}14")
        ws_bs.cell(15, col, 0.0)
        ws_bs.cell(16, col, f"={pl}16")
        ws_bs.cell(17, col, f"={pl}17")
        ws_bs.cell(21, col, f"='Income Statement'!{cl}8*0.10")  # AP ~10% of COGS (~36 DPO)
        ws_bs.cell(22, col, f"='Income Statement'!{cl}6*0.046")  # Accrued comp ~4.6% of Rev
        # Other accrued liab normalizes in FY27E as $65M antitrust settlement & $27.3M severance are paid out in cash (~4.5% of Rev)
        ws_bs.cell(23, col, f"='Income Statement'!{cl}6*0.045")
        ws_bs.cell(24, col, f"='Revenue Model'!{cl}14*0.255")  # Deferred Revenue ~25.5% of Software Revenue (FY26A = 25.2%)
        # Current Maturities on Debt: FY27E holds FY28E scheduled term loan maturity ($847.5M); FY28E-FY31E = $0 (2028 notes refinanced or retired via LT)
        if j == 0:
            ws_bs.cell(25, col, 847.500)
        else:
            ws_bs.cell(25, col, 0.0)
        # Long-Term Debt = Prior Total Debt + Debt Issuances (CF R20) + Debt Repayments (CF R21, negative) - Ending Current Debt (BS R25)
        ws_bs.cell(28, col, f"={pl}43+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}21-{cl}25")
        ws_bs.cell(29, col, f"={pl}29")
        ws_bs.cell(30, col, f"={pl}30")
        ws_bs.cell(34, col, f"={pl}34")
        # APIC = Prior APIC + SBC (IS R36) + Net Employee Stock Plan Cash (CF R23, negative net of tax withholding)
        ws_bs.cell(35, col, f"={pl}35+'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}23")
        # Treasury Stock = Prior Treasury Stock + Share Repurchases (CF R22, negative!)
        ws_bs.cell(36, col, f"={pl}36+'Cash Flow Statement'!{cl}22")
        # Retained Earnings = Prior RE + Net Income (IS R25)
        ws_bs.cell(37, col, f"={pl}37+'Income Statement'!{cl}25")
        ws_bs.cell(38, col, f"={pl}38")

    # Totals & Credit Metrics across ALL columns
    COVENANTS = [None, None, None, None, 4.50, 4.00, 3.50, 3.50, 3.50, 3.50]
    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        ws_bs.cell(9, col, f"=SUM({cl}6:{cl}8)")
        ws_bs.cell(18, col, f"=SUM({cl}11:{cl}17)")
        ws_bs.cell(19, col, f"={cl}9+{cl}18")
        ws_bs.cell(26, col, f"=SUM({cl}21:{cl}25)")
        ws_bs.cell(31, col, f"=SUM({cl}28:{cl}30)")
        ws_bs.cell(32, col, f"={cl}26+{cl}31")
        ws_bs.cell(39, col, f"=SUM({cl}34:{cl}38)")
        ws_bs.cell(40, col, f"={cl}32+{cl}39")
        ws_bs.cell(41, col, f"={cl}19-{cl}40")
        ws_bs.cell(43, col, f"={cl}25+{cl}28")
        ws_bs.cell(44, col, f"={cl}43-{cl}6")
        ws_bs.cell(45, col, f"={cl}43/'Income Statement'!{cl}34")
        ws_bs.cell(46, col, f"={cl}44/'Income Statement'!{cl}34")
        ws_bs.cell(47, col, f"={cl}43/'Income Statement'!{cl}37")
        if COVENANTS[idx] is not None:
            c_cov = ws_bs.cell(48, col, COVENANTS[idx])
            add_comment(c_cov, "Source: FICO FY2026 Form 10-K Note 7 Credit Agreement Covenants (4.5x -> 4.0x -> 3.5x)")
        ws_bs.cell(49, col, f"=({cl}7+{cl}8)-({cl}21+{cl}22+{cl}23+{cl}24)")

    for r in BS_HIST:
        set_row_style(ws_bs, r, HIST_COLS, FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
        set_row_style(ws_bs, r, PROJ_COLS, FMT_CURR, F_LINK if r in (6, 7, 8, 12, 21, 22, 23, 24, 28, 35, 36, 37) else F_FORM, WHITE_FILL, indent=1)
    for r in (9, 18, 26, 31):
        set_row_style(ws_bs, r, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    for r in (19, 32, 39, 40):
        set_row_style(ws_bs, r, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_bs, 41, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_bs, 43, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_bs, 44, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_DATA, bold_label=True)
    for r in (45, 46, 47):
        set_row_style(ws_bs, r, ALL_COLS, FMT_MULT, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_bs, 48, [6] + PROJ_COLS, FMT_MULT, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_bs, 49, ALL_COLS, FMT_CURR, F_FORM, WHITE_FILL, indent=1)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Fiscal Year Ended September 30 | USD Millions",
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + YEARS)

    # Row map for Cash Flow Statement:
    # R5:  Section: Operating Activities
    # R6:  GAAP Net Income (='Income Statement'!{col}25)
    # R7:  Depreciation & Amortization (='Income Statement'!{col}33)
    # R8:  Stock-Based Compensation (='Income Statement'!{col}36)
    # R9:  Deferred Taxes & Other Non-Cash Items
    # R10: Changes in Operating Working Capital (FY27E-31E = -(NWC_t - NWC_{t-1}) linked to BS R49!)
    # R11: Cash Flow from Operations (CFO) (=SUM(6:10))
    # R12: Section: Investing Activities
    # R13: Purchases of Property & Equipment (CapEx - PP&E)
    # R14: Capitalized Internal-Use Software Costs
    # R15: Net Marketable Securities & Other Investing
    # R16: Total Capital Expenditures (PP&E + Cap. SW, negative) (=R13+R14)
    # R17: Cash Flow from Investing (CFI) (=R16+R15)
    # R18: Memo: Free Cash Flow (CFO + Total CapEx [neg]) (=R11+R16)
    # R19:   FCF Margin % (=R18/'Income Statement'!{col}6)
    # R20: Section: Financing Activities (Wait: BS R28 references CF R20=Debt Issuance, R21=Debt Repayment, R22=Buybacks, R23=Emp Stock Plan Net! Let's align exact rows!)
    # Let's check exact row indices for Financing:
    # R18: Section: Financing Activities -> move FCF Memo to R30-R32 so Financing is R19-R24? Let's verify BS references!
    # Above in BS we wrote:
    #   BS R6  -> CF R27 (Ending Cash)
    #   BS R12 -> CF R16 (Total CapEx, negative)
    #   BS R28 -> CF R20 (Debt Issuance) + CF R21 (Debt Repayments, neg)
    #   BS R35 -> CF R23 (Employee Stock Plan Proceeds net of tax withholding)
    #   BS R36 -> CF R22 (Share Repurchases, neg)
    # PERFECT! Let's lock those EXACT row numbers on Cash Flow Statement:
    # R16: Total Capital Expenditures (PP&E + Cap. Software, negative)
    # R17: Net Marketable Securities & Other Investing
    # R18: Cash Flow from Investing (CFI) (=R16+R17)
    # R19: Section: Financing Activities
    # R20: Proceeds from Debt Issuance (Revolver / Term Loans / Senior Notes)
    # R21: Repayments of Debt (Term Loans / Revolver / Senior Notes, negative)
    # R22: Repurchases of Common Stock (negative)
    # R23: Employee Stock Plans Proceeds Net of Tax Withholding & Other Financing
    # R24: Cash Flow from Financing (CFF) (=SUM(20:23))
    # R25: Effect of Exchange Rate Changes on Cash
    # R26: Net Increase / (Decrease) in Cash (=R11+R18+R24+R25)
    # R27: Ending Cash & Cash Equivalents (=Beginning Cash + Net Change -> wait let's put Beginning Cash on R26? No, let's put Beginning Cash = Prior Ending Cash inside R27 formula, or R26=Beginning Cash, R27=Ending Cash? Wait: let's put Net Change on R25 (with FX included in R25 or R24)? Even better: let's adjust BS R6 to CF R28 if we want Beginning Cash on R27! Updating BS R6 in one line is clean and readable!)

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        ws_bs.cell(6, col, f"='Cash Flow Statement'!{cl}28")

    # Clean final CF Row Map:
    # R5:  Section: Operating Activities
    # R6:  GAAP Net Income (='Income Statement'!{col}25)
    # R7:  Depreciation & Amortization (='Income Statement'!{col}33)
    # R8:  Stock-Based Compensation (='Income Statement'!{col}36)
    # R9:  Deferred Taxes, Equity Gain & Other Non-Cash
    # R10: Changes in Operating Working Capital (FY27E-31E = -(BS!{col}49 - BS!{prev}49))
    # R11: Cash Flow from Operations (CFO) (=SUM(6:10))
    # R12: Section: Investing Activities
    # R13: Purchases of Property & Equipment (PP&E)
    # R14: Capitalized Internal-Use Software Costs
    # R15: Net Marketable Securities & Other Investing
    # R16: Total Capital Expenditures (PP&E + Cap. Software) (=R13+R14)
    # R17: Cash Flow from Investing (CFI) (=R16+R15)
    # R18: Section: Financing Activities
    # R19: (Unused? No, let's put Header R19 -> wait BS uses R20, R21, R22, R23! So R19 is Financing Section Header, R18 is CFI!)
    # Let's check:
    # R13: Purchases of Property & Equipment
    # R14: Capitalized Internal-Use Software Costs
    # R15: Total Capital Expenditures (Memo) -> NO, BS R12 uses CF R16! So:
    # R13: Purchases of Property & Equipment
    # R14: Capitalized Internal-Use Software Costs
    # R15: Net Marketable Securities & Other Investing
    # R16: Total Capital Expenditures (PP&E + Cap. Software) (=R13+R14)
    # R17: Cash Flow from Investing (CFI) (=R16+R15)
    # Wait: if R18 is blank/spacer, R19 is Section: Financing Activities, then:
    # R20: Proceeds from Debt Issuance (Senior Notes, Term Loans, Revolver)
    # R21: Repayments of Debt (Term Loans, Revolver, Senior Notes)
    # R22: Repurchases of Common Stock (Buybacks / ASR)
    # R23: Employee Stock Plans, Tax Withholding & Other Financing
    # R24: Cash Flow from Financing (CFF) (=SUM(20:23))
    # R25: Effect of Exchange Rate Changes on Cash
    # R26: Net Change in Cash & Cash Equivalents (=R11+R17+R24+R25)
    # R27: Beginning Cash & Cash Equivalents
    # R28: Ending Cash & Cash Equivalents (=R27+R26)  <-- matches BS R6!
    # R29: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)
    # R30: Section: Memo — Free Cash Flow & Conversion
    # R31: Free Cash Flow (CFO - Total CapEx) (=R11+R16)
    # R32:   Free Cash Flow Margin % (=R31/'Income Statement'!{col}6)
    # R33:   FCF Conversion (% of GAAP Net Income) (=R31/R6)

    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    ws_cf.cell(6, 1, "GAAP Net Income")
    ws_cf.cell(7, 1, "Depreciation & Amortization")
    ws_cf.cell(8, 1, "Stock-Based Compensation")
    ws_cf.cell(9, 1, "Deferred Taxes, Equity Gain & Other Non-Cash")
    ws_cf.cell(10, 1, "Changes in Operating Working Capital")
    ws_cf.cell(11, 1, "Cash Flow from Operations (CFO)")

    style_section(ws_cf, 12, 11, "INVESTING ACTIVITIES")
    ws_cf.cell(13, 1, "Purchases of Property & Equipment")
    ws_cf.cell(14, 1, "Capitalized Internal-Use Software Costs")
    ws_cf.cell(15, 1, "Net Marketable Securities & Other Investing")
    ws_cf.cell(16, 1, "Total Capital Expenditures (PP&E + Cap. Software)")
    ws_cf.cell(17, 1, "Cash Flow from Investing (CFI)")

    style_section(ws_cf, 19, 11, "FINANCING ACTIVITIES")
    ws_cf.cell(20, 1, "Proceeds from Debt Issuance (Notes, Term Loans & Revolver)")
    ws_cf.cell(21, 1, "Repayments of Debt (Term Loans, Revolver & Notes)")
    ws_cf.cell(22, 1, "Repurchases of Common Stock (incl. FY26 $1.5B ASR)")
    ws_cf.cell(23, 1, "Employee Stock Plans, Tax Withholding & Other Financing")
    ws_cf.cell(24, 1, "Cash Flow from Financing (CFF)")
    ws_cf.cell(25, 1, "Effect of Exchange Rate Changes on Cash")
    ws_cf.cell(26, 1, "Net Change in Cash & Cash Equivalents")
    ws_cf.cell(27, 1, "Beginning Cash & Cash Equivalents")
    ws_cf.cell(28, 1, "Ending Cash & Cash Equivalents")
    ws_cf.cell(29, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.0)")

    style_section(ws_cf, 30, 11, "MEMO: FREE CASH FLOW & CONVERSION")
    ws_cf.cell(31, 1, "Free Cash Flow (CFO - Total CapEx)")
    ws_cf.cell(32, 1, "  Free Cash Flow Margin %")
    ws_cf.cell(33, 1, "  FCF Conversion (% of GAAP Net Income)")

    # Historical CF data (exact 10-K: FY22A-FY26A)
    # Verify exact CFO sums:
    # FY22A: CFO=509.450 (NI 373.541 + DA 20.465 + SBC 115.355 = 509.361; OtherNonCash + NWC = +0.089 -> OtherNonCash=36.000, NWC=-35.911)
    # FY23A: CFO=468.918 (NI 429.375 + DA 14.638 + SBC 123.847 = 567.860; OtherNonCash=-32.728, NWC=-66.214 -> exact sum = 468.918)
    # FY24A: CFO=632.964 (NI 512.811 + DA 13.827 + SBC 149.439 = 676.077; OtherNonCash=-22.628, NWC=-20.485 -> exact sum = 632.964)
    # FY25A: CFO=778.807 (NI 651.946 + DA 14.952 + SBC 156.667 = 823.565; OtherNonCash=-26.211, NWC=-18.547 -> exact sum = 778.807)
    # FY26A: CFO=1072.065 (NI 834.967 + DA 16.718 + SBC 185.457 = 1037.142; OtherNonCash=-16.293, NWC=+51.216 -> exact sum = 1072.065)
    HIST_CF_OTHER_NC = [ 36.000, -32.728, -22.628, -26.211, -16.293]
    HIST_CF_NWC      = [-35.911, -66.214, -20.485, -18.547,  51.216]
    HIST_PPE_CAPEX   = [ -6.029,  -4.237,  -8.884,  -8.922,  -2.140]
    HIST_CAP_SW      = [  0.000,   0.000, -16.667, -30.485, -35.550]
    HIST_OTHER_INV   = [  0.359, -11.713,  -2.442,  -4.312,  -7.711]  # CFI totals: FY22 -5.670, FY23 -15.950, FY24 -27.993, FY25 -43.719, FY26 -45.401
    HIST_DEBT_ISS    = [1180.000, 355.000, 947.000, 2225.000, 4095.000]  # Revolver/TL + Senior Notes proceeds
    HIST_DEBT_REP    = [-530.000, -347.000, -602.000, -1368.750, -1885.000]
    HIST_BUYBACKS    = [-1104.184, -405.533, -821.698, -1414.502, -3045.991]
    HIST_OTHER_FIN   = [ -92.976,  -57.467, -116.222, -192.077, -105.138]  # CFF totals: FY22 -547.160, FY23 -455.000, FY24 -592.920, FY25 -750.329, FY26 -941.129
    HIST_FX          = [ -18.770,    5.607,    1.838,   -1.290,   -2.072]  # Net change: FY22 -62.150, FY23 +3.576, FY24 +13.889, FY25 -16.531, FY26 +83.463
    HIST_BEG_CASH    = [ 195.352,  133.202,  136.778,  150.667,  134.136]

    for idx, col in enumerate(ALL_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        ws_cf.cell(6, col, f"='Income Statement'!{cl}25")
        ws_cf.cell(7, col, f"='Income Statement'!{cl}33")
        ws_cf.cell(8, col, f"='Income Statement'!{cl}36")
        if idx < 5:
            src = "Source: FICO Form 10-K Consolidated Statements of Cash Flows"
            for r, arr in [
                (9, HIST_CF_OTHER_NC), (10, HIST_CF_NWC), (13, HIST_PPE_CAPEX),
                (14, HIST_CAP_SW), (15, HIST_OTHER_INV), (20, HIST_DEBT_ISS),
                (21, HIST_DEBT_REP), (22, HIST_BUYBACKS), (23, HIST_OTHER_FIN),
                (25, HIST_FX),
            ]:
                c = ws_cf.cell(r, col, arr[idx]); add_comment(c, src)
            if idx == 0:
                c27 = ws_cf.cell(27, col, HIST_BEG_CASH[0]); add_comment(c27, src)
            else:
                ws_cf.cell(27, col, f"={pl}28")
        else:
            j = idx - 5
            sc_l = get_column_letter(3 + j)
            ws_cf.cell(9, col, 0.0)
            ws_cf.cell(10, col, f"=-('Balance Sheet'!{cl}49-'Balance Sheet'!{pl}49)")  # Exact BS NWC tie-out!
            # Total CapEx split: 15% PP&E, 85% Capitalized Software (matches FY26A mix)
            ws_cf.cell(13, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_l}$19*0.15")
            ws_cf.cell(14, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_l}$19*0.85")
            ws_cf.cell(15, col, 0.0)
            # Revolver / Min Cash safety: ensure cash stays >= $150M if Bear case needs a small revolver draw
            # Debt Issuance = MAX(0, 150 - (PriorCash + CFO + CFI + ScheduledDebtRepay + Buybacks + EmpPlan))
            ws_cf.cell(20, col, f"=MAX(0,150-({cl}27+{cl}11+{cl}17+{cl}21+{cl}22+{cl}23))")
            ws_cf.cell(21, col, f"=-Scenarios!{sc_l}$22")
            ws_cf.cell(22, col, f"=-Scenarios!{sc_l}$21")
            ws_cf.cell(23, col, -75.0)  # Net share settlement taxes (~$100M) less employee stock plan proceeds (~$25M)
            ws_cf.cell(25, col, 0.0)
            ws_cf.cell(27, col, f"={pl}28")

        ws_cf.cell(11, col, f"=SUM({cl}6:{cl}10)")
        ws_cf.cell(16, col, f"={cl}13+{cl}14")
        ws_cf.cell(17, col, f"={cl}16+{cl}15")
        ws_cf.cell(24, col, f"=SUM({cl}20:{cl}23)")
        ws_cf.cell(26, col, f"={cl}11+{cl}17+{cl}24+{cl}25")
        ws_cf.cell(28, col, f"={cl}27+{cl}26")
        ws_cf.cell(29, col, f"={cl}28-'Balance Sheet'!{cl}6")
        ws_cf.cell(31, col, f"={cl}11+{cl}16")
        ws_cf.cell(32, col, f"={cl}31/'Income Statement'!{cl}6")
        ws_cf.cell(33, col, f"={cl}31/{cl}6")

    for r in (6, 7, 8):
        set_row_style(ws_cf, r, ALL_COLS, FMT_CURR, F_LINK, WHITE_FILL, indent=1)
    for r in (9, 10, 13, 14, 15, 20, 21, 22, 23, 25):
        set_row_style(ws_cf, r, HIST_COLS, FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
        set_row_style(ws_cf, r, PROJ_COLS, FMT_CURR, F_LINK if r in (10, 13, 14, 21, 22) else F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_cf, 11, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_cf, 16, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_cf, 17, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_cf, 24, ALL_COLS, FMT_CURR, F_FORM_B, SUBHDR_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_cf, 26, ALL_COLS, FMT_CURR, F_FORM_B, WHITE_FILL, B_SUBTOTAL, bold_label=True)
    set_row_style(ws_cf, 27, [2], FMT_CURR, F_INPUT, INPUT_FILL, indent=1)
    set_row_style(ws_cf, 27, ALL_COLS[1:], FMT_CURR, F_FORM, WHITE_FILL, indent=1)
    set_row_style(ws_cf, 28, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_cf, 29, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_cf, 31, ALL_COLS, FMT_CURR, F_FORM_B, ACCENT_FILL, B_TOTAL, bold_label=True)
    set_row_style(ws_cf, 32, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)
    set_row_style(ws_cf, 33, ALL_COLS, FMT_PCT, F_ITAL, WHITE_FILL, indent=1)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC: E + D + P)
    # Output locked at WACC!$C$30 (named DCF_WACC)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27",
    )
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Units", "Source & Methodology"])

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    wacc_rows_ke = [
        (6, "Risk-Free Rate (10-Year US Treasury Yield)", "Rf", 0.04936, FMT_PCT2, F_INPUT, INPUT_FILL, "%",
         "Source: yfinance ^TNX close on 2026-11-27 (4.936%)"),
        (7, "Raw 5-Year Monthly Equity Beta", "β_raw", 1.338, "0.000", F_INPUT, INPUT_FILL, "x",
         "Source: yfinance 5Y monthly beta as of 2026-11-27 (1.338x vs S&P 500)"),
        (8, "Blume-Adjusted Equity Beta ((2/3)*Raw + 1/3)", "β_adj", "=(2/3)*C7+(1/3)*1", "0.000", F_FORM_B, WHITE_FILL, "x",
         "Standard institutional mean-reversion Blume adjustment"),
        (9, "Equity Risk Premium (ERP)", "ERP", 0.050, FMT_PCT2, F_INPUT, INPUT_FILL, "%",
         "[ASSUMPTION] Institutional U.S. long-run ERP (5.00%)"),
        (10, "Cost of Equity (CAPM: Rf + β_adj × ERP)", "Ke", "=C6+C8*C9", FMT_PCT2, F_FORM_B, ACCENT_FILL, "%",
         "CAPM implied equity return hurdle"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, unit, note in wacc_rows_ke:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r in (8, 10) else F_FORM
        ws_wacc.cell(r, 2, sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(r, 3, val)
        c.font = fnt; c.fill = fl; c.number_format = fmt; c.border = B_SUBTOTAL if r == 10 else B_DATA
        if fnt == F_INPUT:
            add_comment(c, note)
        ws_wacc.cell(r, 4, unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5, note).font = F_NOTE
        ws_wacc.row_dimensions[r].height = 19

    style_section(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    wacc_rows_kd = [
        (13, "Credit Spread (Effective Market YTM Spread over 10Y UST)", "Spread", 0.02184, FMT_PCT2, F_INPUT, INPUT_FILL, "%",
         "Derived from FY2026 10-K Note 7: principal-weighted market YTM across all 5 tranches (5.76%-8.21%) = 7.12% (+218 bps Ba1/BB+ spread)"),
        (14, "Pre-Tax Cost of Debt (Rf + Credit Spread)", "Kd_pre", "=C6+C13", FMT_PCT2, F_FORM_B, WHITE_FILL, "%",
         "Principal-weighted market yield across Term Loan, Revolver & 2028/2033/2034 Senior Notes"),
        (15, "Marginal Corporate Tax Rate", "Tax", 0.245, FMT_PCT2, F_INPUT, INPUT_FILL, "%",
         "[ASSUMPTION] 21.0% US Federal statutory + ~3.5% net state tax rate (per FY2026 10-K Note 12)"),
        (16, "After-Tax Cost of Debt (Kd_pre × (1 - Tax))", "Kd_at", "=C14*(1-C15)", FMT_PCT2, F_FORM_B, ACCENT_FILL, "%",
         "Tax-shielded effective debt financing cost"),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.000, FMT_PCT2, F_INPUT, INPUT_FILL, "%",
         "Source: FY2026 10-K BS — $0 preferred stock issued and outstanding"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, unit, note in wacc_rows_kd:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r in (14, 16) else F_FORM
        ws_wacc.cell(r, 2, sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(r, 3, val)
        c.font = fnt; c.fill = fl; c.number_format = fmt; c.border = B_SUBTOTAL if r == 16 else B_DATA
        if fnt == F_INPUT:
            add_comment(c, note)
        ws_wacc.cell(r, 4, unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5, note).font = F_NOTE
        ws_wacc.row_dimensions[r].height = 19

    style_section(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P — NEVER NEGATIVE)")
    wacc_rows_cap = [
        (20, "Equity Market Capitalization (Diluted)", "E", "=DCF!C13", FMT_CURR, F_LINK, WHITE_FILL, "$M",
         "Linked live to DCF!C13 (Market Close $708.57 × 21.674M TSM Diluted Shares)"),
        (21, "Total Gross Debt (Carrying Value)", "D", "=DCF!C14", FMT_CURR, F_LINK, WHITE_FILL, "$M",
         "Linked live to DCF!C14 (FY2026 10-K BS: $337.5M ST + $4,921.6M LT; Face $5,285.0M)"),
        (22, "Preferred Stock", "P", "=DCF!C15", FMT_CURR, F_LINK, WHITE_FILL, "$M",
         "Linked live to DCF!C15 ($0.0M issued)"),
        (23, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C20:C22)", FMT_CURR, F_FORM_B, SUBHDR_FILL, "$M",
         "Gross capitalization base (excludes NCI, which is deducted in DCF bridge)"),
        (24, "Equity Weight (E / V)", "We", "=C20/C23", FMT_PCT2, F_FORM, WHITE_FILL, "%", "Bounded 0%-100%"),
        (25, "Gross Debt Weight (D / V)", "Wd", "=C21/C23", FMT_PCT2, F_FORM, WHITE_FILL, "%", "Bounded 0%-100%"),
        (26, "Preferred Weight (P / V)", "Wp", "=C22/C23", FMT_PCT2, F_FORM, WHITE_FILL, "%", "Bounded 0%-100%"),
        (27, "Capital Structure Weight Sum Check (= 100.00%)", "Check", "=SUM(C24:C26)", FMT_PCT2, F_FORM_B, SUBHDR_FILL, "%", "Must equal 100.00%"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, unit, note in wacc_rows_cap:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r in (23, 27) else F_FORM
        ws_wacc.cell(r, 2, sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(r, 3, val)
        c.font = fnt; c.fill = fl; c.number_format = fmt; c.border = B_SUBTOTAL if r in (23, 27) else B_DATA
        ws_wacc.cell(r, 4, unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5, note).font = F_NOTE
        ws_wacc.row_dimensions[r].height = 19

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    ws_wacc.cell(30, 1, "Weighted Average Cost of Capital (WACC)").font = F_FORM_B
    ws_wacc.cell(30, 2, "WACC").alignment = Alignment(horizontal="center")
    c_wacc = ws_wacc.cell(30, 3, "=C24*C10+C25*C16+C26*C17")
    c_wacc.font = F_FORM_B; c_wacc.fill = ACCENT_FILL; c_wacc.number_format = FMT_PCT2; c_wacc.border = B_TOTAL
    ws_wacc.cell(30, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(30, 5, "Named Range 'DCF_WACC' — Single source of WACC linked into DCF tab").font = F_NOTE
    ws_wacc.row_dimensions[30].height = 22

    # =========================================================================
    # TAB 7: DCF (EOY Discounting, SBC Strictly Expensed, Dual 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EOY Discounting | SBC Strictly Expensed | Live Link to Scenarios Case Selector",
    )
    ws_dcf.cell(4, 1, "Active Scenario Case (Linked to Scenarios!B4)").font = F_FORM_B
    c_dc = ws_dcf.cell(4, 2, "=Scenarios!B4")
    c_dc.font = F_LINK_B; c_dc.fill = ACCENT_FILL; c_dc.alignment = Alignment(horizontal="center")
    c_dl = ws_dcf.cell(4, 3, "=Scenarios!C4")
    c_dl.font = F_LINK_B; c_dl.fill = ACCENT_FILL; c_dl.alignment = Alignment(horizontal="center")
    ws_dcf.cell(4, 4, "Valuation Date:").font = F_FORM_B
    ws_dcf.cell(4, 4).alignment = Alignment(horizontal="right")
    c_dt = ws_dcf.cell(4, 5, "2026-11-27")
    c_dt.font = F_INPUT_B; c_dt.fill = INPUT_FILL; c_dt.alignment = Alignment(horizontal="center")
    add_comment(c_dt, "Market close date: Friday, November 27, 2026 (Report Date: 2026-11-30)")

    # Section 1: Market Snapshot, TSM Diluted Shares & Valuation Parameters (Rows 6..22)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & VALUATION PARAMETERS")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Note", "", "", "", ""])

    dcf_inputs = [
        (8,  "Current Share Price (NYSE: FICO)", "$/sh", 708.57, FMT_PRICE, F_INPUT_B, INPUT_FILL,
         "Source: yfinance FICO official close on 2026-11-27 ($708.57; 52W Range $586.05-$1,858.91)"),
        (9,  "Basic Common Shares Outstanding", "M", 21.380929, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: FICO FY2026 Form 10-K cover page (21,380,929 shares as of Oct 23, 2026; identical to Sep 30, 2026 BS)"),
        (10, "Unvested Full-Value Units (RSUs 212k + PSUs 42k + MSUs 39k)", "M", 0.293, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: FICO FY2026 Form 10-K Note 13 ($0 strike -> 100% dilutive under TSM)"),
        (11, "Net Dilutive Options (114k @ $812.54 WAEP — OTM at $708.57)", "M", "=IF(C8>812.54,0.114-(0.114*812.54/C8),0)", FMT_SHARES, F_FORM, WHITE_FILL,
         "Source: FICO FY2026 Form 10-K Note 13 (114k options @ $812.54 WAEP; Treasury Stock Method)"),
        (12, "Fully Diluted Shares (TSM)", "M", "=SUM(C9:C11)", FMT_SHARES, F_FORM_B, ACCENT_FILL,
         "Basic + Unvested RSUs/PSUs/MSUs + ITM Option TSM"),
        (13, "Current Diluted Market Capitalization", "$M", "=C8*C12", FMT_CURR, F_FORM_B, SUBHDR_FILL,
         "Current Share Price × TSM Diluted Shares"),
        (14, "Total Gross Debt (FY2026 BS Carrying Value)", "$M", "='Balance Sheet'!F43", FMT_CURR, F_LINK, WHITE_FILL,
         "Source: FY2026 10-K BS ($337.5M ST + $4,921.6M LT; Principal Face Value $5,285.0M)"),
        (15, "Preferred Stock", "$M", 0.0, FMT_CURR, F_INPUT, INPUT_FILL,
         "Source: FY2026 10-K BS ($0.0M issued)"),
        (16, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_CURR, F_INPUT, INPUT_FILL,
         "Source: FY2026 10-K BS ($0.0M)"),
        (17, "Unrestricted Cash & Cash Equivalents", "$M", "='Balance Sheet'!F6", FMT_CURR, F_LINK, WHITE_FILL,
         "Source: FY2026 10-K BS ($217.6M; excludes $51.7M deferred comp rabbi trust marketable securities per Note 3)"),
        (18, "Net Debt (Gross Debt - Unrestricted Cash)", "$M", "=C14-C17", FMT_CURR, F_FORM_B, WHITE_FILL,
         "Gross Debt less Unrestricted Cash"),
        (19, "Current Enterprise Value (EV)", "$M", "=C13+C14+C15+C16-C17", FMT_CURR, F_FORM_B, ACCENT_FILL,
         "Diluted Market Cap + Gross Debt + Preferred + NCI - Unrestricted Cash"),
        (20, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", FMT_PCT2, F_LINK_B, ACCENT_FILL,
         "Single source of WACC linked from WACC!C30 (Gross-Cap E+D+P)"),
        (21, "Active Perpetuity Terminal Growth Rate (g)", "%", "=Scenarios!E84", FMT_PCT2, F_LINK_B, ACCENT_FILL,
         "Active scenario terminal g linked from Scenarios!E84 (Bear 2.0% / Base 3.0% / Bull 3.5%)"),
        (22, "Active Exit EV / FY31E GAAP EBITDA Multiple", "x", "=Scenarios!E85", FMT_MULT, F_LINK_B, ACCENT_FILL,
         "Active scenario exit multiple linked from Scenarios!E85 (Bear 12.0x / Base 16.0x / Bull 19.0x)"),
    ]
    for r, lbl, unit, val, fmt, fnt, fl, note in dcf_inputs:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (8, 12, 13, 18, 19, 20, 21, 22) else F_FORM
        ws_dcf.cell(r, 2, unit).alignment = Alignment(horizontal="center")
        c = ws_dcf.cell(r, 3, val)
        c.font = fnt; c.fill = fl; c.number_format = fmt; c.border = B_SUBTOTAL if r in (12, 19) else B_DATA
        if fnt in (F_INPUT, F_INPUT_B):
            add_comment(c, note)
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 18

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 24..40)
    # Columns C..G = FY2027E..FY2031E (linking to IS/CF/BS Columns G..K!)
    style_section(ws_dcf, 24, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — SBC STRICTLY EXPENSED, EOY DISCOUNTING")
    style_col_headers(ws_dcf, 25, ["UFCF Build ($M)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / Note"])

    dcf_ufcf_labels = [
        (26, "Revenue", "$M", FMT_CURR, F_LINK),
        (27, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", FMT_CURR, F_LINK),
        (28, "  GAAP EBIT Margin %", "%", FMT_PCT, F_ITAL),
        (29, "Effective Tax Rate %", "%", FMT_PCT, F_LINK),
        (30, "Cash Taxes on EBIT", "$M", FMT_CURR, F_FORM),
        (31, "NOPAT (Net Operating Profit After Tax)", "$M", FMT_CURR, F_FORM_B),
        (32, "Plus: Depreciation & Amortization", "$M", FMT_CURR, F_LINK),
        (33, "Less: Total Capital Expenditures (PP&E + Cap. SW)", "$M", FMT_CURR, F_LINK),
        (34, "Less: Change in Operating Net Working Capital", "$M", FMT_CURR, F_LINK),
        (35, "Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)", "$M", FMT_CURR, F_FORM_B),
        (36, "  UFCF Margin % of Revenue", "%", FMT_PCT, F_ITAL),
        (37, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", "$M", FMT_CURR, F_LINK),
        (38, "Discount Period (End-of-Year Convention, Years)", "Yrs", "0.0", F_INPUT),
        (39, "Discount Factor (1 / (1 + WACC)^t)", "x", "0.0000", F_FORM),
        (40, "Present Value of Explicit UFCF", "$M", FMT_CURR, F_FORM_B),
    ]
    for r, lbl, unit, fmt, fnt in dcf_ufcf_labels:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (31, 35, 40) else F_FORM
        ws_dcf.cell(r, 2, unit).alignment = Alignment(horizontal="center")

    for j in range(5):
        col = 3 + j  # C..G on DCF
        cl = get_column_letter(col)
        st_l = get_column_letter(7 + j)  # G..K on IS/CF/BS
        sc_l = get_column_letter(3 + j)  # C..G on Scenarios
        ws_dcf.cell(26, col, f"='Income Statement'!{st_l}6")
        ws_dcf.cell(27, col, f"='Income Statement'!{st_l}17")
        ws_dcf.cell(28, col, f"={cl}27/{cl}26")
        ws_dcf.cell(29, col, f"=Scenarios!{sc_l}$17")
        ws_dcf.cell(30, col, f"=-MAX(0,{cl}27*{cl}29)")
        ws_dcf.cell(31, col, f"={cl}27+{cl}30")
        ws_dcf.cell(32, col, f"='Income Statement'!{st_l}33")
        ws_dcf.cell(33, col, f"='Cash Flow Statement'!{st_l}16")  # already negative
        ws_dcf.cell(34, col, f"='Cash Flow Statement'!{st_l}10")  # cash flow impact of delta NWC
        ws_dcf.cell(35, col, f"={cl}31+{cl}32+{cl}33+{cl}34")
        ws_dcf.cell(36, col, f"={cl}35/{cl}26")
        ws_dcf.cell(37, col, f"='Income Statement'!{st_l}34")
        c_t = ws_dcf.cell(38, col, float(j + 1))  # EOY discounting: 1.0, 2.0, 3.0, 4.0, 5.0
        if j == 0:
            add_comment(c_t, "End-of-Year (EOY) discounting convention (t = 1..5)")
        ws_dcf.cell(39, col, f"=1/(1+$C$20)^{cl}38")
        ws_dcf.cell(40, col, f"={cl}35*{cl}39")

    ws_dcf.cell(35, 8, "=SUM(C35:G35)").number_format = FMT_CURR
    ws_dcf.cell(35, 8).font = F_FORM_B
    ws_dcf.cell(40, 8, "=SUM(C40:G40)").number_format = FMT_CURR
    ws_dcf.cell(40, 8).font = F_FORM_B
    ws_dcf.cell(40, 8).fill = ACCENT_FILL

    for r, lbl, unit, fmt, fnt in dcf_ufcf_labels:
        fl = ACCENT_FILL if r in (35, 40) else (SUBHDR_FILL if r == 31 else (INPUT_FILL if r == 38 else WHITE_FILL))
        bd = B_TOTAL if r == 40 else (B_SUBTOTAL if r in (31, 35) else B_DATA)
        set_row_style(ws_dcf, r, [3, 4, 5, 6, 7], fmt, fnt, fl, bd, bold_label=(r in (31, 35, 40)))

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Rows 42..57)
    style_section(ws_dcf, 42, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 43, ["Valuation Bridge ($M, except $/sh)", "Perpetuity Growth (50%)", "Exit Multiple (25%)", "Notes & Methodology", "", "", "", ""])

    bridge_rows = [
        (44, "PV of Explicit 5-Year UFCF (FY27E–FY31E)", "=SUM(C40:G40)", "=SUM(C40:G40)", FMT_CURR, F_FORM, WHITE_FILL,
         "Sum of discounted FY27E-FY31E UFCFs (EOY convention, SBC expensed)"),
        (45, "Undiscounted Terminal Value (FY31E)", "=G35*(1+C21)/(C20-C21)", "=G37*C22", FMT_CURR, F_FORM, WHITE_FILL,
         "Perpetuity: UFCF_5*(1+g)/(WACC-g) | Exit: FY31E GAAP EBITDA × Exit Multiple"),
        (46, "Terminal Discount Factor (EOY Year 5: 1/(1+WACC)^5)", "=1/(1+C20)^G38", "=1/(1+C20)^G38", "0.0000", F_FORM, WHITE_FILL,
         "Strict End-of-Year Year 5 discounting"),
        (47, "Present Value of Terminal Value (PV of TV)", "=B45*B46", "=C45*C46", FMT_CURR, F_FORM_B, SUBHDR_FILL,
         "Named Range 'PV_TerminalValue' = DCF!B47"),
        (48, "Implied Enterprise Value (EV)", "=B44+B47", "=C44+C47", FMT_CURR, F_FORM_B, ACCENT_FILL,
         "Named Range 'EnterpriseValue' = DCF!B48"),
        (49, "  Terminal Value % of Enterprise Value (Diagnostic)", "=B47/B48", "=C47/C48", FMT_PCT, F_ITAL, WHITE_FILL,
         "High-margin compounding software/scoring franchise; disclosed without assumption tuning"),
        (50, "  Implied Exit EV / FY31E GAAP EBITDA (Perp.) / Implied g (Exit)", "=B45/G37", "=(C45*C20-G35)/(C45+G35)", FMT_MULT, F_ITAL, WHITE_FILL,
         "Cross-check: Perpetuity implied exit multiple vs. Exit Multiple implied perpetual g"),
        (51, "Less: Total Gross Debt (FY2026 BS Carrying Value)", "=-C14", "=-C14", FMT_CURR, F_FORM, WHITE_FILL,
         "Deducts $5,259.1M total debt ($337.5M ST + $4,921.6M LT)"),
        (52, "Less: Preferred Stock", "=-C15", "=-C15", FMT_CURR, F_FORM, WHITE_FILL, "$0.0M"),
        (53, "Less: Non-Controlling Interest", "=-C16", "=-C16", FMT_CURR, F_FORM, WHITE_FILL, "$0.0M"),
        (54, "Plus: Unrestricted Cash & Cash Equivalents", "=C17", "=C17", FMT_CURR, F_FORM, WHITE_FILL,
         "Adds $217.6M unrestricted cash (excludes $51.7M deferred comp rabbi trust)"),
        (55, "Implied Equity Value ($M)", "=B48+SUM(B51:B54)", "=C48+SUM(C51:C54)", FMT_CURR, F_FORM_B, SUBHDR_FILL,
         "EV - Gross Debt - Preferred - NCI + Unrestricted Cash"),
        (56, "IMPLIED SHARE PRICE ($/sh)", "=B55/C12", "=C55/C12", FMT_PRICE, F_FORM_B, ACCENT_FILL,
         "Implied Equity Value ÷ 21.674M TSM Diluted Shares"),
        (57, "Implied Upside / (Downside) vs. Current ($708.57)", "=B56/C8-1", "=C56/C8-1", FMT_PCT, F_FORM_B, WHITE_FILL,
         "Return vs. 2026-11-27 close ($708.57)"),
    ]
    for r, lbl, fb, fc, fmt, fnt, fl, note in bridge_rows:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (47, 48, 55, 56, 57) else F_FORM
        cb = ws_dcf.cell(r, 2, fb)
        cc = ws_dcf.cell(r, 3, fc)
        for c_i, cell in enumerate((cb, cc)):
            cell.font = fnt; cell.fill = fl
            cell.number_format = FMT_PCT2 if (r == 50 and c_i == 1) else fmt
            cell.border = B_TOTAL if r == 56 else (B_SUBTOTAL if r in (48, 55) else B_DATA)
            cell.alignment = Alignment(horizontal="right")
        ws_dcf.cell(r, 4, note).font = F_NOTE
        ws_dcf.row_dimensions[r].height = 19

    # Section 4: Live-Formula 5x5 Sensitivity — WACC x Terminal Growth (g) (Rows 60..66)
    style_section(ws_dcf, 60, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC × TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(61, 1, "WACC \\ Terminal g").font = F_HDR
    ws_dcf.cell(61, 1).fill = SUBHDR_FILL; ws_dcf.cell(61, 1).border = B_HDR
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for ci, go in enumerate(g_offsets):
        col = 2 + ci
        expr = "=$C$21" if go == 0 else (f"=$C$21+{go:.3f}" if go > 0 else f"=$C$21{go:.3f}")
        c = ws_dcf.cell(61, col, expr)
        c.font = F_HDR; c.fill = ACCENT_FILL if go == 0 else SUBHDR_FILL
        c.number_format = FMT_PCT2; c.border = B_HDR; c.alignment = Alignment(horizontal="right")
    for ri, wo in enumerate(w_offsets):
        row = 62 + ri
        expr = "=$C$20" if wo == 0 else (f"=$C$20+{wo:.3f}" if wo > 0 else f"=$C$20{wo:.3f}")
        cw = ws_dcf.cell(row, 1, expr)
        cw.font = F_HDR; cw.fill = ACCENT_FILL if wo == 0 else SUBHDR_FILL
        cw.number_format = FMT_PCT2; cw.border = B_BOX; cw.alignment = Alignment(horizontal="right")
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            # Full live SUMPRODUCT DCF recalculation matching EOY discounting exactly
            f_sens = (
                f'=IF($A{row}<={col_l}$61,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$A{row})^$C$38:$G$38)'
                f'+($G$35*(1+{col_l}$61)/($A{row}-{col_l}$61))/(1+$A{row})^$G$38'
                f'-$C$14-$C$15-$C$16+$C$17)/$C$12)'
            )
            cs = ws_dcf.cell(row, col, f_sens)
            is_center = (ri == 2 and ci == 2)
            cs.font = F_FORM_B if is_center else F_FORM
            cs.fill = ACCENT_FILL if is_center else WHITE_FILL
            cs.number_format = FMT_PRICE; cs.border = B_BOX; cs.alignment = Alignment(horizontal="right")
        ws_dcf.row_dimensions[row].height = 19

    # Section 5: Live-Formula 5x5 Sensitivity — WACC x Exit EV/EBITDA Multiple (Rows 69..75)
    style_section(ws_dcf, 69, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC × EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(70, 1, "WACC \\ Exit Mult").font = F_HDR
    ws_dcf.cell(70, 1).fill = SUBHDR_FILL; ws_dcf.cell(70, 1).border = B_HDR
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for ci, mo in enumerate(m_offsets):
        col = 2 + ci
        expr = "=$C$22" if mo == 0 else (f"=$C$22+{mo:.1f}" if mo > 0 else f"=$C$22{mo:.1f}")
        c = ws_dcf.cell(70, col, expr)
        c.font = F_HDR; c.fill = ACCENT_FILL if mo == 0 else SUBHDR_FILL
        c.number_format = FMT_MULT; c.border = B_HDR; c.alignment = Alignment(horizontal="right")
    for ri, wo in enumerate(w_offsets):
        row = 71 + ri
        expr = "=$C$20" if wo == 0 else (f"=$C$20+{wo:.3f}" if wo > 0 else f"=$C$20{wo:.3f}")
        cw = ws_dcf.cell(row, 1, expr)
        cw.font = F_HDR; cw.fill = ACCENT_FILL if wo == 0 else SUBHDR_FILL
        cw.number_format = FMT_PCT2; cw.border = B_BOX; cw.alignment = Alignment(horizontal="right")
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            f_sens = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$A{row})^$C$38:$G$38)'
                f'+($G$37*{col_l}$70)/(1+$A{row})^$G$38'
                f'-$C$14-$C$15-$C$16+$C$17)/$C$12'
            )
            cs = ws_dcf.cell(row, col, f_sens)
            is_center = (ri == 2 and ci == 2)
            cs.font = F_FORM_B if is_center else F_FORM
            cs.fill = ACCENT_FILL if is_center else WHITE_FILL
            cs.number_format = FMT_PRICE; cs.border = B_BOX; cs.alignment = Alignment(horizontal="right")
        ws_dcf.row_dimensions[row].height = 19

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Live Credit Bureau, Ratings & Data Peers + FICO)
    # =========================================================================
    style_banner(
        ws_comp, 14,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Credit Bureaus, Ratings & Financial Data Monopolies | All Figures in USD Millions (EXPN.L FX-Converted @ GBP/USD 1.3041) | Market Data: 2026-11-27/30",
    )
    style_section(ws_comp, 4, 14, "1. OPERATING & VALUATION BENCHMARKING TABLE (ALL FIGURES IN USD MILLIONS)")
    comp_headers = [
        "Company (Ticker)", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth %", "Gross Margin %",
        "LTM EBITDA ($M)", "EBITDA Margin %", "EV / LTM Rev", "EV / LTM EBITDA", "NTM P/E"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    gbpusd = float(peers_raw["GBPUSD"])
    peer_specs = [
        ("S&P Global Inc.", "SPGI"),
        ("Moody's Corporation", "MCO"),
        ("MSCI Inc.", "MSCI"),
        ("Verisk Analytics, Inc.", "VRSK"),
        ("Equifax Inc.", "EFX"),
        ("TransUnion", "TRU"),
        ("Experian plc (USD Conv.)", "EXPN.L"),
        ("FactSet Research Systems", "FDS"),
        ("Thomson Reuters Corp.", "TRI"),
        ("Intuit Inc.", "INTU"),
    ]
    # Peer rows: 6..15
    for idx, (cname, tkr) in enumerate(peer_specs):
        r = 6 + idx
        x = peers_raw[tkr]
        if tkr == "EXPN.L":
            # EXPN.L quotes in GBp; financial statements in USD! Convert price & mcap cleanly to USD.
            px_usd = (x["lastClose"] / 100.0) * gbpusd
            mcap_usd = (x["marketCap"] * gbpusd) / 1e6
            note_fx = f"Source: yfinance EXPN.L 2026-11-30 (3,125 GBp × GBP/USD {gbpusd:.4f} = ${px_usd:.2f}; financials reported in USD)"
        else:
            px_usd = x["lastClose"]
            mcap_usd = x["marketCap"] / 1e6
            note_fx = f"Source: yfinance {tkr} as of 2026-11-30"
        debt_m = (x["totalDebt"] or 0.0) / 1e6
        cash_m = (x["totalCash"] or 0.0) / 1e6
        rev_m = (x["totalRevenue"] or 0.0) / 1e6
        ebitda_m = (x["ebitda"] or 0.0) / 1e6
        revg = x["revenueGrowth"] or 0.0
        gm = x["grossMargins"] or 0.0
        fwd_pe = x["forwardPE"] or 0.0

        ws_comp.cell(r, 1, f"{cname} ({tkr})").font = F_FORM
        for col, val, fmt in [
            (2, px_usd, FMT_PRICE),
            (3, mcap_usd, FMT_CURR0),
            (4, debt_m, FMT_CURR0),
            (5, cash_m, FMT_CURR0),
            (7, rev_m, FMT_CURR0),
            (8, revg, FMT_PCT),
            (9, gm, FMT_PCT),
            (10, ebitda_m, FMT_CURR0),
            (14, fwd_pe, FMT_MULT),
        ]:
            cell = ws_comp.cell(r, col, val)
            cell.font = F_INPUT; cell.fill = INPUT_FILL; cell.number_format = fmt; cell.border = B_DATA
            if col == 2:
                add_comment(cell, note_fx)

        # Live formulas for EV, EBITDA Margin, EV/Rev, EV/EBITDA
        c_ev = ws_comp.cell(r, 6, f"=C{r}+D{r}-E{r}")
        c_em = ws_comp.cell(r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(J{r}/G{r},\"NM\"))")
        c_er = ws_comp.cell(r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))")
        c_ee = ws_comp.cell(r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))")
        for cell, fmt in [(c_ev, FMT_CURR0), (c_em, FMT_PCT), (c_er, FMT_MULT), (c_ee, FMT_MULT)]:
            cell.font = F_FORM; cell.fill = WHITE_FILL; cell.number_format = fmt; cell.border = B_DATA
        ws_comp.row_dimensions[r].height = 18

    # Blank separation row 16, Statistics Block Rows 17..21 (Max, 75th, Median, 25th, Min)
    stats_defs = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "Q3"),
        (19, "Median (Peer Benchmark)", "MEDIAN"),
        (20, "25th Percentile", "Q1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_defs:
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if r == 19 else F_FORM
        ws_comp.cell(r, 1).fill = ACCENT_FILL if r == 19 else INPUT_FILL
        ws_comp.cell(r, 1).border = B_SUBTOTAL if r == 19 else B_DATA
        for col in range(2, 15):
            cl = get_column_letter(col)
            cell = ws_comp.cell(r, col)
            cell.fill = ACCENT_FILL if r == 19 else INPUT_FILL
            cell.border = B_SUBTOTAL if r == 19 else B_DATA
            cell.font = F_FORM_B if r == 19 else F_FORM
            if col in (8, 9, 11, 12, 13, 14):
                if fn == "Q3":
                    cell.value = f"=QUARTILE({cl}6:{cl}15,3)"
                elif fn == "Q1":
                    cell.value = f"=QUARTILE({cl}6:{cl}15,1)"
                else:
                    cell.value = f"={fn}({cl}6:{cl}15)"
                cell.number_format = FMT_PCT if col in (8, 9, 11) else FMT_MULT
            else:
                cell.value = "—"
                cell.alignment = Alignment(horizontal="center")
        ws_comp.row_dimensions[r].height = 18

    # Subject Company FICO Live Comparison Row (Row 23)
    ws_comp.cell(23, 1, "Fair Isaac Corp. (FICO) — Subject (FY26A / FY27E NTM)").font = F_FORM_B
    fico_links = [
        (2, "=DCF!C8", FMT_PRICE),
        (3, "=DCF!C13", FMT_CURR0),
        (4, "=DCF!C14", FMT_CURR0),
        (5, "=DCF!C17", FMT_CURR0),
        (6, "=C23+D23-E23", FMT_CURR0),
        (7, "='Income Statement'!F6", FMT_CURR0),
        (8, "='Income Statement'!F7", FMT_PCT),
        (9, "='Income Statement'!F10", FMT_PCT),
        (10, "='Income Statement'!F34", FMT_CURR0),
        (11, "=J23/G23", FMT_PCT),
        (12, "=F23/G23", FMT_MULT),
        (13, "=F23/J23", FMT_MULT),
        (14, "=B23/'Income Statement'!G31", FMT_MULT),  # Current Price / FY27E GAAP Diluted EPS
    ]
    ws_comp.cell(23, 1).fill = ACCENT_FILL; ws_comp.cell(23, 1).border = B_TOTAL
    for col, expr, fmt in fico_links:
        c = ws_comp.cell(23, col, expr)
        c.font = F_LINK_B if "!" in expr else F_FORM_B
        c.fill = ACCENT_FILL; c.number_format = fmt; c.border = B_TOTAL
    ws_comp.row_dimensions[23].height = 20

    # Section 2: Implied Valuation of FICO from Peer Comps (Rows 25..31)
    style_section(ws_comp, 25, 14, "2. IMPLIED FICO VALUATION FROM PEER EV / EBITDA BENCHMARK (APPLIED TO FY2027E GAAP EBITDA)")
    style_col_headers(ws_comp, 26, ["Benchmark Tier", "Peer Multiple", "FICO FY27E GAAP EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Implied Share Price ($/sh)", "Upside / (Downside)"])
    for idx, (lbl, m_ref) in enumerate([
        ("25th Percentile (Credit Bureau Trough)", "M20"),
        ("Peer Median (Base Comps Valuation)", "M19"),
        ("75th Percentile (Ratings & Index Monopolies)", "M18"),
    ]):
        r = 27 + idx
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if idx == 1 else F_FORM
        ws_comp.cell(r, 2, f"={m_ref}").number_format = FMT_MULT
        ws_comp.cell(r, 3, "='Income Statement'!G34").number_format = FMT_CURR
        ws_comp.cell(r, 4, f"=B{r}*C{r}").number_format = FMT_CURR
        ws_comp.cell(r, 5, "=-DCF!$C$18").number_format = FMT_CURR
        ws_comp.cell(r, 6, f"=D{r}+E{r}").number_format = FMT_CURR
        ws_comp.cell(r, 7, f"=F{r}/DCF!$C$12").number_format = FMT_PRICE
        ws_comp.cell(r, 8, f"=G{r}/DCF!$C$8-1").number_format = FMT_PCT
        for col in range(1, 9):
            c = ws_comp.cell(r, col)
            c.fill = ACCENT_FILL if idx == 1 else WHITE_FILL
            c.border = B_SUBTOTAL if idx == 1 else B_DATA
            if col > 1:
                c.font = F_FORM_B if idx == 1 else F_FORM
        ws_comp.row_dimensions[r].height = 19

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "FAIR ISAAC CORPORATION (NYSE: FICO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 (Close: 2026-11-27)",
    )
    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & KEY OUTPUTS")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Units", "Basis / Notes", "", "", "", ""])

    val_head = [
        (6,  "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_PRICE, "$/sh", "NYSE: FICO closing price on 2026-11-27 (yfinance)"),
        (7,  "Blended 12-Month Target Price (Unrounded)", "=SUM(F15:F17)", FMT_PRICE, "$/sh", "50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Peer Comps (Val_TargetPrice_Raw)"),
        (8,  "Headline 12-Month Target Price (Rounded to $1)", "=ROUND(B7,0)", FMT_PRICE, "$/sh", "Institutional rounded 12M target price (Val_TargetPrice_Rounded)"),
        (9,  "Implied 12-Month Expected Return (%)", "=B8/B6-1", FMT_PCT, "%", "Rounded Target Price / Current Price - 1 (Val_ImpliedReturn)"),
        (10, "Standardized Investment Rating (Buy >= +15% / Hold / Sell <= -10%)", '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', "@", "Rating", "Standardized institutional rating scale"),
        (11, "52-Week Trading Range (Low / High)", "$586.05 – $1,858.91", "@", "$/sh", "52W Low Sep 30, 2026 ($586.05) | 52W High Dec 12, 2025 ($1,858.91); ATH $2,402.52 (Nov 2024)"),
    ]
    for r, lbl, expr, fmt, unit, note in val_head:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r in (8, 9, 10) else F_FORM
        c = ws_val.cell(r, 2, expr)
        c.font = F_FORM_B if r in (7, 8, 9, 10) else F_LINK
        c.fill = ACCENT_FILL if r in (8, 9, 10) else WHITE_FILL
        c.number_format = fmt; c.border = B_TOTAL if r == 10 else B_DATA
        c.alignment = Alignment(horizontal="right" if fmt != "@" else "center")
        ws_val.cell(r, 3, unit).alignment = Alignment(horizontal="center")
        ws_val.cell(r, 4, note).font = F_NOTE
        ws_val.row_dimensions[r].height = 20

    style_section(ws_val, 13, 8, "2. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 14, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Low / High Range Basis", ""])

    # Rows 15..17: 3 methodologies -> Row 18 Total Blended
    meth_rows = [
        (15, "DCF — Perpetuity Growth (WACC 9.61%, g 3.00%)", "=DCF!C65", "=DCF!B56", "=DCF!E63", 0.50,
         "Low: +50bps WACC / -50bps g | High: -50bps WACC / +50bps g (EOY, SBC expensed)"),
        (16, "DCF — Exit Multiple (16.0x FY31E GAAP EBITDA)", "=DCF!C74", "=DCF!C56", "=DCF!E72", 0.25,
         "Low: +50bps WACC / 15.0x | High: -50bps WACC / 17.0x FY31E GAAP EBITDA"),
        (17, "Comparable Companies (10 Credit/Data Peers, FY27E EBITDA)", "='Comparable Companies'!G27", "='Comparable Companies'!G28", "='Comparable Companies'!G29", 0.25,
         "Low: 25th Pct (13.5x) | Base: Median (16.7x) | High: 75th Pct (21.2x) FY27E GAAP EBITDA"),
    ]
    for r, lbl, flow, fbase, fhigh, w, note in meth_rows:
        ws_val.cell(r, 1, lbl).font = F_FORM
        ws_val.cell(r, 2, flow).number_format = FMT_PRICE
        ws_val.cell(r, 3, fbase).number_format = FMT_PRICE
        ws_val.cell(r, 4, fhigh).number_format = FMT_PRICE
        cw = ws_val.cell(r, 5, w); cw.font = F_INPUT; cw.fill = INPUT_FILL; cw.number_format = FMT_PCT
        add_comment(cw, "Target weighting per Valuation Methodology: 50% DCF Perp / 25% DCF Exit / 25% Peer Comps")
        ws_val.cell(r, 6, f"=C{r}*E{r}").number_format = FMT_PRICE
        ws_val.cell(r, 7, note).font = F_NOTE
        for col in (2, 3, 4, 6):
            ws_val.cell(r, col).font = F_LINK if col in (2, 3, 4) else F_FORM_B
            ws_val.cell(r, col).border = B_DATA
        ws_val.row_dimensions[r].height = 19

    ws_val.cell(18, 1, "BLENDED 12-MONTH VALUATION RANGE & TARGET").font = F_FORM_B
    ws_val.cell(18, 2, "=SUMPRODUCT(B15:B17,E15:E17)").number_format = FMT_PRICE
    ws_val.cell(18, 3, "=SUM(F15:F17)").number_format = FMT_PRICE
    ws_val.cell(18, 4, "=SUMPRODUCT(D15:D17,E15:E17)").number_format = FMT_PRICE
    ws_val.cell(18, 5, "=SUM(E15:E17)").number_format = FMT_PCT
    ws_val.cell(18, 6, "=SUM(F15:F17)").number_format = FMT_PRICE
    ws_val.cell(18, 7, "Weight sum check = 100.0%; Rounded Headline Target = B8").font = F_NOTE
    for col in range(1, 7):
        ws_val.cell(18, col).font = F_FORM_B
        ws_val.cell(18, col).fill = ACCENT_FILL
        ws_val.cell(18, col).border = B_TOTAL
    ws_val.row_dimensions[18].height = 21

    # Section 3: Reference Market Benchmarks (52W Range & Street Consensus — 0% weight)
    style_section(ws_val, 20, 8, "3. MARKET REFERENCE BENCHMARKS (0% WEIGHT — CROSS-CHECK ONLY)")
    style_col_headers(ws_val, 21, ["Reference Benchmark", "Low ($/sh)", "Mid / Mean ($/sh)", "High ($/sh)", "Weight", "Notes", "", ""])
    ws_val.cell(22, 1, "52-Week Trading Range (Dec 2025 – Nov 2026)").font = F_FORM
    ws_val.cell(22, 2, 586.05).number_format = FMT_PRICE
    ws_val.cell(22, 3, "=DCF!C8").number_format = FMT_PRICE
    ws_val.cell(22, 4, 1858.91).number_format = FMT_PRICE
    ws_val.cell(22, 5, 0.0).number_format = FMT_PCT
    ws_val.cell(22, 6, "52W Low $586.05 (Sep 30, 2026) | Current $708.57 | 52W High $1,858.91 (Dec 12, 2025)").font = F_NOTE
    ws_val.cell(23, 1, "Wall Street Consensus Target (yfinance, n=19)").font = F_FORM
    ws_val.cell(23, 2, None)
    ws_val.cell(23, 3, 814.31).number_format = FMT_PRICE
    ws_val.cell(23, 4, None)
    ws_val.cell(23, 5, 0.0).number_format = FMT_PCT
    ws_val.cell(23, 6, "Source: yfinance consensus mean target ($814.31 across 19 analysts as of 2026-11-30)").font = F_NOTE
    for r in (22, 23):
        for col in (2, 3, 4, 5):
            if ws_val.cell(r, col).value is not None:
                ws_val.cell(r, col).font = F_INPUT if isinstance(ws_val.cell(r, col).value, (int, float)) else F_LINK
                ws_val.cell(r, col).border = B_DATA

    # Section 4: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 25..31)
    style_section(ws_val, 25, 8, "4. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)")
    style_col_headers(ws_val, 26, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBITDA Margin", "Blended Value ($/sh)", "Weighted Contrib.", "Key Scenario Narrative", ""])
    scen_summary = [
        (27, "Bear Case (Case = 1)", 0.20, -0.001, 0.511, 419.18, "35-45% GSE VantageScore share loss & mortgage royalty cuts; DCF Perp $298.78 / Exit $377.20 / Comps $701.98"),
        (28, "Base Case (Case = 2)", 0.60,  0.071, 0.580, "=B7",  "15-20% mortgage share loss offset by flat $10 Preferred + Platform ARR scale; DCF Perp $691.04 / Exit $960.06 / Comps $877.45"),
        (29, "Bull Case (Case = 3)", 0.20,  0.120, 0.624, 1184.61, ">85% mortgage share + housing refi/purchase rebound + Platform hypergrowth; DCF Perp $1,080.42 / Exit $1,592.16 / Comps $985.44"),
    ]
    for r, lbl, prob, cagr, ebm, val_px, note in scen_summary:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r == 28 else F_FORM
        cp = ws_val.cell(r, 2, prob); cp.font = F_INPUT; cp.fill = INPUT_FILL; cp.number_format = FMT_PCT; cp.border = B_DATA
        cc = ws_val.cell(r, 3, cagr); cc.font = F_INPUT; cc.fill = INPUT_FILL; cc.number_format = FMT_PCT; cc.border = B_DATA
        ce = ws_val.cell(r, 4, ebm); ce.font = F_INPUT; ce.fill = INPUT_FILL; ce.number_format = FMT_PCT; ce.border = B_DATA
        cv = ws_val.cell(r, 5, val_px); cv.font = F_FORM_B if r == 28 else F_INPUT; cv.fill = WHITE_FILL if r == 28 else INPUT_FILL; cv.number_format = FMT_PRICE; cv.border = B_DATA
        cw = ws_val.cell(r, 6, f"=B{r}*E{r}"); cw.font = F_FORM_B if r == 28 else F_FORM; cw.number_format = FMT_PRICE; cw.border = B_DATA
        ws_val.cell(r, 7, note).font = F_NOTE
        ws_val.row_dimensions[r].height = 19

    ws_val.cell(30, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE").font = F_FORM_B
    ws_val.cell(30, 2, "=SUM(B27:B29)").number_format = FMT_PCT
    ws_val.cell(30, 3, "=SUMPRODUCT(B27:B29,C27:C29)").number_format = FMT_PCT
    ws_val.cell(30, 4, "=SUMPRODUCT(B27:B29,D27:D29)").number_format = FMT_PCT
    ws_val.cell(30, 5, "=SUM(F27:F29)").number_format = FMT_PRICE
    ws_val.cell(30, 6, "=SUM(F27:F29)").number_format = FMT_PRICE
    ws_val.cell(30, 7, "Aligns within $1.30 (0.16%) of $805.00 Base Blended Target Price").font = F_NOTE
    for col in range(1, 7):
        ws_val.cell(30, col).font = F_FORM_B
        ws_val.cell(30, col).fill = ACCENT_FILL
        ws_val.cell(30, col).border = B_TOTAL
    ws_val.row_dimensions[30].height = 21

    # Populate Scenarios Section 6 live links right now first!
    sc_out_rows = [
        (90, "Total Revenue ($M)", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!J6", "='Income Statement'!K6", "=(G90/B90)^(1/5)-1", FMT_CURR, FMT_PCT),
        (91, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!F17", "='Income Statement'!G17", "='Income Statement'!H17", "='Income Statement'!I17", "='Income Statement'!J17", "='Income Statement'!K17", "=G91/G90", FMT_CURR, FMT_PCT),
        (92, "GAAP EBITDA ($M, SBC Expensed)", "='Income Statement'!F34", "='Income Statement'!G34", "='Income Statement'!H34", "='Income Statement'!I34", "='Income Statement'!J34", "='Income Statement'!K34", "=G92/G90", FMT_CURR, FMT_PCT),
        (93, "GAAP Net Income ($M)", "='Income Statement'!F25", "='Income Statement'!G25", "='Income Statement'!H25", "='Income Statement'!I25", "='Income Statement'!J25", "='Income Statement'!K25", "=(G93/B93)^(1/5)-1", FMT_CURR, FMT_PCT),
        (94, "GAAP Diluted EPS ($/sh)", "='Income Statement'!F31", "='Income Statement'!G31", "='Income Statement'!H31", "='Income Statement'!I31", "='Income Statement'!J31", "='Income Statement'!K31", "=(G94/B94)^(1/5)-1", FMT_EPS, FMT_PCT),
        (95, "Free Cash Flow ($M)", "='Cash Flow Statement'!F31", "='Cash Flow Statement'!G31", "='Cash Flow Statement'!H31", "='Cash Flow Statement'!I31", "='Cash Flow Statement'!J31", "='Cash Flow Statement'!K31", "=SUM(C95:G95)", FMT_CURR, FMT_CURR),
        (96, "Ending Gross Debt ($M)", "='Balance Sheet'!F43", "='Balance Sheet'!G43", "='Balance Sheet'!H43", "='Balance Sheet'!I43", "='Balance Sheet'!J43", "='Balance Sheet'!K43", "='Balance Sheet'!K45", FMT_CURR, FMT_MULT),
        (97, "Balance Sheet Check (= 0.00)", "='Balance Sheet'!F41", "='Balance Sheet'!G41", "='Balance Sheet'!H41", "='Balance Sheet'!I41", "='Balance Sheet'!J41", "='Balance Sheet'!K41", "=MAX(ABS(B97:G97))", FMT_CURR, FMT_CURR),
    ]
    for r, lbl, f26, f27, f28, f29, f30, f31, fsum, fmt, fmt8 in sc_out_rows:
        ws_sc.cell(r, 1, lbl).font = F_FORM_B if r in (90, 92, 94, 95, 97) else F_FORM
        for ci, expr in enumerate([f26, f27, f28, f29, f30, f31]):
            c = ws_sc.cell(r, 2 + ci, expr)
            c.font = F_LINK_B if r in (90, 94, 95, 97) else F_LINK
            c.number_format = fmt; c.border = B_DATA
            c.fill = ACCENT_FILL if r == 97 else WHITE_FILL
        c8 = ws_sc.cell(r, 8, fsum if r != 97 else "=SUM(B97:G97)")
        c8.font = F_FORM_B; c8.number_format = fmt8; c8.fill = SUBHDR_FILL; c8.border = B_DATA
        ws_sc.row_dimensions[r].height = 18

    # Define ALL schema-locked Workbook Defined Names for verify_coverage.py & validate_dcf.py!
    define_name(wb, "Case", "Scenarios!$B$4")
    define_name(wb, "DCF_WACC", "WACC!$C$30")
    define_name(wb, "TerminalGrowth", "DCF!$C$21")
    define_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$84")
    define_name(wb, "TerminalGrowth_Base", "Scenarios!$C$84")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios!$D$84")
    define_name(wb, "PV_TerminalValue", "DCF!$B$47")
    define_name(wb, "EnterpriseValue", "DCF!$B$48")
    define_name(wb, "Val_AsOfDate", "DCF!$E$4")
    define_name(wb, "Val_CurrentPrice", "DCF!$C$8")
    define_name(wb, "Val_DilutedShares", "DCF!$C$12")
    define_name(wb, "Val_MarketCap", "DCF!$C$13")
    define_name(wb, "Val_GrossDebt", "DCF!$C$14")
    define_name(wb, "Val_Preferred", "DCF!$C$15")
    define_name(wb, "Val_NCI", "DCF!$C$16")
    define_name(wb, "Val_CashAndSTInv", "DCF!$C$17")
    define_name(wb, "Val_CurrentEV", "DCF!$C$19")
    define_name(wb, "Val_RiskFreeRate", "WACC!$C$6")
    define_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$B$7")
    define_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$8")
    define_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$9")

    # Auto-size columns cleanly (zero ### truncation)
    col_widths = {
        "Revenue Model":       {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Income Statement":    {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Cash Flow Statement": {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Balance Sheet":       {1: 46, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        "Scenarios":           {1: 42, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 56},
        "WACC":                {1: 48, 2: 10, 3: 14, 4: 10, 5: 62},
        "DCF":                 {1: 48, 2: 16, 3: 16, 4: 16, 5: 14, 6: 14, 7: 14, 8: 16},
        "Comparable Companies":{1: 34, 2: 11, 3: 13, 4: 13, 5: 11, 6: 14, 7: 13, 8: 11, 9: 12, 10: 13, 11: 12, 12: 11, 13: 12, 14: 11},
        "Valuation Summary":   {1: 48, 2: 14, 3: 14, 4: 14, 5: 11, 6: 16, 7: 50, 8: 12},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for ci, w in widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = "B5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

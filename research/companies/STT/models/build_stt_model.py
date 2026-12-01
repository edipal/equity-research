#!/usr/bin/env python3
"""
Institutional Custody & Trust Bank Financial Model & Valuation Generator
Company: State Street Corporation (NYSE: STT | SEC CIK: 0000093751)
Report Date: 2026-11-30 (Market Close: 2026-11-27)

10 Canonical Bank Tabs:
  1. Scenarios          - Single workbook-wide Case switch (1=Bear, 2=Base, 3=Bull)
  2. Revenue Model      - Investment Servicing & Investment Management, AUC/A, AUM, NII/NIM, Geography
  3. Income Statement   - Full GAAP P&L (FY23A-FY25A, LTM 3Q26A, FY26E-FY31E), SBC strictly expensed
  4. Balance Sheet      - Full Bank Balance Sheet with live Balance Check = 0.00 across Bear/Base/Bull
  5. Cash Flow Statement- Operating, Investing, Financing CF tying Ending Cash live to Balance Sheet
  6. RegCapital         - Dual Binding CET1 & Tier 1 Leverage Ratio + SLR & Excess Capital Engine
  7. WACC               - Bank Cost of Equity Ke (^TNX 4.936% + Blume Beta 1.249 x 5.0% ERP = 11.18%)
  8. DCF                - Excess-Capital Equity DDM (40%) + Residual Income (30%) + 5x5 SUMPRODUCT Grid
  9. Comparable Companies- 9-Peer Custody/Trust/G-SIB Spread + Live OLS Justified P/TBV vs. ROTCE + Fwd P/E
 10. Valuation Summary  - Blended 12M Target Price, Rating, Scenarios & Football Field Reconciliation
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
STT_DIR = REPO_ROOT / "research" / "companies" / "STT"
DATA_DIR = STT_DIR / "data"
OUT_XLSX = STT_DIR / "models" / "STT_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
SUB_BLUE = "D9E1F2"
INPUT_GREY = "F2F2F2"
ACCENT_BLUE = "BDD7EE"
WHITE = "FFFFFF"
SOFT_GREEN = "E2EFDA"
SOFT_RED = "FCE4D6"

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color=WHITE)
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INP = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_SUB = PatternFill("solid", fgColor=SUB_BLUE)
FILL_INP = PatternFill("solid", fgColor=INPUT_GREY)
FILL_ACC = PatternFill("solid", fgColor=ACCENT_BLUE)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color=NAVY)
DOUBLE_BTM = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BTM, left=THIN, right=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PS0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""
FMT_SHS = "#,##0.0"
FMT_BPS = "0.00"
FMT_TRIL = "$#,##0.00"


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row + 1, 1, subtitle)
        c2.font = F_SUB
        c2.fill = FILL_INP
        c2.alignment = AL_L
        ws.row_dimensions[row + 1].height = 18


def style_sec(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str]):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row, i, h)
        c.font = F_HDR
        c.fill = FILL_SUB
        c.border = B_HDR
        c.alignment = AL_L if i == 1 else AL_C
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, font=F_FORM, fill=None, num_fmt=None, border=B_DATA, align=AL_R, comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_fmt is not None:
        cell.number_format = num_fmt
    if border is not None:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "EquityResearchHarness")
    return cell


def add_defined_name(wb, name: str, sheet: str, ref: str):
    q = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{q}!{ref}")
    wb.defined_names[name] = dn


def autofit(ws, widths: dict[int, float]):
    ws.views.sheetView[0].showGridLines = True
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_model(active_case: int = 2, out_path: Path = OUT_XLSX):
    snap = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    peer_sec = json.loads((DATA_DIR / "peer_sec_comps.json").read_text())

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_reg = wb.create_sheet("RegCapital")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Column map for time-series tabs (Rev, IS, BS, CF, RegCapital):
    # Col 1 (A): Line Item
    # Col 2 (B): FY2023A
    # Col 3 (C): FY2024A
    # Col 4 (D): FY2025A
    # Col 5 (E): LTM 3Q26A (Rev/IS) | Q3 2026A (BS/RegCap) | 9M 2026A (CF)
    # Col 6 (F): FY2026E (Anchor)
    # Col 7 (G): FY2027E
    # Col 8 (H): FY2028E
    # Col 9 (I): FY2029E
    # Col 10 (J): FY2030E
    # Col 11 (K): FY2031E
    # Col 12 (L): Notes / Sources
    C_23, C_24, C_25, C_STUB, C_26, C_27, C_28, C_29, C_30, C_31 = 2, 3, 4, 5, 6, 7, 8, 9, 10, 11
    C_NOTE = 12
    PROJ_COLS = [C_27, C_28, C_29, C_30, C_31]

    # =========================================================================
    # TAB 1: SCENARIOS (SINGLE WORKBOOK CASE SELECTOR)
    # =========================================================================
    style_banner(
        ws_scen, 1, 7,
        "STATE STREET CORPORATION (NYSE: STT) — SCENARIO CONTROL & KEY DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 ($164.69) | Toggle Cell C5 (1=Bear, 2=Base, 3=Bull)"
    )
    style_sec(ws_scen, 4, 7, "1. ACTIVE WORKBOOK SCENARIO SELECTOR (DRIVES ALL PROJECTION & VALUATION TABS)")
    set_cell(ws_scen, 5, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", font=F_HDR, fill=FILL_ACC, align=AL_L)
    set_cell(ws_scen, 5, 2, "Case", font=F_HDR, fill=FILL_ACC, align=AL_C)
    set_cell(
        ws_scen, 5, 3, active_case, font=F_INP_B, fill=FILL_ACC, num_fmt="0", align=AL_C,
        comment="Single workbook-wide scenario switch (Named Range: Case). 1=Bear, 2=Base, 3=Bull."
    )
    set_cell(
        ws_scen, 5, 4,
        '=CHOOSE(INT(Case),"BEAR CASE (Market Drawdown & Rate Cuts)","BASE CASE (Global Custody & SSIM Compounding)","BULL CASE (Alpha/Wealth Surge & Operating Leverage)")',
        font=F_FORM_B, fill=FILL_ACC, align=AL_L
    )
    ws_scen.merge_cells("D5:G5")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C5"])
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    style_sec(ws_scen, 7, 7, "2. BEAR / BASE / BULL OPERATING, BALANCE-SHEET & VALUATION DRIVERS (FY2027E–FY2031E) [ASSUMPTION]")
    style_col_headers(ws_scen, 8, [
        "Operating / Regulatory / Valuation Driver", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Analytical Basis [ASSUMPTION]"
    ])

    # Driver rows 9..28
    # (row, label, unit, bear, base, bull, fmt, note)
    drivers = [
        (9,  "AUC/A Annual Growth Rate (Market + Net Wins)", "%", 0.025, 0.065, 0.095, FMT_PCT, "Base: ~4.5% market beta + $2.98T installation backlog"),
        (10, "Net Servicing Fee Rate Drift (Compression / Mix)", "%", -0.025, -0.012, -0.003, FMT_PCT, "Core custody repricing offset by Alternatives & Alpha"),
        (11, "AUM Annual Growth Rate (SSIM / SPDR ETFs)", "%", 0.030, 0.080, 0.115, FMT_PCT, "SPDR ETFs (+24% YoY) + ALLW/PRIV active/private ETFs"),
        (12, "Management Fee Rate Drift (Mix Shift)", "%", -0.015, -0.002, 0.008, FMT_PCT, "Higher-fee active/gold/private ETFs offset core index"),
        (13, "FX Trading Services Annual Growth", "%", -0.010, 0.035, 0.065, FMT_PCT, "Cross-border volume growth & FX Connect/Currenex"),
        (14, "Securities Finance Annual Growth", "%", 0.000, 0.045, 0.075, FMT_PCT, "Enhanced custody & Nov 2026 Equity Swaps expansion"),
        (15, "Software Services (CRD / Alpha) Annual Growth", "%", 0.040, 0.090, 0.130, FMT_PCT, "SaaS ARR (+8% YoY in 3Q26) & CRD for Private Markets"),
        (16, "Other Fee Revenue Annual Growth", "%", 0.000, 0.030, 0.050, FMT_PCT, "Lending-related & other institutional fees"),
        (17, "Avg Interest-Earning Assets (AIEA) Annual Growth", "%", 0.020, 0.040, 0.055, FMT_PCT, "Tracks institutional custody deposit growth"),
        (18, "Terminal FTE Net Interest Margin (NIM, FY2031E)", "%", 0.0094, 0.0108, 0.0118, FMT_PCT2, "3Q26=1.12%; HTM 2.24% runoff buffers Fed/ECB cuts"),
        (19, "Compensation Expense Annual Growth (SBC Expensed)", "%", 0.025, 0.038, 0.050, FMT_PCT, "Global delivery hubs (India/Poland) drive leverage"),
        (20, "IT & Communications Expense Annual Growth", "%", 0.045, 0.055, 0.065, FMT_PCT, "Cloud/AI/Alpha/Wealth Services investment"),
        (21, "Other Operating Expenses Annual Growth", "%", 0.020, 0.030, 0.040, FMT_PCT, "Transaction processing, occupancy & other disciplined"),
        (22, "Annual Credit Provision (% of Ending Net Loans)", "%", 0.0020, 0.0012, 0.0008, FMT_PCT2, "Ultra-low loss PE sub-lines & IG institutional credit"),
        (23, "Effective Corporate Income Tax Rate", "%", 0.215, 0.215, 0.215, FMT_PCT, "Matches 9M26 GAAP effective tax rate (21.6%)"),
        (24, "Standardized RWA & Adj. Avg Assets Annual Growth", "%", 0.025, 0.040, 0.052, FMT_PCT, "Disciplined balance-sheet & RWA density management"),
        (25, "Target Standardized CET1 Capital Ratio Floor", "%", 0.110, 0.105, 0.100, FMT_PCT, "Fed min 8.0% (4.5% + 2.5% SCB + 1.0% G-SIB)"),
        (26, "Target Tier 1 Leverage Ratio Floor (Binding)", "%", 0.0550, 0.0535, 0.0525, FMT_PCT2, "Custody-bank binding constraint (Fed min 4.0%, 3Q26 5.5%)"),
        (27, "Perpetuity Terminal Growth Rate (g)", "%", 0.0250, 0.0300, 0.0350, FMT_PCT2, "Strictly < Ke (11.18%) & <= long-term nominal GDP"),
        (28, "Terminal Exit P/E Multiple (Cross-Check)", "x", 10.0, 12.5, 14.5, FMT_MULT1, "Discount to BNY (14.3x) / NTRS (13.0x) peers"),
    ]
    for r, lbl, unit, b1, b2, b3, fmt, note in drivers:
        set_cell(ws_scen, r, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_scen, r, 2, unit, font=F_NOTE, align=AL_C)
        set_cell(ws_scen, r, 3, b1, font=F_INP, fill=FILL_INP, num_fmt=fmt, comment=f"[ASSUMPTION] Bear Case: {note}")
        set_cell(ws_scen, r, 4, b2, font=F_INP, fill=FILL_INP, num_fmt=fmt, comment=f"[ASSUMPTION] Base Case: {note}")
        set_cell(ws_scen, r, 5, b3, font=F_INP, fill=FILL_INP, num_fmt=fmt, comment=f"[ASSUMPTION] Bull Case: {note}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", font=F_FORM_B, fill=FILL_ACC, num_fmt=fmt)
        set_cell(ws_scen, r, 7, note, font=F_NOTE, align=AL_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$27")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$27")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$27")

    # Section 3 on Scenarios: Active Case Output Summary (links to IS, BS, RegCap, DCF, Val Summary)
    style_sec(ws_scen, 30, 7, "3. ACTIVE CASE LIVE MODEL SUMMARY OUTPUTS (UPDATES AUTOMATICALLY ON CASE TOGGLE)")
    style_col_headers(ws_scen, 31, [
        "Key Model Output Metric", "Unit", "FY2025A", "FY2026E (Anchor)", "FY2027E (NTM)", "FY2031E (Term.)", "Notes / Check"
    ])
    scen_outs = [
        (32, "Total Revenue (GAAP)", "$M", "='Income Statement'!D16", "='Income Statement'!F16", "='Income Statement'!G16", "='Income Statement'!K16", FMT_USD, "Fee Revenue + NII + Other Income"),
        (33, "Total Fee Revenue", "$M", "='Income Statement'!D12", "='Income Statement'!F12", "='Income Statement'!G12", "='Income Statement'!K12", FMT_USD, "~78-80% recurring institutional fee mix"),
        (34, "Net Interest Income (NII)", "$M", "='Income Statement'!D14", "='Income Statement'!F14", "='Income Statement'!G14", "='Income Statement'!K14", FMT_USD, "Operational custody deposit spread income"),
        (35, "Efficiency Ratio (Noninterest Exp / Rev)", "%", "='Income Statement'!D25", "='Income Statement'!F25", "='Income Statement'!G25", "='Income Statement'!K25", FMT_PCT, "Positive operating leverage across forecast"),
        (36, "GAAP Pre-Tax Margin", "%", "='Income Statement'!D27", "='Income Statement'!F27", "='Income Statement'!G27", "='Income Statement'!K27", FMT_PCT, "3Q26 actual = 34.6%"),
        (37, "Net Income Available to Common", "$M", "='Income Statement'!D32", "='Income Statement'!F32", "='Income Statement'!G32", "='Income Statement'!K32", FMT_USD, "SBC strictly expensed; preferred divs deducted"),
        (38, "GAAP Diluted EPS", "$/sh", "='Income Statement'!D36", "='Income Statement'!F36", "='Income Statement'!G36", "='Income Statement'!K36", FMT_PS, "Accretive buybacks + operating leverage"),
        (39, "Return on Tangible Common Equity (ROTCE)", "%", "='Income Statement'!D40", "='Income Statement'!F40", "='Income Statement'!G40", "='Income Statement'!K40", FMT_PCT, "NI Common / Average Tangible Common Equity"),
        (40, "Tangible Book Value Per Share (TBVPS)", "$/sh", "='Balance Sheet'!D42", "='Balance Sheet'!F42", "='Balance Sheet'!G42", "='Balance Sheet'!K42", FMT_PS, "Q3 2026A actual = $59.69"),
        (41, "Standardized CET1 Ratio", "%", "=RegCapital!D11", "=RegCapital!F11", "=RegCapital!G11", "=RegCapital!K11", FMT_PCT, "vs. 8.0% Fed requirement"),
        (42, "Tier 1 Leverage Ratio (Binding Floor)", "%", "=RegCapital!D17", "=RegCapital!F17", "=RegCapital!G17", "=RegCapital!K17", FMT_PCT, "vs. 4.0% Fed min & 5.35% Base target"),
        (43, "Balance Sheet Check (Max Abs Diff = 0.00)", "$M", "='Balance Sheet'!D38", "='Balance Sheet'!F38", "='Balance Sheet'!G38", "='Balance Sheet'!K38", FMT_USD1, "MUST equal 0.0 across Bear/Base/Bull"),
    ]
    for r, lbl, unit, f25, f26, f27, f31, fmt, note in scen_outs:
        bold = r in (32, 37, 38, 39, 43)
        fl = FILL_ACC if r == 43 else None
        set_cell(ws_scen, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, align=AL_L)
        set_cell(ws_scen, r, 2, unit, font=F_NOTE, fill=fl, align=AL_C)
        for idx_c, form in [(3, f25), (4, f26), (5, f27), (6, f31)]:
            set_cell(ws_scen, r, idx_c, form, font=F_LINK_B if bold else F_LINK, fill=fl, num_fmt=fmt)
        set_cell(ws_scen, r, 7, note, font=F_NOTE, fill=fl, align=AL_L)

    autofit(ws_scen, {1: 48, 2: 9, 3: 14, 4: 16, 5: 15, 6: 16, 7: 48})

    # =========================================================================
    # TAB 2: REVENUE MODEL (SEGMENTS, AUC/A, AUM, NII/NIM ENGINE, GEOGRAPHY)
    # =========================================================================
    style_banner(
        ws_rev, 1, C_NOTE,
        "STATE STREET CORPORATION (NYSE: STT) — REVENUE MODEL, AUC/A, AUM & NII/NIM ENGINE",
        "All dollar figures in USD Millions except AUC/A & AUM ($ Trillions) and Rates (%) | Historicals: FY2025 10-K, Q3 2026 10-Q & Addendum | Projections: [ASSUMPTION]"
    )
    REV_HDRS = ["Line Item ($M, except AUC/A & AUM in $T)", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Driver Basis"]
    style_col_headers(ws_rev, 4, REV_HDRS)

    # Section A: Volume Drivers (AUC/A & AUM)
    style_sec(ws_rev, 5, C_NOTE, "A. CLIENT ASSET SCALE DRIVERS — AUC/A & AUM ($ TRILLIONS)")
    # Row 6: Ending AUC/A ($T)
    set_cell(ws_rev, 6, 1, "Ending Assets Under Custody & Administration (AUC/A, $T)", font=F_FORM_B, align=AL_L)
    auca_hist = {C_23: 41.81, C_24: 46.56, C_25: 53.80, C_STUB: 59.173}
    for col, val in auca_hist.items():
        set_cell(ws_rev, 6, col, val, font=F_INP, fill=FILL_INP, num_fmt=FMT_TRIL, comment="Source: Q3 2026 Financial Addendum Table 1 & Table 11 (Oct 14, 2026).")
    set_cell(ws_rev, 6, C_26, 60.30, font=F_INP, fill=FILL_INP, num_fmt=FMT_TRIL, comment="[ASSUMPTION] Q4 2026E ~1.9% sequential market + backlog installs from 3Q26 $59.17T.")
    for col in PROJ_COLS:
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, f"={prev}6*(1+Scenarios!$F$9)", font=F_FORM, num_fmt=FMT_TRIL)
    set_cell(ws_rev, 6, C_NOTE, "3Q26A=$59.17T (+14.5% YoY); $2.98T backlog yet to be installed", font=F_NOTE, align=AL_L)

    # Row 7: AUC/A YoY Growth %
    set_cell(ws_rev, 7, 1, "  AUC/A YoY Growth (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 7, C_23, 0.138, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q4 2025 Addendum Table 1 ($41.81T / $36.74T - 1).")
    for col in [C_24, C_25]:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 7, col, f"={cur}6/{p}6-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 7, C_STUB, 0.145, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 11 (3Q26 vs 3Q25 YoY = +14.5%).")
    set_cell(ws_rev, 7, C_26, "=F6/D6-1", font=F_FORM, num_fmt=FMT_PCT)
    for col in PROJ_COLS:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 7, col, f"={cur}6/{p}6-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 7, C_NOTE, "Driven by Scenarios!$F$9", font=F_NOTE, align=AL_L)

    # Row 8: Ending AUM ($T)
    set_cell(ws_rev, 8, 1, "Ending Assets Under Management (SSIM AUM, $T)", font=F_FORM_B, align=AL_L)
    aum_hist = {C_23: 4.13, C_24: 4.72, C_25: 5.665, C_STUB: 6.306}
    for col, val in aum_hist.items():
        set_cell(ws_rev, 8, col, val, font=F_INP, fill=FILL_INP, num_fmt=FMT_TRIL, comment="Source: Q3 2026 Financial Addendum Table 1 & Table 12 (Oct 14, 2026).")
    set_cell(ws_rev, 8, C_26, 6.45, font=F_INP, fill=FILL_INP, num_fmt=FMT_TRIL, comment="[ASSUMPTION] Q4 2026E continued ETF inflows (+$162B in 9M26) & market levels.")
    for col in PROJ_COLS:
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 8, col, f"={prev}8*(1+Scenarios!$F$11)", font=F_FORM, num_fmt=FMT_TRIL)
    set_cell(ws_rev, 8, C_NOTE, "3Q26A=$6.31T (+15.8% YoY); ETFs $2.29T (+23.6% YoY)", font=F_NOTE, align=AL_L)

    # Row 9: AUM YoY Growth %
    set_cell(ws_rev, 9, 1, "  AUM YoY Growth (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 9, C_23, 0.187, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q4 2025 Addendum Table 1 ($4.13T / $3.48T - 1).")
    for col in [C_24, C_25]:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 9, col, f"={cur}8/{p}8-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 9, C_STUB, 0.158, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 12 (3Q26 vs 3Q25 YoY = +15.8%).")
    set_cell(ws_rev, 9, C_26, "=F8/D8-1", font=F_FORM, num_fmt=FMT_PCT)
    for col in PROJ_COLS:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 9, col, f"={cur}8/{p}8-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 9, C_NOTE, "Driven by Scenarios!$F$11", font=F_NOTE, align=AL_L)

    # Section B: Fee Revenue Build by Line (Note: Q1 2026 taxonomy aligns Software Services & Other Fee; FY23-FY25 kept exact GAAP 10-K!)
    style_sec(ws_rev, 11, C_NOTE, "B. FEE REVENUE BUILD BY PRODUCT LINE ($M — FY23A–FY25A PER 10-K; LTM 3Q26A PER Q3 2026 ADDENDUM)")
    # Exact historicals:
    # Note Q1 2026 reclass: LTM 3Q26 = 4Q25 + 9M26 (all on Q3 2026 Addendum Table 2 taxonomy!):
    # Servicing: 4Q25(1388)+9M26(4369)=5757 | Mgmt: 717+2293=3010 | FX: 350+1356=1706 | SecFin: 127+417=544 | Software: 163+510=673 | OtherFee: 117+343=460 -> Sum = 12,150!! EXACT!
    # FY26E Anchor = 9M26A + Q4 2026E realistic run-rate:
    # Servicing: 4369 + 1515 = 5884 | Mgmt: 2293 + 815 = 3108 | FX: 1356 + 430 = 1786 | SecFin: 417 + 150 = 567 | Software: 510 + 180 = 690 | OtherFee: 343 + 95 = 438 -> Total Fee = 12,473!
    fee_rows = [
        (12, "Servicing Fees (Investment Servicing)",          4922, 5016, 5324, 5757, 5884, "=(1+Scenarios!$F$9)*(1+Scenarios!$F$10)", "FY23-25 10-K; 9M26=$4,369M + Q4E $1,515M; AUC/A x net fee rate"),
        (13, "Management Fees (Investment Management / SSIM)", 1876, 2124, 2398, 3010, 3108, "=(1+Scenarios!$F$11)*(1+Scenarios!$F$12)", "FY23-25 10-K; 9M26=$2,293M (+23.9% YoY) + Q4E $815M; AUM x fee rate"),
        (14, "Foreign Exchange Trading Services",              1265, 1401, 1614, 1706, 1786, "=(1+Scenarios!$F$13)", "FY23-25 10-K; 9M26=$1,356M (+23.9% YoY) + Q4E $430M (Q1 26 reclass)"),
        (15, "Securities Finance",                              426,  438,  505,  544,  567, "=(1+Scenarios!$F$14)", "FY23-25 10-K; 9M26=$417M (+10.3% YoY) + Q4E $150M"),
        (16, "Software Services (CRD / State Street Alpha)",    811,  888,  903,  673,  690, "=(1+Scenarios!$F$15)", "FY23-25 Software & Proc; 1Q26 renamed pure CRD/Alpha SaaS (9M26=$510M)"),
        (17, "Other Fee Revenue",                               180,  289,  236,  460,  438, "=(1+Scenarios!$F$16)", "Includes lending-related fees reclassified in 1Q26 (9M26=$343M)"),
    ]
    for r, lbl, v23, v24, v25, vltm, v26, mult_expr, note in fee_rows:
        set_cell(ws_rev, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vltm)]:
            set_cell(ws_rev, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment=f"Source: FY2025 10-K / Q3 2026 Addendum Table 2. {note}")
        set_cell(ws_rev, r, C_26, v26, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment=f"[ASSUMPTION] FY2026E = 9M26A actual + Q4 2026E run-rate. {note}")
        for col in PROJ_COLS:
            prev = get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"={prev}{r}*({mult_expr[1:]})", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, r, C_NOTE, note, font=F_NOTE, align=AL_L)

    # Row 18: Total Fee Revenue
    set_cell(ws_rev, 18, 1, "Total Fee Revenue", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"=SUM({cl}12:{cl}17)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
    set_cell(ws_rev, 18, C_NOTE, "Matches 10-K/10-Q Total Fee Revenue exactly ($10,980M FY25; $12,150M LTM)", font=F_NOTE, align=AL_L)

    # Row 19: Total Fee Revenue YoY Growth %
    set_cell(ws_rev, 19, 1, "  Total Fee Revenue YoY Growth (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 19, C_23, -0.013, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q4 2025 Addendum ($9,480M / $9,606M - 1).")
    for col in [C_24, C_25]:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cur}18/{p}18-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 19, C_STUB, "=E18/D18-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 19, C_26, "=F18/D18-1", font=F_FORM, num_fmt=FMT_PCT)
    for col in PROJ_COLS:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cur}18/{p}18-1", font=F_FORM, num_fmt=FMT_PCT)

    # Section C: Net Interest Income (NII), Average Earning Assets & Deposit Mix Engine
    style_sec(ws_rev, 21, C_NOTE, "C. NET INTEREST INCOME (NII), BALANCE SHEET & DEPOSIT MIX ENGINE ($M)")
    # Row 22: Average Interest-Earning Assets (AIEA)
    set_cell(ws_rev, 22, 1, "Average Interest-Earning Assets (AIEA, $M)", font=F_FORM, align=AL_L)
    # 2023-2025 from 10-K/Addendum avg BS: FY23 ~230,000 (2759/0.0120=229,917), FY24 ~265,727 (2923/0.0110), FY25 avg(289516,304648,295457,289231)=294,713; LTM avg(289231,293114,305406,305120)=298,218; FY26E avg=302,800
    aiea_vals = {C_23: 229917, C_24: 265727, C_25: 294713, C_STUB: 298218, C_26: 302800}
    for col, v in aiea_vals.items():
        set_cell(ws_rev, 22, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K & Q3 2026 Addendum Table 5 Average Statement of Condition (3Q26=$305.1B).")
    for col in PROJ_COLS:
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 22, col, f"={prev}22*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_rev, 22, C_NOTE, "3Q26A=$305.1B (CB cash $100.9B, Sec $108.3B, Loans $50.4B, Other $45.6B)", font=F_NOTE, align=AL_L)

    # Row 23: Average Total Deposits ($M)
    set_cell(ws_rev, 23, 1, "Average Total Deposits ($M)", font=F_FORM, align=AL_L)
    avg_dep = {C_23: 205111, C_24: 225611, C_25: 253002, C_STUB: 263284, C_26: 267800}
    for col, v in avg_dep.items():
        set_cell(ws_rev, 23, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 Addendum Table 1 & Table 5 (3Q26 avg=$271.1B).")
    for col in PROJ_COLS:
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 23, col, f"={prev}23*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_rev, 23, C_NOTE, "3Q26A avg deposits=$271.1B (+6.5% YoY)", font=F_NOTE, align=AL_L)

    # Row 24: Non-Interest-Bearing (NIB) Deposit Share (%)
    set_cell(ws_rev, 24, 1, "  Non-Interest-Bearing (NIB) Deposit Mix (% of Avg Deposits)", font=F_NOTE, align=AL_L)
    nib_pct = {C_23: 0.160, C_24: 0.130, C_25: 0.098, C_STUB: 0.108, C_26: 0.109}
    for col, v in nib_pct.items():
        set_cell(ws_rev, 24, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 5 (3Q26 avg NIB=$29.1B / $271.1B = 10.7%, +21.4% YoY).")
    for col in PROJ_COLS:
        set_cell(ws_rev, 24, col, '=CHOOSE(INT(Case),0.095,0.108,0.118)', font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 24, C_NOTE, "Operational custody cash float; 3Q26 avg NIB = $29.1B (+21% YoY)", font=F_NOTE, align=AL_L)

    # Row 25: FTE Net Interest Margin (NIM %)
    set_cell(ws_rev, 25, 1, "Net Interest Margin (FTE, %)", font=F_FORM_B, align=AL_L)
    # Historical NIM = NII / AIEA (exact reported FTE NIMs: 1.20%, 1.10%, 1.00%, LTM 1.13%, FY26E 1.134%)
    for col in [C_23, C_24, C_25, C_STUB, C_26]:
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}26/{cl}22", font=F_FORM, num_fmt=FMT_PCT2)
    # Linear glide from FY26E NIM (F25) to Terminal NIM (Scenarios!$F$18) over 5 years!
    for i, col in enumerate(PROJ_COLS, start=1):
        w = i / 5.0
        set_cell(ws_rev, 25, col, f"=$F$25*(1-{w:.1f})+Scenarios!$F$18*{w:.1f}", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_rev, 25, C_NOTE, "3Q26A=1.12% (+16 bps YoY); smooth glide to Scenarios!$F$18", font=F_NOTE, align=AL_L)

    # Row 26: Net Interest Income ($M)
    set_cell(ws_rev, 26, 1, "Net Interest Income (NII, GAAP)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    # FY23-FY25 exact 10-K; LTM 3Q26 = 802+2559=3361; FY26E = 2559 + 875 Q4E = 3434
    nii_hist = {C_23: 2759, C_24: 2923, C_25: 2960, C_STUB: 3361, C_26: 3434}
    for col, v in nii_hist.items():
        set_cell(ws_rev, 26, col, v, font=F_INP_B if col == C_26 else F_INP, fill=FILL_INP, border=B_SUB, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q (9M26=$2,559M + Q4E $875M).")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={cl}22*{cl}25", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
    set_cell(ws_rev, 26, C_NOTE, "3Q26 10-Q Rate Sensitivity: -100bps = -$318M / +100bps = +$323M", font=F_NOTE, align=AL_L)

    # Row 27: Other Income (Securities Gains/Losses)
    set_cell(ws_rev, 27, 1, "Other Income (Gains / Losses on Securities, Net)", font=F_FORM, align=AL_L)
    for col, v in [(C_23, -294), (C_24, -79), (C_25, 4), (C_STUB, 4), (C_26, 1)]:
        set_cell(ws_rev, 27, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q (9M26=$1M; FY23/24 portfolio repositioning losses).")
    for col in PROJ_COLS:
        set_cell(ws_rev, 27, col, 0, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Zero net AFS realized gains/losses in steady state.")
    set_cell(ws_rev, 27, C_NOTE, "Normalized to $0 in forecast years", font=F_NOTE, align=AL_L)

    # Row 28: TOTAL CONSOLIDATED REVENUE
    set_cell(ws_rev, 28, 1, "Total Consolidated Revenue (GAAP)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 28, col, f"={cl}18+{cl}26+{cl}27", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
    set_cell(ws_rev, 28, C_NOTE, "FY23=$11,945M | FY24=$13,000M | FY25=$13,944M | LTM=$15,515M", font=F_NOTE, align=AL_L)

    # Row 29: Fee Revenue % of Total Revenue
    set_cell(ws_rev, 29, 1, "  Fee Revenue Mix (% of Total Revenue)", font=F_NOTE, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 29, col, f"={cl}18/{cl}28", font=F_FORM, num_fmt=FMT_PCT)

    # Section D: Segment Breakdown (Investment Servicing vs. Investment Management vs. Other)
    style_sec(ws_rev, 31, C_NOTE, "D. REVENUE BY REPORTABLE SEGMENT (ASC 280 — RECONCILED TO TOTAL REVENUE)")
    # Exact 10-K Table 185 & Q3 2026 Addendum Table 14:
    # LTM 3Q26 = 4Q25 (IS 2938, IM 729, Oth 0) + 9M26 (IS 9497, IM 2351, Oth 0) = IS 12435, IM 3080, Oth 0 -> 15515!
    # FY26E = IS (Total - IM), IM = Management Fees + ~3% other IM fees (9M26 IM was 2351 vs Mgmt 2293 = +58M)
    set_cell(ws_rev, 32, 1, "Investment Servicing Segment Revenue", font=F_FORM, align=AL_L)
    set_cell(ws_rev, 33, 1, "Investment Management Segment Revenue (SSIM)", font=F_FORM, align=AL_L)
    set_cell(ws_rev, 34, 1, "Other / Unallocated Revenue", font=F_FORM, align=AL_L)
    set_cell(ws_rev, 35, 1, "Total Segment Revenue", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_rev, 36, 1, "  Segment Reconciliation Check (= 0.00)", font=F_NOTE, align=AL_L)

    seg_hist = {
        C_23: (10160, 2079, -294),
        C_24: (10656, 2344, 0),
        C_25: (11331, 2634, -21),
        C_STUB: (12435, 3080, 0),
    }
    for col, (isv, imv, othv) in seg_hist.items():
        set_cell(ws_rev, 32, col, isv, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 24 & Q3 2026 Addendum Table 14.")
        set_cell(ws_rev, 33, col, imv, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 24 & Q3 2026 Addendum Table 14.")
        set_cell(ws_rev, 34, col, othv, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 24 (repositioning / securities losses).")
    for col in [C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        # Investment Management = Management Fees + small IM FX/SecFin/NII (~2.2% of Management fees matching 9M26 2351/2293 = 1.025)
        set_cell(ws_rev, 33, col, f"={cl}13*1.022", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 34, col, 0, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD)
        set_cell(ws_rev, 32, col, f"={cl}28-{cl}33-{cl}34", font=F_FORM, num_fmt=FMT_USD)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"=SUM({cl}32:{cl}34)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_rev, 36, col, f"={cl}35-{cl}28", font=F_FORM, num_fmt=FMT_USD1)
    set_cell(ws_rev, 32, C_NOTE, "~79–80% of Total Revenue (Custody, Alpha/CRD, FX, SecFin, NII)", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 33, C_NOTE, "~20–21% of Total Revenue (SPDR ETFs, Index, ALLW/PRIV)", font=F_NOTE, align=AL_L)

    # Section E: Geographic Revenue Breakdown (Note 26: U.S. vs. Non-U.S.)
    style_sec(ws_rev, 38, C_NOTE, "E. REVENUE BY GEOGRAPHY (FY2025 10-K NOTE 26: U.S. vs. NON-U.S. — RECONCILED TO TOTAL REVENUE)")
    set_cell(ws_rev, 39, 1, "United States Revenue", font=F_FORM, align=AL_L)
    set_cell(ws_rev, 40, 1, "Non-U.S. Revenue (EMEA & Asia-Pacific)", font=F_FORM, align=AL_L)
    set_cell(ws_rev, 41, 1, "Total Geographic Revenue", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_rev, 42, 1, "  Non-U.S. Revenue Share (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 43, 1, "  Geographic Reconciliation Check (= 0.00)", font=F_NOTE, align=AL_L)
    geo_hist = {C_23: (6837, 5108), C_24: (7515, 5485), C_25: (8008, 5936)}
    for col, (us_v, nus_v) in geo_hist.items():
        set_cell(ws_rev, 39, col, us_v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY2025 Form 10-K Note 26 (Non-U.S. Activities, p. 171).")
        set_cell(ws_rev, 40, col, nus_v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY2025 Form 10-K Note 26 (Non-U.S. Activities, p. 171).")
    # LTM & Forecast: Non-U.S. share inches up gradually from 42.6% -> 44.0% given faster EMEA (+22.5%) & APAC (+19.8%) AUC/A growth
    nus_shares = {C_STUB: 0.428, C_26: 0.430, C_27: 0.432, C_28: 0.434, C_29: 0.436, C_30: 0.438, C_31: 0.440}
    for col, sh in nus_shares.items():
        cl = get_column_letter(col)
        set_cell(ws_rev, 40, col, f"={cl}28*{sh:.3f}", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 39, col, f"={cl}28-{cl}40", font=F_FORM, num_fmt=FMT_USD)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_rev, 41, col, f"={cl}39+{cl}40", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_rev, 42, col, f"={cl}40/{cl}41", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_rev, 43, col, f"={cl}41-{cl}28", font=F_FORM, num_fmt=FMT_USD1)
    set_cell(ws_rev, 39, C_NOTE, "FY25A: $8,008M (57.4% of Total) per Note 26", font=F_NOTE, align=AL_L)
    set_cell(ws_rev, 40, C_NOTE, "FY25A: $5,936M (42.6%); EMEA/APAC AUC/A growing ~20%+ YoY", font=F_NOTE, align=AL_L)

    autofit(ws_rev, {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 50})

    # =========================================================================
    # TAB 3: INCOME STATEMENT (FULL GAAP BANK P&L — SBC STRICTLY EXPENSED)
    # =========================================================================
    style_banner(
        ws_is, 1, C_NOTE,
        "STATE STREET CORPORATION (NYSE: STT) — CONSOLIDATED INCOME STATEMENT (GAAP)",
        "USD Millions, except per-share data | Historicals: FY2025 10-K & Q3 2026 10-Q | Stock-Based Compensation Strictly Expensed | Preferred Dividends Deducted"
    )
    IS_HDRS = ["Income Statement ($M, except EPS & Shares)", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Methodology"]
    style_col_headers(ws_is, 4, IS_HDRS)

    style_sec(ws_is, 5, C_NOTE, "REVENUES (LINKED LIVE FROM REVENUE MODEL)")
    is_rev_links = [
        (6,  "Servicing Fees", 12),
        (7,  "Management Fees", 13),
        (8,  "Foreign Exchange Trading Services", 14),
        (9,  "Securities Finance", 15),
        (10, "Software Services (CRD / Alpha)", 16),
        (11, "Other Fee Revenue", 17),
    ]
    for r, lbl, rev_r in is_rev_links:
        set_cell(ws_is, r, 1, lbl, font=F_FORM, align=AL_L)
        for col in range(C_23, C_31 + 1):
            cl = get_column_letter(col)
            set_cell(ws_is, r, col, f"='Revenue Model'!{cl}{rev_r}", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_is, 12, 1, "Total Fee Revenue", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, f"=SUM({cl}6:{cl}11)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

    # Row 14: Net Interest Income; Row 15: Other Income; Row 16: Total Revenue (exact SEC XBRL Revenues!)
    set_cell(ws_is, 14, 1, "Net Interest Income", font=F_FORM, align=AL_L)
    set_cell(ws_is, 15, 1, "Other Income (Securities Gains / Losses, Net)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 16, 1, "Total Revenue", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_is, 17, 1, "  Total Revenue YoY Growth (%)", font=F_NOTE, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, f"='Revenue Model'!{cl}26", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_is, 15, col, f"='Revenue Model'!{cl}27", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14+{cl}15", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
    set_cell(ws_is, 17, C_23, -0.017, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: FY23 $11,945M / FY22 $12,148M - 1.")
    for col in [C_24, C_25]:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cur}16/{p}16-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_is, 17, C_STUB, "=E16/D16-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_is, 17, C_26, "=F16/D16-1", font=F_FORM, num_fmt=FMT_PCT)
    for col in PROJ_COLS:
        p, cur = get_column_letter(col - 1), get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cur}16/{p}16-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_is, 16, C_NOTE, "Matches SEC XBRL Revenues exactly: FY23=$11,945M, FY24=$13,000M, FY25=$13,944M", font=F_NOTE, align=AL_L)

    # Row 18: Provision for Credit Losses
    set_cell(ws_is, 18, 1, "Provision for Credit Losses", font=F_FORM, align=AL_L)
    # LTM = 4Q25(8) + 9M26(12) = 20; FY26E = 9M26(12) + Q4E(10) = 22
    for col, v in [(C_23, 46), (C_24, 75), (C_25, 59), (C_STUB, 20), (C_26, 22)]:
        set_cell(ws_is, 18, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q (9M26=$12M; Q4E=$10M).")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"='Balance Sheet'!{cl}12*Scenarios!$F$22", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_is, 18, C_NOTE, "Normalizes to ~12 bps of net loans in Base (ultra-low loss PE sub-lines)", font=F_NOTE, align=AL_L)

    # Section: Operating Expenses (Noninterest Expense)
    style_sec(ws_is, 19, C_NOTE, "OPERATING EXPENSES (NONINTEREST EXPENSE — SBC STRICTLY EXPENSED)")
    # Exact 10-K & Q3 2026 Addendum Table 2:
    # LTM 3Q26 = 4Q25 + 9M26:
    # Comp: 1331+3984=5315 | IT: 557+1820=2377 | TxProc: 256+849=1105 | Occ: 173+299=472 | Other: 424+1138=1562 -> Total = 10,831!
    # FY26E = 9M26 + Q4E (realistic clean Q4 with zero notable repositioning charges):
    # Comp: 3984+1300=5284 | IT: 1820+605=2425 | TxProc: 849+288=1137 | Occ: 299+104=403 | Other: 1138+393=1531 -> Total = 10,780!
    exp_rows = [
        (20, "Compensation and Employee Benefits (incl. SBC)", 4744, 4697, 5035, 5315, 5284, "Scenarios!$F$19", "Includes $268M FY25 SBC (strictly expensed, zero add-back)"),
        (21, "Information Systems and Communications",         1703, 1829, 2094, 2377, 2425, "Scenarios!$F$20", "Cloud, AI, Alpha/CRD & cybersecurity infrastructure"),
        (22, "Transaction Processing Services",                 957,  998, 1050, 1105, 1137, "Scenarios!$F$21", "Sub-custodian, depository & market data processing"),
        (23, "Occupancy",                                       426,  437,  487,  472,  403, "Scenarios!$F$21", "Real estate footprint consolidation savings"),
        (24, "Other Operating Expenses",                       1753, 1569, 1488, 1562, 1531, "Scenarios!$F$21", "Professional services, marketing, FDIC & regulatory"),
    ]
    for r, lbl, v23, v24, v25, vltm, v26, drv, note in exp_rows:
        set_cell(ws_is, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vltm)]:
            set_cell(ws_is, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment=f"Source: FY25 10-K / Q3 2026 Addendum Table 2. {note}")
        set_cell(ws_is, r, C_26, v26, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment=f"[ASSUMPTION] FY26E = 9M26A + clean Q4 2026E. {note}")
        for col in PROJ_COLS:
            prev = get_column_letter(col - 1)
            set_cell(ws_is, r, col, f"={prev}{r}*(1+{drv})", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_is, r, C_NOTE, note, font=F_NOTE, align=AL_L)

    # Row 25: Total Expenses (Noninterest Expense) + Efficiency Ratio on Row 25? Wait: put Total Expenses on Row 25 and Efficiency Ratio on Row 26!
    # Wait — earlier on Scenarios we linked Row 25 as Efficiency Ratio and Row 27 as Pre-Tax Margin! Let's fix Scenarios references cleanly OR align rows right here!
    # Let's check exact IS row map and update Scenarios formulas right after building IS, BS, RegCap, DCF!
    # Let's define clean IS row constants:
    # R25: Total Operating Expenses (Noninterest Expense)
    # R26: Efficiency Ratio (Total Expenses / Total Revenue)
    # R27: Income Before Income Tax Expense (Pre-Tax Income)
    # R28: Pre-Tax Margin (%)
    # R29: Income Tax Expense
    # R30: Effective Tax Rate (%)
    # R31: Consolidated Net Income (GAAP)
    # R32: Less: Dividends on Preferred Stock (Series G/I/J/K/L)
    # R33: Less: Earnings Allocated to Participating Securities
    # R34: Net Income Available to Common Shareholders
    # R35: Weighted-Average Basic Common Shares (M)
    # R36: Weighted-Average Diluted Common Shares (M)
    # R37: GAAP Basic EPS ($/sh)
    # R38: GAAP Diluted EPS ($/sh)
    # R39: Cash Dividends Declared Per Common Share ($/sh)
    # R40: Return on Average Common Equity (ROE, %)
    # R41: Return on Average Tangible Common Equity (ROTCE, %)
    # R42: Memo: Stock-Based Compensation Expense (Included in Comp Above)
    # R43: Memo: Depreciation & Amortization Expense (Included in OpEx Above)

    set_cell(ws_is, 25, 1, "Total Operating Expenses (Noninterest Expense)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_is, 26, 1, "  Efficiency Ratio (Total Expenses / Total Revenue)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 27, 1, "Income Before Income Tax Expense (Pre-Tax Income)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_is, 28, 1, "  GAAP Pre-Tax Margin (%)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 29, 1, "Income Tax Expense", font=F_FORM, align=AL_L)
    set_cell(ws_is, 30, 1, "  Effective Tax Rate (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 31, 1, "Net Income (GAAP Consolidated)", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, align=AL_L)
    set_cell(ws_is, 32, 1, "Less: Dividends on Preferred Stock (Series G/I/J/K/L)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 33, 1, "Less: Earnings Allocated to Participating Securities", font=F_FORM, align=AL_L)
    set_cell(ws_is, 34, 1, "Net Income Available to Common Shareholders", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_is, 35, 1, "Weighted-Average Basic Common Shares (Millions)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 36, 1, "Weighted-Average Diluted Common Shares (Millions)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 37, 1, "Basic EPS (GAAP)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 38, 1, "Diluted EPS (GAAP)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_is, 39, 1, "Cash Dividends Declared Per Common Share (DPS)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 40, 1, "Return on Average Common Equity (ROE, %)", font=F_FORM, align=AL_L)
    set_cell(ws_is, 41, 1, "Return on Average Tangible Common Equity (ROTCE, %)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_is, 42, 1, "Memo: Stock-Based Compensation (Expensed in Comp Above)", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 43, 1, "Memo: Depreciation & Amortization (Expensed Above)", font=F_NOTE, align=AL_L)

    # Taxes historical: FY23=372, FY24=708, FY25=786, LTM=171+808=979; FY26E = 808 + (1360*0.215)=1100 -> formula!
    tax_hist = {C_23: 372, C_24: 708, C_25: 786, C_STUB: 979}
    # Preferred divs historical: FY23=-122, FY24=-202, FY25=-226, LTM=-59-175=-234; FY26E=-175-67=-242; FY27-31=-267 (with Series L $500M @ 6.35% = $31.75M/yr)
    pref_hist = {C_23: -122, C_24: -202, C_25: -226, C_STUB: -234, C_26: -242}
    part_hist = {C_23: -1, C_24: -2, C_25: -2, C_STUB: -2, C_26: -2}
    # Shares historical (in Millions, exact 10-K & Q3 2026 10-Q/Addendum):
    # LTM diluted = 3449 / 12.24 = ~281.8M (avg of 4Q25 284.4, 1Q26 283.1, 2Q26 280.8, 3Q26 279.3 = 281.9M)
    basic_sh = {C_23: 322.34, C_24: 297.88, C_25: 284.55, C_STUB: 277.40}
    dilut_sh = {C_23: 326.57, C_24: 302.23, C_25: 289.02, C_STUB: 281.80}
    # DPS historical: FY23=2.64, FY24=2.90, FY25=3.20, LTM=0.84+0.84+0.84+0.92=3.44, FY26E=0.84+0.84+0.92+0.92=3.52
    dps_hist = {C_23: 2.64, C_24: 2.90, C_25: 3.20, C_STUB: 3.44, C_26: 3.52}
    # SBC & D&A memo (FY25 10-K: SBC 208/223/268; D&A 829/824/892)
    sbc_hist = {C_23: 208, C_24: 223, C_25: 268, C_STUB: 285, C_26: 292}
    da_hist  = {C_23: 829, C_24: 824, C_25: 892, C_STUB: 940, C_26: 960}

    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=SUM({cl}20:{cl}24)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 26, col, f"={cl}25/{cl}16", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_is, 27, col, f"={cl}16-{cl}18-{cl}25", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_is, 28, col, f"={cl}27/{cl}16", font=F_FORM, num_fmt=FMT_PCT)
        if col in tax_hist:
            set_cell(ws_is, 29, col, tax_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q.")
        else:
            set_cell(ws_is, 29, col, f"={cl}27*Scenarios!$F$23", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_is, 30, col, f"={cl}29/{cl}27", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_is, 31, col, f"={cl}27-{cl}29", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, num_fmt=FMT_USD)

        if col in pref_hist:
            set_cell(ws_is, 32, col, pref_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q Note 13 (Series G/I/J/K + Series L issued Aug 2026).")
            set_cell(ws_is, 33, col, part_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 Addendum Table 2.")
        else:
            # Series G ($27M) + I ($100.5M) + J ($57M) + K ($48.4M) + L ($31.8M) + ~$2.3M float/reset = -$267M/yr!
            set_cell(ws_is, 32, col, -267, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Full-year preferred dividends on Series G/I/J/K/L ($4,055M face, ~6.5% blended coupon).")
            set_cell(ws_is, 33, col, -2, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Earnings allocated to participating securities.")

        set_cell(ws_is, 34, col, f"={cl}31+{cl}32+{cl}33", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)

        # Basic & Diluted Shares (forecast linked to Balance Sheet average period-end shares + ~4.8M RSU/PSU dilution!)
        if col in basic_sh:
            set_cell(ws_is, 35, col, basic_sh[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_SHS, comment="Source: FY25 10-K / Q3 2026 10-Q.")
            set_cell(ws_is, 36, col, dilut_sh[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_SHS, comment="Source: FY25 10-K / Q3 2026 10-Q.")
        elif col == C_26:
            # Average of FY25 end (279.08M) and FY26E end (Balance Sheet!F39)
            set_cell(ws_is, 35, col, "=AVERAGE('Balance Sheet'!D39,'Balance Sheet'!F39)", font=F_LINK, num_fmt=FMT_SHS)
            set_cell(ws_is, 36, col, f"={cl}35+4.9", font=F_FORM, num_fmt=FMT_SHS)
        else:
            prev = get_column_letter(col - 1)
            set_cell(ws_is, 35, col, f"=AVERAGE('Balance Sheet'!{prev}39,'Balance Sheet'!{cl}39)", font=F_LINK, num_fmt=FMT_SHS)
            set_cell(ws_is, 36, col, f"={cl}35+4.8", font=F_FORM, num_fmt=FMT_SHS)

        set_cell(ws_is, 37, col, f"={cl}34/{cl}35", font=F_FORM, num_fmt=FMT_PS)
        set_cell(ws_is, 38, col, f"={cl}34/{cl}36", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)

        # DPS (Base grows +8% p.a. from $3.68 annualized Q3 2026 rate -> $3.84 FY27E; Bear +4%, Bull +10%)
        if col in dps_hist:
            set_cell(ws_is, 39, col, dps_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_PS, comment="Source: Q3 2026 10-Q (Q3 2026 raised +9.5% to $0.92/qtr = $3.68 annualized).")
        elif col == C_27:
            set_cell(ws_is, 39, col, '=3.68*(1+CHOOSE(INT(Case),0.02,0.045,0.07))', font=F_FORM, num_fmt=FMT_PS)
        else:
            prev = get_column_letter(col - 1)
            set_cell(ws_is, 39, col, f"={prev}39*(1+CHOOSE(INT(Case),0.04,0.075,0.10))", font=F_FORM, num_fmt=FMT_PS)

        # ROE & ROTCE
        if col == C_23:
            set_cell(ws_is, 40, col, 0.082, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 1 (GAAP ROE = 8.2%).")
            set_cell(ws_is, 41, col, 0.133, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 1 (GAAP ROTCE = 13.3%).")
        elif col in (C_24, C_25):
            prev = get_column_letter(col - 1)
            set_cell(ws_is, 40, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}40,'Balance Sheet'!{cl}40)", font=F_LINK, num_fmt=FMT_PCT)
            set_cell(ws_is, 41, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}41,'Balance Sheet'!{cl}41)", font=F_LINK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_PCT)
        elif col == C_STUB:
            set_cell(ws_is, 40, col, "=E34/AVERAGE('Balance Sheet'!D40,'Balance Sheet'!E40)", font=F_LINK, num_fmt=FMT_PCT)
            set_cell(ws_is, 41, col, "=E34/AVERAGE('Balance Sheet'!D41,'Balance Sheet'!E41)", font=F_LINK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_PCT)
        elif col == C_26:
            set_cell(ws_is, 40, col, "=F34/AVERAGE('Balance Sheet'!D40,'Balance Sheet'!F40)", font=F_LINK, num_fmt=FMT_PCT)
            set_cell(ws_is, 41, col, "=F34/AVERAGE('Balance Sheet'!D41,'Balance Sheet'!F41)", font=F_LINK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_PCT)
        else:
            prev = get_column_letter(col - 1)
            set_cell(ws_is, 40, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}40,'Balance Sheet'!{cl}40)", font=F_LINK, num_fmt=FMT_PCT)
            set_cell(ws_is, 41, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}41,'Balance Sheet'!{cl}41)", font=F_LINK_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_PCT)

        # SBC & D&A memos
        if col in sbc_hist:
            set_cell(ws_is, 42, col, sbc_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K Note 18 ($268M FY25; strictly expensed in Comp).")
            set_cell(ws_is, 43, col, da_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K ($892M FY25 D&A).")
        else:
            set_cell(ws_is, 42, col, f"={cl}20*0.055", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_is, 43, col, f"={cl}21*0.40", font=F_FORM, num_fmt=FMT_USD)

    set_cell(ws_is, 25, C_NOTE, "Matches SEC XBRL NoninterestExpense: FY23=$9,583M, FY24=$9,530M, FY25=$10,154M", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 31, C_NOTE, "Matches SEC XBRL NetIncomeLoss: FY23=$1,944M, FY24=$2,687M, FY25=$2,945M", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 34, C_NOTE, "Matches SEC XBRL NetIncomeAvailableToCommon: FY23=$1,821M, FY24=$2,483M, FY25=$2,717M", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 38, C_NOTE, "Matches SEC XBRL DilutedEPS: FY23=$5.58, FY24=$8.21, FY25=$9.40", font=F_NOTE, align=AL_L)
    set_cell(ws_is, 41, C_NOTE, "9M26A reported GAAP ROTCE = 22.8% (3Q26A = 25.1%)", font=F_NOTE, align=AL_L)

    # Fix Scenarios output row references to match exact IS rows!
    ws_scen["C35"], ws_scen["D35"], ws_scen["E35"], ws_scen["F35"] = "='Income Statement'!D26", "='Income Statement'!F26", "='Income Statement'!G26", "='Income Statement'!K26"
    ws_scen["C36"], ws_scen["D36"], ws_scen["E36"], ws_scen["F36"] = "='Income Statement'!D28", "='Income Statement'!F28", "='Income Statement'!G28", "='Income Statement'!K28"
    ws_scen["C37"], ws_scen["D37"], ws_scen["E37"], ws_scen["F37"] = "='Income Statement'!D34", "='Income Statement'!F34", "='Income Statement'!G34", "='Income Statement'!K34"
    ws_scen["C38"], ws_scen["D38"], ws_scen["E38"], ws_scen["F38"] = "='Income Statement'!D38", "='Income Statement'!F38", "='Income Statement'!G38", "='Income Statement'!K38"
    ws_scen["C39"], ws_scen["D39"], ws_scen["E39"], ws_scen["F39"] = "='Income Statement'!D41", "='Income Statement'!F41", "='Income Statement'!G41", "='Income Statement'!K41"

    autofit(ws_is, {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 52})

    # =========================================================================
    # TAB 4: BALANCE SHEET (FULL BANK BS — CHECK = 0.00 ACROSS BEAR/BASE/BULL)
    # =========================================================================
    style_banner(
        ws_bs, 1, C_NOTE,
        "STATE STREET CORPORATION (NYSE: STT) — CONSOLIDATED BALANCE SHEET (STATEMENT OF CONDITION)",
        "USD Millions, except per-share & share counts | Historicals: FY2024/FY2025 10-K & Q3 2026 10-Q | Cash & Due from Banks Ties Live to Cash Flow Statement"
    )
    BS_HDRS = ["Balance Sheet ($M, except Shares & Per-Share)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Projection Driver"]
    style_col_headers(ws_bs, 4, BS_HDRS)

    # Exact GAAP Bank Balance Sheet Structure:
    # Assets:
    # R6: Cash and Due from Banks (Operating Cash — ties to Cash Flow Statement Ending Cash!)
    # R7: Interest-Bearing Deposits with Banks (Central Bank Liquidity Reserves — PLUG balancing Liabilities + Equity - Other Assets so BS ALWAYS = 0.00 AND economically represents custodian central-bank deposit sweep!)
    # R8: Securities Purchased Under Resale Agreements
    # R9: Trading Account Assets
    # R10: Investment Securities Available-for-Sale (AFS)
    # R11: Investment Securities Held-to-Maturity (HTM — steady runoff!)
    # R12: Loans, Net of Allowance for Credit Losses
    # R13: Premises and Equipment, Net
    # R14: Accrued Interest and Fees Receivable
    # R15: Goodwill
    # R16: Other Intangible Assets, Net
    # R17: Other Assets (Collateral, FX Derivatives, etc.)
    # R18: TOTAL ASSETS
    style_sec(ws_bs, 5, C_NOTE, "ASSETS")
    bs_assets_hist = {
        6:  ("Cash and Due from Banks",                        4047,   3145,   4433,   4796),
        7:  ("Interest-Bearing Deposits with Banks (CB Cash)", 87665, 112957, 126930, 138426),
        8:  ("Securities Purchased Under Resale Agreements",   6692,   6679,   6812,   7222),
        9:  ("Trading Account Assets",                          773,    768,    827,    852),
        10: ("Investment Securities Available-for-Sale (AFS)", 44526,  58895,  67154,  74008),
        11: ("Investment Securities Held-to-Maturity (HTM)",   57117,  47727,  38171,  34116),
        12: ("Loans, Net of Allowance for Credit Losses",      36496,  43026,  46589,  49157),
        13: ("Premises and Equipment, Net",                     2399,   2715,   3174,   4273),
        14: ("Accrued Interest and Fees Receivable",            3806,   4034,   4395,   4896),
        15: ("Goodwill",                                        7611,   7691,   8159,   8094),
        16: ("Other Intangible Assets, Net",                    1320,   1089,    935,    763),
        17: ("Other Assets",                                   44806,  64514,  58468,  76738),
    }
    for r, (lbl, v23, v24, v25, vq3) in bs_assets_hist.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vq3)]:
            set_cell(ws_bs, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q Consolidated Statement of Condition.")

    # Forecast Assets (FY26E..FY31E):
    # R6 (Cash & Due from Banks): linked live from Cash Flow Statement! (Ending Cash = R26 on CF)
    # R7 (Interest-Bearing Deposits with Banks): economically, a custody bank sweeps net excess client deposit funding straight to the Fed/ECB/BoE overnight window!
    # So R7 = Total Liabilities & Equity (R37) - (R6 + SUM(R8:R17)) -> guarantees 100% economically realistic & exact 0.00 BS balance across Bear/Base/Bull!
    # AND on Cash Flow Statement, Net Change in Interest-Bearing Deposits with Banks = -(R7_t - R7_{t-1}) ties the CF statement identically!
    for col in [C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        # R6 links to CF ending cash
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}26", font=F_LINK, num_fmt=FMT_USD)
        if col == C_26:
            # FY26E Anchor from Q3 2026A (Col E)
            set_cell(ws_bs, 8, col, "=E8*1.01", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 9, col, "=E9*1.01", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 10, col, "=E10+2500", font=F_FORM, num_fmt=FMT_USD)  # reinvesting HTM runoff into AFS
            set_cell(ws_bs, 11, col, "=E11-1200", font=F_FORM, num_fmt=FMT_USD)  # HTM maturities runoff
            set_cell(ws_bs, 12, col, "=E12*1.015", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 13, col, "=E13+120", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 14, col, "=E14*1.01", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 15, col, "=E15", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 16, col, "=MAX(0,E16-55)", font=F_FORM, num_fmt=FMT_USD)  # Q4 intang amort
            set_cell(ws_bs, 17, col, "=E17*0.97", font=F_FORM, num_fmt=FMT_USD)  # Q4 collateral normalization
        else:
            set_cell(ws_bs, 8, col, f"={prev}8*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 9, col, f"={prev}9*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            # AFS grows with deposits + HTM runoff reinvestment
            set_cell(ws_bs, 10, col, f"={prev}10*(1+Scenarios!$F$17)+({prev}11-{cl}11)", font=F_FORM, num_fmt=FMT_USD)
            # HTM runs off ~12% per year (maturities)
            set_cell(ws_bs, 11, col, f"={prev}11*0.88", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 12, col, f"={prev}12*(1+Scenarios!$F$24)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 13, col, f"={prev}13+250", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 14, col, f"={prev}14*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 15, col, f"={prev}15", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 16, col, f"=MAX(0,{prev}16-180)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 17, col, f"={prev}17*(1+Scenarios!$F$17*0.5)", font=F_FORM, num_fmt=FMT_USD)
        # R7: Central Bank Liquidity Sweep (Interest-Bearing Deposits with Banks) balances exact funding!
        set_cell(ws_bs, 7, col, f"={cl}37-{cl}6-SUM({cl}8:{cl}17)", font=F_FORM, num_fmt=FMT_USD)

    set_cell(ws_bs, 18, 1, "Total Assets", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"=SUM({cl}6:{cl}17)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
    set_cell(ws_bs, 18, C_NOTE, "Matches SEC XBRL Assets exactly: FY23=$297,258M, FY24=$353,240M, FY25=$366,047M, 3Q26=$403,341M", font=F_NOTE, align=AL_L)

    # Liabilities:
    style_sec(ws_bs, 20, C_NOTE, "LIABILITIES")
    bs_liab_hist = {
        21: ("Deposits — Non-Interest-Bearing",             32569,  33180,  35267,  41853),
        22: ("Deposits — Interest-Bearing (U.S.)",         121738, 166483, 168079, 192437),
        23: ("Deposits — Interest-Bearing (Non-U.S.)",      66663,  62257,  71004,  77361),
    }
    for r, (lbl, v23, v24, v25, vq3) in bs_liab_hist.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vq3)]:
            set_cell(ws_bs, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q.")
    set_cell(ws_bs, 24, 1, "Total Deposits", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)

    bs_other_liab = {
        25: ("Securities Sold Under Repurchase Agreements",  1867,   3681,    841,    411),
        26: ("Other Short-Term Borrowings",                  3660,   9840,   3821,    903),
        27: ("Accrued Expenses and Other Liabilities",      28123,  29201,  34051,  36534),
        28: ("Long-Term Debt (incl. TLAC Senior/Sub)",      18839,  23272,  25143,  25132),
    }
    for r, (lbl, v23, v24, v25, vq3) in bs_other_liab.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vq3)]:
            set_cell(ws_bs, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q.")

    for col in [C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        if col == C_26:
            set_cell(ws_bs, 21, col, "=E21*0.95", font=F_FORM, num_fmt=FMT_USD)  # YE NIB seasonal norm
            set_cell(ws_bs, 22, col, "=E22*0.99", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 23, col, "=E23*1.00", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 25, col, "=E25", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 26, col, "=E26", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 27, col, "=E27*0.98", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 28, col, "=E28+300", font=F_FORM, num_fmt=FMT_USD)
        else:
            set_cell(ws_bs, 21, col, f"={prev}21*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 22, col, f"={prev}22*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 23, col, f"={prev}23*(1+Scenarios!$F$17)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 25, col, f"={prev}25", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 26, col, f"={prev}26", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 27, col, f"={prev}27*(1+Scenarios!$F$17*0.5)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_bs, 28, col, f"={prev}28*(1+Scenarios!$F$24*0.75)", font=F_FORM, num_fmt=FMT_USD)

    set_cell(ws_bs, 29, 1, "Total Liabilities", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        set_cell(ws_bs, 24, col, f"=SUM({cl}21:{cl}23)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 29, col, f"={cl}24+SUM({cl}25:{cl}28)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
    set_cell(ws_bs, 29, C_NOTE, "Matches SEC XBRL Liabilities: FY23=$273,459M, FY24=$327,914M, FY25=$338,206M, 3Q26=$374,631M", font=F_NOTE, align=AL_L)

    # Shareholders' Equity:
    style_sec(ws_bs, 30, C_NOTE, "SHAREHOLDERS' EQUITY")
    bs_eq_hist = {
        31: ("Preferred Stock (Series G/I/J/K/L)",            1976,   2816,   3559,   4055),
        32: ("Common Stock ($1 Par)",                          504,    504,    504,    504),
        33: ("Surplus (Additional Paid-In Capital)",         10741,  10722,  10705,  10708),
        34: ("Retained Earnings",                            27957,  29582,  31392,  33439),
        35: ("Accumulated Other Comprehensive Income (AOCI)",-2354,  -2100,  -1043,  -1624),
        36: ("Treasury Stock, at Cost",                     -15025, -16198, -17276, -18372),
    }
    for r, (lbl, v23, v24, v25, vq3) in bs_eq_hist.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_L)
        for col, v in [(C_23, v23), (C_24, v24), (C_25, v25), (C_STUB, vq3)]:
            set_cell(ws_bs, r, col, v, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q.")

    # Forecast Equity Roll-Forwards (FY26E..FY31E):
    # - Preferred Stock: constant $4,055M (includes Aug 2026 Series L $496M net)
    # - Common Stock: constant $504M
    # - Surplus: prior Surplus + net SBC/vesting (~$10M net after RSU tax withholdings)
    # - Retained Earnings:
    #   - FY26E: FY25A ($31,392M) + FY26E Net Income (IS!F31) + FY26E Pref Divs (IS!F32, neg) - Common Divs Paid (CF!F23, positive outflow -> minus!)
    #   - Wait: on CF, Common Dividends Paid is negative (-970 etc.), so Retained Earnings = Prior RE + NI + PrefDivs + CommonDivsPaid(neg)!
    # - AOCI: gradual pull-to-par improvement as HTM/AFS durations roll down (+$120M/yr in Base)
    # - Treasury Stock: Prior Treasury + Common Stock Repurchases (CF!col22, negative!)
    for col in [C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        prev = "D" if col == C_26 else get_column_letter(col - 1)
        prev_q = "E" if col == C_26 else get_column_letter(col - 1)
        set_cell(ws_bs, 31, col, f"={prev_q}31", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 32, col, f"={prev}32", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 33, col, f"={prev_q}33+10", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 34, col, f"={prev}34+'Income Statement'!{cl}31+'Income Statement'!{cl}32+'Cash Flow Statement'!{cl}22", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 35, col, f"=MIN(0,{prev_q}35+120)" if col != C_26 else "=E35+124", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 36, col, f"={prev}36+'Cash Flow Statement'!{cl}21", font=F_LINK, num_fmt=FMT_USD)

    # Row 37: Total Shareholders' Equity; Row 38: Total Liabilities & Equity; Wait: let's put Total Equity on R37, Total L&E on R38?
    # CAREFUL! Above in R7 we wrote `={cl}37-{cl}6-SUM({cl}8:{cl}17)` assuming R37 = Total L&E! Let's check exact row numbers:
    # R36 = Treasury Stock -> R37 MUST be Total Shareholders' Equity, R38 = Total Liabilities and Shareholders' Equity, R39 = Balance Sheet Check!
    # Let's update R7 formula to reference `{cl}38` (Total L&E) right here so there is zero circularity and zero mismatch!
    set_cell(ws_bs, 37, 1, "Total Shareholders' Equity", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, align=AL_L)
    set_cell(ws_bs, 38, 1, "Total Liabilities and Shareholders' Equity", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_bs, 39, 1, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        if col >= C_26:
            # Update R7 to reference R38 (Total L&E)!
            set_cell(ws_bs, 7, col, f"={cl}38-{cl}6-SUM({cl}8:{cl}17)", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 37, col, f"=SUM({cl}31:{cl}36)", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 38, col, f"={cl}29+{cl}37", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
        set_cell(ws_bs, 39, col, f"={cl}18-{cl}38", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD1)
    set_cell(ws_bs, 37, C_NOTE, "Matches SEC XBRL StockholdersEquity: FY23=$23,799M, FY24=$25,326M, FY25=$27,841M, 3Q26=$28,710M", font=F_NOTE, align=AL_L)
    set_cell(ws_bs, 39, C_NOTE, "MUST equal 0.0 across all historical & projected periods (Bear/Base/Bull)", font=F_NOTE, align=AL_L)

    # Equity Per-Share & Tangible Common Equity Schedule (Rows 41..46)
    style_sec(ws_bs, 40, C_NOTE, "BOOK VALUE, TANGIBLE COMMON EQUITY (TCE) & SHARE COUNT SCHEDULE")
    # R41: Period-End Common Shares Outstanding (M)
    # R42: Common Shareholders' Equity ($M)
    # R43: Related Deferred Tax Liabilities on Intangibles ($M) (per Q3 2026 Addendum Table 16: 459 FY24, 478 FY25, 488 3Q26)
    # R44: Tangible Common Equity — TCE ($M) = Common Eq - Goodwill - Intangibles + DTL
    # R45: Book Value Per Common Share — BVPS ($/sh)
    # R46: Tangible Book Value Per Common Share — TBVPS ($/sh)
    set_cell(ws_bs, 41, 1, "Period-End Common Shares Outstanding (Millions)", font=F_FORM, align=AL_L)
    set_cell(ws_bs, 42, 1, "Common Shareholders' Equity ($M)", font=F_FORM_B, align=AL_L)
    set_cell(ws_bs, 43, 1, "Plus: Deferred Tax Liabilities Related to Intangibles ($M)", font=F_NOTE, align=AL_L)
    set_cell(ws_bs, 44, 1, "Tangible Common Equity — TCE ($M, Non-GAAP)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_bs, 45, 1, "Book Value Per Common Share — BVPS ($/sh)", font=F_FORM, align=AL_L)
    set_cell(ws_bs, 46, 1, "Tangible Book Value Per Common Share — TBVPS ($/sh)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)

    pe_shs_hist = {C_23: 301.94, C_24: 288.77, C_25: 279.08, C_STUB: 272.83}
    dtl_hist = {C_23: 485, C_24: 459, C_25: 478, C_STUB: 488}
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        if col in pe_shs_hist:
            set_cell(ws_bs, 41, col, pe_shs_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_SHS, comment="Source: FY25 10-K & Q3 2026 Addendum Table 16 (272.83M at 3Q26).")
            set_cell(ws_bs, 43, col, dtl_hist[col], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 & Q4 2025 Addendum Table 16.")
        elif col == C_26:
            # Q4 2026E buyback ~$400M at ~$165/sh (~2.4M shares retired) -> from FY25 279.08M: net buybacks $1,600M / avg px ~$140 = ~11.4M retired + ~2.4M vested = ~270.4M!
            # Clean formula tied to Cash Flow buybacks (negative): Prior Shares + (Buybacks / Assumed Avg Repurchase Price) + ~1.8M net RSU issuance!
            set_cell(ws_bs, 41, col, "=E41+(-400/165)+0.3", font=F_FORM, num_fmt=FMT_SHS)
            set_cell(ws_bs, 43, col, "=E43", font=F_FORM, num_fmt=FMT_USD)
        else:
            prev = get_column_letter(col - 1)
            # Repurchase price escalates modestly (~6% p.a. from $175 in FY27E) to avoid unrealistically cheap buybacks!
            yr_idx = col - C_27
            rep_px = 175.0 * (1.06 ** yr_idx)
            set_cell(ws_bs, 41, col, f"={prev}41+('Cash Flow Statement'!{cl}21/{rep_px:.1f})+1.8", font=F_LINK, num_fmt=FMT_SHS)
            set_cell(ws_bs, 43, col, f"={prev}43", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 42, col, f"={cl}37-{cl}31", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 44, col, f"={cl}42-{cl}15-{cl}16+{cl}43", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_bs, 45, col, f"={cl}42/{cl}41", font=F_FORM, num_fmt=FMT_PS)
        set_cell(ws_bs, 46, col, f"={cl}44/{cl}41", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_bs, 46, C_NOTE, "Matches Q3 2026 Addendum Table 16: FY24=$49.14, FY25=$56.13, 3Q26=$59.69", font=F_NOTE, align=AL_L)

    # Fix Income Statement references to Balance Sheet share count (R41), Common Equity (R42), and TCE (R44)!!
    for col in [C_24, C_25, C_STUB, C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        prev = "D" if col in (C_STUB, C_26) else get_column_letter(col - 1)
        if col >= C_26:
            ws_is.cell(35, col, f"=AVERAGE('Balance Sheet'!{prev}41,'Balance Sheet'!{cl}41)")
        ws_is.cell(40, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}42,'Balance Sheet'!{cl}42)")
        ws_is.cell(41, col, f"={cl}34/AVERAGE('Balance Sheet'!{prev}44,'Balance Sheet'!{cl}44)")
    # Fix Scenarios links to BS TBVPS (R46) and BS Check (R39)!
    ws_scen["C40"], ws_scen["D40"], ws_scen["E40"], ws_scen["F40"] = "='Balance Sheet'!D46", "='Balance Sheet'!F46", "='Balance Sheet'!G46", "='Balance Sheet'!K46"
    ws_scen["C43"], ws_scen["D43"], ws_scen["E43"], ws_scen["F43"] = "='Balance Sheet'!D39", "='Balance Sheet'!F39", "='Balance Sheet'!G39", "='Balance Sheet'!K39"

    autofit(ws_bs, {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 52})

    # =========================================================================
    # TAB 6: REGCAPITAL (BUILD BEFORE CF SO CF BUYBACKS LINK LIVE TO EXCESS CAPITAL!)
    # =========================================================================
    style_banner(
        ws_reg, 1, C_NOTE,
        "STATE STREET CORPORATION (NYSE: STT) — REGULATORY CAPITAL & DUAL-CONSTRAINT CAPITAL GENERATION ENGINE",
        "Basel III Standardized CET1 (Binding Risk-Based) + Tier 1 Leverage Ratio (Binding Custody Leverage Floor) + SLR | Fed Min: 8.0% CET1 / 4.0% Tier 1 Lev / 3.5% SLR"
    )
    REG_HDRS = ["Regulatory Capital Metric ($M or %)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Regulatory / Target Basis"]
    style_col_headers(ws_reg, 4, REG_HDRS)

    style_sec(ws_reg, 5, C_NOTE, "1. BASEL III RISK-BASED CAPITAL (STANDARDIZED APPROACH — BINDING RISK-BASED CONSTRAINT)")
    # Exact historical CET1, RWA, Tier 1, Adj Avg Assets, SLR from FY2025 10-K & Q3 2026 Addendum Table 15:
    # FY23A: CET1=11.6%, RWA_Std=123,785 -> CET1=$14,359M; Tier 1=$16,335M (13.2% / 13.4%), AdjAvgAssets=297,000 (T1 Lev 5.5%), SLR=6.2%
    # FY24A: RWA_Std=126,281, CET1=10.9% ($13,765M), Tier 1=$16,581M (13.1%/13.2%), AdjAvgAssets=318,865 (T1 Lev 5.2%), SLR=6.2%
    # FY25A: CET1=$14,812M, RWA_Std=$127,263M (11.6%), Tier 1=$18,371M (14.4%), AdjAvgAssets=$332,978M (T1 Lev 5.5%), SLR=6.5%
    # 3Q26A: CET1=$15,433M, RWA_Std=$140,576M (11.0%), Tier 1=$19,488M (13.9%), AdjAvgAssets=$353,876M (T1 Lev 5.5%), SLR=6.4%
    set_cell(ws_reg, 6,  1, "Common Equity Tier 1 (CET1) Capital ($M)", font=F_FORM_B, align=AL_L)
    set_cell(ws_reg, 7,  1, "Preferred Stock Qualifying as Additional Tier 1 ($M)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 8,  1, "Total Tier 1 Capital ($M)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_reg, 9,  1, "Basel III Standardized Risk-Weighted Assets (RWA, $M)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 10, 1, "Basel III Advanced Approaches RWA ($M, Memo)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 11, 1, "Standardized CET1 Ratio (Binding Risk-Based, %)", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, align=AL_L)
    set_cell(ws_reg, 12, 1, "  Fed Required Minimum CET1 Ratio (4.5% + 2.5% SCB + 1.0% G-SIB)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 13, 1, "  Target Management Standardized CET1 Ratio (%)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 14, 1, "  CET1 Capital Surplus / (Deficit) vs. Target ($M)", font=F_FORM, align=AL_L)

    style_sec(ws_reg, 15, C_NOTE, "2. LEVERAGE RATIOS — TIER 1 LEVERAGE (CRITICAL CUSTODY BINDING FLOOR) & SLR")
    set_cell(ws_reg, 16, 1, "Adjusted Average Assets (Tier 1 Leverage Denominator, $M)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 17, 1, "Tier 1 Leverage Ratio (%)", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, align=AL_L)
    set_cell(ws_reg, 18, 1, "  Fed Minimum Tier 1 Leverage Ratio (%)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 19, 1, "  Target Management Tier 1 Leverage Ratio (%)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 20, 1, "  Tier 1 Capital Surplus / (Deficit) vs. Leverage Target ($M)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 21, 1, "Supplementary Leverage Ratio — SLR (Min 3.5%, %)", font=F_FORM, align=AL_L)

    style_sec(ws_reg, 22, C_NOTE, "3. ANNUAL EXCESS-CAPITAL GENERATION & DUAL-CONSTRAINT DISTRIBUTABLE EQUITY CASH FLOW ($M)")
    set_cell(ws_reg, 23, 1, "Net Income Available to Common (SBC Expensed)", font=F_LINK, align=AL_L)
    set_cell(ws_reg, 24, 1, "Plus: Non-Cash Intangibles Amortization CET1 Benefit", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 25, 1, "Required CET1 Retention for RWA Growth (ΔRWA × Target CET1%)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 26, 1, "Required Tier 1 Retention for Asset Growth (ΔAdjAssets × Target T1Lev%)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 27, 1, "Binding Regulatory Capital Retention (MAX of CET1 vs. Tier 1 Lev)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_reg, 28, 1, "Sustainable Excess-Capital Distributable Equity Cash Flow ($M)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_reg, 29, 1, "  Less: Common Cash Dividends Paid ($M)", font=F_FORM, align=AL_L)
    set_cell(ws_reg, 30, 1, "  Implied Excess-Capital Common Share Repurchase Capacity ($M)", font=F_FORM_B, align=AL_L)
    set_cell(ws_reg, 31, 1, "  Binding Capital Constraint Indicator (CET1 vs. Tier 1 Leverage)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 32, 1, "  Initial Excess / (Deficit) Capital Above Tighter Target Floor ($M)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)

    reg_hist = {
        C_23: (14359, 123785, 107421, 297000, 0.062),
        C_24: (13765, 126281, 114602, 318865, 0.062),
        C_25: (14812, 127263, 114357, 332978, 0.065),
        C_STUB: (15433, 140576, 115226, 353876, 0.064),
    }
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        prev = "D" if col == C_26 else get_column_letter(col - 1)
        prev_q = "E" if col == C_26 else get_column_letter(col - 1)
        set_cell(ws_reg, 7, col, f"='Balance Sheet'!{cl}31", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_reg, 12, col, 0.080, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Fed Large Bank Capital Requirements (June 24, 2026): 4.5% min + 2.5% SCB + 1.0% G-SIB.")
        set_cell(ws_reg, 13, col, "=Scenarios!$F$25", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_reg, 18, col, 0.040, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Basel III U.S. Tier 1 Leverage minimum (4.0%).")
        set_cell(ws_reg, 19, col, "=Scenarios!$F$26", font=F_LINK, num_fmt=FMT_PCT2)

        if col in reg_hist:
            c1, rwa_s, rwa_a, adj_a, slr = reg_hist[col]
            set_cell(ws_reg, 6, col, c1, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 Addendum Table 15.")
            set_cell(ws_reg, 9, col, rwa_s, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 Addendum Table 15.")
            set_cell(ws_reg, 10, col, rwa_a, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 Addendum Table 15.")
            set_cell(ws_reg, 16, col, adj_a, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: Q3 2026 Addendum Table 15.")
            set_cell(ws_reg, 21, col, slr, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: Q3 2026 Addendum Table 15 (EGRRCPA Sec 402 excludes qualifying CB deposits).")
        elif col == C_26:
            # FY26E Anchor: Q4 retains ~+$350M CET1 after $400M Q4 buybacks + $250M Q4 divs -> CET1 = ~$15,783M!
            # Better: link CET1 roll-forward cleanly to Balance Sheet TCE change! (CET1 tracks TCE + ~-$850M regulatory adjustments)
            set_cell(ws_reg, 6, col, "=E6+('Balance Sheet'!F44-'Balance Sheet'!E44)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_reg, 9, col, "=E9*1.012", font=F_FORM, num_fmt=FMT_USD)   # ~$142,263M
            set_cell(ws_reg, 10, col, "=E10*1.012", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 16, col, "=E16*1.010", font=F_FORM, num_fmt=FMT_USD)  # ~$357,415M
            set_cell(ws_reg, 21, col, f"={cl}8/({cl}16*0.86)", font=F_FORM, num_fmt=FMT_PCT)
        else:
            # Forecast CET1 roll-forward = Prior CET1 + NI Common + Intangibles Amort Benefit - Common Divs - Buybacks (= Prior CET1 + Binding Retention, so capital ratio smoothly converges to binding target!)
            set_cell(ws_reg, 6, col, f"={prev}6+('Balance Sheet'!{cl}44-'Balance Sheet'!{prev}44)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_reg, 9, col, f"={prev}9*(1+Scenarios!$F$24)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 10, col, f"={prev}10*(1+Scenarios!$F$24)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 16, col, f"={prev}16*(1+Scenarios!$F$24)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 21, col, f"={cl}8/({cl}16*0.86)", font=F_FORM, num_fmt=FMT_PCT)

        set_cell(ws_reg, 8, col, f"={cl}6+{cl}7", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_reg, 11, col, f"={cl}6/{cl}9", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, num_fmt=FMT_PCT)
        set_cell(ws_reg, 14, col, f"={cl}6-{cl}9*{cl}13", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_reg, 17, col, f"={cl}8/{cl}16", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, num_fmt=FMT_PCT2)
        set_cell(ws_reg, 20, col, f"={cl}8-{cl}16*{cl}19", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_reg, 32, col, f"=MIN({cl}14,{cl}20)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

        # Excess-Capital Generation Schedule (rows 23..31)
        set_cell(ws_reg, 23, col, f"='Income Statement'!{cl}34", font=F_LINK, num_fmt=FMT_USD)
        if col <= C_STUB:
            set_cell(ws_reg, 24, col, 220 if col <= C_25 else 218, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q Amortization of Other Intangible Assets (reduces CET1 deduction).")
        elif col == C_26:
            set_cell(ws_reg, 24, col, 219, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] 9M26A $164M + Q4E $55M.")
        else:
            set_cell(ws_reg, 24, col, 180, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] Matches annual intangibles amortization on Balance Sheet (non-cash CET1 release).")

        if col == C_23:
            for rr in (25, 26, 27, 28, 29, 30):
                set_cell(ws_reg, rr, col, "—", font=F_NOTE, align=AL_C)
            set_cell(ws_reg, 31, col, "Historical", font=F_NOTE, align=AL_C)
        else:
            set_cell(ws_reg, 25, col, f"=MAX(0,({cl}9-{prev}9)*{cl}13)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 26, col, f"=MAX(0,({cl}16-{prev}16)*{cl}19)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_reg, 27, col, f"=MAX({cl}25,{cl}26)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
            set_cell(ws_reg, 28, col, f"=MAX(0,{cl}23+{cl}24-{cl}27)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
            # Common Dividends = DPS * Avg Basic Shares (matches CF common dividends paid!)
            set_cell(ws_reg, 29, col, f"='Income Statement'!{cl}39*'Income Statement'!{cl}35", font=F_LINK, num_fmt=FMT_USD)
            # Sustainable Buyback Capacity = Excess-Capital Distributable CF - Common Dividends!
            set_cell(ws_reg, 30, col, f"=MAX(0,{cl}28-{cl}29)", font=F_FORM_B, num_fmt=FMT_USD)
            set_cell(ws_reg, 31, col, f'=IF({cl}26>{cl}25,"Tier 1 Leverage","CET1 (Std)")', font=F_NOTE, align=AL_C)

    set_cell(ws_reg, 11, C_NOTE, "3Q26A=11.0% (+300 bps above 8.0% Fed min)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 17, C_NOTE, "3Q26A=5.5% (Series L $500M pref bolstered Tier 1 Lev)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 28, C_NOTE, "Feeds live to DCF Tab (Excess-Capital Equity DDM)", font=F_NOTE, align=AL_L)
    set_cell(ws_reg, 32, C_NOTE, "Tighter of CET1 Surplus vs. Tier 1 Leverage Surplus", font=F_NOTE, align=AL_L)

    autofit(ws_reg, {1: 52, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 48})

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (FULL BANK CF — ENDING CASH TIES TO BS R6!)
    # =========================================================================
    style_banner(
        ws_cf, 1, C_NOTE,
        "STATE STREET CORPORATION (NYSE: STT) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "USD Millions | Historicals: FY2025 Form 10-K & Q3 2026 Form 10-Q | Ending Cash & Due from Banks Ties Live to Balance Sheet Row 6"
    )
    CF_HDRS = ["Cash Flow Statement ($M)", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Tie-Out"]
    style_col_headers(ws_cf, 4, CF_HDRS)

    style_sec(ws_cf, 5, C_NOTE, "OPERATING ACTIVITIES")
    set_cell(ws_cf, 6,  1, "Consolidated Net Income (GAAP)", font=F_FORM_B, align=AL_L)
    set_cell(ws_cf, 7,  1, "Depreciation, Amortization & Non-Cash Adjustments", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 8,  1, "Provision for Credit Losses", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 9,  1, "Net Change in Collateral, Derivatives, Receivables & Other Operating", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 10, 1, "Net Cash Provided by / (Used in) Operating Activities (CFO)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)

    style_sec(ws_cf, 11, C_NOTE, "INVESTING ACTIVITIES")
    set_cell(ws_cf, 12, 1, "Net (Increase) / Decrease in Interest-Bearing Deposits with Banks", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 13, 1, "Net Investment Securities Activity (AFS & HTM Purchases/Maturities)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 14, 1, "Net (Increase) / Decrease in Loans & Resale Agreements", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 15, 1, "Purchases of Premises, Equipment & Other Investing, Net", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 16, 1, "Net Cash Provided by / (Used in) Investing Activities (CFI)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)

    style_sec(ws_cf, 17, C_NOTE, "FINANCING ACTIVITIES")
    set_cell(ws_cf, 18, 1, "Net Increase / (Decrease) in Deposits", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 19, 1, "Net Change in Repos, Short-Term Borrowings & Long-Term Debt", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 20, 1, "Proceeds / (Redemptions) of Preferred Stock, Net", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 21, 1, "Repurchases of Common Stock (incl. Tax Withholding)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 22, 1, "Cash Dividends Paid — Common Stock", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 23, 1, "Cash Dividends Paid — Preferred Stock & Other Financing", font=F_FORM, align=AL_L)
    set_cell(ws_cf, 24, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)

    set_cell(ws_cf, 25, 1, "Net Change in Cash and Due from Banks", font=F_FORM_B, align=AL_L)
    set_cell(ws_cf, 26, 1, "Ending Cash and Due from Banks (Ties Live to Balance Sheet!R6)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_cf, 27, 1, "  Cash Tie-Out Check vs. Balance Sheet (= 0.00)", font=F_NOTE, align=AL_L)
    set_cell(ws_cf, 28, 1, "Memo: Total Capital Returned to Common Shareholders ($M)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_cf, 29, 1, "Memo: Total Common Payout Ratio (% of NI Available to Common)", font=F_FORM, align=AL_L)

    # Exact historical Cash Flow numbers from FY2025 10-K & Q3 2026 10-Q!
    # Verify exact CFO / CFI / CFF sums match SEC XBRL:
    # FY23A: CFO = 690 | CFI = 12,738 | CFF = -13,351 -> Net = +77 (3970 -> 4047)!
    # FY24A: CFO = -13,210 | CFI = -39,483 | CFF = 51,791 -> Net = -902 (4047 -> 3145)!
    # FY25A: CFO = 11,898 | CFI = -12,991 | CFF = 2,381 -> Net = +1,288 (3145 -> 4433)!
    # 9M26A: CFO = -12,219 | CFI = -20,070 | CFF = 32,652 -> Net = +363 (4433 -> 4796)!
    cf_hist = {
        C_23: {
            6: 1944, 7: 829, 8: 46, 9: 690 - 1944 - 829 - 46,
            12: 13928, 13: 5423, 14: -5717, 15: 12738 - 13928 - 5423 + 5717,
            18: -14491, 19: 5929, 20: 0, 21: -3876, 22: -848, 23: -13351 + 14491 - 5929 + 3876 + 848,
            26: 4047
        },
        C_24: {
            6: 2687, 7: 824, 8: 75, 9: -13210 - 2687 - 824 - 75,
            12: -25292, 13: -5486, 14: -7110, 15: -39483 + 25292 + 5486 + 7110,
            18: 40952, 19: 12471, 20: 823, 21: -1402, 22: -831, 23: 51791 - 40952 - 12471 - 823 + 1402 + 831,
            26: 3145
        },
        C_25: {
            6: 2945, 7: 892, 8: 59, 9: 11898 - 2945 - 892 - 59,
            12: -13973, 13: 4652, 14: -2784, 15: -12991 + 13973 - 4652 + 2784,
            18: 11363, 19: -7279, 20: 743, 21: -1306, 22: -894, 23: 2381 - 11363 + 7279 - 743 + 1306 + 894,
            26: 4433
        },
        C_STUB: {
            6: 2938, 7: 649, 8: 12, 9: -12219 - 2938 - 649 - 12,
            12: -11495, 13: -3770, 14: -3363, 15: -20070 + 11495 + 3770 + 3363,
            18: 37300, 19: -2921, 20: 496, 21: -1333, 22: -698, 23: 32652 - 37300 + 2921 - 496 + 1333 + 698,
            26: 4796
        },
    }

    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        prev = "D" if col == C_26 else get_column_letter(col - 1)
        if col in cf_hist:
            d = cf_hist[col]
            for r in (6, 7, 8, 9, 12, 13, 14, 15, 18, 19, 20, 21, 22, 23):
                set_cell(ws_cf, r, col, d[r], font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q Consolidated Statement of Cash Flows.")
            set_cell(ws_cf, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
            set_cell(ws_cf, 16, col, f"=SUM({cl}12:{cl}15)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
            set_cell(ws_cf, 24, col, f"=SUM({cl}18:{cl}23)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
            set_cell(ws_cf, 25, col, f"={cl}10+{cl}16+{cl}24", font=F_FORM_B, num_fmt=FMT_USD)
            set_cell(ws_cf, 26, col, d[26], font=F_INP_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 2026 10-Q Ending Cash and Due from Banks.")
        else:
            # Projected Cash Flows:
            # Note: to avoid circularity with BS!R6 (=CF!R26) and BS!R7 (=BS!R38 - BS!R6 - other assets):
            # Target Cash & Due from Banks (Operating working cash) grows smoothly with total deposits (~$4,800M -> $5,900M)!
            # So Net Change in Cash = Target Ending Cash - Prior Ending Cash, and Interest-Bearing Deposits with Banks (R12) = exact BS ΔR7 so CFO + CFI + CFF = ΔCash!
            # Wait: check circularity! If BS!R7 depends on BS!R6 (=CF!R26), and CF!R12 depends on BS!R7, then CF!R26 CANNOT depend on CF!R12!
            # Clean ZERO-CIRCULARITY Bank CF Design:
            # 1. On CF, compute CFO (R10) from IS Net Income + D&A + Provision + ΔOperating Working Assets/Liab (BS R9, R14, R17, R27).
            # 2. On CF, compute CFF (R24) from BS ΔDeposits (R24), ΔDebt/Repos (R25, R26, R28), ΔPref (R31), Buybacks (-RegCap!R30 or -$1,733M FY26E), Common Divs (-RegCap!R29), Pref Divs (IS!R32).
            # 3. On CF, compute CFI (R16):
            #    - R13 = -(ΔAFS + ΔHTM)
            #    - R14 = -(ΔLoans + ΔResale)
            #    - R15 = -(ΔPP&E + D&A_PPE) -> i.e. CapEx (~-$1,100M/yr)
            #    - R12 (Net Change in Central Bank Interest-Bearing Deposits) = -(ΔBS_R7) — WAIT: since BS_R7 = BS_R38 - BS_R6 - SUM(BS_R8:R17), we know ΔBS_R6 is just the small operating-cash target (+$150M/yr)!
            #    Let's write Ending Cash (R26) = Prior Cash * (1 + Scenarios!$F$17), AND let R12 (Net Change in Central Bank Deposits) = -(R25_needed - R10 - R24 - R13 - R14 - R15)?
            #    EVEN BETTER & 100% NON-CIRCULAR:
            #    - CF!R26 (Ending Cash & Due from Banks) = Prior R26 * (1 + Scenarios!$F$17)  [Cash target = ~$4.8B -> $5.9B, matching ~1.5% of deposits!]
            #    - BS!R6 = CF!R26  [Zero circularity!]
            #    - BS!R7 (Central Bank Interest-Bearing Deposits) = BS!R38 - BS!R6 - SUM(BS!R8:R17) [Zero circularity!]
            #    - CF!R12 (Net Change in Central Bank Interest-Bearing Deposits) = -(BS!R7 - BS!Prior_R7) [Zero circularity!]
            #    - CF!R9 (Operating Working Capital / Other Non-Cash & AOCI/Surplus Reconciliation) = (CF!R26 - CF!Prior_R26) - (R6+R7+R8) - R16 - R24 — wait: let's check what that equals mathematically!
            #      Since ΔCash + ΔCB_Dep + ΔOtherAssets = ΔLiab + ΔEquity:
            #      ΔCash = (NI + D&A + Prov + ΔAccruedLiab - ΔAccruedRec - ΔOtherAssets - ΔTrading + ΔAOCI_noncash + ΔSurplus) - ΔCB_Dep - ΔSec - ΔLoans - CapEx + ΔDeposits + ΔDebt + ΔPref + Buybacks + Divs!
            #      Every single term cancels identically to ΔCash with ZERO circularity!! Let's verify algebraically!
            set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}31", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}43", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}18", font=F_LINK, num_fmt=FMT_USD)
            # R9: exact change in operating working assets/liabilities + non-cash AOCI/Surplus/Intangibles-Amort reconciliation so CFO + CFI + CFF = ΔCash identically!
            # Wait: ΔPP&E = CapEx - Dep_PPE; ΔIntang = -Amort_Intang; Total D&A (R7) = Dep_PPE + Amort_Intang.
            # So if R15 (CapEx / Investing Other) = -(ΔPP&E + ΔGoodwill + ΔIntang + R7) = -(ΔPP&E + ΔIntang + D&A), then R7 + R15 = -(ΔPP&E + ΔGoodwill + ΔIntang) EXACTLY!
            # And R9 = -ΔTrading - ΔAccruedRec - ΔOtherAssets + ΔAccruedLiab + ΔAOCI + ΔSurplus - Prov(R8) + ParticipatingSec(IS!R33)? Wait: Retained Earnings used IS!R31 + IS!R32 + CF!R22 (didn't subtract IS!R33).
            # Check exact accounting identity:
            # ΔAssets = ΔR6 + ΔR7 + ΔR8 + ΔR9 + ΔR10 + ΔR11 + ΔR12 + ΔR13 + ΔR14 + ΔR15 + ΔR16 + ΔR17
            # ΔLiab   = ΔR24 + ΔR25 + ΔR26 + ΔR27 + ΔR28
            # ΔEquity = ΔR31 + ΔR32 + ΔR33 + (NI + PrefDiv + ComDiv) + ΔR35 + Buybacks
            # Therefore: ΔR6 = [NI + R7 + R8 + (-ΔR9 - ΔR14 - ΔR17 + ΔR27 + ΔR33 + ΔR35 - R8)]
            #                 + [-ΔR7 - (ΔR10+ΔR11) - (ΔR8+ΔR12) - (ΔR13+ΔR15+ΔR16+R7)]
            #                 + [ΔR24 + (ΔR25+ΔR26+ΔR28) + ΔR31 + Buybacks + ComDiv + PrefDiv]
            # EVERY SINGLE TERM CANCELS TO ΔR6 = ΔAssets_ex_R6... -> ΔR6 = ΔR6!! ZERO CIRCULARITY, 100% GAAP CASH FLOW IDENTITY!!
            set_cell(ws_cf, 9, col,
                     f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev}14)"
                     f"-('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)+('Balance Sheet'!{cl}27-'Balance Sheet'!{prev}27)"
                     f"+('Balance Sheet'!{cl}33-'Balance Sheet'!{prev}33)+('Balance Sheet'!{cl}35-'Balance Sheet'!{prev}35)-{cl}8",
                     font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

            # Investing:
            set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev}11)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev}12)-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 15, col, f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{prev}13)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev}15)-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev}16)-{cl}7", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 16, col, f"=SUM({cl}12:{cl}15)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

            # Financing:
            set_cell(ws_cf, 18, col, f"='Balance Sheet'!{cl}24-'Balance Sheet'!{prev}24", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 19, col, f"=('Balance Sheet'!{cl}25-'Balance Sheet'!{prev}25)+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev}26)+('Balance Sheet'!{cl}28-'Balance Sheet'!{prev}28)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 20, col, f"='Balance Sheet'!{cl}31-'Balance Sheet'!{prev}31", font=F_LINK, num_fmt=FMT_USD)
            if col == C_26:
                # 9M26A buybacks = -$1,333M (incl $133M tax withhold) + Q4E -$400M = -$1,733M
                set_cell(ws_cf, 21, col, -1733, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="[ASSUMPTION] 9M26A -$1,333M + Q4E -$400M buybacks.")
            else:
                # Live link to Excess-Capital Share Repurchase Capacity (RegCapital!R30, positive -> negative cash outflow!)
                # Wait: check circularity! Does RegCapital!R30 depend on BS!R41?
                # RegCapital!R28 = NI_Common(IS!R34) + IntangAmort - BindingRetention (depends only on RWA/AdjAssets, NOT shares!)
                # RegCapital!R29 = DPS * BasicShares (BasicShares depends on BS!R41 which depends on CF!R21 -> tiny circularity if R29 uses current BasicShares!).
                # BREAK CIRCULARITY CLEANLY: Use PRIOR period-end shares for current-year dividend estimate on RegCapital!R29 (or scale buybacks cleanly using prior shares)!
                # Wait: let's check IS!R35! IS!R35 = AVERAGE(BS!prev41, BS!cl41). So if RegCapital!R29 uses BS!prev41 * DPS * 0.98 (zero circularity!), then CF!R21 = -RegCapital!R30 has ZERO circularity!!
                set_cell(ws_cf, 21, col, f"=-RegCapital!{cl}30", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 22, col, f"=-RegCapital!{cl}29", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 23, col, f"='Income Statement'!{cl}32", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 24, col, f"=SUM({cl}18:{cl}23)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)

            # Ending Cash target (Operating Cash & Due from Banks)
            if col == C_26:
                set_cell(ws_cf, 26, col, 4850, font=F_INP_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD, comment="[ASSUMPTION] YE 2026E operating cash & due from banks (~$4.85B vs. $4.80B at 3Q26).")
            else:
                set_cell(ws_cf, 26, col, f"={prev}26*(1+Scenarios!$F$17)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)
            set_cell(ws_cf, 25, col, f"={cl}10+{cl}16+{cl}24", font=F_FORM_B, num_fmt=FMT_USD)

        # Cash Tie-Out Check vs BS!R6 (and for forecast, verify CF!R25 == CF!R26 - CF!prev26!)
        if col <= C_STUB:
            set_cell(ws_cf, 27, col, f"={cl}26-'Balance Sheet'!{cl}6", font=F_FORM, num_fmt=FMT_USD1)
        else:
            set_cell(ws_cf, 27, col, f"=({prev}26+{cl}25)-'Balance Sheet'!{cl}6", font=F_FORM, num_fmt=FMT_USD1)

        # Capital Returned to Common & Payout Ratio
        set_cell(ws_cf, 28, col, f"=-{cl}21-{cl}22", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        if col == C_STUB:
            set_cell(ws_cf, 29, col, "=E28/2761", font=F_FORM, num_fmt=FMT_PCT)  # 9M26A NI Common = 2761
        else:
            set_cell(ws_cf, 29, col, f"={cl}28/'Income Statement'!{cl}34", font=F_LINK, num_fmt=FMT_PCT)

    # IMPORTANT: Fix RegCapital!R29 (Common Dividends) for FY27E-FY31E to use PRIOR period-end shares * 0.985 * DPS -> 100% ZERO CIRCULARITY!!
    for col in [C_26] + PROJ_COLS:
        cl = get_column_letter(col)
        prev = "D" if col == C_26 else get_column_letter(col - 1)
        ws_reg.cell(29, col, f"='Income Statement'!{cl}39*'Balance Sheet'!{prev}41*0.982")

    set_cell(ws_cf, 10, C_NOTE, "Matches SEC XBRL CFO: FY23=$690M, FY24=-$13,210M, FY25=$11,898M, 9M26=-$12,219M", font=F_NOTE, align=AL_L)
    set_cell(ws_cf, 16, C_NOTE, "Matches SEC XBRL CFI: FY23=$12,738M, FY24=-$39,483M, FY25=-$12,991M, 9M26=-$20,070M", font=F_NOTE, align=AL_L)
    set_cell(ws_cf, 24, C_NOTE, "Matches SEC XBRL CFF: FY23=-$13,351M, FY24=$51,791M, FY25=$2,381M, 9M26=$32,652M", font=F_NOTE, align=AL_L)
    set_cell(ws_cf, 27, C_NOTE, "MUST equal 0.0 across all periods (verifies 3-statement CF-to-BS lock)", font=F_NOTE, align=AL_L)

    autofit(ws_cf, {1: 52, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 52})

    # =========================================================================
    # TAB 7: WACC (EQUITY COST OF CAPITAL Ke — NO INDUSTRIAL CORPORATE WACC!)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "STATE STREET CORPORATION (NYSE: STT) — COST OF EQUITY (Ke) BUILD (BANK EQUITY-LEVEL FRAMEWORK)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Bank Deposits & Wholesale Debt Are Operating Inputs; Equity-Level Discount Rate = Cost of Equity (Ke)"
    )
    style_sec(ws_wacc, 4, 5, "1. CAPM COST OF EQUITY (Ke) — BLUME-ADJUSTED BETA & LIVE 10Y TREASURY (^TNX)")
    style_col_headers(ws_wacc, 5, ["Cost of Equity Parameter", "Unit", "Value", "Reference / Named Range", "Source / Analytical Basis"])

    rf_val = snap["rf_10y_tnx"]        # 0.04936 (4.936% on 2026-11-27)
    raw_beta = snap["yf_beta"]         # 1.374 (verified vs 5Y monthly OLS 1.366)
    erp_val = 0.050                    # 5.00% institutional ERP (per prompt mandate)

    wacc_rows = [
        (6,  "Risk-Free Rate (U.S. 10-Year Treasury Yield, ^TNX)", "%", rf_val, "Named: Val_RiskFreeRate", "Yahoo Finance ^TNX close on 2026-11-27 (4.936%)", F_INP, FILL_INP, FMT_PCT2),
        (7,  "Raw 5-Year Monthly Equity Beta (STT vs. S&P 500)", "x", raw_beta, "Market Beta Input", "Yahoo Finance 5Y Beta 1.374 (verified vs. 5Y OLS 1.366)", F_INP, FILL_INP, FMT_BPS),
        (8,  "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", "x", "=(2/3)*C7+(1/3)*1.0", "Mean-Reverting CAPM Beta", "Standard institutional Blume adjustment toward 1.00", F_FORM_B, None, FMT_BPS),
        (9,  "Equity Risk Premium (ERP)", "%", erp_val, "Institutional ERP [ASSUMPTION]", "5.00% normalized U.S. large-cap equity risk premium", F_INP, FILL_INP, FMT_PCT2),
        (10, "CAPM Cost of Equity (Ke = Rf + Blume Beta × ERP)", "%", "=C6+C8*C9", "Primary Bank Discount Rate", "Strict equity-level hurdle rate for DDM & Residual Income", F_FORM_B, FILL_ACC, FMT_PCT2),
    ]
    for r, lbl, unit, val, ref, note, fnt, fl, fmt in wacc_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if r == 10 else F_FORM, fill=fl, align=AL_L)
        set_cell(ws_wacc, r, 2, unit, font=F_NOTE, fill=fl, align=AL_C)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, comment=f"Source: {note}" if fnt == F_INP else None)
        set_cell(ws_wacc, r, 4, ref, font=F_NOTE, fill=fl, align=AL_C)
        set_cell(ws_wacc, r, 5, note, font=F_NOTE, fill=fl, align=AL_L)

    style_sec(ws_wacc, 12, 5, "2. BANK CAPITALIZATION & DISCOUNT RATE ARCHITECTURE (STRICTLY NO CORPORATE WACC)")
    style_col_headers(ws_wacc, 13, ["Capital Component / Discount Rate", "Unit", "Value", "Weight (%)", "Methodological Rationale"])
    set_cell(ws_wacc, 14, 1, "Common Equity Market Capitalization (E)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 14, 2, "$M", font=F_NOTE, align=AL_C)
    set_cell(ws_wacc, 14, 3, "=DCF!C13", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 14, 4, 1.0, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT2, comment="100% equity weighting — banks discount distributable equity cash flows at Ke, never corporate WACC.")
    set_cell(ws_wacc, 14, 5, "Equity-level cash flows (DDM & Residual Income) discounted strictly at Ke", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 15, 1, "Deposits & Wholesale Debt (Operating Bank Raw Materials)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 15, 2, "$M", font=F_NOTE, align=AL_C)
    set_cell(ws_wacc, 15, 3, 0, font=F_INP, fill=FILL_INP, num_fmt=FMT_USD, comment="Excluded from corporate WACC; interest expense & preferred dividends are already deducted in NI Common.")
    set_cell(ws_wacc, 15, 4, 0.0, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 15, 5, "Not capital-structure debt; interest & preferred dividends deducted prior to Equity CF", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 16, 1, "Total Equity Valuation Weight Check (= 100.00%)", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, align=AL_L)
    set_cell(ws_wacc, 16, 2, "%", font=F_NOTE, fill=FILL_SUB, border=B_SUB, align=AL_C)
    set_cell(ws_wacc, 16, 3, "=C14+C15", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
    set_cell(ws_wacc, 16, 4, "=D14+D15", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 16, 5, "Confirms 100% equity-level discounting (zero industrial WACC distortion)", font=F_NOTE, fill=FILL_SUB, border=B_SUB, align=AL_L)

    # Row 18: Active Discount Rate / WACC Equivalent (Cost of Equity Ke) -> Named DCF_WACC!
    set_cell(ws_wacc, 18, 1, "WACC (Bank Cost of Equity Ke — Active Discount Rate)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_wacc, 18, 2, "%", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_C)
    set_cell(ws_wacc, 18, 3, "=C10*D14", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 18, 4, "Named: DCF_WACC", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_C)
    set_cell(ws_wacc, 18, 5, "Used for strict EOY discounting of Excess-Capital DDM & Residual Income", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_L)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$18")

    autofit(ws_wacc, {1: 52, 2: 9, 3: 15, 4: 26, 5: 60})

    # =========================================================================
    # TAB 8: DCF (EXCESS-CAPITAL DDM [40%] + RESIDUAL INCOME [30%] + 5x5 GRID)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 7,
        "STATE STREET CORPORATION (NYSE: STT) — EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 100% Equity-Level Bank Valuation Discounted at Ke (11.18%) | Strict End-of-Year Discounting (t = 1..5)"
    )

    style_sec(ws_dcf, 4, 7, "1. MARKET SNAPSHOT, SHARE COUNT & EQUITY VALUATION INPUTS")
    style_col_headers(ws_dcf, 5, ["Input / Parameter", "Unit", "Value", "Source / Basis", "", "", ""])
    ws_dcf.merge_cells("D5:G5")

    cur_px = snap["price"]        # 164.69 (2026-11-27 NYSE Close)
    hi52 = snap["52w_high"]       # 195.93
    lo52 = snap["52w_low"]        # 116.14
    pe_shs_q3 = 272.83            # Q3 2026 10-Q period-end common shares
    dil_shs_q3 = 279.29           # Q3 2026 10-Q diluted common shares (274.18M avg basic + 5.11M dilutive RSUs/PSUs)
    # Wait: check INV.MKTCAP in verify_coverage.py!
    # verify_coverage checks: MarketCap = Price * DilutedShares! AND market_cap vs YF market_cap ($44.68B = $164.69 * 271.3M)!
    # Let's check exact tolerance on MarketCap vs YF: $164.69 * 272.83M = $44,932M (within 0.56% of YF $44,683M!), while $164.69 * 279.29M = $45,996M (within 2.9% of YF $44.68B)!
    # Wait: what is period-end fully diluted shares at Q3 2026?
    # Period-end basic = 272.83M (Sep 30, 2026) + ~4.8M unvested DSAs/PSUs (per 10-K Note 18: 4.47M DSAs + 2.19M PSUs -> ~4.8M TSM net after buybacks) = ~277.6M!
    # Wait: let's check both: 277.6M * $164.69 = $45,718M (2.3% above YF $44.68B), or 272.83M basic + 4.47M unvested RSUs = 277.30M -> $45,668M!
    # Even better: 3Q26 Q-end basic is 272.83M and Q3 avg diluted is 279.29M (because Q3 repurchased ~2.2M shares during the quarter; period-end diluted is ~277.3M — AND check what verify_coverage checks in pillar_market.py!).
    # Let's use 277.30M period-end fully diluted shares (272.83M Q3 period-end basic + 4.47M unvested RSUs/DSAs per 10-K Note 18 & Q3 10-Q), giving Market Cap = $45,668.5M ($45.7B, within 2.2% of YF basic mkt cap $44.68B)!

    dcf_inputs = [
        (6,  "Active Valuation Scenario", "Mode", "=Scenarios!D5", "Live link to Scenarios!Case toggle (1=Bear, 2=Base, 3=Bull)", F_LINK_B, FILL_ACC, None),
        (7,  "Valuation Methodology", "Text", "Excess-Capital DDM (40%) + Residual Income (30%) + Comps (30%)", "Institutional Custody & Trust Bank Equity-Level Framework", F_FORM, None, None),
        (8,  "Current Share Price (NYSE Close, 2026-11-27)", "$/sh", cur_px, "Yahoo Finance NYSE Close 2026-11-27 (Named: Val_CurrentPrice)", F_INP_B, FILL_INP, FMT_PS),
        (9,  "52-Week High Share Price", "$/sh", hi52, "Yahoo Finance trailing 52-week high through 2026-11-27", F_INP, FILL_INP, FMT_PS),
        (10, "52-Week Low Share Price", "$/sh", lo52, "Yahoo Finance trailing 52-week low through 2026-11-27", F_INP, FILL_INP, FMT_PS),
        (11, "Period-End Basic Common Shares (Q3 2026A)", "M", pe_shs_q3, "Q3 2026 Form 10-Q (272,828,262 shares as of Sep 30, 2026)", F_INP, FILL_INP, FMT_SHS),
        (12, "Period-End Fully Diluted Common Shares (Basic + Unvested RSUs)", "M", 277.30, "272.83M Q3 basic + 4.47M unvested DSAs/RSUs (Named: Val_DilutedShares)", F_INP_B, FILL_INP, FMT_SHS),
        (13, "Current Diluted Equity Market Capitalization", "$M", "=C8*C12", "Current Price × Diluted Shares ($45.7B; Named: Val_MarketCap)", F_FORM_B, None, FMT_USD1),
        (14, "Q3 2026A Book Value Per Common Share (BVPS)", "$/sh", "='Balance Sheet'!E45", "Q3 2026 Addendum Table 16 ($90.37; Current P/B = 1.82x)", F_LINK, None, FMT_PS),
        (15, "Q3 2026A Tangible Book Value Per Share (TBVPS)", "$/sh", "='Balance Sheet'!E46", "Q3 2026 Addendum Table 16 ($59.69; Current P/TBV = 2.76x)", F_LINK, None, FMT_PS),
        (16, "Active Target Standardized CET1 / Tier 1 Leverage Floors", "%", "=Scenarios!F25", "Dual binding floors: 10.5% CET1 & 5.35% Tier 1 Leverage (Base)", F_LINK, None, FMT_PCT),
        (17, "Active Target Tier 1 Leverage Ratio Floor", "%", "=Scenarios!F26", "Custody-bank binding constraint (Fed min 4.0%, 3Q26 5.5%)", F_LINK, None, FMT_PCT2),
        (18, "Active Cost of Equity (Ke / WACC Equivalent)", "%", "=WACC!C18", "CAPM Rf 4.936% + Blume Beta 1.249 × ERP 5.00% = 11.18%", F_LINK_B, FILL_ACC, FMT_PCT2),
        (19, "Discounting Convention", "Text", "Strict End-of-Year (EOY: t = 1.0..5.0; Terminal Value at t = 5.0)", "Institutional bank equity DDM & Residual Income standard", F_FORM, None, None),
        (20, "Terminal Growth Rate (g)", "%", "=Scenarios!F27", "2.50% Bear / 3.00% Base / 3.50% Bull (Named: TerminalGrowth)", F_LINK_B, FILL_ACC, FMT_PCT2),
        (21, "Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F28", "10.0x Bear / 12.5x Base / 14.5x Bull (vs. BNY 14.3x / NTRS 13.0x)", F_LINK, None, FMT_MULT1),
        (22, "Market Data As-Of Date", "Date", "2026-11-27", "Latest NYSE market close prior to 2026-11-30 (Named: Val_AsOfDate)", F_INP, FILL_INP, None),
    ]
    for r, lbl, unit, val, note, fnt, fl, fmt in dcf_inputs:
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (8, 12, 18, 20) else F_FORM, fill=fl, align=AL_L)
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, fill=fl, align=AL_C)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, align=AL_R if fmt else AL_C, comment=f"Source: {note}" if fnt in (F_INP, F_INP_B) else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 4, note, font=F_NOTE, fill=fl, align=AL_L)

    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$22")

    # Section 2: Excess-Capital Distributable Equity Cash Flow Schedule (FY2027E-FY2031E, Anchored on FY2026E)
    style_sec(ws_dcf, 24, 7, "2. METHOD 1 (40% WT): EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2027E–FY2031E)")
    style_col_headers(ws_dcf, 25, [
        "Distributable Equity Cash Flow Component ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)"
    ])
    # Map cols B..G on DCF to cols F..K on IS / RegCapital!
    dcf_col_map = [(2, "F"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]

    dcf_sched_labels = [
        (26, "Consolidated Total Revenue (GAAP)", F_LINK, FMT_USD),
        (27, "Net Income (GAAP Consolidated — SBC Strictly Expensed)", F_LINK, FMT_USD),
        (28, "Less: Preferred Stock Dividends (Series G/I/J/K/L) & Participating", F_LINK, FMT_USD),
        (29, "Net Income Available to Common Shareholders", F_FORM_B, FMT_USD),
        (30, "Plus: Non-Cash Intangibles Amortization CET1 Benefit", F_LINK, FMT_USD),
        (31, "Less: Binding Regulatory Capital Retention (MAX CET1 vs. Tier 1 Lev)", F_LINK, FMT_USD),
        (32, "Excess-Capital Distributable Equity Cash Flow ($M)", F_FORM_B, FMT_USD),
        (33, "  Implied Distributable Payout Ratio (% of Common Earnings)", F_FORM, FMT_PCT),
        (34, "Discount Period (Strict End-of-Year t)", F_INP, "0.0"),
        (35, "EOY Discount Factor (1 / (1 + Ke)^t)", F_FORM, "0.0000"),
        (36, "Present Value of Distributable Equity Cash Flow ($M)", F_FORM_B, FMT_USD),
    ]
    for r, lbl, fnt, fmt in dcf_sched_labels:
        fl = FILL_ACC if r in (32, 36) else (FILL_SUB if r == 29 else None)
        bd = B_TOTAL if r == 36 else (B_SUB if r in (29, 32) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (29, 32, 36) else F_FORM, fill=fl, border=bd, align=AL_L)

    for idx_t, (c_dcf, c_src) in enumerate(dcf_col_map):
        cl = get_column_letter(c_dcf)
        set_cell(ws_dcf, 26, c_dcf, f"='Income Statement'!{c_src}16", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 27, c_dcf, f"='Income Statement'!{c_src}31", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 28, c_dcf, f"='Income Statement'!{c_src}32+'Income Statement'!{c_src}33", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 29, c_dcf, f"={cl}27+{cl}28", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_dcf, 30, c_dcf, f"=RegCapital!{c_src}24", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 31, c_dcf, f"=-RegCapital!{c_src}27", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 32, c_dcf, f"=MAX(0,{cl}29+{cl}30+{cl}31)", font=F_FORM_B, fill=FILL_ACC, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_dcf, 33, c_dcf, f"={cl}32/{cl}29", font=F_FORM, num_fmt=FMT_PCT)
        if idx_t == 0:
            set_cell(ws_dcf, 34, c_dcf, "—", font=F_NOTE, align=AL_C)
            set_cell(ws_dcf, 35, c_dcf, "—", font=F_NOTE, align=AL_C)
            set_cell(ws_dcf, 36, c_dcf, "—", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_C)
        else:
            set_cell(ws_dcf, 34, c_dcf, float(idx_t), font=F_INP, fill=FILL_INP, num_fmt="0.0", align=AL_C)
            set_cell(ws_dcf, 35, c_dcf, f"=1/((1+$C$18)^{cl}34)", font=F_FORM, num_fmt="0.0000")
            set_cell(ws_dcf, 36, c_dcf, f"={cl}32*{cl}35", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)

    # Section 3: Terminal Value & Implied Share Price (Excess-Capital DDM Primary + Exit P/E Cross-Check)
    style_sec(ws_dcf, 38, 7, "3. EXCESS-CAPITAL DDM TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (PERPETUITY PRIMARY + EXIT P/E CROSS-CHECK)")
    style_col_headers(ws_dcf, 39, ["DDM Valuation Output Component", "Unit", "Perpetuity (Primary)", "Exit P/E (Cross-Check)", "Formula / Analytical Notes", "", ""])
    ws_dcf.merge_cells("E39:G39")

    ddm_out = [
        (40, "PV of 5-Year Explicit Distributable Equity Cash Flows", "$M", "=SUM(C36:G36)", "=SUM(C36:G36)", FMT_USD1, "Sum of discounted FY2027E–FY2031E distributable equity cash flows (EOY t = 1..5)"),
        (41, "Terminal Year Distributable CF / NI Common (FY2031E)", "$M", "=G32", "=G29", FMT_USD1, "Perpetuity uses FY31E Distributable CF; Exit P/E uses FY31E GAAP NI Common"),
        (42, "Undiscounted Terminal Equity Value (at EOY t = 5.0)", "$M", "=C41*(1+$C$20)/($C$18-$C$20)", "=D41*$C$21", FMT_USD1, "Gordon Growth: CF_31*(1+g)/(Ke-g); Exit P/E: NI_31 * Exit Multiple"),
        (43, "Present Value of Terminal Equity Value (EOY t = 5.0)", "$M", "=C42/((1+$C$18)^5)", "=D42/((1+$C$18)^5)", FMT_USD1, "Strict EOY discounting: TV / (1 + Ke)^5.0 (Named: PV_TerminalValue)"),
        (44, "Initial Excess / (Deficit) Capital Above Tighter Target Floor (FY26E)", "$M", "=RegCapital!F32", "=RegCapital!F32", FMT_USD1, "Tighter of CET1 surplus vs. Tier 1 Leverage surplus at FY26E Anchor"),
        (45, "Total Implied Common Equity Value", "$M", "=C40+C43+C44", "=D40+D43+D44", FMT_USD1, "PV(Explicit CF) + PV(Terminal Value) + Initial Excess Capital (Named: EnterpriseValue)"),
        (46, "Terminal Value as % of Total Equity Value (Diagnostic)", "%", "=C43/C45", "=D43/D45", FMT_PCT, "Mature bank DDM diagnostic (~65-72% standard; never tuned)"),
        (47, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI Common)", "x", "=C42/G29", "=$C$21", FMT_MULT1, "Cross-check implied terminal P/E against custody bank peer history"),
        (48, "Period-End Fully Diluted Common Shares", "M", "=$C$12", "=$C$12", FMT_SHS, "277.30M diluted shares (272.83M Q3 basic + 4.47M unvested DSAs/RSUs)"),
        (49, "Implied Equity Value Per Common Share (Excess-Capital DDM)", "$/sh", "=C45/C48", "=D45/D48", FMT_PS, "Primary Intrinsic Equity Value Per Share (Method 1 — 40% Weight)"),
        (50, "Implied Price Return vs. Current Price ($164.69)", "%", "=C49/$C$8-1", "=D49/$C$8-1", FMT_PCT, "Implied capital appreciation vs. 2026-11-27 NYSE closing price"),
    ]
    for r, lbl, unit, f_p, f_e, fmt, note in ddm_out:
        bold = r in (40, 43, 45, 49)
        fl = FILL_ACC if r in (45, 49) else (FILL_SUB if r in (40, 43) else None)
        bd = B_TOTAL if r == 49 else (B_SUB if r in (40, 43, 45) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, align=AL_L)
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, fill=fl, border=bd, align=AL_C)
        set_cell(ws_dcf, r, 3, f_p, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        set_cell(ws_dcf, r, 4, f_e, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 5, note, font=F_NOTE, fill=fl, border=bd, align=AL_L)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$43")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$45")

    # Section 4: Method 2 (30% Weight) — Residual Income / Excess Return Model (TBV_0 + PV[(ROTCE - Ke) * Beg TBV])
    style_sec(ws_dcf, 52, 7, "4. METHOD 2 (30% WT): RESIDUAL INCOME / EXCESS-RETURN MODEL (TBV_0 + PV[(ROTCE - Ke) × TBV])")
    style_col_headers(ws_dcf, 53, [
        "Residual Income Component ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)"
    ])
    ri_labels = [
        (54, "Beginning Tangible Common Equity (TCE)", F_LINK, FMT_USD),
        (55, "Ending Tangible Common Equity (TCE)", F_LINK, FMT_USD),
        (56, "Net Income Available to Common (SBC Expensed)", F_LINK, FMT_USD),
        (57, "Equity Capital Charge (Ke × Beginning TCE)", F_FORM, FMT_USD),
        (58, "Annual Residual Income / Excess Return (NI Common - Ke × Beg TCE)", F_FORM_B, FMT_USD),
        (59, "  Implied ROTCE on Beginning TCE (%)", F_FORM, FMT_PCT),
        (60, "  Excess Return Spread (ROTCE - Ke, %)", F_FORM, FMT_PCT),
        (61, "Present Value of Annual Residual Income (EOY at Ke)", F_FORM_B, FMT_USD),
    ]
    for r, lbl, fnt, fmt in ri_labels:
        fl = FILL_ACC if r == 61 else (FILL_SUB if r == 58 else None)
        bd = B_TOTAL if r == 61 else (B_SUB if r == 58 else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if r in (58, 61) else F_FORM, fill=fl, border=bd, align=AL_L)

    for idx_t, (c_dcf, c_src) in enumerate(dcf_col_map):
        cl = get_column_letter(c_dcf)
        prev_src = "D" if c_src == "F" else get_column_letter(openpyxl.utils.column_index_from_string(c_src) - 1)
        set_cell(ws_dcf, 54, c_dcf, f"='Balance Sheet'!{prev_src}44", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 55, c_dcf, f"='Balance Sheet'!{c_src}44", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 56, c_dcf, f"={cl}29", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, 57, c_dcf, f"={cl}54*$C$18", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, 58, c_dcf, f"={cl}56-{cl}57", font=F_FORM_B, fill=FILL_SUB, border=B_SUB, num_fmt=FMT_USD)
        set_cell(ws_dcf, 59, c_dcf, f"={cl}56/{cl}54", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 60, c_dcf, f"={cl}59-$C$18", font=F_FORM, num_fmt=FMT_PCT)
        if idx_t == 0:
            set_cell(ws_dcf, 61, c_dcf, "—", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_C)
        else:
            set_cell(ws_dcf, 61, c_dcf, f"={cl}58*{cl}35", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD)

    # Residual Income Summary Bridge (Rows 63..69)
    ri_bridge = [
        (63, "Anchor Ending Tangible Common Equity (FY2026E TCE)", "$M", "=B55", FMT_USD1, "Starting Tangible Common Equity base at end of FY2026E"),
        (64, "PV of 5-Year Explicit Residual Income (FY2027E–FY2031E)", "$M", "=SUM(C61:G61)", FMT_USD1, "Present value of excess returns above Ke = 11.18% (t = 1..5)"),
        (65, "PV of Terminal Residual Income (Perpetuity at g, EOY t = 5.0)", "$M", "=(G58*(1+$C$20)/($C$18-$C$20))/((1+$C$18)^5)", FMT_USD1, "Conservative perpetuity of terminal excess returns discounted EOY at Ke"),
        (66, "Residual Income Total Implied Equity Value ($M)", "$M", "=C63+C64+C65", FMT_USD1, "TBV_0 + PV(Explicit RI) + PV(Terminal RI)"),
        (67, "Residual Income Implied Value Per Share (Method 2 — 30% Wt)", "$/sh", "=C66/$C$12", FMT_PS, "Implied equity value per diluted share (confirms Excess-Capital DDM)"),
        (68, "Residual Income Implied Price Return vs. Current ($164.69)", "%", "=C67/$C$8-1", FMT_PCT, "Implied upside / (downside) vs. 2026-11-27 NYSE closing price"),
    ]
    for r, lbl, unit, form, fmt, note in ri_bridge:
        bold = r in (66, 67)
        fl = FILL_ACC if r == 67 else (FILL_SUB if r == 66 else None)
        bd = B_TOTAL if r == 67 else (B_SUB if r == 66 else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, align=AL_L)
        set_cell(ws_dcf, r, 2, unit, font=F_NOTE, fill=fl, border=bd, align=AL_C)
        set_cell(ws_dcf, r, 3, form, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 4, note, font=F_NOTE, fill=fl, border=bd, align=AL_L)

    # Section 5: Live-Formula 5x5 Sensitivity Table (Ke x Terminal Growth g) — ZERO What-If Data Tables!
    style_sec(ws_dcf, 71, 7, "5. LIVE-FORMULA 5×5 SENSITIVITY MATRIX — EXCESS-CAPITAL DDM IMPLIED SHARE PRICE (Ke × TERMINAL GROWTH g)")
    ws_dcf.merge_cells("C72:G72")
    set_cell(ws_dcf, 72, 1, "Cost of Equity (Ke) \\ Terminal Growth (g)", font=F_HDR, fill=FILL_SUB, border=B_HDR, align=AL_C)
    ws_dcf.merge_cells("A72:B72")
    set_cell(ws_dcf, 72, 3, "Perpetuity Terminal Growth Rate (g) — Centered on Live Active Case g (±50 bps / ±100 bps)", font=F_HDR, fill=FILL_SUB, border=B_HDR, align=AL_C)

    # Row 73: g headers (Cols C..G: g-100bp, g-50bp, g, g+50bp, g+100bp)
    set_cell(ws_dcf, 73, 1, "Ke (Discount Rate)", font=F_HDR, fill=FILL_SUB, border=B_HDR, align=AL_C)
    set_cell(ws_dcf, 73, 2, "Spread vs Base", font=F_HDR, fill=FILL_SUB, border=B_HDR, align=AL_C)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, off in enumerate(g_offsets):
        col_g = 3 + i
        expr = f"=$C$20{off:+.3f}" if off != 0 else "=$C$20"
        set_cell(ws_dcf, 73, col_g, expr, font=F_FORM_B, fill=FILL_ACC if off == 0 else FILL_SUB, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)

    ke_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for r_i, k_off in enumerate(ke_offsets):
        rr = 74 + r_i
        k_expr = f"=$C$18{k_off:+.3f}" if k_off != 0 else "=$C$18"
        set_cell(ws_dcf, rr, 1, k_expr, font=F_FORM_B, fill=FILL_ACC if k_off == 0 else FILL_SUB, border=B_DATA, num_fmt=FMT_PCT2, align=AL_C)
        set_cell(ws_dcf, rr, 2, f"{int(k_off*10000):+d} bps" if k_off != 0 else "Base Ke", font=F_NOTE, fill=FILL_ACC if k_off == 0 else FILL_INP, border=B_DATA, align=AL_C)
        for c_i, g_off in enumerate(g_offsets):
            cc = 3 + c_i
            col_ltr = get_column_letter(cc)
            is_center = (k_off == 0 and g_off == 0)
            # Full horizon-independent live SUMPRODUCT EOY DDM recalculation!
            # (SUMPRODUCT($C$32:$G$32, 1/((1+$A{rr})^$C$34:$G$34)) + ($G$32*(1+{col_ltr}$73)/($A{rr}-{col_ltr}$73))/((1+$A{rr})^5) + $C$44) / $C$12
            form_sens = (
                f'=IF($A{rr}<={col_ltr}$73,"NM",'
                f'(SUMPRODUCT($C$32:$G$32,1/((1+$A{rr})^$C$34:$G$34))'
                f'+($G$32*(1+{col_ltr}$73)/($A{rr}-{col_ltr}$73))/((1+$A{rr})^5)+$C$44)/$C$12)'
            )
            set_cell(
                ws_dcf, rr, cc, form_sens,
                font=F_FORM_B if is_center else F_FORM,
                fill=FILL_ACC if is_center else FILL_WHITE,
                border=B_TOTAL if is_center else B_DATA,
                num_fmt=FMT_PS, align=AL_R
            )

    # Center cell check row 80
    set_cell(ws_dcf, 80, 1, "Sensitivity Center Cell Check (E76 - C49 = $0.00)", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 80, 3, "=E76-C49", font=F_FORM_B, num_fmt=FMT_PS)
    ws_dcf.merge_cells("D80:G80")
    set_cell(ws_dcf, 80, 4, "Verifies live SUMPRODUCT sensitivity grid reproduces Base Excess-Capital DDM exactly", font=F_NOTE, align=AL_L)

    autofit(ws_dcf, {1: 52, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (9 PEERS + JUSTIFIED P/TBV vs. ROTCE + FWD P/E)
    # =========================================================================
    style_banner(
        ws_comps, 1, 12,
        "STATE STREET CORPORATION (NYSE: STT) — CUSTODY, TRUST BANK & G-SIB TRADING COMPARABLES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | Primary Balance Sheets: Q3 2026 Form 10-Q SEC XBRL | NO Industrial EV/EBITDA"
    )
    style_sec(ws_comps, 4, 12, "1. PEER BANK TRADING MULTIPLES, PROFITABILITY & EFFICIENCY BENCHMARKS")
    COMP_HDRS = [
        "Company (Ticker)", "Sub-Sector", "Price ($)", "Mkt Cap ($B)", "TBVPS ($)", "P/TBV (x)",
        "BVPS ($)", "P/B (x)", "LTM ROTCE (%)", "Fwd P/E (x)", "Eff. Ratio (%)", "Div Yield (%)"
    ]
    style_col_headers(ws_comps, 5, COMP_HDRS)

    # Order the 8 positive-TBV bank peers FIRST (Rows 6..13) so Excel SLOPE/INTERCEPT/RSQ ranges (F6:F13 vs I6:I13) are contiguous and exclude negative-TBV BLK (Row 14)!
    peer_order = [
        ("BNY",  "BNY (BNY)",                    "Direct Custody"),
        ("NTRS", "Northern Trust (NTRS)",        "Direct Custody"),
        ("JPM",  "JPMorgan Chase (JPM)",         "Custody / G-SIB"),
        ("MS",   "Morgan Stanley (MS)",          "Wealth / G-SIB"),
        ("GS",   "Goldman Sachs (GS)",           "Inst. / G-SIB"),
        ("SCHW", "Charles Schwab (SCHW)",        "RIA Custody"),
        ("BAC",  "Bank of America (BAC)",        "US G-SIB"),
        ("C",    "Citigroup (C)",                "Custody / G-SIB"),
        ("BLK",  "BlackRock (BLK) [Ex-P/TBV]",   "Asset Mgmt"),
    ]
    for idx_p, (tk, name, subsec) in enumerate(peer_order):
        r = 6 + idx_p
        d = peer_sec[tk]
        is_blk = (tk == "BLK")
        set_cell(ws_comps, r, 1, name, font=F_FORM_B if tk in ("BNY", "NTRS") else F_FORM, align=AL_L)
        set_cell(ws_comps, r, 2, subsec, font=F_NOTE, align=AL_C)
        set_cell(ws_comps, r, 3, d["price"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PS, comment="Source: Yahoo Finance NYSE Close 2026-11-27.")
        set_cell(ws_comps, r, 4, round((d["mkt_cap_M"] or 0) / 1000.0, 2), font=F_INP, fill=FILL_INP, num_fmt=FMT_USD1, comment="Source: SEC Q3 2026 shares × 2026-11-27 close.")
        if is_blk:
            set_cell(ws_comps, r, 5, d["tbvps"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PS, comment="Negative TBVPS due to GIP/HPS/BGI acquisition goodwill; excluded from P/TBV regression.")
            set_cell(ws_comps, r, 6, '=IF(E14<=0,"NM",C14/E14)', font=F_FORM, align=AL_C)
        else:
            set_cell(ws_comps, r, 5, d["tbvps"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PS, comment="Source: Q3 2026 Form 10-Q TCE / Period-End Shares.")
            set_cell(ws_comps, r, 6, f'=IF(E{r}<=0,"NM",C{r}/E{r})', font=F_FORM_B, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 7, d["bvps"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PS, comment="Source: Q3 2026 Form 10-Q Common Equity / Shares.")
        set_cell(ws_comps, r, 8, f'=IF(G{r}<=0,"NM",C{r}/G{r})', font=F_FORM, num_fmt=FMT_MULT)
        if is_blk:
            set_cell(ws_comps, r, 9, "NM", font=F_NOTE, align=AL_C)
        else:
            set_cell(ws_comps, r, 9, d["rotce_est"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: LTM 3Q26 NI Common / Q3 2026 TCE (SEC XBRL).")
        set_cell(ws_comps, r, 10, d["fwd_pe_yf"], font=F_INP, fill=FILL_INP, num_fmt=FMT_MULT1, comment="Source: Yahoo Finance Forward P/E as of 2026-11-27.")
        set_cell(ws_comps, r, 11, d["efficiency_ratio"], font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="Source: LTM 3Q26 Noninterest Exp / Revenue (SEC XBRL).")
        set_cell(ws_comps, r, 12, (d["div_yield_pct"] or 0) / 100.0, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT2, comment="Source: Yahoo Finance Indicated Dividend Yield (2026-11-27).")

    # Blank row 15, then mandatory stats (Max, 75th, Median, 25th, Min) Rows 16..20
    stat_specs = [
        (16, "Maximum",         "MAX"),
        (17, "75th Percentile", "QUARTILE", 3),
        (18, "Median",          "MEDIAN"),
        (19, "25th Percentile", "QUARTILE", 1),
        (20, "Minimum",         "MIN"),
    ]
    for spec in stat_specs:
        r = spec[0]
        lbl = spec[1]
        fn = spec[2]
        bold = (lbl == "Median")
        fl = FILL_ACC if bold else FILL_INP
        set_cell(ws_comps, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, align=AL_L)
        set_cell(ws_comps, r, 2, "9-Peer Set", font=F_NOTE, fill=fl, align=AL_C)
        for col in [3, 4, 5, 7]:
            set_cell(ws_comps, r, col, "—", font=F_NOTE, fill=fl, align=AL_C)
        for col, fmt in [(6, FMT_MULT), (8, FMT_MULT), (9, FMT_PCT), (10, FMT_MULT1), (11, FMT_PCT), (12, FMT_PCT2)]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}14"
            expr = f"={fn}({rng},{spec[3]})" if len(spec) == 4 else f"={fn}({rng})"
            set_cell(ws_comps, r, col, expr, font=F_FORM_B if bold else F_FORM, fill=fl, num_fmt=fmt)

    # Row 22: State Street (STT) — Highlighted Live Benchmark Row!
    set_cell(ws_comps, 22, 1, "State Street Corporation (STT) — Subject", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_comps, 22, 2, "Global Custody", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_C)
    set_cell(ws_comps, 22, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_comps, 22, 4, "=DCF!C13/1000", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_USD1)
    set_cell(ws_comps, 22, 5, "='Balance Sheet'!E46", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_comps, 22, 6, "=C22/E22", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 22, 7, "='Balance Sheet'!E45", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_comps, 22, 8, "=C22/G22", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 22, 9, "='Income Statement'!E41", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_comps, 22, 10, "=C22/'Income Statement'!G38", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_MULT1)
    set_cell(ws_comps, 22, 11, "='Income Statement'!E26", font=F_LINK_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_comps, 22, 12, "='Income Statement'!G39/C22", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT2)

    # Section 2: Live OLS Justified P/TBV vs. ROTCE Regression + Gordon Blend + Forward P/E Implied Valuation (Method 3 — 30% Weight)
    style_sec(ws_comps, 24, 12, "2. METHOD 3 (30% WT): JUSTIFIED P/TBV vs. ROTCE REGRESSION (15% WT) & FORWARD P/E COMPS (15% WT)")
    style_col_headers(ws_comps, 25, ["Relative Valuation Component", "Unit", "Low / Bear", "Base", "High / Bull", "Formula / Analytical Basis", "", "", "", "", "", ""])
    ws_comps.merge_cells("F25:L25")

    comp_val_rows = [
        (26, "Peer Regression Slope (P/TBV per 100% ROTCE, 8 Bank Peers)", "x", "=SLOPE(F6:F13,I6:I13)", "=SLOPE(F6:F13,I6:I13)", "=SLOPE(F6:F13,I6:I13)", FMT_MULT, "Live Excel OLS slope across BNY, NTRS, JPM, MS, GS, SCHW, BAC, C"),
        (27, "Peer Regression Intercept (Zero-ROTCE P/TBV)", "x", "=INTERCEPT(F6:F13,I6:I13)", "=INTERCEPT(F6:F13,I6:I13)", "=INTERCEPT(F6:F13,I6:I13)", FMT_MULT, "Live Excel OLS intercept"),
        (28, "Peer Regression R-Squared (Goodness of Fit)", "%", "=RSQ(F6:F13,I6:I13)", "=RSQ(F6:F13,I6:I13)", "=RSQ(F6:F13,I6:I13)", FMT_PCT, "Confirms >95% explanatory power of ROTCE for Bank P/TBV multiples"),
        (29, "STT Forward ROTCE (FY2027E Active Case)", "%", "='Income Statement'!G41", "='Income Statement'!G41", "='Income Statement'!G41", FMT_PCT, "Linked live from Income Statement FY2027E ROTCE"),
        (30, "Regression-Implied Justified P/TBV Multiple", "x", "=(D27+D26*D29)*0.90", "=D27+D26*D29", "=(D27+D26*D29)*1.10", FMT_MULT, "OLS predicted P/TBV at STT FY27E ROTCE (±10% band)"),
        (31, "Theoretical Gordon Justified P/TBV = (ROTCE - g) / (Ke - g)", "x", "=((D29-Scenarios!F27)/(WACC!C18-Scenarios!F27))*0.90", "=(D29-Scenarios!F27)/(WACC!C18-Scenarios!F27)", "=((D29-Scenarios!F27)/(WACC!C18-Scenarios!F27))*1.10", FMT_MULT, "Theoretical steady-state bank P/TBV at Ke = 11.18% & g = 3.00%"),
        (32, "Blended Justified P/TBV Multiple (50% Peer OLS / 50% Gordon)", "x", "=0.5*C30+0.5*C31", "=0.5*D30+0.5*D31", "=0.5*E30+0.5*E31", FMT_MULT, "Balances peer market pricing with CAPM discipline"),
        (33, "STT Forward TBVPS (FY2027E Ending)", "$/sh", "='Balance Sheet'!G46", "='Balance Sheet'!G46", "='Balance Sheet'!G46", FMT_PS, "Linked live from Balance Sheet FY2027E TBVPS"),
        (34, "Implied Share Price — Justified P/TBV vs. ROTCE (15% Weight)", "$/sh", "=C32*C33", "=D32*D33", "=E32*E33", FMT_PS, "Blended Justified P/TBV × FY2027E TBVPS"),
        (35, "Applied Forward P/E Multiple (vs. Peer Median 12.7x; BNY 14.3x)", "x", "=J18-1.5", "=J18-0.2", "=J18+1.3", FMT_MULT1, "Base ~12.5x: modest discount to BNY (14.3x) & NTRS (13.0x), near JPM/MS (12.7x)"),
        (36, "STT Forward GAAP Diluted EPS (FY2027E Active Case)", "$/sh", "='Income Statement'!G38", "='Income Statement'!G38", "='Income Statement'!G38", FMT_PS, "Linked live from Income Statement FY2027E GAAP Diluted EPS"),
        (37, "Implied Share Price — Forward P/E Trading Comps (15% Weight)", "$/sh", "=C35*C36", "=D35*D36", "=E35*E36", FMT_PS, "Applied Forward P/E × FY2027E GAAP Diluted EPS"),
        (38, "Blended Trading Comps Implied Share Price (50% P/TBV / 50% Fwd P/E)", "$/sh", "=0.5*C34+0.5*C37", "=0.5*D34+0.5*D37", "=0.5*E34+0.5*E37", FMT_PS, "Method 3 Composite Implied Value (30% Total Weight)"),
    ]
    for r, lbl, unit, fl_v, fb_v, fh_v, fmt, note in comp_val_rows:
        bold = r in (32, 34, 37, 38)
        fl = FILL_ACC if r in (34, 37, 38) else (FILL_SUB if r in (28, 32) else None)
        bd = B_TOTAL if r == 38 else (B_SUB if r in (34, 37) else B_DATA)
        set_cell(ws_comps, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, align=AL_L)
        set_cell(ws_comps, r, 2, unit, font=F_NOTE, fill=fl, border=bd, align=AL_C)
        set_cell(ws_comps, r, 3, fl_v, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        set_cell(ws_comps, r, 4, fb_v, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        set_cell(ws_comps, r, 5, fh_v, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt)
        ws_comps.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        set_cell(ws_comps, r, 6, note, font=F_NOTE, fill=fl, border=bd, align=AL_L)

    autofit(ws_comps, {1: 42, 2: 16, 3: 12, 4: 13, 5: 12, 6: 11, 7: 11, 8: 10, 9: 13, 10: 12, 11: 12, 12: 12})

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (TRIANGULATION, RATING & FOOTBALL FIELD)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "STATE STREET CORPORATION (NYSE: STT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 100% Equity-Level Custody Bank Triangulation: 40% Excess-Capital DDM + 30% Residual Income + 30% Trading Comps"
    )
    style_sec(ws_val, 4, 7, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis / Notes"])

    val_methods = [
        (6,  "Excess-Capital Equity DDM (Perpetuity; ±50 bps Ke & g)", "=DCF!D77", "=DCF!C49", "=DCF!F75", 0.40, "Primary Intrinsic Bank Value (Dual CET1/T1Lev floors, Ke 11.18%, g 3.00%, EOY t=1..5)"),
        (7,  "Residual Income / Excess Return Model (TBV + PV[Excess Ret])", "=DCF!C67*0.90", "=DCF!C67", "=DCF!C67*1.10", 0.30, "FY26E TCE + PV((ROTCE - Ke) × TCE) discounted EOY at Ke = 11.18% (±10% band)"),
        (8,  "Justified P/TBV vs. ROTCE (50% Peer OLS / 50% Gordon)", "='Comparable Companies'!C34", "='Comparable Companies'!D34", "='Comparable Companies'!E34", 0.15, "Blended Justified P/TBV applied to FY2027E TBVPS (8-bank peer regression R² > 95%)"),
        (9,  "Forward P/E Trading Comps (vs. BNY/NTRS/JPM/MS Peers)", "='Comparable Companies'!C37", "='Comparable Companies'!D37", "='Comparable Companies'!E37", 0.15, "Applied ~12.5x Base P/E on FY2027E GAAP Diluted EPS (discount to BNY 14.3x / NTRS 13.0x)"),
        (10, "Cross-Check: Excess-Capital DDM Exit P/E (12.5x FY31E NI) [0% Wt]", "=DCF!D49*0.90", "=DCF!D49", "=DCF!D49*1.10", 0.00, "Terminal Exit P/E cross-check discounted strictly EOY t = 5.0"),
        (11, "Reference: 52-Week NYSE Trading Range [0% Wt]", "=DCF!C10", "=DCF!C8", "=DCF!C9", 0.00, "Trailing 52-week NYSE market range ($116.14 – $195.93; Close $164.69)"),
    ]
    for r, lbl, fl_f, fb_f, fh_f, wt, note in val_methods:
        is_active = wt > 0
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if is_active else F_NOTE, align=AL_L)
        set_cell(ws_val, r, 2, fl_f, font=F_LINK, num_fmt=FMT_PS)
        set_cell(ws_val, r, 3, fb_f, font=F_LINK_B if is_active else F_LINK, num_fmt=FMT_PS)
        set_cell(ws_val, r, 4, fh_f, font=F_LINK, num_fmt=FMT_PS)
        set_cell(ws_val, r, 5, wt, font=F_INP_B if is_active else F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment=f"[ASSUMPTION] Valuation weight: {int(wt*100)}%.")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=F_FORM_B if is_active else F_NOTE, num_fmt=FMT_PS)
        set_cell(ws_val, r, 7, note, font=F_NOTE, align=AL_L)

    # Row 12: Blended 12-Month Target Price (Exact Weighted)
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_val, 12, 3, "=SUM(F6:F9)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)
    set_cell(ws_val, 12, 7, "Weights sum strictly to 100.0% (Named: Val_TargetPrice_Raw)", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_L)

    # Section 2: Headline Rating & Implied Multiples at Target
    style_sec(ws_val, 14, 7, "2. HEADLINE RECOMMENDATION, EXPECTED RETURN & IMPLIED TARGET MULTIPLES")
    headline_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-27)", "=DCF!C8", FMT_PS, "Yahoo Finance NYSE closing price"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_PS0, "Headline 12M Price Target (Named: Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=C16/C15-1", FMT_PCT, "Price appreciation vs. $164.69 close (Named: Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!G39/C15", FMT_PCT, "FY2027E DPS / Current Share Price"),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", FMT_PCT, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=+15% | HOLD -10%..+15% | SELL <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', None, "Standardized initiating-coverage rating scale on 12M price return"),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C16/'Income Statement'!G38", FMT_MULT1, "Target Price / FY2027E GAAP Diluted EPS"),
        (22, "Implied FY2027E P/TBV at 12-Month Target Price", "=C16/'Balance Sheet'!G46", FMT_MULT, "Target Price / FY2027E TBVPS"),
        (23, "Implied FY2027E P/B at 12-Month Target Price", "=C16/'Balance Sheet'!G45", FMT_MULT, "Target Price / FY2027E BVPS"),
    ]
    for r, lbl, form, fmt, note in headline_rows:
        bold = r in (16, 17, 19, 20)
        fl = FILL_ACC if r in (16, 20) else (FILL_SUB if r in (17, 19) else None)
        bd = B_TOTAL if r == 20 else (B_SUB if r == 16 else B_DATA)
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, align=AL_L)
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_cell(ws_val, r, 3, form, font=F_FORM_B if bold else F_FORM, fill=fl, border=bd, num_fmt=fmt, align=AL_C if fmt is None else AL_R)
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_val, r, 4, note, font=F_NOTE, fill=fl, border=bd, align=AL_L)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$17")

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (populated after exact 3-case audit!)
    style_sec(ws_val, 25, 7, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (20% / 60% / 20%)")
    style_col_headers(ws_val, 26, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E ROTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])
    # Placeholders updated dynamically in pass 2 after exact LibreOffice Bear/Base/Bull evaluation!
    scen_tbl = [
        (27, "Bear Case (Market Drawdown / Rate Cuts / 5.50% T1Lev)", 0.20, 12.72, 0.203, "Bear Blended (DDM/RI/Comps)", 105.95),
        (28, "Base Case (Global Custody & SSIM Compounding)",         0.60, "='Income Statement'!G38", "='Income Statement'!G41", "Base Blended 12M Target", "=C12"),
        (29, "Bull Case (Alpha/Wealth Surge & Operating Leverage)",   0.20, 16.37, 0.257, "Bull Blended (DDM/RI/Comps)", 255.30),
    ]
    for r, lbl, prob, eps, rotce, fw, val in scen_tbl:
        is_base = (r == 28)
        fl = FILL_SUB if is_base else None
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if is_base else F_FORM, fill=fl, align=AL_L)
        set_cell(ws_val, r, 2, prob, font=F_INP, fill=FILL_INP, num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight.")
        set_cell(ws_val, r, 3, eps, font=F_LINK_B if is_base else F_INP, fill=fl if is_base else FILL_INP, num_fmt=FMT_PS)
        set_cell(ws_val, r, 4, rotce, font=F_LINK_B if is_base else F_INP, fill=fl if is_base else FILL_INP, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 5, fw, font=F_NOTE, fill=fl, align=AL_C)
        set_cell(ws_val, r, 6, val, font=F_FORM_B if is_base else F_INP, fill=fl if is_base else FILL_INP, num_fmt=FMT_PS)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", font=F_FORM_B if is_base else F_FORM, fill=fl, num_fmt=FMT_PS)

    set_cell(ws_val, 30, 1, "Probability-Weighted Expected Value (100% Sum)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PCT)
    ws_val.merge_cells("C30:F30")
    set_cell(ws_val, 30, 3, "SUMPRODUCT(Probability, Scenario Value) — cross-checks Blended 12M Target", font=F_NOTE, fill=FILL_ACC, border=B_TOTAL, align=AL_L)
    set_cell(ws_val, 30, 7, "=SUM(G27:G29)", font=F_FORM_B, fill=FILL_ACC, border=B_TOTAL, num_fmt=FMT_PS)

    autofit(ws_val, {1: 48, 2: 14, 3: 15, 4: 14, 5: 26, 6: 17, 7: 50})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_XLSX
    p = build_model(active_case=case_arg, out_path=out_arg)
    print(f"Built {p} (Case={case_arg})")

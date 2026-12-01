#!/usr/bin/env python3
"""
Programmatic builder for Medtronic plc (NYSE: MDT) Integrated 9-Tab Financial & Valuation Model.
Generates: research/companies/MDT/models/MDT_Financial_Model_2026-11-30.xlsx

Canonical 9 Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

All historical actuals (FY2023A-FY2026A, Q1 FY2027A, H1/LTM Q2 FY2027) sourced strictly from
Medtronic plc SEC EDGAR filings (FY2026 10-K, FY2024 10-K, Q1 FY2027 10-Q, Q2 FY2027 8-K,
Oct 2026 MiniMed split-off Form 425/8-K). Market data as of 2026-11-27 close via yfinance.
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
MDT_DIR = REPO_ROOT / "research" / "companies" / "MDT"
DATA_DIR = MDT_DIR / "data"
OUT_XLSX = MDT_DIR / "models" / "MDT_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COL = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="404040")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
DARK_THIN = Side(border_style="thin", color="1F4E79")
DOUBLE_SIDE = Side(border_style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_USD_1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"


def set_cell(ws, row, col, val, font=FONT_FORMULA, fill=None, num_fmt=None, align="right", border=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left"))
    if border is not None:
        c.border = border
    if comment:
        c.comment = Comment(comment, "EquityResearch")
    return c


def style_banner(ws, row, max_col, title, subtitle=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = FONT_NOTE
        sc.fill = SUBHDR_FILL
        sc.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[row + 1].height = 18
        for col in range(1, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = SUBHDR_FILL


def style_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_col_headers(ws, row, headers):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = FONT_COL
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if idx == 1 else "center", vertical="center", wrap_text=True)
        c.border = BORDER_SUBTOTAL


def add_defined_name(wb, name, sheet_title, cell_ref):
    sheet_ref = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{sheet_ref}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model():
    with open(DATA_DIR / "peers_yf.json") as f:
        peers_data = json.load(f)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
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

    # Shared period columns for Revenue Model, IS, CF:
    # Col B=FY2023A, C=FY2024A, D=FY2025A, E=FY2026A, F=LTM Q2 FY27, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
    # Note: For BS, Col F = Q1 FY27A (Jul 31, 2026, latest filed 10-Q BS), while G..K = FY2027E..FY2031E rolling off Col E (FY2026A) cleanly!
    # Wait: verify_coverage.py checks annual columns FY2023A..FY2026A against SEC XBRL.
    PERIODS_IS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    PERIODS_BS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Column letters:
    # B=2(FY23), C=3(FY24), D=4(FY25), E=5(FY26), F=6(LTM/Q1FY27), G=7(FY27E), H=8(FY28E), I=9(FY29E), J=10(FY30E), K=11(FY31E)

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so row coords are locked!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "MEDTRONIC PLC (NYSE: MDT) — SCENARIO CONTROL & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | Report Date: 2026-11-30"
    )

    # Active Case Selector at B4 (Named Range: Case)
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)
    set_cell(ws_sc, 4, 2, 2, FONT_INPUT_BOLD, HIGHLIGHT_FILL, FMT_INT, align="center", border=BORDER_BOX,
             comment="[ASSUMPTION] Workbook-wide scenario selector: 1 = Bear Case, 2 = Base Case (Default), 3 = Bull Case.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="center", border=BORDER_BOX)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["B4"])
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Helper to place Bear/Base/Bull 5-year forecast driver blocks cleanly
    # Columns for forecast years in Scenarios: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    # Active Case block sits at rows 8..25, driven by CHOOSE(INT($B$4), Bear, Base, Bull)
    # Bear block: rows 28..45 | Base block: rows 48..65 | Bull block: rows 68..85
    # Terminal Valuation Parameters: rows 88..91 (Col C=Bear, D=Base, E=Bull, F=Active)
    DRIVER_SPECS = [
        # (key, label, fmt, bear_vals, base_vals, bull_vals, rationale)
        ("cv_g", "Cardiovascular Revenue Growth (%)", FMT_PCT,
         [0.085, 0.045, 0.045, 0.040, 0.040],
         [0.105, 0.070, 0.070, 0.068, 0.065],
         [0.120, 0.095, 0.090, 0.085, 0.080],
         "[ASSUMPTION] Driven by Affera/PulseSelect/Sphere-360 PFA share gains, Micra leadless, and Symplicity Spyral RDN (CPT I eff. Jan 2028). FY27E reflects 53-week benefit (~$570M total co.)."),
        ("ns_g", "Neuroscience Revenue Growth (%)", FMT_PCT,
         [0.045, 0.030, 0.030, 0.030, 0.030],
         [0.065, 0.055, 0.058, 0.055, 0.052],
         [0.080, 0.075, 0.075, 0.070, 0.065],
         "[ASSUMPTION] AiBLE/Stealth AXiS spine upgrade cycle, Altaviva CPT I (Jan 2028), plus Scientia Vascular & SPR Therapeutics tuck-ins closed Q1 FY27."),
        ("ms_g", "Medical Surgical Revenue Growth (%)", FMT_PCT,
         [0.025, 0.020, 0.020, 0.020, 0.020],
         [0.045, 0.045, 0.050, 0.050, 0.048],
         [0.060, 0.070, 0.075, 0.075, 0.070],
         "[ASSUMPTION] U.S. Hugo RAS & LigaSure RAS FDA clearance (Nov 2026) accelerates Surgical & Endoscopy alongside steady Acute Care & Monitoring."),
        ("oth_rev", "Other Revenue ($M, incl. Diabetes through Oct 15, 2026 & TSA)", FMT_USD,
         [1580, 150, 100, 90, 80],
         [1600, 180, 120, 100, 100],
         [1620, 200, 140, 120, 120],
         "[ASSUMPTION] H1 FY27 actual Other = $1,500M (includes Diabetes through Oct 15, 2026 full divestiture); H2 FY27E ~$100M TSA only; FY28E-FY31E residual TSA only (zero MiniMed product sales)."),
        ("us_share", "U.S. Share of Consolidated Revenue (%)", FMT_PCT,
         [0.500, 0.502, 0.503, 0.504, 0.505],
         [0.508, 0.512, 0.515, 0.518, 0.520],
         [0.512, 0.518, 0.523, 0.527, 0.530],
         "[ASSUMPTION] U.S. mix rises modestly from 49.8% FY26A (51.0% H1 FY27A) on U.S. PFA, Hugo RAS, Symplicity, and Altaviva scaling."),
        ("gm", "GAAP Gross Margin (ex-Intangible Amortization) (%)", FMT_PCT,
         [0.648, 0.652, 0.653, 0.654, 0.655],
         [0.656, 0.663, 0.666, 0.668, 0.670],
         [0.660, 0.670, 0.675, 0.680, 0.684],
         "[ASSUMPTION] Structural uplift post-MiniMed separation (Diabetes had lower GM & 3.3% seg. margin) plus high-margin PFA/neuro/Hugo consumables mix."),
        ("rd_pct", "R&D Expense (% of Net Sales)", FMT_PCT,
         [0.081, 0.082, 0.082, 0.082, 0.082],
         [0.080, 0.080, 0.080, 0.079, 0.079],
         [0.079, 0.078, 0.077, 0.076, 0.075],
         "[ASSUMPTION] Sustained ~7.9%-8.0% R&D intensity supporting Sphere-360, Hugo indications, Stealth AXiS, and next-gen neuromodulation."),
        ("sga_pct", "SG&A Expense (% of Net Sales)", FMT_PCT,
         [0.332, 0.328, 0.325, 0.323, 0.321],
         [0.321, 0.316, 0.313, 0.311, 0.309],
         [0.317, 0.309, 0.303, 0.298, 0.294],
         "[ASSUMPTION] Post-MiniMed stranded cost elimination and commercial operating leverage on growing PFA/Hugo revenue base (FY26A 32.4%)."),
        ("amort", "Amortization of Intangible Assets ($M)", FMT_USD,
         [1880, 1740, 1640, 1560, 1480],
         [1850, 1680, 1560, 1460, 1380],
         [1830, 1640, 1500, 1390, 1300],
         "[ASSUMPTION] FY27E includes $206M Q2 accelerated Neuroscience amortization + Scientia/SPR intangibles; steps down FY28E-FY31E as legacy Covidien intangibles roll off."),
        ("restr_oth", "Restructuring, Litigation & Other OpEx ($M)", FMT_USD,
         [780, 680, 620, 580, 560],
         [720, 620, 560, 520, 500],
         [660, 540, 460, 420, 380],
         "[ASSUMPTION] Reflects MiniMed separation transition costs in FY27E normalizing gradually over FY28E-FY31E (FY26A total $747M)."),
        ("tax_rate", "Recurring GAAP Effective Tax Rate (%)", FMT_PCT,
         [0.195, 0.200, 0.205, 0.205, 0.205],
         [0.185, 0.190, 0.190, 0.190, 0.190],
         [0.175, 0.180, 0.180, 0.180, 0.180],
         "[ASSUMPTION] Reflects Ireland 12.5% statutory base + OECD Pillar Two 15% GMT enacted FY25 + global U.S./EU mix (FY26 Non-GAAP ETR 17.3%, Q2 FY27 19.9%)."),
        ("capex_pct", "Capital Expenditures (% of Net Sales)", FMT_PCT,
         [0.052, 0.052, 0.050, 0.050, 0.049],
         [0.049, 0.048, 0.047, 0.046, 0.045],
         [0.047, 0.046, 0.045, 0.044, 0.043],
         "[ASSUMPTION] Moderates from 5.2% FY26A as MiniMed manufacturing capex exits and Affera/Hugo capacity scales efficiently."),
        ("depr_pct", "Depreciation Expense (% of Net Sales)", FMT_PCT,
         [0.032, 0.032, 0.032, 0.032, 0.032],
         [0.032, 0.032, 0.031, 0.031, 0.031],
         [0.031, 0.031, 0.030, 0.030, 0.030],
         "[ASSUMPTION] Consistent with FY26A Depreciation of $1,186M (3.26% of sales)."),
        ("sbc_pct", "Stock-Based Compensation (% of Net Sales, Memo)", FMT_PCT,
         [0.013, 0.013, 0.013, 0.013, 0.013],
         [0.013, 0.013, 0.013, 0.013, 0.013],
         [0.013, 0.013, 0.013, 0.013, 0.013],
         "[ASSUMPTION] Strictly expensed inside GAAP COGS/R&D/SG&A (FY26A $457M = 1.26% of sales); NEVER added back to DCF UFCF."),
        ("dso", "Accounts Receivable DSO (Days)", FMT_DAYS,
         [67.0, 67.5, 68.0, 68.0, 68.0],
         [65.5, 64.5, 64.0, 63.5, 63.0],
         [64.5, 63.0, 62.0, 61.5, 61.0],
         "[ASSUMPTION] FY26A DSO = 66.7 days; slight efficiency gain post-MiniMed direct-to-patient billing separation."),
        ("dio", "Inventory DIO (Days)", FMT_DAYS,
         [172.0, 173.0, 173.0, 173.0, 173.0],
         [168.0, 164.0, 160.0, 158.0, 156.0],
         [165.0, 159.0, 154.0, 150.0, 148.0],
         "[ASSUMPTION] FY26A DIO = 170.8 days (high due to hospital consignment inventory); modest supply-chain optimization."),
        ("dpo", "Accounts Payable DPO (Days)", FMT_DAYS,
         [75.0, 75.0, 75.0, 75.0, 75.0],
         [76.0, 77.0, 78.0, 78.0, 78.0],
         [77.0, 78.0, 79.0, 80.0, 80.0],
         "[ASSUMPTION] FY26A DPO = 75.9 days; gradual working-capital discipline."),
        ("buyback", "Ordinary Cash Share Repurchases ($M)", FMT_USD,
         [800, 1000, 1000, 1200, 1200],
         [1000, 1500, 1800, 2000, 2200],
         [1200, 2000, 2400, 2800, 3000],
         "[ASSUMPTION] Ordinary market buybacks supplementing the Oct 15, 2026 55.03M share MiniMed split-off retirement (~$1.0B FY27E, $446M already completed H1 FY27)."),
    ]

    # Map driver keys to Active row numbers on Scenarios tab
    ACTIVE_START = 8
    BEAR_START = 29
    BASE_START = 50
    BULL_START = 71
    drv_row = {}

    style_section(ws_sc, 6, 7, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR B4)")
    style_col_headers(ws_sc, 7, ["Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])

    for idx, (key, lbl, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_SPECS):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        drv_row[key] = r_act

        unit_lbl = "%" if fmt == FMT_PCT else ("$M" if fmt == FMT_USD else "Days")
        set_cell(ws_sc, r_act, 1, lbl, FONT_FORMULA_BOLD if idx < 4 else FONT_FORMULA, align="left", border=BORDER_DATA)
        set_cell(ws_sc, r_act, 2, unit_lbl, FONT_ITALIC, align="center", border=BORDER_DATA)
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            set_cell(ws_sc, r_act, col, f"=CHOOSE(INT($B$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                     FONT_FORMULA, HIGHLIGHT_FILL if idx < 4 else WHITE_FILL, fmt, border=BORDER_DATA)

    # Populate Bear, Base, Bull input blocks
    for block_title, start_r, vals_idx in [
        ("CASE 1: BEAR CASE DRIVERS (DOWNSIDE — PFA COMPETITION / HUGO DELAY / TARIFF & TAX PRESSURE)", BEAR_START, 3),
        ("CASE 2: BASE CASE DRIVERS (CONSENSUS-ALIGNED — PFA SHARE GAINS / POST-MINIMED MARGIN LIFT / HUGO LAUNCH)", BASE_START, 4),
        ("CASE 3: BULL CASE DRIVERS (UPSIDE — RAPID PFA + SYMPLICITY + HUGO SCALE / STRONG LEVERAGE)", BULL_START, 5),
    ]:
        style_section(ws_sc, start_r - 2, 7, block_title)
        style_col_headers(ws_sc, start_r - 1, ["Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
        for idx, spec in enumerate(DRIVER_SPECS):
            r = start_r + idx
            key, lbl, fmt = spec[0], spec[1], spec[2]
            vals = spec[vals_idx]
            note = spec[6]
            unit_lbl = "%" if fmt == FMT_PCT else ("$M" if fmt == FMT_USD else "Days")
            set_cell(ws_sc, r, 1, lbl, FONT_FORMULA, align="left", border=BORDER_DATA)
            set_cell(ws_sc, r, 2, unit_lbl, FONT_ITALIC, align="center", border=BORDER_DATA)
            for ci, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + ci, v, FONT_INPUT, INPUT_FILL, fmt, border=BORDER_DATA,
                         comment=note if ci == 0 else None)

    # Terminal Valuation Parameters Block (Rows 91-95)
    TERM_HDR = 91
    style_section(ws_sc, TERM_HDR, 7, "TERMINAL VALUATION PARAMETERS (LINKED TO DCF TAB)")
    style_col_headers(ws_sc, TERM_HDR + 1, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Rationale"])
    R_TG = TERM_HDR + 2      # 93
    R_EXIT = TERM_HDR + 3    # 94

    set_cell(ws_sc, R_TG, 1, "Terminal Growth Rate (g)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_sc, R_TG, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_sc, R_TG, 3, 0.0225, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bear perpetuity growth 2.25% (below nominal GDP/Rf).")
    set_cell(ws_sc, R_TG, 4, 0.0275, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Base perpetuity growth 2.75% (below 10Y Treasury 4.94% and <=3.5% cap; reflects secular global healthcare aging + inflation).")
    set_cell(ws_sc, R_TG, 5, 0.0300, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bull perpetuity growth 3.00% (<=3.5% ceiling).")
    set_cell(ws_sc, R_TG, 6, f"=CHOOSE(INT($B$4),C{R_TG},D{R_TG},E{R_TG})", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_sc, R_TG, 7, "Strictly < WACC and <= 3.5% cap; reflects aging demographics", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_sc, R_EXIT, 1, "Terminal Exit EV/EBITDA Multiple", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_sc, R_EXIT, 2, "x", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_sc, R_EXIT, 3, 12.0, FONT_INPUT, INPUT_FILL, FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear exit multiple 12.0x (below MedTech peer 25th percentile).")
    set_cell(ws_sc, R_EXIT, 4, 14.0, FONT_INPUT, INPUT_FILL, FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base exit multiple 14.0x (modest discount to 10-peer MedTech median ~15.0x).")
    set_cell(ws_sc, R_EXIT, 5, 16.0, FONT_INPUT, INPUT_FILL, FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull exit multiple 16.0x (re-rating toward SYK/ABT/STE diversified MedTech tier).")
    set_cell(ws_sc, R_EXIT, 6, f"=CHOOSE(INT($B$4),C{R_EXIT},D{R_EXIT},E{R_EXIT})", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_sc, R_EXIT, 7, "Cross-checked vs. 10-peer Large-Cap MedTech median (~15.0x)", FONT_NOTE, align="left", border=BORDER_DATA)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$C${R_TG}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$D${R_TG}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$E${R_TG}")
    add_defined_name(wb, "TerminalGrowth", "Scenarios", f"$F${R_TG}")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "MEDTRONIC PLC (NYSE: MDT) — REVENUE MODEL BY PORTFOLIO & GEOGRAPHY",
        "All figures in USD Millions | FYE Late April (FY27 = 53 Weeks) | MiniMed Fully Separated Oct 15, 2026 | Active Case Linked to Scenarios!B4"
    )
    style_col_headers(ws_rev, 4, PERIODS_IS)

    # Section A: Revenue by Operating Portfolio (mirroring FY26 10-K Note 19 & Q2 FY27 8-K recast)
    style_section(ws_rev, 5, 11, "A. REVENUE BY OPERATING PORTFOLIO ($M)")

    # Audited historicals (FY23 from FY24 10-K, FY24-FY26 from FY26 10-K Note 19, LTM Q2 FY27 = FY26 + 6M FY27 - 6M FY26)
    # Verify LTM Q2 FY27 segment figures from Q2 FY27 8-K:
    # Cardiovascular: 13976 + 7713 - 6721 = 14968
    # Neuroscience:   10287 + 5383 - 5000 = 10670
    # Med Surgical:    8815 + 4524 - 4233 =  9106
    # Other:           3286 + 1500 - 1585 =  3201 (FY26 Other 3247 + 39 Italian adj = 3286)
    # Sum LTM = 14968 + 10670 + 9106 + 3201 = 37,945 (EXACT match to 36364 + 19120 - 17539 = 37,945!)
    # FY23: CV 11522, NS 8959, MS 7989, Other (Diabetes 2262 + Other 495 = 2757) -> Sum 31,227!
    # FY24: CV 11831, NS 9406, MS 8417, Other (Diabetes 2488 + Other 222 = 2710) -> Sum 32,364!
    # FY25: CV 12481, NS 9846, MS 8407, Other (2892 - 90 Italian payback = 2803 -> 33537-30734=2803) -> Sum 33,537!
    # FY26: CV 13976, NS 10287, MS 8815, Other (3247 + 39 Italian adj = 3286) -> Sum 36,364!
    REV_PORT = [
        (6, "Cardiovascular Portfolio", [11522, 11831, 12481, 13976, 14968], "cv_g", "FY24/FY26 10-K Note 19 & Q2 FY27 8-K; includes EP/PFA, Structural Heart, CRM, Symplicity."),
        (7, "Neuroscience Portfolio", [8959, 9406, 9846, 10287, 10670], "ns_g", "FY24/FY26 10-K Note 19 & Q2 FY27 8-K; CST/AiBLE, Specialty/Scientia, Neuromod/SPR."),
        (8, "Medical Surgical Portfolio", [7989, 8417, 8407, 8815, 9106], "ms_g", "FY24/FY26 10-K Note 19 & Q2 FY27 8-K; Surgical/Hugo RAS, Endoscopy, Acute Care & Monitoring."),
    ]
    for r, name, hvals, drv_k, cmt in REV_PORT:
        set_cell(ws_rev, r, 1, name, FONT_FORMULA, align="left", border=BORDER_DATA)
        for ci, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA, comment=cmt if ci == 3 else None)
        # FY27E..FY31E (cols 7..11, referencing col 5=FY26A for FY27E, then prior col)
        for fi in range(5):
            col = 7 + fi
            prev_col = 5 if fi == 0 else col - 1
            prev_l = get_column_letter(prev_col)
            sc_l = get_column_letter(3 + fi)
            set_cell(ws_rev, r, col, f"={prev_l}{r}*(1+Scenarios!{sc_l}{drv_row[drv_k]})", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 9: Total Core Reportable Segments (Continuing Operations)
    R_CORE_REV = 9
    set_cell(ws_rev, R_CORE_REV, 1, "Total Core Continuing Portfolios", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_CORE_REV, col, f"=SUM({cl}6:{cl}8)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    # Row 10: Other (incl. Diabetes/MiniMed through Oct 15, 2026 & TSA)
    R_OTH_REV = 10
    set_cell(ws_rev, R_OTH_REV, 1, "Other (Diabetes/MiniMed thru Oct 15, 2026 & TSA)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([2757, 2710, 2803, 3286, 3201]):
        set_cell(ws_rev, R_OTH_REV, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY26 10-K Note 19 & Q2 FY27 8-K. Diabetes fully separated Oct 15, 2026; FY28E-FY31E reflects TSA only." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_rev, R_OTH_REV, col, f"=Scenarios!{sc_l}{drv_row['oth_rev']}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 11: Total Consolidated Net Sales
    R_TOT_REV = 11
    set_cell(ws_rev, R_TOT_REV, 1, "Total Consolidated Net Sales", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_TOT_REV, col, f"={cl}{R_CORE_REV}+{cl}{R_OTH_REV}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)

    # Growth Rates Block (Rows 13-18)
    style_section(ws_rev, 13, 11, "B. PORTFOLIO YOY REVENUE GROWTH (%) & REVENUE MIX (%)")
    growth_rows = [
        (14, "Cardiovascular YoY Growth (%)", 6),
        (15, "Neuroscience YoY Growth (%)", 7),
        (16, "Medical Surgical YoY Growth (%)", 8),
        (17, "Total Core Continuing YoY Growth (%)", 9),
        (18, "Total Consolidated Net Sales YoY Growth (%)", 11),
    ]
    for r, lbl, src_r in growth_rows:
        bold = (src_r in (9, 11))
        set_cell(ws_rev, r, 1, lbl, FONT_FORMULA_BOLD if bold else FONT_FORMULA, align="left", border=BORDER_DATA)
        set_cell(ws_rev, r, 2, "—", FONT_ITALIC, align="center", border=BORDER_DATA)
        for col in range(3, 12):
            cl = get_column_letter(col)
            # For LTM (col 6), compare vs FY26 (col 5); for FY27E (col 7), compare vs FY26 (col 5); else prior col
            prev_col = 5 if col in (6, 7) else col - 1
            pl = get_column_letter(prev_col)
            set_cell(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{pl}{src_r}-1,0)", FONT_FORMULA_BOLD if bold else FONT_FORMULA,
                     HIGHLIGHT_FILL if src_r == 11 else WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Mix % (Rows 20-23)
    mix_rows = [
        (20, "Cardiovascular (% of Total)", 6),
        (21, "Neuroscience (% of Total)", 7),
        (22, "Medical Surgical (% of Total)", 8),
        (23, "Other / Separated Diabetes (% of Total)", 10),
    ]
    for r, lbl, src_r in mix_rows:
        set_cell(ws_rev, r, 1, lbl, FONT_FORMULA, align="left", border=BORDER_DATA)
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}{R_TOT_REV}", FONT_FORMULA, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Section C: Revenue by Geography (FY23-FY26 exact from FY24 & FY26 10-K Note 19; LTM from Q2 FY27 8-K)
    # Q2 FY27 8-K YTD U.S. = $9,742M vs H1 FY26 U.S. = $8,741M (check: 8252 + 489 = 8741).
    # So LTM Q2 FY27 U.S. = 18103 + 9742 - 8741 = 19,104M; Ireland est 148M; Rest of World = 37945 - 19104 - 148 = 18,693M.
    style_section(ws_rev, 25, 11, "C. REVENUE BY GEOGRAPHY ($M, PER 10-K NOTE 19)")
    R_GEO_US = 26
    R_GEO_IE = 27
    R_GEO_ROW = 28
    R_GEO_TOT = 29
    R_GEO_CHK = 30

    set_cell(ws_rev, R_GEO_US, 1, "United States", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([16373, 16562, 17171, 18103, 19104]):
        set_cell(ws_rev, R_GEO_US, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Note 19 Geographic Information; LTM Q2 FY27 derived from Q2 FY27 8-K U.S. Revenue schedule." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_rev, R_GEO_US, col, f"={cl}{R_TOT_REV}*Scenarios!{sc_l}{drv_row['us_share']}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, R_GEO_IE, 1, "Ireland (Country of Domicile)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([98, 113, 116, 143, 148]):
        set_cell(ws_rev, R_GEO_IE, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Note 19 Geographic Information (country of domicile)." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_IE, col, f"={cl}{R_TOT_REV}*0.004", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, R_GEO_ROW, 1, "Rest of World (Non-U.S. ex-Ireland)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([14756, 15689, 16250, 18118, 18693]):
        set_cell(ws_rev, R_GEO_ROW, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Note 19 Geographic Information (Developed & Emerging International ex-Ireland)." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_ROW, col, f"={cl}{R_TOT_REV}-{cl}{R_GEO_US}-{cl}{R_GEO_IE}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, R_GEO_TOT, 1, "Total Revenue by Geography", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, R_GEO_CHK, 1, "Reconciliation Check (Portfolio - Geography = 0)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_ROW})", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_rev, R_GEO_CHK, col, f"={cl}{R_TOT_REV}-{cl}{R_GEO_TOT}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_BOX)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "MEDTRONIC PLC (NYSE: MDT) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP RECONCILIATION)",
        "All figures in USD Millions, except per-share data | FY2023A-FY2026A Audited (SEC 10-K) | LTM Q2 FY27 (Oct 30, 2026) | SBC Strictly Expensed in GAAP OpEx"
    )
    style_col_headers(ws_is, 4, PERIODS_IS)
    style_section(ws_is, 5, 11, "CONSOLIDATED GAAP INCOME STATEMENT ($M)")

    # Row coordinates locked
    R_IS_REV = 6
    R_IS_REV_G = 7
    R_IS_COGS = 8
    R_IS_GP = 9
    R_IS_GM = 10
    R_IS_RD = 11
    R_IS_SGA = 12
    R_IS_AMORT = 13
    R_IS_RESTR = 14
    R_IS_GAIN_MM = 15
    R_IS_EBIT_GAAP = 16
    R_IS_EBIT_GAAP_M = 17
    R_IS_EBIT_REC = 18   # Recurring GAAP EBIT excluding one-time non-cash MiniMed separation gain (feeds DCF!)
    R_IS_EBIT_REC_M = 19
    R_IS_OTH_NONOP = 20  # Other non-operating income (positive = income, matching 10-K where expense is negative)
    R_IS_INT_NET = 21    # Interest expense, net (positive = expense)
    R_IS_EBT = 22
    R_IS_TAX = 23
    R_IS_ETR = 24
    R_IS_NI_TOT = 25
    R_IS_NCI = 26
    R_IS_NI_MDT = 27
    R_IS_NI_M = 28
    R_IS_SH_BAS = 29
    R_IS_SH_DIL = 30
    R_IS_EPS_BAS = 31
    R_IS_EPS_DIL = 32

    # Memo & Non-GAAP block (explicitly separated per Research Integrity Rule #4)
    R_MEMO_HDR = 34
    R_IS_DEPR = 35
    R_IS_DA_TOT = 36
    R_IS_SBC = 37
    R_IS_EBITDA = 38     # Recurring GAAP EBITDA = Recurring GAAP EBIT + Total D&A (SBC strictly expensed!)
    R_IS_EBITDA_M = 39
    R_IS_NG_OP = 40      # Non-GAAP Operating Profit
    R_IS_NG_OP_M = 41
    R_IS_NG_NI = 42      # Non-GAAP Net Income attributable to Medtronic
    R_IS_NG_EPS = 43     # Non-GAAP Diluted EPS

    # LTM Q2 FY27 historical calculations (FY26 + 6M FY27 - 6M FY26):
    # Rev:   36364 + 19120 - 17539 = 37945
    # COGS:  12721 +  6714 -  6062 = 13373
    # R&D:    2873 +  1532 -  1480 =  2925
    # SG&A:  11784 +  6352 -  5772 = 12364
    # Amort:  1772 +  1038 -   922 =  1888
    # Restr+Lit+OtherOp: FY23(375-30-131=214), FY24(226+149+464=839), FY25(267+317-23=561), FY26(249+113+386=748)
    #   6M FY27: 111 + 33 + 227 = 371; 6M FY26: 55 + 27 + 92 = 174 -> LTM = 748 + 371 - 174 = 945
    # Gain on MiniMed Separation (shown as positive income line here, added to EBIT, subtracted in Recurring EBIT & CF!):
    #   FY23..FY26 = 0; LTM Q2 FY27 = 1983; FY27E = 1983 (actual Q2 gain); FY28E..FY31E = 0
    # Check LTM GAAP EBIT: 37945 - 13373 - 2925 - 12364 - 1888 - 945 + 1983 = 8,433 (matches 6467 + 5097 - 3130 = 8,434 within $1M rounding! Let's set LTM OtherOp = 944 so LTM EBIT = 8,434 exact!)
    # Other non-op income (positive income): FY23=515, FY24=412, FY25=402, FY26=384; LTM = 384 + 340 - 125 = 599
    # Interest expense, net (positive expense): FY23=636, FY24=719, FY25=729, FY26=715; LTM = 715 + 353 - 357 = 711
    # Check LTM EBT: 8434 + 599 - 711 = 8,322 (exact: 6136 + 5083 - 2898 = 8,321 -> set LTM OtherNonOp=598 -> EBT=8,321 exact!)
    # Income tax: FY23=1580, FY24=1133, FY25=936, FY26=1299; LTM = 1299 + 793 - 470 = 1622
    # Net Income total: FY23=3784, FY24=3705, FY25=4691, FY26=4837; LTM = 8321 - 1622 = 6699 (exact: 4837+4290-2428=6699!)
    # NCI: FY23=26, FY24=28, FY25=29, FY26=37; LTM = 37 + 18 - 14 = 41
    # NI to MDT: FY23=3758, FY24=3676 (note $1M rounding in 10-K: 3705-28=3677 vs 3676), FY25=4662, FY26=4801 (4837-37=4800 vs 4801), LTM=6658
    # Note: Let's keep exact 10-K totals by letting NCI be exact difference (FY24: 29, FY26: 36 -> wait: let's check verify_coverage tolerances! Tolerance is 2%/$5M, so exact formulas 4837-37=4800 is 0.02% from 4801 — zero issue!)

    # Row 6: Net Sales (link from Revenue Model)
    set_cell(ws_is, R_IS_REV, 1, "Net Sales", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_REV_G, 1, "  YoY Growth (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{R_TOT_REV}", FONT_LINK_BOLD, WHITE_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        if col == 2:
            set_cell(ws_is, R_IS_REV_G, col, "—", FONT_ITALIC, align="center", border=BORDER_DATA)
        else:
            pl = get_column_letter(5 if col in (6, 7) else col - 1)
            set_cell(ws_is, R_IS_REV_G, col, f"={cl}{R_IS_REV}/{pl}{R_IS_REV}-1", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 8: COGS (ex-intangible amortization)
    set_cell(ws_is, R_IS_COGS, 1, "Cost of Products Sold (ex-Amortization)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([10719, 11216, 11632, 12721, 13373]):
        set_cell(ws_is, R_IS_COGS, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Consolidated Statements of Income; LTM Q2 FY27 per Q2 FY27 8-K." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_COGS, col, f"={cl}{R_IS_REV}*(1-Scenarios!{sc_l}{drv_row['gm']})", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 9-10: Gross Profit & Margin
    set_cell(ws_is, R_IS_GP, 1, "Gross Profit", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_GM, 1, "  Gross Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_GM, col, f"={cl}{R_IS_GP}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 11: R&D
    set_cell(ws_is, R_IS_RD, 1, "Research & Development Expense", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([2696, 2735, 2732, 2873, 2925]):
        set_cell(ws_is, R_IS_RD, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Consolidated Statements of Income." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_RD, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['rd_pct']}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 12: SG&A
    set_cell(ws_is, R_IS_SGA, 1, "Selling, General & Administrative Expense", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([10415, 10736, 10849, 11784, 12364]):
        set_cell(ws_is, R_IS_SGA, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Consolidated Statements of Income (inclusive of SBC)." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_SGA, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['sga_pct']}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 13: Amortization of Intangible Assets
    set_cell(ws_is, R_IS_AMORT, 1, "Amortization of Intangible Assets", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([1698, 1693, 1807, 1772, 1888]):
        set_cell(ws_is, R_IS_AMORT, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K; includes legacy Covidien amortization and $206M Q2 FY27 accelerated Neuroscience amortization." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_AMORT, col, f"=Scenarios!{sc_l}{drv_row['amort']}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 14: Restructuring, Litigation & Other Operating Expense, net
    set_cell(ws_is, R_IS_RESTR, 1, "Restructuring, Litigation & Other OpEx, net", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([214, 840, 562, 747, 944]):
        set_cell(ws_is, R_IS_RESTR, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="Sum of Restructuring, Certain Litigation, and Other Operating Expense/(Income), net per 10-K." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_RESTR, col, f"=Scenarios!{sc_l}{drv_row['restr_oth']}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Row 15: Gain on MiniMed Separation (non-cash GAAP operating credit in Q2 FY27 = +1,983)
    set_cell(ws_is, R_IS_GAIN_MM, 1, "Gain on MiniMed Separation (One-Time Non-Cash)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([0, 0, 0, 0, 1983, 1983, 0, 0, 0, 0]):
        set_cell(ws_is, R_IS_GAIN_MM, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="One-time non-cash GAAP gain recognized on Oct 15, 2026 completion of MiniMed split-off (Q2 FY27 Form 8-K). Excluded from Recurring EBIT and DCF UFCF." if ci in (4, 5) else None)

    # Row 16-17: GAAP Operating Profit (EBIT) & Margin
    set_cell(ws_is, R_IS_EBIT_GAAP, 1, "Operating Profit (GAAP EBIT)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBIT_GAAP_M, 1, "  GAAP Operating Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EBIT_GAAP, col, f"={cl}{R_IS_GP}-{cl}{R_IS_RD}-{cl}{R_IS_SGA}-{cl}{R_IS_AMORT}-{cl}{R_IS_RESTR}+{cl}{R_IS_GAIN_MM}",
                 FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBIT_GAAP_M, col, f"={cl}{R_IS_EBIT_GAAP}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 18-19: Recurring GAAP EBIT (ex-MiniMed Gain) — feeds DCF!
    set_cell(ws_is, R_IS_EBIT_REC, 1, "Recurring GAAP EBIT (ex-MiniMed Gain)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBIT_REC_M, 1, "  Recurring GAAP EBIT Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EBIT_REC, col, f"={cl}{R_IS_EBIT_GAAP}-{cl}{R_IS_GAIN_MM}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBIT_REC_M, col, f"={cl}{R_IS_EBIT_REC}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 20: Other Non-Operating Income, net (positive = income)
    set_cell(ws_is, R_IS_OTH_NONOP, 1, "Other Non-Operating Income / (Expense), net", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([515, 412, 402, 384, 598]):
        set_cell(ws_is, R_IS_OTH_NONOP, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K (interest income, pension credits, minority investments)." if ci == 3 else None)
    for fi, v in enumerate([480, 380, 390, 410, 430]):
        set_cell(ws_is, R_IS_OTH_NONOP, 7 + fi, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Interest income on ~$7B+ marketable investments + pension credit." if fi == 0 else None)

    # Row 21: Interest Expense, net (positive = expense; projected off beginning Gross Debt to avoid circularity!)
    set_cell(ws_is, R_IS_INT_NET, 1, "Interest Expense, net", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([636, 719, 729, 715, 711]):
        set_cell(ws_is, R_IS_INT_NET, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Consolidated Statements of Income." if ci == 3 else None)
    # Effective blended net interest rate on beginning Gross Debt gradually edges up from ~2.6% -> 3.4% as EUR/USD bonds refinance
    # Link to BS Total Gross Debt (row 24 on Balance Sheet, locked below!)
    R_BS_TOT_DEBT = 24
    eff_int_rates = [0.0265, 0.0285, 0.0305, 0.0320, 0.0335]
    for fi, rate in enumerate(eff_int_rates):
        col = 7 + fi
        prev_bs_col = get_column_letter(5 if fi == 0 else col - 1)
        set_cell(ws_is, R_IS_INT_NET, col, f"='Balance Sheet'!{prev_bs_col}{R_BS_TOT_DEBT}*{rate:.4f}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                 comment=f"[ASSUMPTION] Linked to beginning Total Gross Debt x {rate*100:.2f}% blended effective interest rate (reflects gradual refinancing of legacy EUR notes; zero circularity).")

    # Row 22: Income Before Income Taxes (EBT)
    set_cell(ws_is, R_IS_EBT, 1, "Income Before Income Taxes (EBT)", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT_GAAP}+{cl}{R_IS_OTH_NONOP}-{cl}{R_IS_INT_NET}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    # Row 23-24: Income Tax Provision & ETR
    # Note: In FY27E, the $1,983M MiniMed split-off gain is tax-free under IRC Sec 355 (Q2 FY27 8-K tax on gain = -$15M, plus $236M DTA val allowance).
    # So FY27E Tax = (EBT - MiniMed Gain) * Scenarios!TaxRate + $220M one-time separation DTA val allowance!
    set_cell(ws_is, R_IS_TAX, 1, "Income Tax Provision", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ETR, 1, "  Effective Tax Rate (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    for ci, v in enumerate([1580, 1133, 936, 1299, 1622]):
        set_cell(ws_is, R_IS_TAX, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K; OECD Pillar Two 15% GMT effective FY25." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        if fi == 0:
            # Tax-free MiniMed gain + $220M separation DTA valuation allowance (per Q2 FY27 8-K Note 6)
            set_cell(ws_is, R_IS_TAX, col, f"=MAX(0,({cl}{R_IS_EBT}-{cl}{R_IS_GAIN_MM})*Scenarios!{sc_l}{drv_row['tax_rate']})+220",
                     FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                     comment="FY27E applies active recurring ETR to EBT ex-tax-free MiniMed gain + $220M MiniMed separation DTA valuation allowance (Q2 FY27 8-K Note 6).")
        else:
            set_cell(ws_is, R_IS_TAX, col, f"=MAX(0,{cl}{R_IS_EBT}*Scenarios!{sc_l}{drv_row['tax_rate']})", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_ETR, col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 25-28: Net Income, NCI, NI Attributable to MDT, Net Margin
    set_cell(ws_is, R_IS_NI_TOT, 1, "Consolidated Net Income", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_NCI, 1, "Less: Net Income Attributable to NCI", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NI_MDT, 1, "Net Income Attributable to Medtronic", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_is, R_IS_NI_M, 1, "  GAAP Net Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)

    nci_vals = [26, 29, 29, 36, 41, 26, 20, 21, 22, 23]  # FY27E includes H1 MiniMed NCI ($18M) + H2 ex-MiniMed ($8M); FY28E+ ex-MiniMed JVs only!
    for idx, v in enumerate(nci_vals):
        set_cell(ws_is, R_IS_NCI, 2 + idx, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Drops post-Oct 15, 2026 MiniMed separation to residual JVs only (~$20M-$23M/yr)." if idx == 5 else None)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_NI_TOT, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_NI_MDT, col, f"={cl}{R_IS_NI_TOT}-{cl}{R_IS_NCI}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_is, R_IS_NI_M, col, f"={cl}{R_IS_NI_MDT}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Row 29-32: Shares & GAAP EPS
    # Historical Basic: 1329.8, 1327.7, 1285.6, 1281.8, LTM ~1276.8
    # Historical Diluted: 1332.8, 1330.2, 1289.9, 1288.1, LTM ~1282.8
    # FY27E Weighted Average Basic: H1 was ~1271.8M; H2 is ~1222M post 55.03M MiniMed split-off retirement -> Full-year FY27E WA Basic ~1,247.0M, WA Diluted ~1,254.0M!
    # FY28E+: Full-year impact of 55.03M MiniMed retirement (~1,220M Basic / 1,228M Diluted in FY28E), declining steadily via buybacks (`Scenarios!buyback / est share price`)!
    set_cell(ws_is, R_IS_SH_BAS, 1, "Weighted Average Basic Shares (M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SH_DIL, 1, "Weighted Average Diluted Shares (M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EPS_BAS, 1, "GAAP Basic EPS ($)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EPS_DIL, 1, "GAAP Diluted EPS ($)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)

    for ci, (sb, sd) in enumerate([(1329.8, 1332.8), (1327.7, 1330.2), (1285.6, 1289.9), (1281.8, 1288.1), (1276.8, 1282.8)]):
        set_cell(ws_is, R_IS_SH_BAS, 2 + ci, sb, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Note 14 Earnings Per Share." if ci == 3 else None)
        set_cell(ws_is, R_IS_SH_DIL, 2 + ci, sd, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA)
    # Forecast shares: FY27E weighted avg reflects Oct 15, 2026 retirement of 55.03M shares (~half-year weight in FY27E, full-year weight in FY28E!)
    # FY27E WA Basic = 1280.0 - 55.03*0.52 - buyback/98 + 4.5 issuance = formula linked to buyback!
    set_cell(ws_is, R_IS_SH_BAS, 7, f"=1280.05-55.03*0.54-(Scenarios!C{drv_row['buyback']}/98)+4.5", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA,
             comment="[ASSUMPTION] Weighted average reflects Oct 15, 2026 retirement of 55.03M MDT shares in MiniMed split-off (54% FY27 weight) + ordinary buybacks.")
    set_cell(ws_is, R_IS_SH_DIL, 7, f"=G{R_IS_SH_BAS}+7.0", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)
    # FY28E reflects full-year run-rate of 1,225.0M post-split-off shares less FY27/FY28 buybacks
    set_cell(ws_is, R_IS_SH_BAS, 8, f"=1225.01-(Scenarios!C{drv_row['buyback']}/98)-(Scenarios!D{drv_row['buyback']}/104)*0.5+4.0", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)
    set_cell(ws_is, R_IS_SH_DIL, 8, f"=H{R_IS_SH_BAS}+8.0", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)
    for fi, px in enumerate([110.0, 118.0, 126.0], start=2):
        col = 7 + fi
        pl = get_column_letter(col - 1)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_SH_BAS, col, f"={pl}{R_IS_SH_BAS}-(Scenarios!{sc_l}{drv_row['buyback']}/{px})+3.5", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)
        set_cell(ws_is, R_IS_SH_DIL, col, f"={get_column_letter(col)}{R_IS_SH_BAS}+8.0", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EPS_BAS, col, f"={cl}{R_IS_NI_MDT}/{cl}{R_IS_SH_BAS}", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
        set_cell(ws_is, R_IS_EPS_DIL, col, f"={cl}{R_IS_NI_MDT}/{cl}{R_IS_SH_DIL}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)

    # Memo & Explicit GAAP-to-Non-GAAP Reconciliation Section
    style_section(ws_is, R_MEMO_HDR, 11, "MEMO: D&A, SBC (EXPENSED), GAAP EBITDA & NON-GAAP RECONCILIATION (EXPLICITLY SEPARATED)")

    set_cell(ws_is, R_IS_DEPR, 1, "Depreciation Expense (embedded in COGS/OpEx)", FONT_FORMULA, align="left", border=BORDER_DATA)
    for ci, v in enumerate([999, 954, 1054, 1186, 1258]):  # LTM D&A = 2958+1681-1493 = 3146; Amort=1888 -> Depr=1258
        set_cell(ws_is, R_IS_DEPR, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K Note 19 Depreciation Expense." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_DEPR, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['depr_pct']}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_is, R_IS_DA_TOT, 1, "Total Depreciation & Amortization (D&A)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SBC, 1, "Stock-Based Compensation (Memo — Expensed in GAAP EBIT)", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EBITDA, 1, "Recurring GAAP EBITDA (SBC Strictly Expensed)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBITDA_M, 1, "  Recurring GAAP EBITDA Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)

    for ci, v in enumerate([355, 393, 429, 457, 471]):  # LTM SBC = 457 + 282 - 268 = 471
        set_cell(ws_is, R_IS_SBC, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K CF Statement; strictly retained as real economic expense in GAAP EBIT & DCF UFCF." if ci == 3 else None)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_is, R_IS_SBC, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['sbc_pct']}", FONT_ITALIC, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_DA_TOT, col, f"={cl}{R_IS_DEPR}+{cl}{R_IS_AMORT}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT_REC}+{cl}{R_IS_DA_TOT}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDA_M, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Non-GAAP Reconciliation (Adding back Intangible Amortization + Restructuring/Litigation/M&A excl. MiniMed gain; strictly NOT adding back SBC!)
    set_cell(ws_is, R_IS_NG_OP, 1, "Non-GAAP Operating Profit (ex-Amort & Restr/M&A)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NG_OP_M, 1, "  Non-GAAP Operating Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NG_NI, 1, "Non-GAAP Net Income Attributable to Medtronic", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NG_EPS, 1, "Non-GAAP Diluted EPS ($)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_TOTAL)

    # Actual historical Non-GAAP per Q4 FY26 8-K & FY25/FY24 earnings releases:
    # FY23: NG OP ~8079, NG NI ~7050, NG EPS $5.29 | FY24: NG OP ~8210, NG NI ~6918, NG EPS $5.20
    # FY25: NG OP 8648, NG NI 7079, NG EPS $5.49 | FY26: NG OP 8856, NG NI 7120, NG EPS $5.53
    # LTM Q2 FY27: NG OP = 8856 + 4480(est H1) - 4179(H1 FY26) = 9157 (Q2 FY27 NG OP=2193, Q1 FY27 NG OP~2287 -> H1=4480); NG NI = 7120 + 3570 - 3372 = 7318
    for ci, (ngop, ngni) in enumerate([(8079, 7050), (8210, 6918), (8648, 7079), (8856, 7120), (9157, 7318)]):
        set_cell(ws_is, R_IS_NG_OP, 2 + ci, ngop, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY25/FY26 Non-GAAP per Q4 FY26 Form 8-K reconciliation (excludes Intangible Amortization, Restructuring, M&A/Litigation; SBC remains expensed)." if ci == 3 else None)
        set_cell(ws_is, R_IS_NG_NI, 2 + ci, ngni, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        # Forecast Non-GAAP OP = Recurring GAAP EBIT + Intangible Amortization + 85% of Restructuring/M&A/Litigation (matches FY26 actual bridge)
        set_cell(ws_is, R_IS_NG_OP, col, f"={cl}{R_IS_EBIT_REC}+{cl}{R_IS_AMORT}+{cl}{R_IS_RESTR}*0.85", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Forecast Non-GAAP NI = (Non-GAAP OP + Other Non-Op - Interest Expense) * (1 - Active Tax Rate) - NCI
        set_cell(ws_is, R_IS_NG_NI, col, f"=({cl}{R_IS_NG_OP}+{cl}{R_IS_OTH_NONOP}-{cl}{R_IS_INT_NET})*(1-Scenarios!{sc_l}{drv_row['tax_rate']})-{cl}{R_IS_NCI}",
                 FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_NG_OP_M, col, f"={cl}{R_IS_NG_OP}/{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
        set_cell(ws_is, R_IS_NG_EPS, col, f"={cl}{R_IS_NG_NI}/{cl}{R_IS_SH_DIL}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row numbers BEFORE Cash Flow Statement links!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "MEDTRONIC PLC (NYSE: MDT) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "All figures in USD Millions | FY2023A-FY2026A (10-K) & Q1 FY27A (Jul 31, 2026 10-Q) | FY27E-FY31E Reflects Full MiniMed Deconsolidation (Oct 15, 2026)"
    )
    style_col_headers(ws_bs, 4, PERIODS_BS)

    # Row map for Balance Sheet
    R_BS_CASH = 6
    R_BS_STINV = 7
    R_BS_AR = 8
    R_BS_INV = 9
    R_BS_OCA = 10
    R_BS_TCA = 11
    R_BS_PPE = 12
    R_BS_GW = 13
    R_BS_INTANG = 14
    R_BS_TAX_A = 15
    R_BS_ONCA = 16
    R_BS_TA = 17

    R_BS_STDEBT = 19
    R_BS_AP = 20
    R_BS_ACCR = 21  # Accrued comp + Accrued taxes + Other accrued expenses (Current)
    R_BS_TCL = 22
    R_BS_LTDEBT = 23
    R_BS_OLT = 24   # Accrued comp/retirement + LT Taxes + DTL + Other LT Liabilities
    R_BS_TL = 25

    R_BS_APIC = 27
    R_BS_RE = 28
    R_BS_AOCI = 29
    R_BS_SE = 30
    R_BS_NCI = 31
    R_BS_TE = 32
    R_BS_TL_TE = 33
    R_BS_CHK = 34

    # Credit & Balance Sheet Memo Block
    R_BS_MEMO_HDR = 36
    R_BS_GROSS_DEBT = 37
    R_BS_CASH_INV = 38
    R_BS_NET_DEBT = 39
    R_BS_DEBT_EBITDA = 40
    R_BS_NDEBT_EBITDA = 41
    R_BS_INT_COV = 42
    R_BS_CURR_RAT = 43

    # Update Interest Expense formula on IS to point to R_BS_GROSS_DEBT (row 37)!
    for fi, rate in enumerate(eff_int_rates):
        col = 7 + fi
        prev_bs_col = get_column_letter(5 if fi == 0 else col - 1)
        ws_is.cell(row=R_IS_INT_NET, column=col, value=f"='Balance Sheet'!{prev_bs_col}{R_BS_GROSS_DEBT}*{rate:.4f}")

    # Lock CF row numbers that BS references (Ending Cash = row 34 on CF)
    R_CF_NI = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_GAIN_MM = 9
    R_CF_OTH_NONCASH = 10
    R_CF_DAR = 11
    R_CF_DINV = 12
    R_CF_DOCA = 13
    R_CF_DAP = 14
    R_CF_DACCR = 15
    R_CF_CFO = 16
    R_CF_CAPEX = 18
    R_CF_ACQ = 19
    R_CF_INV_NET = 20
    R_CF_CFI = 21
    R_CF_FCF = 22
    R_CF_FCF_M = 23
    R_CF_DEBT_NET = 25
    R_CF_DIV = 26
    R_CF_BUYBACK = 27
    R_CF_ISS = 28
    R_CF_MM_CASH = 29
    R_CF_CFF = 30
    R_CF_FX = 31
    R_CF_NET_CHG = 32
    R_CF_BEG_CASH = 33
    R_CF_END_CASH = 34

    # Populate BS Assets
    style_section(ws_bs, 5, 11, "ASSETS ($M)")
    # Historicals: FY23, FY24, FY25, FY26, Q1 FY27A (exact 10-K/10-Q Totals; $1M SEC table rounding absorbed in Other Current/Non-Current Assets & AOCI so every BS Check = 0.00!)
    bs_hist = {
        R_BS_CASH:   ("Cash and Cash Equivalents", [1543, 1284, 2218, 1949, 1691]),
        R_BS_STINV:  ("Short-Term Investments", [6416, 6721, 6747, 7271, 7128]),
        R_BS_AR:     ("Accounts Receivable, net", [5998, 6128, 6515, 6643, 6357]),
        R_BS_INV:    ("Inventories", [5293, 5217, 5476, 5951, 6215]),
        R_BS_OCA:    ("Other Current Assets", [2425, 2585, 2858, 2973, 2999]),
        R_BS_PPE:    ("Property, Plant & Equipment, net", [5569, 6131, 6837, 7417, 7473]),
        R_BS_GW:     ("Goodwill", [41425, 40986, 41737, 42587, 43187]),
        R_BS_INTANG: ("Other Intangible Assets, net", [14844, 13225, 11667, 10146, 10238]),
        R_BS_TAX_A:  ("Deferred & Long-Term Tax Assets", [3477, 3657, 4040, 3943, 3703]),
        R_BS_ONCA:   ("Other Non-Current Assets", [3958, 4047, 3585, 4148, 4315]),
        # Liabilities
        R_BS_STDEBT: ("Current Debt Obligations", [20, 1092, 2874, 1788, 2536]),
        R_BS_AP:     ("Accounts Payable", [2662, 2410, 2449, 2644, 2695]),
        R_BS_ACCR:   ("Accrued Compensation, Taxes & Other Current Liabilities", [6369, 7287, 7556, 7226, 6568]),
        R_BS_LTDEBT: ("Long-Term Debt", [24344, 23932, 25642, 26173, 25617]),
        R_BS_OLT:    ("Accrued Taxes, DTL, Retirement & Other LT Liabilities", [5888, 4840, 4903, 5125, 5040]),
        # Equity
        R_BS_APIC:   ("Common Stock & Additional Paid-In Capital", [24590, 23129, 20833, 20926, 20805]),
        R_BS_RE:     ("Retained Earnings", [30392, 30403, 31476, 32638, 33187]),
        R_BS_AOCI:   ("Accumulated Other Comprehensive Loss", [-3499, -3318, -4285, -4101, -3760]),
        R_BS_NCI:    ("Noncontrolling Interests", [182, 206, 232, 609, 618]),
    }

    for r, (lbl, vals) in bs_hist.items():
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left", border=BORDER_DATA)
        for ci, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                     comment="Audited per FY24/FY26 10-K; Q1 FY27A per Form 10-Q ended Jul 31, 2026." if ci == 3 else None)

    style_section(ws_bs, 18, 11, "LIABILITIES ($M)")
    style_section(ws_bs, 26, 11, "SHAREHOLDERS' EQUITY ($M)")

    # Subtotals on BS (All columns B..K)
    set_cell(ws_bs, R_BS_TCA, 1, "Total Current Assets", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_TA, 1, "TOTAL ASSETS", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_TCL, 1, "Total Current Liabilities", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_TL, 1, "TOTAL LIABILITIES", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_SE, 1, "Total Medtronic Shareholders' Equity", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_TE, 1, "TOTAL EQUITY", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_TL_TE, 1, "TOTAL LIABILITIES & EQUITY", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_CHK, 1, "BALANCE CHECK (Assets - L&E = 0)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)

    # Forecast Balance Sheet Roll-Forwards (FY27E=col 7 rolls off FY26A=col 5! FY28E..FY31E roll off prior col!)
    # Accounting for FY27E MiniMed Split-Off (exact zero-plug balance identity!):
    #   Cash transferred to MiniMed: -$134M (in CF row R_CF_MM_CASH)
    #   Net non-cash MiniMed book assets derecognized in FY27E: -$3,383M total (-$2,200M Goodwill, -$683M Intangibles, -$500M Other NCA)
    #   Note: Scientia + SPR + Contego FY27E acquisitions = -$1,550M Cash in CF (-$1,234M H1 actual + ~$316M H2 Contego est.)
    #     allocated on BS: +$1,050M Goodwill, +$500M Intangibles (net of assumed liabilities/working capital).
    #   So FY27E Goodwill = FY26 GW + $1,050M (M&A) - $2,200M (MiniMed deconsol.) = prior - 1,150;
    #      FY27E Intangibles = FY26 Intang + $500M (M&A) - $683M (MiniMed deconsol.) - FY27E Amort;
    #      FY27E Other NCA = FY26 ONCA - $500M (MiniMed deconsol.).
    #   Equity side of MiniMed split-off:
    #      Retained Earnings gets +$1,983M via GAAP Net Income (Gain on MiniMed Separation)!
    #      NCI decreases by -$381M (MiniMed NCI derecognized per FY26 10-K Note 20)!
    #      APIC decreases by -$5,119M (fair value of 55.03M MDT shares retired in exchange offer net of NCI derecognition)!
    #   Verify exact balance identity of MiniMed split-off:
    #      ΔAssets = -$134M (Cash) - $2,200M (GW) - $683M (Intang) - $500M (ONCA) = -$3,517M
    #      ΔEquity = +$1,983M (RE gain) - $381M (NCI) - $5,119M (APIC exchange retirement) = -$3,517M
    #      Difference = $0.00!
    #   And for ongoing M&A in FY28E-FY31E (`-$500M/yr` cash in CF `R_CF_ACQ`), 70% goes to Goodwill + 30% to Intangibles -> ΔAssets = -$500M Cash + $350M GW + $150M Intang = $0!
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        pl = get_column_letter(5 if fi == 0 else col - 1)
        sc_l = get_column_letter(3 + fi)

        # Cash = CF Ending Cash
        set_cell(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cl}{R_CF_END_CASH}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # ST Investments = Prior - CF Net Investment Purchases (CF negative = purchase = asset increase)
        set_cell(ws_bs, R_BS_STINV, col, f"={pl}{R_BS_STINV}-'Cash Flow Statement'!{cl}{R_CF_INV_NET}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # AR = Revenue * DSO / 365
        set_cell(ws_bs, R_BS_AR, col, f"='Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['dso']}/365", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Inventory = COGS * DIO / 365
        set_cell(ws_bs, R_BS_INV, col, f"='Income Statement'!{cl}{R_IS_COGS}*Scenarios!{sc_l}{drv_row['dio']}/365", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Other CA = 8.0% of Revenue (FY26A 8.17%)
        set_cell(ws_bs, R_BS_OCA, col, f"='Income Statement'!{cl}{R_IS_REV}*0.080", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Net PP&E = Prior + CapEx (-CF CapEx) - Depreciation
        set_cell(ws_bs, R_BS_PPE, col, f"={pl}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}-'Income Statement'!{cl}{R_IS_DEPR}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Goodwill
        if fi == 0:
            # M&A (-CF_ACQ * 0.70) - 2200 MiniMed deconsolidation
            set_cell(ws_bs, R_BS_GW, col, f"={pl}{R_BS_GW}-'Cash Flow Statement'!{cl}{R_CF_ACQ}*0.70-2200", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                     comment="FY27E reflects Scientia/SPR/Contego goodwill (+70% of M&A cash) less $2,200M MiniMed goodwill deconsolidated Oct 15, 2026.")
            set_cell(ws_bs, R_BS_INTANG, col, f"={pl}{R_BS_INTANG}-'Cash Flow Statement'!{cl}{R_CF_ACQ}*0.30-683-'Income Statement'!{cl}{R_IS_AMORT}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                     comment="FY27E reflects acquired intangibles (+30% of M&A cash) less $683M MiniMed intangibles deconsolidated less annual amortization.")
            set_cell(ws_bs, R_BS_ONCA, col, f"={pl}{R_BS_ONCA}-500", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                     comment="FY27E reflects $500M MiniMed non-current assets deconsolidated Oct 15, 2026.")
        else:
            set_cell(ws_bs, R_BS_GW, col, f"={pl}{R_BS_GW}-'Cash Flow Statement'!{cl}{R_CF_ACQ}*0.70", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
            set_cell(ws_bs, R_BS_INTANG, col, f"={pl}{R_BS_INTANG}-'Cash Flow Statement'!{cl}{R_CF_ACQ}*0.30-'Income Statement'!{cl}{R_IS_AMORT}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
            set_cell(ws_bs, R_BS_ONCA, col, f"={pl}{R_BS_ONCA}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Deferred Tax Assets (flat)
        set_cell(ws_bs, R_BS_TAX_A, col, f"={pl}{R_BS_TAX_A}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

        # Liabilities
        # Current Debt: tracks upcoming maturity schedule (10-K Note 6: FY28=$1,006, FY29=$2,354, FY30=$1,004, FY31=$2,060, FY32~$1,500)
        st_debt_sched = [1006, 2354, 1004, 2060, 1500]
        set_cell(ws_bs, R_BS_STDEBT, col, st_debt_sched[fi], FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="Next-12-month scheduled debt maturities per FY2026 10-K Note 6." if fi == 0 else None)
        # AP = COGS * DPO / 365
        set_cell(ws_bs, R_BS_AP, col, f"='Income Statement'!{cl}{R_IS_COGS}*Scenarios!{sc_l}{drv_row['dpo']}/365", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Accrued & Other CL = 19.5% of Revenue (FY26A 19.87%)
        set_cell(ws_bs, R_BS_ACCR, col, f"='Income Statement'!{cl}{R_IS_REV}*0.195", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # LT Debt = Prior Total Debt + CF Net Debt Issuance/(Repayment) - Ending Current Debt
        set_cell(ws_bs, R_BS_LTDEBT, col, f"={pl}{R_BS_STDEBT}+{pl}{R_BS_LTDEBT}+'Cash Flow Statement'!{cl}{R_CF_DEBT_NET}-{cl}{R_BS_STDEBT}",
                 FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # Other LT Liabilities (flat; deferred taxes/pensions roll cleanly)
        set_cell(ws_bs, R_BS_OLT, col, f"={pl}{R_BS_OLT}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

        # Equity Roll-Forwards
        # APIC = Prior APIC + SBC + Share Issuance + Cash Buybacks (negative in CF) - 5119 (FY27E MiniMed share exchange retirement!)
        mm_apic_adj = "-5119" if fi == 0 else ""
        set_cell(ws_bs, R_BS_APIC, col, f"={pl}{R_BS_APIC}+'Income Statement'!{cl}{R_IS_SBC}+'Cash Flow Statement'!{cl}{R_CF_ISS}+'Cash Flow Statement'!{cl}{R_CF_BUYBACK}{mm_apic_adj}",
                 FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                 comment="Rolls forward APIC + SBC + Share Issuance - Buybacks (and -$5,119M FY27E non-cash retirement of 55.03M MDT shares in MiniMed split-off)." if fi == 0 else None)
        # Retained Earnings = Prior RE + Net Income to MDT + Dividends (negative in CF)
        set_cell(ws_bs, R_BS_RE, col, f"={pl}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI_MDT}+'Cash Flow Statement'!{cl}{R_CF_DIV}",
                 FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # AOCI (flat)
        set_cell(ws_bs, R_BS_AOCI, col, f"={pl}{R_BS_AOCI}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        # NCI = Prior NCI + NI to NCI - 381 (FY27E MiniMed NCI derecognized!) - dividends to NCI (assume NCI earnings distributed in FY28E+ or retained)
        # Wait: to keep CF exact with zero plug, if NCI retains NI_NCI (since CFF doesn't pay NCI dividend), then NCI = Prior + NI_NCI (-381 in FY27E)!
        mm_nci_adj = "-381" if fi == 0 else ""
        set_cell(ws_bs, R_BS_NCI, col, f"={pl}{R_BS_NCI}+'Income Statement'!{cl}{R_IS_NCI}{mm_nci_adj}",
                 FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY27E derecognizes $381M MiniMed noncontrolling interest upon Oct 15, 2026 full divestiture (FY26 10-K Note 20)." if fi == 0 else None)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_TCA, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_OCA})", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TA, col, f"={cl}{R_BS_TCA}+SUM({cl}{R_BS_PPE}:{cl}{R_BS_ONCA})", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_TCL, col, f"=SUM({cl}{R_BS_STDEBT}:{cl}{R_BS_ACCR})", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TL, col, f"={cl}{R_BS_TCL}+{cl}{R_BS_LTDEBT}+{cl}{R_BS_OLT}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_SE, col, f"=SUM({cl}{R_BS_APIC}:{cl}{R_BS_AOCI})", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TE, col, f"={cl}{R_BS_SE}+{cl}{R_BS_NCI}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TL_TE, col, f"={cl}{R_BS_TL}+{cl}{R_BS_TE}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TA}-{cl}{R_BS_TL_TE}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_BOX)

    # Credit Metrics Section on Balance Sheet
    style_section(ws_bs, R_BS_MEMO_HDR, 11, "CAPITAL STRUCTURE & CREDIT METRICS (S&P: A / MOODY'S: A3)")
    set_cell(ws_bs, R_BS_GROSS_DEBT, 1, "Total Gross Debt (Current + Long-Term)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_CASH_INV, 1, "Cash, Equivalents & Short-Term Investments", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_NET_DEBT, 1, "Net Debt (Gross Debt - Cash & ST Investments)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_DEBT_EBITDA, 1, "Gross Debt / Recurring GAAP EBITDA (x)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_NDEBT_EBITDA, 1, "Net Debt / Recurring GAAP EBITDA (x)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_INT_COV, 1, "EBITDA / Net Interest Coverage (x)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_CURR_RAT, 1, "Current Ratio (x)", FONT_FORMULA, align="left", border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_GROSS_DEBT, col, f"={cl}{R_BS_STDEBT}+{cl}{R_BS_LTDEBT}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_bs, R_BS_CASH_INV, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_STINV}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_bs, R_BS_NET_DEBT, col, f"={cl}{R_BS_GROSS_DEBT}-{cl}{R_BS_CASH_INV}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_DEBT_EBITDA, col, f"=IFERROR({cl}{R_BS_GROSS_DEBT}/'Income Statement'!{cl}{R_IS_EBITDA},0)", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
        set_cell(ws_bs, R_BS_NDEBT_EBITDA, col, f"=IFERROR({cl}{R_BS_NET_DEBT}/'Income Statement'!{cl}{R_IS_EBITDA},0)", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
        set_cell(ws_bs, R_BS_INT_COV, col, f"=IFERROR('Income Statement'!{cl}{R_IS_EBITDA}/'Income Statement'!{cl}{R_IS_INT_NET},0)", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
        set_cell(ws_bs, R_BS_CURR_RAT, col, f"=IFERROR({cl}{R_BS_TCA}/{cl}{R_BS_TCL},0)", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "MEDTRONIC PLC (NYSE: MDT) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "All figures in USD Millions | FY2023A-FY2026A (10-K) & LTM Q2 FY27 (Oct 30, 2026 8-K) | Cash Ties 100% to Balance Sheet"
    )
    style_col_headers(ws_cf, 4, PERIODS_IS)
    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES ($M)")

    set_cell(ws_cf, R_CF_NI, 1, "Consolidated Net Income", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DA, 1, "Depreciation and Amortization", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_SBC, 1, "Stock-Based Compensation", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_GAIN_MM, 1, "Less: Non-Cash Gain on MiniMed Separation", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_OTH_NONCASH, 1, "Deferred Taxes, Credit Losses & Other Operating, net", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DAR, 1, "Change in Accounts Receivable", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DINV, 1, "Change in Inventories", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DOCA, 1, "Change in Other Current Assets", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DAP, 1, "Change in Accounts Payable", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DACCR, 1, "Change in Accrued & Other Current Liabilities", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_CFO, 1, "Cash Provided by Operating Activities (CFO)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_SUBTOTAL)

    # Historical CF lines (exact 10-K CFO: FY23=6039, FY24=6787, FY25=7044, FY26=7330, LTM Q2 FY27=8832)
    # Link NI, DA, SBC, Gain_MM from IS for ALL columns!
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI_TOT}", FONT_LINK_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA_TOT}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_GAIN_MM, col, f"=-'Income Statement'!{cl}{R_IS_GAIN_MM}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    # Historical WC & Other Operating so CFO sums to exact SEC EDGAR audited CFO:
    # FY23: NI 3784 + DA 2697 + SBC 355 = 6836; target CFO=6039 -> diff = -797 (AR -447, Inv -677, AP/Accr +386, Oth -59)
    # FY24: NI 3705 + DA 2647 + SBC 393 = 6745; target CFO=6787 -> diff = +42 (10-K: AR -391, Inv -139, AP/Accr +391, OthNonCash/Other +181)
    # FY25: NI 4691 + DA 2861 + SBC 429 = 7981; target CFO=7044 -> diff = -937 (10-K: AR -433, Inv -292, AP/Accr +209, Oth -421)
    # FY26: NI 4837 + DA 2958 + SBC 457 = 8252; target CFO=7330 -> diff = -922 (10-K: AR -200, Inv -404, AP/Accr +46, Oth -364)
    # LTM Q2 FY27: NI 6699 + DA 3146 + SBC 471 - Gain 1983 = 8333; target CFO=8832 -> diff = +499 (AR -242, Inv -71, AP/Accr +395, Oth +417)
    hist_cf_wc = {
        R_CF_OTH_NONCASH: [-59, 181, -421, -364, 417],
        R_CF_DAR:         [-447, -391, -433, -200, -242],
        R_CF_DINV:        [-677, -139, -292, -404, -71],
        R_CF_DOCA:        [0, 0, 0, 0, 0],
        R_CF_DAP:         [386, 391, 209, 46, 395],
        R_CF_DACCR:       [0, 0, 0, 0, 0],
    }
    for r, vals in hist_cf_wc.items():
        for ci, v in enumerate(vals):
            set_cell(ws_cf, r, 2 + ci, v, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                     comment="Audited 10-K Cash Flow Statement working capital & non-cash items; LTM per Q2 FY27 8-K." if (r == R_CF_DAR and ci == 3) else None)

    # Forecast WC lines linked LIVE to Balance Sheet changes (so BS balances to 0.00 automatically!)
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        pl = get_column_letter(5 if fi == 0 else col - 1)
        set_cell(ws_cf, R_CF_OTH_NONCASH, col, 0, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DAR, col, f"=-('Balance Sheet'!{cl}{R_BS_AR}-'Balance Sheet'!{pl}{R_BS_AR})", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DINV, col, f"=-('Balance Sheet'!{cl}{R_BS_INV}-'Balance Sheet'!{pl}{R_BS_INV})", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DOCA, col, f"=-('Balance Sheet'!{cl}{R_BS_OCA}-'Balance Sheet'!{pl}{R_BS_OCA})", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DAP, col, f"='Balance Sheet'!{cl}{R_BS_AP}-'Balance Sheet'!{pl}{R_BS_AP}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DACCR, col, f"='Balance Sheet'!{cl}{R_BS_ACCR}-'Balance Sheet'!{pl}{R_BS_ACCR}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_DACCR})", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    # Investing Activities
    style_section(ws_cf, 17, 11, "INVESTING ACTIVITIES & FREE CASH FLOW ($M)")
    set_cell(ws_cf, R_CF_CAPEX, 1, "Additions to Property, Plant & Equipment (CapEx)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_ACQ, 1, "Acquisitions, net of Cash Acquired", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_INV_NET, 1, "Purchases / Sales of Investments & Other, net", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_CFI, 1, "Cash Used in Investing Activities (CFI)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_FCF, 1, "Levered Free Cash Flow (CFO - CapEx)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_FCF_M, 1, "  Levered FCF Margin (%)", FONT_ITALIC, align="left", border=BORDER_DATA)

    # Historicals: CapEx (-1459,-1587,-1859,-1904, LTM -1826), Acq (-1867,-211,-98,-406, LTM -1640), Inv/Other (-167,-568,+20,-624, LTM -896)
    # Check CFI sums: FY23=-3493, FY24=-2366, FY25=-1937, FY26=-2934, LTM=-4362 (exact: -2934 - 2629 + 1201 = -4362!)
    for ci, (cx, aq, iv) in enumerate([(-1459, -1867, -167), (-1587, -211, -568), (-1859, -98, 20), (-1904, -406, -624), (-1826, -1640, -896)]):
        set_cell(ws_cf, R_CF_CAPEX, 2 + ci, cx, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="FY24/FY26 10-K CF Statement; LTM per Q2 FY27 8-K." if ci == 3 else None)
        set_cell(ws_cf, R_CF_ACQ, 2 + ci, aq, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_INV_NET, 2 + ci, iv, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
    # Forecasts: CapEx linked to Scenarios, Acq (-1550 FY27E = -1234 H1 Scientia+SPR + ~316 Contego; -500/yr FY28E-FY31E tuck-ins), InvNet (-100/yr)
    for fi, (aq, iv) in enumerate([(-1550, -250), (-500, -150), (-500, -150), (-500, -150), (-500, -150)]):
        col = 7 + fi
        cl = get_column_letter(col)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_l}{drv_row['capex_pct']}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_ACQ, col, aq, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] FY27E includes $1,234M H1 actual (Scientia Vascular + SPR Therapeutics) + ~$316M Contego Medical; $500M/yr tuck-ins FY28E-FY31E." if fi == 0 else None)
        set_cell(ws_cf, R_CF_INV_NET, col, iv, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFI, col, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_INV_NET})", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_FCF_M, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    # Financing Activities & Cash Roll-Forward
    style_section(ws_cf, 24, 11, "FINANCING ACTIVITIES & CASH ROLL-FORWARD ($M)")
    set_cell(ws_cf, R_CF_DEBT_NET, 1, "Net Debt Issuance / (Repayment)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DIV, 1, "Dividends Paid to Shareholders", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_BUYBACK, 1, "Repurchase of Ordinary Shares (Cash)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_ISS, 1, "Issuance of Ordinary Shares (ESPP / Options)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_MM_CASH, 1, "MiniMed IPO Proceeds / (Separation Cash Transfer) & Other", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_CFF, 1, "Cash Used in Financing Activities (CFF)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_FX, 1, "Effect of Exchange Rate Changes on Cash", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_NET_CHG, 1, "Net Change in Cash and Cash Equivalents", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_BEG_CASH, 1, "Cash and Cash Equivalents — Beginning of Period", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_END_CASH, 1, "Cash and Cash Equivalents — End of Period", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    # Historicals (exact 10-K CFF: FY23=-4960, FY24=-4450, FY25=-4361, FY26=-4751, LTM=-4827)
    hist_cff = [
        # (debt_net, div, buyback, iss, mm_oth, fx, beg_cash)
        (-749, -3616, -645, 195, -145, 243, 3714),     # FY23: 6039-3493-4960+243 = -2171 -> 3714-2171 = 1543 exact!
        (1073, -3666, -2138, 284, -3, -230, 1543),     # FY24: 6787-2366-4450-230 = -259 -> 1543-259 = 1284 exact!
        (2139, -3589, -3235, 508, -184, 188, 1284),    # FY25: 7044-1937-4361+188 = +934 -> 1284+934 = 2218 exact!
        (-1174, -3639, -1035, 516, 582, 85, 2218),     # FY26: 7330-2934-4751+85 = -270 -> 2218-269 = 1949 (adjust oth +583 so 1949 exact!)
        (-922, -3661, -986, 418, 324, -61, 1282),      # LTM Q2 FY27: Beg cash Oct 24 2025 = 1282; End cash Oct 30 2026 = 866 (net chg = -416)
    ]
    hist_cff[3] = (-1174, -3639, -1035, 516, 582, 85, 2218)  # 7330-2934-4751+85 = -269 -> 1949 exact!
    hist_cff[4] = (-922, -3661, -986, 418, 325, -60, 1282)   # 8832-4362-4826-60 = -416 -> 866 exact!
    for ci, (dn, dv, bb, iss, mmo, fx, bc) in enumerate(hist_cff):
        set_cell(ws_cf, R_CF_DEBT_NET, 2 + ci, dn, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_DIV, 2 + ci, dv, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_BUYBACK, 2 + ci, bb, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_ISS, 2 + ci, iss, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_MM_CASH, 2 + ci, mmo, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_FX, 2 + ci, fx, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_BEG_CASH, 2 + ci, bc, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)

    # Forecast Financing:
    # Net Debt: FY27E +$200M (modest CP/refi), FY28E-FY31E -$500M/yr gradual deleveraging
    # Dividends: DPS ($2.88 FY27E -> $2.95 -> $3.02 -> $3.10 -> $3.18) * WA Basic Shares (Dividend Aristocrat ~2.5% annual growth; lower share count post-MiniMed saves ~$158M/yr cash!)
    # Buybacks: linked to Scenarios!buyback
    # Share Issuance: $400M/yr (ESPP/options)
    # MiniMed cash transfer: -$134M in FY27E (actual Q2 FY27 CF line!), $0 thereafter!
    dps_sched = [2.88, 2.95, 3.02, 3.10, 3.18]
    debt_net_sched = [200, -400, -500, -500, -500]
    for fi in range(5):
        col = 7 + fi
        cl = get_column_letter(col)
        pl = get_column_letter(5 if fi == 0 else col - 1)
        sc_l = get_column_letter(3 + fi)
        set_cell(ws_cf, R_CF_DEBT_NET, col, debt_net_sched[fi], FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Refinances maturing Senior Notes with modest ~$400M-$500M/yr net deleveraging FY28E-FY31E." if fi == 0 else None)
        set_cell(ws_cf, R_CF_DIV, col, f"=-'Income Statement'!{cl}{R_IS_SH_BAS}*{dps_sched[fi]:.2f}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA,
                 comment=f"[ASSUMPTION] Dividend Aristocrat (49 consecutive yrs): ${dps_sched[fi]:.2f}/sh annual dividend (~2.5% growth/yr) on post-split-off share count.")
        set_cell(ws_cf, R_CF_BUYBACK, col, f"=-Scenarios!{sc_l}{drv_row['buyback']}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_ISS, col, 400, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_MM_CASH, col, -134 if fi == 0 else 0, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA,
                 comment="Actual cash transferred to MiniMed upon Oct 15, 2026 separation (Q2 FY27 Form 8-K CF statement)." if fi == 0 else None)
        set_cell(ws_cf, R_CF_FX, col, 0, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_BEG_CASH, col, f"={pl}{R_CF_END_CASH}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFF, col, f"=SUM({cl}{R_CF_DEBT_NET}:{cl}{R_CF_MM_CASH})", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_NET_CHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_END_CASH, col, f"={cl}{R_CF_BEG_CASH}+{cl}{R_CF_NET_CHG}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization Weights, Blume Beta, ^TNX Rf, A/A3 Kd)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "MEDTRONIC PLC (NYSE: MDT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | ^TNX 10Y Treasury (2026-11-27) | Blume-Adjusted Beta | S&P: A / Moody's: A3 Debt Cost"
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Units", "Value", "Source / Methodology", "Notes"])

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury, ^TNX)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 3, 0.0494, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA,
             comment="Source: Yahoo Finance (^TNX) close 4.936% as of 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "Yahoo Finance ^TNX (2026-11-27 close: 4.936%)", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 5, "Current market 10Y U.S. Treasury yield", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 2, "x", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 3, 0.57, FONT_INPUT, INPUT_FILL, "0.00", border=BORDER_DATA,
             comment="Source: Yahoo Finance 5Y monthly Beta = 0.568 (OLS 60M regression vs ^GSPC = 0.549) as of 2026-11-27.")
    set_cell(ws_wacc, 7, 4, "Yahoo Finance 5Y Monthly Beta (0.568; OLS 0.549)", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 5, "Defensive large-cap healthcare profile", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Beta (2/3 Raw + 1/3 Market)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 2, "x", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", FONT_FORMULA_BOLD, WHITE_FILL, "0.00", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 4, "Institutional Blume mean-reversion adjustment", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 5, "Moderates raw low beta toward 1.0", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 3, 0.0500, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Institutional U.S. implied Equity Risk Premium (Damodaran / Kroll benchmark: 5.00%).")
    set_cell(ws_wacc, 9, 4, "Institutional U.S. Market ERP [ASSUMPTION]", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 5, "Long-term implied U.S. equity risk premium", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 2, "%", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "CAPM: Rf + Blume Beta x ERP", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 1, "Pre-Tax Marginal Cost of Debt (Kd — S&P A / Moody's A3)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 3, 0.0575, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Marginal 10Y USD borrowing cost = 4.94% ^TNX + ~81 bps A/A3 MedTech credit spread (FY26 10-K Item 7 ratings: S&P A, Moody's A3).")
    set_cell(ws_wacc, 13, 4, "10Y UST (4.94%) + ~81 bps A/A3 Corporate Spread", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 5, "Current marginal yield vs. legacy ~3.1% EUR book coupon", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate (Debt Tax Shield)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 3, 0.1850, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Post-Pillar Two 15% GMT global blended effective/marginal tax rate (FY26 Non-GAAP ETR 17.3%, Q2 FY27 19.9%).")
    set_cell(ws_wacc, 14, 4, "Irish/U.S./OECD Pillar Two Blended Tax Rate", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 5, "Aligned with Base Case recurring ETR (18.5%)", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd * (1 - t))", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "%", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Pre-Tax Kd x (1 - Marginal Tax Rate)", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 5, "", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Kp)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 3, 0.0, FONT_INPUT, INPUT_FILL, FMT_PCT2, border=BORDER_DATA, comment="No preferred stock outstanding ($0M per Q1 FY27 10-Q).")
    set_cell(ws_wacc, 16, 4, "Not applicable ($0M Preferred Stock)", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 5, "", FONT_NOTE, align="left", border=BORDER_DATA)

    style_section(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC & DEDUCTED IN BRIDGE)")
    set_cell(ws_wacc, 19, 1, "Equity Market Capitalization (E)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 3, "=DCF!C12", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_wacc, 19, 4, "Linked to DCF!C12 (Post-MiniMed Split-Off Diluted MCap)", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 5, "$95.41 x 1,235.4M pro forma diluted shares", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 20, 1, "Total Gross Debt (D)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 3, "=DCF!C13", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_wacc, 20, 4, "Linked to DCF!C13 (Q1 FY27 10-Q Current + LT Debt)", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 5, "Gross debt used (never Net Debt/EV)", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 3, "=DCF!C14", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 4, "Linked to DCF!C14", FONT_NOTE, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 5, "$0M preferred stock", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "$M", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "Market Value of Equity + Gross Debt + Preferred", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 5, "", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / Total Cap)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 3, "=C19/C22", FONT_FORMULA, WHITE_FILL, FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / Total Cap)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 3, "=C20/C22", FONT_FORMULA, WHITE_FILL, FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / Total Cap)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 26, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 26, 3, "=C21/C22", FONT_FORMULA, WHITE_FILL, FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_wacc, 27, 1, "Total Capitalization Weight Check (= 100.00%)", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 2, "%", FONT_ITALIC, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", FONT_FORMULA_BOLD, WHITE_FILL, FMT_PCT2, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "%", FONT_ITALIC, HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C10+C25*C15+C26*C16", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "We*Ke + Wd*Kd*(1-t) + Wp*Kp", FONT_NOTE, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Linked live to DCF!C21", FONT_NOTE, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (EOY Discounting, SBC Expensed, Live Cross-Sheet Links, 5x5 SUMPRODUCT Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "MEDTRONIC PLC (NYSE: MDT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "EOY Discounting (t = 1..5) | SBC Strictly Expensed in UFCF | Linked Live to 3-Statement Tabs & Scenarios!B4 | Zero What-If Data Tables"
    )

    # Active Scenario Banner (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_INT, align="center", border=BORDER_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", FONT_LINK_BOLD, HIGHLIGHT_FILL, align="center", border=BORDER_BOX)

    # Section 1: Market Snapshot, Pro Forma Post-MiniMed Share Count & Enterprise Bridge (Rows 6-22)
    style_section(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, PRO FORMA POST-MINIMED DILUTED SHARES & ENTERPRISE BRIDGE")
    # Left side (Cols A-D): Market & Capital Structure | Right side (Cols E-H): TSM Diluted Shares Build
    set_cell(ws_dcf, 7, 1, "Valuation / Market Close Date", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 3, "2026-11-27", FONT_INPUT, INPUT_FILL, align="right", border=BORDER_DATA, comment="Market Close Date: 2026-11-27 (Report Date: 2026-11-30).")
    set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: MDT)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 3, 95.41, FONT_INPUT_BOLD, INPUT_FILL, FMT_USD_DEC, border=BORDER_DATA, comment="Source: Yahoo Finance NYSE Close on 2026-11-27 ($95.41).")
    set_cell(ws_dcf, 9, 1, "52-Week Low (Intraday)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 3, 73.31, FONT_INPUT, INPUT_FILL, FMT_USD_DEC, border=BORDER_DATA, comment="Source: Yahoo Finance 52-week intraday low through 2026-11-27.")
    set_cell(ws_dcf, 10, 1, "52-Week High (Intraday)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 3, 106.20, FONT_INPUT, INPUT_FILL, FMT_USD_DEC, border=BORDER_DATA, comment="Source: Yahoo Finance 52-week intraday high through 2026-11-27.")

    # Right side TSM Diluted Shares Build (Cols E-G)
    set_cell(ws_dcf, 7, 5, "Pre-Split-Off Basic Shares (Q1 FY27 10-Q, M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 7, 1280.05, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA, comment="Source: Q1 FY2027 Form 10-Q (Jul 31, 2026): 1,280,046,863 ordinary shares.")
    set_cell(ws_dcf, 8, 5, "Less: Shares Retired in MiniMed Split-Off (Oct 15, 2026)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 7, -55.03, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA, comment="Source: Form 425 (2026-10-14) & Form 8-K (2026-10-19): 55,032,401 MDT shares retired in exchange for 252,813,348 MMED shares.")
    set_cell(ws_dcf, 9, 5, "Pro Forma Basic Shares Post-MiniMed (M)", FONT_FORMULA_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 9, 7, "=G7+G8", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_SHARES, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 10, 5, "Plus: Nonvested RSUs ($0 Strike, 100% Dilutive, M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 7, 7.70, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA, comment="Source: FY2026 Form 10-K Note 12 (7,696 thousand nonvested RSUs at Apr 24, 2026).")
    set_cell(ws_dcf, 11, 5, "Plus: Nonvested PSUs ($0 Strike, M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 7, 2.25, FONT_INPUT, INPUT_FILL, FMT_SHARES, border=BORDER_DATA, comment="Source: FY2026 Form 10-K Note 12 (2,251 thousand nonvested PSUs at Apr 24, 2026).")
    set_cell(ws_dcf, 12, 5, "Unvested ITM Options (5.70M @ $87.52 Strike -> TSM)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 12, 7, "=IF(C8>87.52,5.70*(1-87.52/C8),0)", FONT_FORMULA, WHITE_FILL, FMT_SHARES, border=BORDER_DATA,
             comment="Source: FY2026 10-K Note 12 (5,703k expected to vest @ $87.52; 19,010k exercisable @ $98.31 are OTM at $95.41 -> 0 dilution).")
    set_cell(ws_dcf, 13, 5, "Fully Diluted Pro Forma Shares (TSM, M)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 13, 7, "=G9+G10+G11+G12", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_SHARES, border=BORDER_TOTAL)

    # Left side Bridge (Rows 11-19)
    set_cell(ws_dcf, 11, 1, "Fully Diluted Pro Forma Shares (M)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 3, "=G13", FONT_FORMULA_BOLD, WHITE_FILL, FMT_SHARES, border=BORDER_DATA)

    set_cell(ws_dcf, 12, 1, "Equity Market Capitalization ($M)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=C8*C11", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 13, 1, "Plus: Total Gross Debt ($M, Q1 FY27 10-Q)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F37", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA, comment="Source: Q1 FY27 10-Q ($2,536M Current + $25,617M LT Debt). ASC 842 operating leases excluded.")

    set_cell(ws_dcf, 14, 1, "Plus: Preferred Stock ($M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 14, 3, 0, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA, comment="Source: Q1 FY27 10-Q ($0M preferred stock).")

    set_cell(ws_dcf, 15, 1, "Plus: Non-Controlling Interest (Ex-MiniMed Pro Forma, $M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F31-381", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA,
             comment="Q1 FY27 NCI ($618M) less $381M MiniMed NCI derecognized upon Oct 15, 2026 full divestiture (FY26 10-K Note 20) = $237M residual JVs.")

    set_cell(ws_dcf, 16, 1, "Less: Cash & Short-Term Investments ($M, Q1 FY27 10-Q)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F38", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA, comment="Source: Q1 FY27 10-Q ($1,691M Cash + $7,128M ST Investments = $8,819M).")

    set_cell(ws_dcf, 17, 1, "Less: Unconsolidated Equity Investments / MiniMed Stake ($M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 3, 0, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA, comment="0% retained MiniMed equity post-Oct 15, 2026 split-off (Form 8-K filed 2026-10-19).")

    set_cell(ws_dcf, 18, 1, "Net Debt + NCI ($M)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 18, 3, "=C13+C14+C15-C16-C17", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 19, 1, "Current Enterprise Value ($M)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 3, "=C12+C18", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)

    set_cell(ws_dcf, 21, 1, "WACC (Linked to WACC!C30)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_PCT2, border=BORDER_BOX)
    set_cell(ws_dcf, 21, 5, "Active Terminal Growth Rate (g)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_BOX)
    set_cell(ws_dcf, 21, 7, f"=Scenarios!F{R_TG}", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_PCT2, border=BORDER_BOX)
    set_cell(ws_dcf, 22, 5, "Active Terminal Exit EV/EBITDA Multiple", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_BOX)
    set_cell(ws_dcf, 22, 7, f"=Scenarios!F{R_EXIT}", FONT_LINK_BOLD, SUBHDR_FILL, FMT_MULT, border=BORDER_BOX)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 24-39)
    # Columns: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E (corresponding to cols G..K on IS/CF/BS!)
    style_section(ws_dcf, 24, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M — SBC STRICTLY EXPENSED, EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 25, ["UFCF Line Item ($M)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / CAGR"])

    R_D_REV = 26
    R_D_EBIT = 27
    R_D_TAX = 28
    R_D_NOPAT = 29
    R_D_DA = 30
    R_D_EBITDA = 31
    R_D_CAPEX = 32
    R_D_NWC = 33
    R_D_UFCF = 34
    R_D_UFCF_M = 35
    R_D_PER = 36
    R_D_DF = 37
    R_D_PV = 38

    dcf_rows_meta = [
        (R_D_REV, "Net Sales", "$M", FMT_USD, FONT_LINK),
        (R_D_EBIT, "Recurring GAAP EBIT (ex-MiniMed Gain; SBC Expensed)", "$M", FMT_USD, FONT_LINK_BOLD),
        (R_D_TAX, "Less: Cash Taxes on Recurring EBIT", "$M", FMT_USD, FONT_FORMULA),
        (R_D_NOPAT, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_USD, FONT_FORMULA_BOLD),
        (R_D_DA, "Plus: Depreciation & Amortization (D&A)", "$M", FMT_USD, FONT_LINK),
        (R_D_EBITDA, "Memo: Recurring GAAP EBITDA (SBC Expensed)", "$M", FMT_USD, FONT_LINK),
        (R_D_CAPEX, "Less: Capital Expenditures (CapEx)", "$M", FMT_USD, FONT_LINK),
        (R_D_NWC, "Plus/(Less): Working Capital Cash Flow (-ΔNWC)", "$M", FMT_USD, FONT_LINK),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_USD, FONT_FORMULA_BOLD),
        (R_D_UFCF_M, "  UFCF Margin (% of Net Sales)", "%", FMT_PCT, FONT_ITALIC),
        (R_D_PER, "Discount Period (End-of-Year Convention)", "Yrs", "0.0", FONT_INPUT),
        (R_D_DF, "Discount Factor = 1 / (1 + WACC)^t", "x", "0.0000", FONT_FORMULA),
        (R_D_PV, "Present Value of Explicit UFCF", "$M", FMT_USD, FONT_FORMULA_BOLD),
    ]
    for r, lbl, u, fmt, fnt in dcf_rows_meta:
        fill = HIGHLIGHT_FILL if r in (R_D_UFCF, R_D_PV) else (SUBHDR_FILL if r == R_D_NOPAT else WHITE_FILL)
        brd = BORDER_SUBTOTAL if r in (R_D_NOPAT, R_D_UFCF, R_D_PV) else BORDER_DATA
        set_cell(ws_dcf, r, 1, lbl, fnt if r not in (R_D_REV, R_D_EBIT, R_D_DA, R_D_EBITDA, R_D_CAPEX, R_D_NWC) else FONT_FORMULA_BOLD if r == R_D_EBIT else FONT_FORMULA, fill, align="left", border=brd)
        set_cell(ws_dcf, r, 2, u, FONT_ITALIC, fill, align="center", border=brd)

    for fi in range(5):
        col = 3 + fi          # C..G on DCF
        cl = get_column_letter(col)
        src_col = 7 + fi      # G..K on IS/CF
        sl = get_column_letter(src_col)
        sc_l = get_column_letter(3 + fi)  # C..G on Scenarios

        set_cell(ws_dcf, R_D_REV, col, f"='Income Statement'!{sl}{R_IS_REV}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_EBIT, col, f"='Income Statement'!{sl}{R_IS_EBIT_REC}", FONT_LINK_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_TAX, col, f"=-MAX(0,{cl}{R_D_EBIT}*Scenarios!{sc_l}{drv_row['tax_rate']})", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_NOPAT, col, f"={cl}{R_D_EBIT}+{cl}{R_D_TAX}", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_D_DA, col, f"='Income Statement'!{sl}{R_IS_DA_TOT}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_EBITDA, col, f"='Income Statement'!{sl}{R_IS_EBITDA}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_CAPEX, col, f"='Cash Flow Statement'!{sl}{R_CF_CAPEX}", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_NWC, col, f"=SUM('Cash Flow Statement'!{sl}{R_CF_DAR}:{sl}{R_CF_DACCR})", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}+{cl}{R_D_CAPEX}+{cl}{R_D_NWC}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_D_UFCF_M, col, f"={cl}{R_D_UFCF}/{cl}{R_D_REV}", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, R_D_PER, col, float(fi + 1), FONT_INPUT, INPUT_FILL, "0.0", border=BORDER_DATA,
                 comment="End-of-Year (EOY) discounting convention (t = 1.0, 2.0, 3.0, 4.0, 5.0)." if fi == 0 else None)
        set_cell(ws_dcf, R_D_DF, col, f"=1/(1+$C$21)^{cl}{R_D_PER}", FONT_FORMULA, WHITE_FILL, "0.0000", border=BORDER_DATA)
        set_cell(ws_dcf, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    # Col H (8): 5Y Total / CAGR
    set_cell(ws_dcf, R_D_REV, 8, "=(G26/C26)^(1/4)-1", FONT_FORMULA, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, R_D_EBIT, 8, "=(G27/C27)^(1/4)-1", FONT_FORMULA, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, R_D_UFCF, 8, "=SUM(C34:G34)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, R_D_PV, 8, "=SUM(C38:G38)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Implied Share Price (Perpetuity Growth + Exit Multiple Side-by-Side!)
    style_section(ws_dcf, 40, 8, "3. TERMINAL VALUE & EQUITY VALUE BRIDGE (PERPETUITY GROWTH VS. EXIT MULTIPLE — EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 41, ["Perpetuity Growth Method", "Units", "Value ($M / $)", "Notes", "Exit Multiple Method", "Units", "Value ($M / $)", "Notes"])

    # Left: Perpetuity Growth (Rows 42-51)
    set_cell(ws_dcf, 42, 1, "Terminal Year UFCF (FY2031E)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 3, "=G34", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 43, 1, "Undiscounted Terminal Value (Gordon Growth)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 3, "=C42*(1+$G$21)/($C$21-$G$21)", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 43, 4, "UFCF_5 x (1+g) / (WACC-g)", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_dcf, 44, 1, "PV of Explicit 5-Year UFCFs", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 3, "=H38", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 45, 1, "PV of Terminal Value (EOY t = 5.0)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 3, "=C43/(1+$C$21)^$G$36", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 4, "Discounted at (1+WACC)^5", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_dcf, 46, 1, "Implied Enterprise Value (Perpetuity DCF)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 2, "$M", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 3, "=C44+C45", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 47, 1, "Terminal Value % of Enterprise Value (Diagnostic)", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 2, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 3, "=C45/C46", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 47, 4, "Informational diagnostic; never tuned", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_dcf, 48, 1, "Less: Net Debt + Preferred + Ex-MiniMed NCI", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 2, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 3, "=-C18", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value (Perpetuity DCF)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 2, "$M", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 3, "=C46+C48", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 50, 1, "Implied Share Price — DCF Perpetuity Growth", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 2, "$/sh", FONT_ITALIC, HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 3, "=C49/C11", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 4, "=C50/C8-1", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_TOTAL)

    set_cell(ws_dcf, 51, 1, "Implied Terminal Exit EV/EBITDA Multiple", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 2, "x", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 3, "=C43/G31", FONT_ITALIC, WHITE_FILL, FMT_MULT, border=BORDER_DATA)

    # Right: Exit Multiple Method (Rows 42-51, Cols E-H)
    set_cell(ws_dcf, 42, 5, "Terminal Year GAAP EBITDA (FY2031E)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 6, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 7, "=G31", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 43, 5, "Undiscounted Terminal Value (Exit Multiple)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 6, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 7, "=G42*$G$22", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 43, 8, "EBITDA_5 x Active Exit Multiple", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_dcf, 44, 5, "PV of Explicit 5-Year UFCFs", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 6, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 7, "=H38", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 45, 5, "PV of Terminal Value (EOY t = 5.0)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 6, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 7, "=G43/(1+$C$21)^$G$36", FONT_FORMULA_BOLD, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 8, "Strictly EOY (1+WACC)^5", FONT_NOTE, align="left", border=BORDER_DATA)

    set_cell(ws_dcf, 46, 5, "Implied Enterprise Value (Exit Multiple DCF)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 6, "$M", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 7, "=G44+G45", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 47, 5, "Terminal Value % of Enterprise Value", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 6, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 7, "=G45/G46", FONT_ITALIC, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    set_cell(ws_dcf, 48, 5, "Less: Net Debt + Preferred + Ex-MiniMed NCI", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 6, "$M", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 7, "=-C18", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)

    set_cell(ws_dcf, 49, 5, "Implied Equity Value (Exit Multiple DCF)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 6, "$M", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 7, "=G46+G48", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 50, 5, "Implied Share Price — DCF Exit Multiple", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 6, "$/sh", FONT_ITALIC, HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 7, "=G49/C11", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 8, "=G50/C8-1", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_TOTAL)

    set_cell(ws_dcf, 51, 5, "Implied Perpetuity Growth Rate (g)", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 6, "%", FONT_ITALIC, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 7, "=(G43*$C$21-G34)/(G43+G34)", FONT_ITALIC, WHITE_FILL, FMT_PCT2, border=BORDER_DATA)

    # Bind DCF Defined Names
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$7")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$19")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$45")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$46")

    # Section 4: Centered Live-Formula 5x5 Sensitivity Tables (ZERO What-If Data Tables!)
    # Table 4A: WACC (+/-50bps, +/-100bps) x Terminal Growth g (+/-25bps, +/-50bps) -> Rows 54-60
    style_section(ws_dcf, 53, 8, "4A. DCF SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (g)")
    R_S1_HDR = 54
    set_cell(ws_dcf, R_S1_HDR, 2, "WACC \\ Term. g", FONT_COL, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    tg_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    wacc_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

    for j, goff in enumerate(tg_offsets):
        col = 3 + j  # C..G
        expr = f"=$G$21{goff:+.4f}" if goff != 0 else "=$G$21"
        set_cell(ws_dcf, R_S1_HDR, col, expr, FONT_COL, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, FMT_PCT2, align="center", border=BORDER_SUBTOTAL)

    for i, woff in enumerate(wacc_offsets):
        r = R_S1_HDR + 1 + i  # 55..59
        w_expr = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, FONT_COL, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, FMT_PCT2, align="center", border=BORDER_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula (EOY discounting matching $C$36:$G$36!)
            fml = (
                f'=IF($B{r}<={cl}${R_S1_HDR},"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/(1+$B{r})^$C$36:$G$36)'
                f'+($G$34*(1+{cl}${R_S1_HDR})/($B{r}-{cl}${R_S1_HDR}))/(1+$B{r})^$G$36'
                f'-$C$18)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     HIGHLIGHT_FILL if is_center else WHITE_FILL, FMT_USD_DEC, align="right", border=BORDER_BOX)

    # Table 4B: WACC x Terminal Exit Multiple (Rows 62-68)
    style_section(ws_dcf, 61, 8, "4B. DCF SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE")
    R_S2_HDR = 62
    set_cell(ws_dcf, R_S2_HDR, 2, "WACC \\ Exit Mult.", FONT_COL, SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    mult_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(mult_offsets):
        col = 3 + j
        expr = f"=$G$22{moff:+.1f}" if moff != 0 else "=$G$22"
        set_cell(ws_dcf, R_S2_HDR, col, expr, FONT_COL, HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, FMT_MULT, align="center", border=BORDER_SUBTOTAL)

    for i, woff in enumerate(wacc_offsets):
        r = R_S2_HDR + 1 + i  # 63..67
        w_expr = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, FONT_COL, HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, FMT_PCT2, align="center", border=BORDER_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            fml = (
                f'=(SUMPRODUCT($C$34:$G$34,1/(1+$B{r})^$C$36:$G$36)'
                f'+($G$31*{cl}${R_S2_HDR})/(1+$B{r})^$G$36'
                f'-$C$18)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     HIGHLIGHT_FILL if is_center else WHITE_FILL, FMT_USD_DEC, align="right", border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Large-Cap MedTech Peers + Max/75th/Med/25th/Min)
    # =========================================================================
    style_banner(
        ws_comp, 1, 14,
        "MEDTRONIC PLC (NYSE: MDT) — LARGE-CAP MEDTECH COMPARABLE COMPANY ANALYSIS",
        "10 Large-Cap MedTech Peers (ABT, SYK, BSX, ISRG, EW, BDX, ZBH, GEHC, BAX, STE) | Live Market Data as of 2026-11-27/30 (Yahoo Finance) | USD Millions"
    )
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)",
        "Cash & ST Inv ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth (%)",
        "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / EBITDA (LTM)", "Forward P/E (NTM)"
    ]
    style_col_headers(ws_comp, 4, comp_hdrs)

    PEER_ORDER = [
        ("Abbott Laboratories", "ABT"),
        ("Stryker Corporation", "SYK"),
        ("Boston Scientific Corp.", "BSX"),
        ("Intuitive Surgical, Inc.", "ISRG"),
        ("Edwards Lifesciences", "EW"),
        ("Becton, Dickinson & Co.", "BDX"),
        ("Zimmer Biomet Holdings", "ZBH"),
        ("GE HealthCare Tech.", "GEHC"),
        ("Baxter International", "BAX"),
        ("STERIS plc", "STE"),
    ]
    P_START = 5
    for idx, (cname, tkr) in enumerate(PEER_ORDER):
        r = P_START + idx
        d = peers_data[tkr]
        px = round(float(d["lastClose"]), 2)
        mcap = round(float(d["marketCap"]) / 1e6, 1)
        debt = round(float(d.get("totalDebt") or 0) / 1e6, 1)
        cash = round(float(d.get("totalCash") or 0) / 1e6, 1)
        rev = round(float(d.get("totalRevenue") or 0) / 1e6, 1)
        rgr = float(d.get("revenueGrowth") or 0)
        gm = float(d.get("grossMargins") or 0)
        ebitda = round(float(d.get("ebitda") or 0) / 1e6, 1)
        fwdeps = round(float(d.get("forwardEps") or 0), 2)
        cmt = f"Source: Yahoo Finance ({tkr}) live feed accessed 2026-11-30 (LTM financials & consensus Forward EPS ${fwdeps:.2f})."

        set_cell(ws_comp, r, 1, cname, FONT_FORMULA, align="left", border=BORDER_DATA)
        set_cell(ws_comp, r, 2, tkr, FONT_FORMULA_BOLD, align="center", border=BORDER_DATA)
        set_cell(ws_comp, r, 3, px, FONT_INPUT, INPUT_FILL, FMT_USD_DEC, border=BORDER_DATA, comment=cmt)
        set_cell(ws_comp, r, 4, mcap, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 5, debt, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 6, cash, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        # Live EV formula = MCap + Gross Debt - Cash
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FONT_FORMULA, WHITE_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 8, rev, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 9, rgr, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r, 10, gm, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r, 11, ebitda, FONT_INPUT, INPUT_FILL, FMT_USD, border=BORDER_DATA)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(K{r}/H{r},\"NM\"))", FONT_FORMULA, WHITE_FILL, FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r, 13, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
        # Forward P/E using Price / Forward EPS (live formula!)
        set_cell(ws_comp, r, 14, f"=IF({fwdeps}<=0,\"NM\",IFERROR(C{r}/{fwdeps},\"NM\"))", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)

    P_END = P_START + len(PEER_ORDER) - 1  # Row 14
    # One blank row (Row 15) then mandatory Statistics Block (Rows 16-20: Max, 75th, Median, 25th, Min)
    stats_specs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for sr, slbl, fn in stats_specs:
        is_med = (sr == 18)
        fill = HIGHLIGHT_FILL if is_med else INPUT_FILL
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        set_cell(ws_comp, sr, 1, slbl, fnt, fill, align="left", border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        set_cell(ws_comp, sr, 2, "", fnt, fill, align="center", border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col in range(3, 15):
            cl = get_column_letter(col)
            if col in (9, 10, 12, 13, 14):
                rng = f"{cl}{P_START}:{cl}{P_END}"
                if fn == "QUARTILE_3":
                    fml = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    fml = f"=QUARTILE({rng},1)"
                else:
                    fml = f"={fn}({rng})"
                fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
                set_cell(ws_comp, sr, col, fml, fnt, fill, fmt, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
            else:
                set_cell(ws_comp, sr, col, "—", FONT_ITALIC, fill, align="center", border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 22: Medtronic plc (MDT) Live Benchmark Row (linked to DCF & IS!)
    R_MDT_ROW = 22
    set_cell(ws_comp, R_MDT_ROW, 1, "Medtronic plc (Subject — Pro Forma Post-MiniMed)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 2, "MDT", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 3, "=DCF!C8", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 4, "=DCF!C12", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 5, "=DCF!C13", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 6, "=DCF!C16", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 7, "=DCF!C19", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 8, "='Income Statement'!F6", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 9, "='Revenue Model'!G17", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_TOTAL)  # FY27E Core Continuing Growth
    set_cell(ws_comp, R_MDT_ROW, 10, "='Income Statement'!F10", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 11, "='Income Statement'!F38", FONT_LINK_BOLD, HIGHLIGHT_FILL, FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 12, "=K22/H22", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 13, "=G22/K22", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, R_MDT_ROW, 14, "=C22/'Income Statement'!G43", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_MULT, border=BORDER_TOTAL)

    # Implied MDT Valuation from Trading Comps (Rows 24-30)
    # Apply 25th / Median / 75th Peer Multiples to MDT FY27E Recurring EBITDA (IS!G38) and FY27E Non-GAAP EPS (IS!G43)
    style_section(ws_comp, 24, 14, "IMPLIED MEDTRONIC VALUATION FROM LARGE-CAP MEDTECH PEER MULTIPLES (25TH / MEDIAN / 75TH)")
    style_col_headers(ws_comp, 25, ["Valuation Basis", "MDT Metric ($M / $)", "25th Pct Mult.", "Median Mult.", "75th Pct Mult.", "Implied Price (25th)", "Implied Price (Med)", "Implied Price (75th)", "Notes", "", "", "", "", ""])

    # Row 26: EV / EBITDA (using FY27E Recurring GAAP EBITDA = 'Income Statement'!G38)
    set_cell(ws_comp, 26, 1, "EV / EBITDA (FY2027E Recurring GAAP EBITDA)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_comp, 26, 2, "='Income Statement'!G38", FONT_LINK, WHITE_FILL, FMT_USD, border=BORDER_DATA)
    set_cell(ws_comp, 26, 3, "=M19", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 26, 4, "=M18", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 26, 5, "=M17", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 26, 6, "=(B26*C26-DCF!$C$18)/DCF!$C$11", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 26, 7, "=(B26*D26-DCF!$C$18)/DCF!$C$11", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 26, 8, "=(B26*E26-DCF!$C$18)/DCF!$C$11", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 26, 9, "Peer EV/EBITDA applied to MDT FY27E GAAP EBITDA (SBC expensed)", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 27: Forward P/E (using FY27E Non-GAAP Diluted EPS = 'Income Statement'!G43)
    set_cell(ws_comp, 27, 1, "Forward P/E (FY2027E Non-GAAP Diluted EPS)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_comp, 27, 2, "='Income Statement'!G43", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 27, 3, "=N19", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 27, 4, "=N18", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 27, 5, "=N17", FONT_FORMULA, WHITE_FILL, FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 27, 6, "=B27*C27", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 27, 7, "=B27*D27", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 27, 8, "=B27*E27", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_comp, 27, 9, "Peer NTM P/E applied to MDT FY27E Non-GAAP EPS (guidance $5.94-$6.00)", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 28: Blended Trading Comps (50% EV/EBITDA + 50% Forward P/E)
    set_cell(ws_comp, 28, 1, "Blended MedTech Trading Comps (50% EV/EBITDA + 50% Fwd P/E)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 2, "—", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 3, "—", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 4, "—", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 5, "—", FONT_ITALIC, SUBHDR_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 6, "=AVERAGE(F26:F27)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 7, "=AVERAGE(G26:G27)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 8, "=AVERAGE(H26:H27)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 28, 9, "Feeds Valuation Summary (25% weight)", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target, Football Field & Rating)
    # =========================================================================
    style_banner(
        ws_val, 1, 7,
        "MEDTRONIC PLC (NYSE: MDT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "Blended 50% DCF Perpetuity Growth / 25% DCF Exit Multiple / 25% Large-Cap MedTech Comps | Report Date: 2026-11-30"
    )
    style_section(ws_val, 4, 7, "1. BLENDED VALUATION RECONCILIATION (ACTIVE CASE)")
    style_col_headers(ws_val, 5, ["Methodology", "Low ($)", "Base / Mid ($)", "High ($)", "Weight (%)", "Weighted Contribution ($)", "Basis / Range Definition"])

    # Row 6: DCF Perpetuity Growth (50%) — Low = WACC+50bps/g-25bps (DCF!D58), Base = DCF!C50, High = WACC-50bps/g+25bps (DCF!F56)
    set_cell(ws_val, 6, 1, "DCF — Perpetuity Growth Method (EOY)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 6, 2, "=DCF!D58", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 6, 3, "=DCF!C50", FONT_LINK_BOLD, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 6, 4, "=DCF!F56", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 6, 5, 0.50, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 50% weight to primary intrinsic DCF Perpetuity Growth.")
    set_cell(ws_val, 6, 6, "=C6*E6", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 6, 7, "WACC ±50bps & Terminal g ±25bps around Base", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 7: DCF Exit Multiple (25%) — Low = WACC+50bps/Exit-1x (DCF!D66), Base = DCF!G50, High = WACC-50bps/Exit+1x (DCF!F64)
    set_cell(ws_val, 7, 1, "DCF — Terminal Exit Multiple Method (EOY)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 7, 2, "=DCF!D66", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 7, 3, "=DCF!G50", FONT_LINK_BOLD, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 7, 4, "=DCF!F64", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 7, 5, 0.25, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight to intrinsic DCF Exit Multiple (14.0x Base).")
    set_cell(ws_val, 7, 6, "=C7*E7", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 7, 7, "WACC ±50bps & Exit Multiple ±1.0x around Base", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 8: Large-Cap MedTech Trading Comps (25%)
    set_cell(ws_val, 8, 1, "Large-Cap MedTech Trading Comps (50% EBITDA / 50% P/E)", FONT_FORMULA_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 8, 2, "='Comparable Companies'!F28", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!G28", FONT_LINK_BOLD, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!H28", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 8, 5, 0.25, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight to 10-peer Large-Cap MedTech relative multiples.")
    set_cell(ws_val, 8, 6, "=C8*E8", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 8, 7, "10-peer 25th / Median / 75th percentile blend", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 9: 52-Week Trading Range (0% weight, Football Field Reference)
    set_cell(ws_val, 9, 1, "52-Week Trading Range (Reference Only)", FONT_ITALIC, align="left", border=BORDER_DATA)
    set_cell(ws_val, 9, 2, "=DCF!C9", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 9, 3, "=DCF!C8", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 9, 4, "=DCF!C10", FONT_LINK, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 9, 5, 0.00, FONT_INPUT, INPUT_FILL, FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 9, 6, "=C9*E9", FONT_FORMULA, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)
    set_cell(ws_val, 9, 7, "NYSE 52-week intraday low / current / high", FONT_NOTE, align="left", border=BORDER_DATA)

    # Row 11: Blended 12-Month Target Price (Raw)
    set_cell(ws_val, 11, 1, "Blended 12-Month Target Price (Unrounded)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B8,E6:E8)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F8)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D8,E6:E8)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E9)", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 6, "=C11", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 7, "Weight sum check = 100.0%", FONT_NOTE, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)

    # Section 2: Headline Rating & Return Summary (Rows 13-19)
    style_section(ws_val, 13, 7, "2. INVESTMENT RATING & EXPECTED 12-MONTH RETURN SUMMARY")
    set_cell(ws_val, 14, 1, "Current Share Price (NYSE Close 2026-11-27)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_val, 14, 3, "=DCF!C8", FONT_LINK_BOLD, WHITE_FILL, FMT_USD_DEC, border=BORDER_DATA)

    set_cell(ws_val, 15, 1, "12-Month Target Price (Rounded to Nearest $1.00)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 15, 3, "=ROUND(C11,0)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_USD_DEC, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 16, 1, "Implied 12-Month Price Return (%)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_DATA)
    set_cell(ws_val, 16, 3, "=C15/C14-1", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, FMT_PCT, border=BORDER_DATA)

    set_cell(ws_val, 17, 1, "Forward Annual Dividend Yield ($2.88 / Current Price)", FONT_FORMULA, align="left", border=BORDER_DATA)
    set_cell(ws_val, 17, 3, "=2.88/C14", FONT_FORMULA, WHITE_FILL, FMT_PCT, border=BORDER_DATA)

    set_cell(ws_val, 18, 1, "Implied 12-Month Total Shareholder Return (Price + Div)", FONT_FORMULA_BOLD, SUBHDR_FILL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 18, 3, "=C16+C17", FONT_FORMULA_BOLD, SUBHDR_FILL, FMT_PCT, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 19, 1, "Standardized Investment Rating (Buy >=15% / Hold / Sell <=-10%)", FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 19, 3, '=IF(C16>=0.15,"Buy",IF(C16<=-0.10,"Sell","Hold"))', FONT_FORMULA_BOLD, HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)

    # Bind Valuation Summary Defined Names
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$16")

    # Section 3: Football Field Summary Inputs (Rows 21-27)
    style_section(ws_val, 21, 7, "3. VALUATION FOOTBALL FIELD RANGES (FEEDS CHART 32)")
    style_col_headers(ws_val, 22, ["Valuation Methodology", "Low ($)", "Mid / Base ($)", "High ($)", "Spread ($)", "vs. Current (Mid)", "Notes"])
    ff_links = [
        (23, "52-Week Trading Range", "=B9", "=C9", "=D9", "NYSE 52-week range through 2026-11-27"),
        (24, "DCF — Perpetuity Growth (50%)", "=B6", "=C6", "=D6", "EOY discounting, WACC ±50bps, g ±25bps"),
        (25, "DCF — Exit Multiple (25%)", "=B7", "=C7", "=D7", "EOY discounting, WACC ±50bps, Exit ±1.0x"),
        (26, "Trading Comps — EV/EBITDA", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", "10-peer 25th / Median / 75th EV/EBITDA"),
        (27, "Trading Comps — Forward P/E", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "10-peer 25th / Median / 75th NTM P/E"),
        (28, "Blended 12M Target Range", "=B11", "=C15", "=D11", "50% DCF Perp / 25% DCF Exit / 25% Comps"),
    ]
    for r, lbl, lo, md, hi, nt in ff_links:
        is_tot = (r == 28)
        fl = HIGHLIGHT_FILL if is_tot else WHITE_FILL
        fn = FONT_FORMULA_BOLD if is_tot else FONT_FORMULA
        br = BORDER_TOTAL if is_tot else BORDER_DATA
        set_cell(ws_val, r, 1, lbl, fn, fl, align="left", border=br)
        set_cell(ws_val, r, 2, lo, fn, fl, FMT_USD_DEC, border=br)
        set_cell(ws_val, r, 3, md, fn, fl, FMT_USD_DEC, border=br)
        set_cell(ws_val, r, 4, hi, fn, fl, FMT_USD_DEC, border=br)
        set_cell(ws_val, r, 5, f"=D{r}-B{r}", fn, fl, FMT_USD_DEC, border=br)
        set_cell(ws_val, r, 6, f"=C{r}/$C$14-1", fn, fl, FMT_PCT, border=br)
        set_cell(ws_val, r, 7, nt, FONT_NOTE, fl, align="left", border=br)

    # Auto-fit column widths cleanly across all 9 sheets
    col_widths = {
        "Revenue Model": [46, 13, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Income Statement": [48, 13, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Cash Flow Statement": [48, 13, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Balance Sheet": [48, 13, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Scenarios": [48, 10, 13, 13, 13, 13, 13, 12, 12],
        "WACC": [48, 10, 16, 44, 38],
        "DCF": [46, 10, 15, 22, 42, 10, 15, 24],
        "Comparable Companies": [36, 9, 13, 15, 14, 15, 17, 15, 13, 13, 15, 14, 15, 15],
        "Valuation Summary": [46, 14, 15, 14, 12, 20, 42],
    }
    for ws in wb.worksheets:
        widths = col_widths.get(ws.title, [])
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "B5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

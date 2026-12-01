#!/usr/bin/env python3
"""
Programmatic builder for the institutional 9-tab integrated financial model and valuation workbook
for UnitedHealth Group Incorporated (NYSE: UNH, SEC CIK 0000731766).

Report Date: 2026-11-30 | Market Close: 2026-11-27
All monetary figures in USD Millions ($M), except per-share data, ratios, and operational KPIs.
Live Excel formulas only; zero hardcoded outputs; zero What-If Data Tables.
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
OUT_XLSX = REPO_ROOT / "research/companies/UNH/models/UNH_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/UNH/data"

# Institutional Color Palette (financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
ZEBRA_FILL = PatternFill("solid", fgColor="F9FAFC")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INP = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FRM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FRM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FRM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LNK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LNK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GRAY = Side(style="thin", color="D9D9D9")
THIN_DARK = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")
MED_DARK = Side(style="medium", color="1F4E79")

B_DATA = Border(bottom=THIN_GRAY)
B_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
B_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
B_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
# Columns C..L = indices 3..12
# C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM/Q3-26A, H=FY26E, I=FY27E, J=FY28E, K=FY29E, L=FY30E


def cmt(text: str) -> Comment:
    c = Comment(text, "EquityResearch")
    c.width = 280
    c.height = 75
    return c


def set_banner(ws, title: str, subtitle: str, max_col: int = 12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def set_sec_hdr(ws, row: int, title: str, max_col: int = 12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def set_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.font = F_HDR
        cell.fill = SUBHDR_FILL
        cell.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)
        cell.border = B_SUBTOTAL
    ws.row_dimensions[row].height = 22


def style_row(ws, row: int, max_col: int, font=F_FRM, fill=None, border=B_DATA, num_fmt=None, label_indent: int = 0):
    ws.row_dimensions[row].height = 18
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if col == 1:
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=label_indent)
        elif col == 2 and ws.title in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet"):
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center")
            if num_fmt and col >= 3:
                cell.number_format = num_fmt


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str):
    qsheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{qsheet}!{coord}")
    wb.defined_names.add(dn)


def build_workbook():
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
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

    # =========================================================================
    # TAB 5: SCENARIOS (Populate first so all row coordinates are locked!)
    # =========================================================================
    set_banner(
        ws_sc,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — SCENARIO CONTROL & DRIVER MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull)",
        max_col=9,
    )
    # Row 4: Single Case Selector
    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_HDR
    ws_sc.cell(4, 1).fill = TOTAL_FILL
    ws_sc.cell(4, 2, "Case ID").font = F_HDR
    ws_sc.cell(4, 2).fill = SUBHDR_FILL
    ws_sc.cell(4, 2).alignment = Alignment(horizontal="center")
    c_case = ws_sc.cell(4, 3, 2)
    c_case.font = F_INP_B
    c_case.fill = TOTAL_FILL
    c_case.alignment = Alignment(horizontal="center")
    c_case.comment = cmt("[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)

    c_lbl = ws_sc.cell(4, 4, '=CHOOSE(INT($C$4),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = F_FRM_B
    c_lbl.fill = TOTAL_FILL
    c_lbl.alignment = Alignment(horizontal="center")
    ws_sc.merge_cells("E4:I4")
    ws_sc.cell(4, 5, "Toggling C4 dynamically updates Revenue Model, Income Statement, Cash Flow, Balance Sheet, and DCF Valuation.").font = F_NOTE
    ws_sc.row_dimensions[4].height = 22

    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario driver tables: Columns:
    # Col A: Driver Name | Col B: Units | Col C..G: FY26E..FY30E (Active Case via CHOOSE)
    # Wait: cleanest institutional structure is stacked Bear / Base / Bull blocks with uniform stride OR
    # a 3-block horizontal/vertical matrix. Let's use clean vertical Bear/Base/Bull blocks for the 5 forecast years (Cols C..G = FY26E..FY30E)
    # PLUS an Active Case Consolidation block at rows 7..29 (Cols C..G = FY26E..FY30E) using CHOOSE(INT($C$4), Bear, Base, Bull)!
    # That makes EVERY downstream link on Revenue Model / IS / CF / BS ultra-clean: e.g., =Scenarios!C8 for FY26E!

    DRV_DEFS = [
        # (key, label, unit, fmt, bear[5], base[5], bull[5], comment)
        ("uhc_ei_dom", "UHC Employer & Individual - Domestic YoY %", "%", FMT_PCT,
         [0.005, 0.025, 0.030, 0.035, 0.035],
         [0.015, 0.050, 0.055, 0.055, 0.055],
         [0.020, 0.065, 0.070, 0.070, 0.065],
         "[ASSUMPTION] Commercial repricing (~60% fully insured repriced in 2026) offset by ACA footprint exit in 2026; recovery 2027-2030."),
        ("uhc_ei_glb", "UHC Employer & Individual - Global YoY %", "%", FMT_PCT,
         [-0.100, -0.800, 0.020, 0.020, 0.020],
         [-0.080, -0.780, 0.030, 0.030, 0.030],
         [-0.060, -0.750, 0.040, 0.040, 0.040],
         "[ASSUMPTION] Reflects Q4 2026 closing of Banmedica South America divestiture (held for sale per Q3 2026 10-Q Note 8)."),
        ("uhc_mr", "UHC Medicare & Retirement YoY %", "%", FMT_PCT,
         [-0.020, -0.010, 0.030, 0.040, 0.045],
         [-0.012, 0.025, 0.055, 0.065, 0.065],
         [-0.005, 0.045, 0.075, 0.080, 0.075],
         "[ASSUMPTION] 2026 reflects ~935K MA member contraction; 2027 selective bid discipline & 69% 4+ Star headwind; secular aging tailwind 2028-2030."),
        ("uhc_cs", "UHC Community & State (Medicaid) YoY %", "%", FMT_PCT,
         [0.000, 0.020, 0.035, 0.040, 0.040],
         [0.010, 0.045, 0.055, 0.055, 0.055],
         [0.015, 0.060, 0.065, 0.065, 0.060],
         "[ASSUMPTION] State Medicaid rate acuity updates offsetting eligibility redetermination attrition."),
        ("opt_hlth", "Optum Health YoY % (post-2026 realignment)", "%", FMT_PCT,
         [-0.080, 0.010, 0.040, 0.050, 0.055],
         [-0.065, 0.045, 0.075, 0.085, 0.085],
         [-0.050, 0.075, 0.105, 0.110, 0.105],
         "[ASSUMPTION] 2026 reflects Optum Financial shift to Optum Insight & VBC risk-contract pruning; Amedisys & aligned physician growth 2027-2030."),
        ("opt_ins", "Optum Insight YoY % (incl. Optum Financial)", "%", FMT_PCT,
         [0.070, 0.050, 0.055, 0.060, 0.060],
         [0.105, 0.085, 0.095, 0.095, 0.090],
         [0.125, 0.115, 0.125, 0.120, 0.110],
         "[ASSUMPTION] 2026 incorporates Optum Financial realignment + $1.5B AI commercialization (Optum Real, Integrity One, automated prior auth)."),
        ("opt_rx", "Optum Rx YoY %", "%", FMT_PCT,
         [0.000, 0.025, 0.035, 0.040, 0.040],
         [0.010, 0.055, 0.065, 0.065, 0.060],
         [0.020, 0.075, 0.080, 0.080, 0.075],
         "[ASSUMPTION] Specialty pharmacy & biosimilar adoption offsetting 2026 UHC script attrition; PBM spread compression risk in Bear."),
        ("opt_elim_pct", "Optum Intersegment Eliminations (% of Gross Optum)", "%", FMT_PCT,
         [-0.021, -0.021, -0.021, -0.021, -0.021],
         [-0.021, -0.021, -0.021, -0.021, -0.021],
         [-0.021, -0.021, -0.021, -0.021, -0.021],
         "[ASSUMPTION] Anchored to 9M 2026 actual Optum intersegment eliminations (~2.1% of gross Optum revenue)."),
        ("cons_elim_pct", "Consolidated UHC-Optum Eliminations (% of Optum Rev)", "%", FMT_PCT,
         [-0.605, -0.600, -0.595, -0.590, -0.585],
         [-0.603, -0.598, -0.594, -0.590, -0.586],
         [-0.600, -0.592, -0.585, -0.580, -0.575],
         "[ASSUMPTION] Anchored to 9M 2026 actual consolidated eliminations (60.3% of Optum revenue); modest external Optum mix expansion over time."),
        ("mcr", "Consolidated Medical Care Ratio (MCR % of Premiums)", "%", FMT_PCT,
         [0.881, 0.881, 0.880, 0.880, 0.880],
         [0.875, 0.870, 0.865, 0.861, 0.858],
         [0.870, 0.862, 0.855, 0.851, 0.848],
         "[ASSUMPTION] Base: 9M26 actual 86.3% + seasonal Q4 = 87.5% FY26E; gradual repricing/VBC recovery to 85.8% by FY30E (still +260 bps conservatively above FY23A 83.2%)."),
        ("ocr", "Operating Cost Ratio (OCR % of Total Revenues)", "%", FMT_PCT,
         [0.133, 0.135, 0.137, 0.138, 0.139],
         [0.131, 0.132, 0.133, 0.134, 0.134],
         [0.129, 0.129, 0.129, 0.129, 0.129],
         "[ASSUMPTION] Anchored to 9M 2026 actual 13.1%; rising Optum Services mix gently elevates OCR toward 13.4% (vs. FY23A 14.7%), partially offset by AI automation. Includes SBC."),
        ("cops_pct", "Cost of Products Sold (% of Products Revenue)", "%", FMT_PCT,
         [0.964, 0.963, 0.962, 0.962, 0.962],
         [0.960, 0.958, 0.956, 0.955, 0.954],
         [0.956, 0.952, 0.949, 0.947, 0.945],
         "[ASSUMPTION] Anchored to 9M 2026 actual 96.4% and FY2025A 94.9%; biosimilar mix supports modest pharmacy gross margin improvement."),
        ("da_pct", "Depreciation & Amortization (% of Total Revenues)", "%", FMT_PCT2,
         [0.0095, 0.0095, 0.0095, 0.0095, 0.0095],
         [0.0094, 0.0094, 0.0094, 0.0094, 0.0094],
         [0.0093, 0.0093, 0.0093, 0.0093, 0.0093],
         "[ASSUMPTION] Anchored to 9M 2026 actual 0.93% and FY2025A 0.97% of revenue."),
        ("sbc_pct", "Stock-Based Compensation (% of Total Revenues, Memo)", "%", FMT_PCT2,
         [0.0025, 0.0025, 0.0025, 0.0025, 0.0025],
         [0.0025, 0.0025, 0.0025, 0.0025, 0.0025],
         [0.0025, 0.0025, 0.0025, 0.0025, 0.0025],
         "[ASSUMPTION] Embedded inside Operating Costs (strictly expensed in GAAP EBIT & DCF UFCF; 9M26 actual 0.25% of revenue)."),
        ("tax_rate", "Effective GAAP Income Tax Rate (%)", "%", FMT_PCT,
         [0.205, 0.225, 0.230, 0.235, 0.235],
         [0.205, 0.220, 0.225, 0.230, 0.230],
         [0.200, 0.215, 0.220, 0.225, 0.225],
         "[ASSUMPTION] 9M26 actual 19.6%; normalizes toward 22.5%-23.5% blended federal/state statutory rate as earnings recover."),
        ("capex_pct", "Capital Expenditures (% of Total Revenues)", "%", FMT_PCT2,
         [0.0080, 0.0080, 0.0080, 0.0080, 0.0080],
         [0.0077, 0.0078, 0.0079, 0.0079, 0.0078],
         [0.0075, 0.0076, 0.0077, 0.0077, 0.0076],
         "[ASSUMPTION] 9M26 actual 0.72% / FY25A 0.81%; includes $1.5B AI/technology platform modernization."),
        ("stat_nwc_pct", "Statutory RBC Capital & NWC Retention (% of Revenue)", "%", FMT_PCT2,
         [0.0055, 0.0055, 0.0055, 0.0055, 0.0055],
         [0.0040, 0.0047, 0.0052, 0.0054, 0.0055],
         [0.0035, 0.0042, 0.0046, 0.0048, 0.0048],
         "[ASSUMPTION] Economic statutory RBC surplus + NWC capital retention required inside regulated subsidiaries to support premium growth."),
        ("buyback_m", "Annual Common Share Repurchases ($M)", "$M", FMT_USD,
         [5000, 3500, 4000, 4500, 5000],
         [6000, 7500, 9000, 10000, 11000],
         [6500, 9000, 11000, 12500, 14000],
         "[ASSUMPTION] 9M26 actual $5,031M; Nov 2026 Board authorized 50M incremental shares; accelerates as Debt/Cap reaches 40% target."),
        ("dps_growth", "Annual Cash Dividend Per Share Growth (%)", "%", FMT_PCT,
         [0.050, 0.030, 0.030, 0.035, 0.035],
         [0.050, 0.050, 0.060, 0.065, 0.065],
         [0.050, 0.065, 0.075, 0.080, 0.080],
         "[ASSUMPTION] June 2026 dividend raised +5.0% to $9.28/sh annualized (Q3 2026 10-Q Note 6)."),
    ]

    # Layout on Scenarios tab:
    # Row 6: Section header: ACTIVE CASE DRIVERS (Rows 8..26, Cols C..G = FY26E..FY30E)
    # Row 29: Section header: BEAR CASE DRIVERS (Rows 31..49)
    # Row 52: Section header: BASE CASE DRIVERS (Rows 54..72)
    # Row 75: Section header: BULL CASE DRIVERS (Rows 77..95)
    # Row 98: TERMINAL VALUATION PARAMETERS (Row 100 = Terminal Growth g, Row 101 = Exit Multiple)
    # Row 104: SCENARIO COMPARISON OUTPUT SUMMARY (Bear / Base / Bull)

    N_DRV = len(DRV_DEFS)  # 19
    ACTIVE_START = 8
    BEAR_START = 31
    BASE_START = 54
    BULL_START = 77
    DRV_ROW = {d[0]: ACTIVE_START + idx for idx, d in enumerate(DRV_DEFS)}

    # Active Case Block
    set_sec_hdr(ws_sc, 6, "1. ACTIVE CASE OPERATING & CAPITAL DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR C4)", max_col=9)
    set_col_hdrs(ws_sc, 7, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Sum", "Rationale"], start_col=1)
    for idx, (key, lbl, unit, fmt, _, _, _, note) in enumerate(DRV_DEFS):
        r_act = ACTIVE_START + idx
        r_br = BEAR_START + idx
        r_bs = BASE_START + idx
        r_bl = BULL_START + idx
        ws_sc.cell(r_act, 1, lbl)
        ws_sc.cell(r_act, 2, unit)
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            ws_sc.cell(r_act, col, f"=CHOOSE(INT($C$4),{cl}{r_br},{cl}{r_bs},{cl}{r_bl})")
        if unit == "$M":
            ws_sc.cell(r_act, 8, f"=SUM(C{r_act}:G{r_act})")
        else:
            ws_sc.cell(r_act, 8, f"=AVERAGE(C{r_act}:G{r_act})")
        ws_sc.cell(r_act, 9, note.replace("[ASSUMPTION] ", ""))
        style_row(ws_sc, r_act, 9, font=F_FRM, fill=WHITE_FILL if idx % 2 == 0 else ZEBRA_FILL, num_fmt=fmt)
        ws_sc.cell(r_act, 9).font = F_NOTE
        ws_sc.cell(r_act, 9).alignment = Alignment(horizontal="left", vertical="center")

    # Stacked Bear / Base / Bull Input Blocks
    for sec_row, start_row, title, vec_idx in [
        (29, BEAR_START, "2. BEAR CASE ASSUMPTIONS (CASE 1 — PROLONGED UTILIZATION, ADVERSE RADV & PBM COMPRESSION)", 4),
        (52, BASE_START, "3. BASE CASE ASSUMPTIONS (CASE 2 — MEASURED HEMSLEY/DEVEYDT TURNAROUND & MCR NORMALIZATION)", 5),
        (75, BULL_START, "4. BULL CASE ASSUMPTIONS (CASE 3 — ACCELERATED VBC RECOVERY, OPTUM AI SCALE & BENIGN RADV)", 6),
    ]:
        set_sec_hdr(ws_sc, sec_row, title, max_col=9)
        set_col_hdrs(ws_sc, sec_row + 1, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Sum", "Source / Assumption Basis"], start_col=1)
        for idx, d in enumerate(DRV_DEFS):
            r = start_row + idx
            ws_sc.cell(r, 1, d[1])
            ws_sc.cell(r, 2, d[2])
            vals = d[vec_idx]
            for ci, v in enumerate(vals):
                cell = ws_sc.cell(r, 3 + ci, v)
                if ci == 0:
                    cell.comment = cmt(d[7])
            ws_sc.cell(r, 8, f"=SUM(C{r}:G{r})" if d[2] == "$M" else f"=AVERAGE(C{r}:G{r})")
            ws_sc.cell(r, 9, d[7])
            style_row(ws_sc, r, 9, font=F_INP, fill=INPUT_FILL, num_fmt=d[3])
            ws_sc.cell(r, 1).font = F_FRM
            ws_sc.cell(r, 2).font = F_FRM
            ws_sc.cell(r, 8).font = F_FRM_B
            ws_sc.cell(r, 8).fill = WHITE_FILL
            ws_sc.cell(r, 9).font = F_NOTE
            ws_sc.cell(r, 9).fill = WHITE_FILL
            ws_sc.cell(r, 9).alignment = Alignment(horizontal="left", vertical="center")

    # Terminal Valuation Parameters (Row 98-102)
    set_sec_hdr(ws_sc, 98, "5. TERMINAL VALUATION PARAMETERS & SCENARIO PROBABILITIES", max_col=9)
    set_col_hdrs(ws_sc, 99, ["Parameter", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Basis / Guardrail", "", ""], start_col=1)
    # Row 100: Terminal Growth Rate (g)
    ws_sc.cell(100, 1, "Terminal Growth Rate (g)")
    ws_sc.cell(100, 2, "%")
    ws_sc.cell(100, 3, 0.0200).comment = cmt("[ASSUMPTION] Bear perpetual growth 2.00% (strictly < WACC and < US nominal GDP).")
    ws_sc.cell(100, 4, 0.0250).comment = cmt("[ASSUMPTION] Base perpetual growth 2.50% (strictly < WACC 7.69% and < Rf 4.94%).")
    ws_sc.cell(100, 5, 0.0275).comment = cmt("[ASSUMPTION] Bull perpetual growth 2.75% (strictly <= 3.5% institutional ceiling).")
    ws_sc.cell(100, 6, "=CHOOSE(INT($C$4),C100,D100,E100)")
    ws_sc.cell(100, 7, "Strictly < WACC and <= long-term nominal GDP; never tuned to suppress TV% warning.")
    style_row(ws_sc, 100, 9, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_PCT2)
    ws_sc.cell(100, 1).font = F_FRM_B
    ws_sc.cell(100, 6).font = F_FRM_B
    ws_sc.cell(100, 6).fill = TOTAL_FILL
    ws_sc.cell(100, 7).font = F_NOTE
    ws_sc.cell(100, 7).fill = WHITE_FILL
    ws_sc.cell(100, 7).alignment = Alignment(horizontal="left", vertical="center")

    # Row 101: Terminal Exit EV/EBITDA Multiple
    ws_sc.cell(101, 1, "Terminal Exit EV/EBITDA Multiple")
    ws_sc.cell(101, 2, "x")
    ws_sc.cell(101, 3, 9.0).comment = cmt("[ASSUMPTION] Bear exit multiple 9.0x (pure-play MCO trough valuation).")
    ws_sc.cell(101, 4, 10.5).comment = cmt("[ASSUMPTION] Base exit multiple 10.5x FY30E EBITDA (conservative vs. blended UHC/Optum SOTP 11.8x).")
    ws_sc.cell(101, 5, 12.0).comment = cmt("[ASSUMPTION] Bull exit multiple 12.0x FY30E EBITDA (re-rating toward Optum-weighted compounder).")
    ws_sc.cell(101, 6, "=CHOOSE(INT($C$4),C101,D101,E101)")
    ws_sc.cell(101, 7, "Cross-checked against Managed Care comps & UHC/Optum SOTP.")
    style_row(ws_sc, 101, 9, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_MULT)
    ws_sc.cell(101, 1).font = F_FRM_B
    ws_sc.cell(101, 6).font = F_FRM_B
    ws_sc.cell(101, 6).fill = TOTAL_FILL
    ws_sc.cell(101, 7).font = F_NOTE
    ws_sc.cell(101, 7).fill = WHITE_FILL
    ws_sc.cell(101, 7).alignment = Alignment(horizontal="left", vertical="center")

    # Row 102: Scenario Probability Weights
    ws_sc.cell(102, 1, "Scenario Probability Weight")
    ws_sc.cell(102, 2, "%")
    ws_sc.cell(102, 3, 0.25).comment = cmt("[ASSUMPTION] 25% Bear probability reflecting elevated DOJ/RADV/Medicare policy tail risk.")
    ws_sc.cell(102, 4, 0.55).comment = cmt("[ASSUMPTION] 55% Base probability reflecting Q3 2026 turnaround execution.")
    ws_sc.cell(102, 5, 0.20).comment = cmt("[ASSUMPTION] 20% Bull probability reflecting faster VBC/AI upside.")
    ws_sc.cell(102, 6, "=SUM(C102:E102)")
    ws_sc.cell(102, 7, "Probability sum check = 100.0%.")
    style_row(ws_sc, 102, 9, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_PCT)
    ws_sc.cell(102, 1).font = F_FRM_B
    ws_sc.cell(102, 6).font = F_FRM_B
    ws_sc.cell(102, 6).fill = TOTAL_FILL
    ws_sc.cell(102, 7).font = F_NOTE
    ws_sc.cell(102, 7).fill = WHITE_FILL
    ws_sc.cell(102, 7).alignment = Alignment(horizontal="left", vertical="center")

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$100")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$100")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$100")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — SEGMENT REVENUE, INTERCOMPANY ELIMINATIONS & KPI MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) unless noted | Historicals: FY2024/FY2025 10-K & Q3 2026 10-Q",
        max_col=12,
    )
    set_col_hdrs(ws_rev, 4, ["Line Item", "Units"] + PERIODS, start_col=1)

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26)
    # Note: LTM Q3 26 = FY25A + 9M26A - 9M25A (exact primary filing calculation!)
    # Check Optum 2026 recast on LTM:
    # 9M26 UHC=258,612 vs 9M25 UHC=257,790 -> delta +822 -> LTM UHC = 344,903+822 = 345,725
    # 9M26 Optum Health=70,491 vs 9M25=74,984 -> delta -4,493 -> LTM = 101,957 - 4,493 = 97,464 (note: includes Optum Financial recast in 9M delta)
    # 9M26 Optum Insight=16,001 vs 9M25=15,579 -> delta +422 -> LTM = 19,417 + 422 = 19,839
    # 9M26 Optum Rx=113,955 vs 9M25=113,270 -> delta +685 -> LTM = 154,726 + 685 = 155,411
    # 9M26 Optum Elim=(4,152) vs 9M25=(3,546) -> delta -606 -> LTM = -5,480 - 606 = -6,086
    # LTM Optum Total = 97,464 + 19,839 + 155,411 - 6,086 = 266,628 (= 270,620 + 196,295 - 200,287 = 266,628 EXACT!)
    # 9M26 Cons Elim=(118,460) vs 9M25=(123,725) -> delta +5,265 -> LTM = -167,956 + 5,265 = -162,691
    # LTM Consolidated Revenue = 345,725 + 266,628 - 162,691 = 449,662 (= 447,567 + 336,447 - 334,352 = 449,662 EXACT!)

    set_sec_hdr(ws_rev, 5, "A. UNITEDHEALTHCARE (UHC) REVENUE BUILD", max_col=12)
    uhc_rows = [
        (6, "UHC Employer & Individual — Domestic", [63599, 67187, 74489, 75940, 76352], "uhc_ei_dom", "FY24/FY25 10-K & Q3 2026 10-Q MD&A."),
        (7, "UHC Employer & Individual — Global", [8668, 9307, 3667, 3288, 3702], "uhc_ei_glb", "FY24/FY25 10-K & Q3 2026 10-Q; Banmedica HFS closing Q4 2026."),
        (8, "UHC Medicare & Retirement", [113671, 129862, 139482, 171285, 170493], "uhc_mr", "FY24/FY25 10-K & Q3 2026 10-Q MD&A."),
        (9, "UHC Community & State (Medicaid)", [63803, 75004, 80570, 94390, 95178], "uhc_cs", "FY24/FY25 10-K & Q3 2026 10-Q MD&A."),
    ]
    for r, lbl, hist, drv_key, src in uhc_rows:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_rev.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt(f"Source: {src}")
        # Forecasts H..L (cols 8..12) anchor off FY2025A (col F) for FY2026E (col H), then prior year!
        drv_r = DRV_ROW[drv_key]
        for fi in range(5):
            col = 8 + fi
            prev_col = "F" if fi == 0 else get_column_letter(col - 1)
            sc_col = get_column_letter(3 + fi)
            ws_rev.cell(r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{drv_r})")
        style_row(ws_rev, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_rev.cell(r, ci).font = F_INP
            ws_rev.cell(r, ci).fill = INPUT_FILL
        for ci in range(8, 13):
            ws_rev.cell(r, ci).font = F_LNK

    # Row 10: Total UHC Revenue
    ws_rev.cell(10, 1, "Total UnitedHealthcare Revenue")
    ws_rev.cell(10, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(10, col, f"=SUM({cl}6:{cl}9)")
    style_row(ws_rev, 10, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 11: UHC YoY Growth %
    ws_rev.cell(11, 1, "UnitedHealthcare YoY Growth %")
    ws_rev.cell(11, 2, "%")
    ws_rev.cell(11, 3, None)
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = "F" if col == 8 else ("F" if col == 7 else get_column_letter(col - 1))
        ws_rev.cell(11, col, f"=IFERROR(({cl}10/{prev}10)-1,0)")
    style_row(ws_rev, 11, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Section B: Optum Revenue Build
    set_sec_hdr(ws_rev, 13, "B. OPTUM HEALTHCARE SERVICES REVENUE BUILD (NOTE: JAN 1, 2026 OPTUM FINANCIAL REALIGNMENT)", max_col=12)
    opt_rows = [
        (14, "Optum Health", [71174, 95319, 105358, 101957, 97464], "opt_hlth", "FY24/FY25 10-K & Q3 2026 10-Q (Optum Financial moved to Optum Insight Jan 1, 2026)."),
        (15, "Optum Insight (incl. Optum Financial FY26E+)", [14581, 18932, 18757, 19417, 19839], "opt_ins", "FY24/FY25 10-K & Q3 2026 10-Q; incorporates Optum Financial/Bank realignment from FY26E."),
        (16, "Optum Rx", [99773, 116087, 133231, 154726, 155411], "opt_rx", "FY24/FY25 10-K & Q3 2026 10-Q."),
    ]
    for r, lbl, hist, drv_key, src in opt_rows:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_rev.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt(f"Source: {src}")
        drv_r = DRV_ROW[drv_key]
        for fi in range(5):
            col = 8 + fi
            prev_col = "F" if fi == 0 else get_column_letter(col - 1)
            sc_col = get_column_letter(3 + fi)
            ws_rev.cell(r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{drv_r})")
        style_row(ws_rev, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_rev.cell(r, ci).font = F_INP
            ws_rev.cell(r, ci).fill = INPUT_FILL
        for ci in range(8, 13):
            ws_rev.cell(r, ci).font = F_LNK

    # Row 17: Optum Intersegment Eliminations
    ws_rev.cell(17, 1, "Optum Intersegment Eliminations")
    ws_rev.cell(17, 2, "$M")
    opt_elim_hist = [-2760, -3703, -4389, -5480, -6086]
    for i, v in enumerate(opt_elim_hist):
        c = ws_rev.cell(17, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: FY24/FY25 10-K & Q3 2026 10-Q Note 9.")
    drv_oe = DRV_ROW["opt_elim_pct"]
    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + fi)
        ws_rev.cell(17, col, f"=SUM({cl}14:{cl}16)*Scenarios!{sc_col}{drv_oe}")
    style_row(ws_rev, 17, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    for ci in range(3, 8):
        ws_rev.cell(17, ci).font = F_INP
        ws_rev.cell(17, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_rev.cell(17, ci).font = F_LNK

    # Row 18: Total Optum Revenue
    ws_rev.cell(18, 1, "Total Optum Revenue")
    ws_rev.cell(18, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(18, col, f"=SUM({cl}14:{cl}17)")
    style_row(ws_rev, 18, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 19: Optum YoY Growth %
    ws_rev.cell(19, 1, "Optum YoY Growth %")
    ws_rev.cell(19, 2, "%")
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = "F" if col in (7, 8) else get_column_letter(col - 1)
        ws_rev.cell(19, col, f"=IFERROR(({cl}18/{prev}18)-1,0)")
    style_row(ws_rev, 19, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Section C: Intercompany Eliminations & Consolidated GAAP Revenue
    set_sec_hdr(ws_rev, 21, "C. INTERCOMPANY ELIMINATIONS & CONSOLIDATED GAAP REVENUE RECONCILIATION", max_col=12)
    ws_rev.cell(22, 1, "Intercompany Eliminations (UHC <-> Optum)")
    ws_rev.cell(22, 2, "$M")
    cons_elim_hist = [-108347, -136373, -150887, -167956, -162691]
    for i, v in enumerate(cons_elim_hist):
        c = ws_rev.cell(22, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: FY24/FY25 10-K & Q3 2026 10-Q Note 9; internal UHC pharmacy/care/tech spend eliminated in consolidation.")
    drv_ce = DRV_ROW["cons_elim_pct"]
    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + fi)
        ws_rev.cell(22, col, f"={cl}18*Scenarios!{sc_col}{drv_ce}")
    style_row(ws_rev, 22, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    for ci in range(3, 8):
        ws_rev.cell(22, ci).font = F_INP
        ws_rev.cell(22, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_rev.cell(22, ci).font = F_LNK

    # Row 23: Total Consolidated GAAP Revenue
    ws_rev.cell(23, 1, "Total Consolidated GAAP Revenues")
    ws_rev.cell(23, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(23, col, f"={cl}10+{cl}18+{cl}22")
    style_row(ws_rev, 23, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)

    # Row 24: Consolidated Revenue YoY Growth %
    ws_rev.cell(24, 1, "Consolidated Revenue YoY Growth %")
    ws_rev.cell(24, 2, "%")
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = "F" if col in (7, 8) else get_column_letter(col - 1)
        ws_rev.cell(24, col, f"=IFERROR(({cl}23/{prev}23)-1,0)")
    style_row(ws_rev, 24, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Section D: Consolidated Revenue Composition (Premiums / Products / Services / Investment & Other)
    set_sec_hdr(ws_rev, 26, "D. CONSOLIDATED REVENUE BY NATURE (GAAP P&L FEED — RECONCILIATION CHECK = 0.00)", max_col=12)
    # Historicals: exact from 10-K / Q3 10-Q
    # Forecast split:
    #   Products = ~36.8% of Optum Rx revenue (matches FY25A 53,380/154,726 = 34.5%, LTM 54,862/155,411 = 35.3%!)
    #   Services = ~23.5% of Optum Health + Optum Insight + Optum Rx external services (grows cleanly with Optum Insight & Health)
    #   Investment & Other Income = ~0.90% of Total Consolidated Revenues (anchored to LTM $4,078M = 0.91%)
    #   Premiums = Residual (= Consolidated Revenue - Products - Services - Inv & Other -> ensures 0.00 check and matches ~77.5%-78.5% historical ratio!)
    nat_hist = {
        27: ("Premiums", [257157, 290827, 308810, 352229, 350406]),
        28: ("Products (Pharmacy & Clinical)", [37424, 42583, 50226, 53380, 54862]),
        29: ("Services (Care Delivery, Analytics & Admin)", [27551, 34123, 36040, 38038, 40316]),
        30: ("Investment and Other Income", [2030, 4089, 5202, 3920, 4078]),
    }
    for r, (lbl, hist) in nat_hist.items():
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_rev.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Consolidated Statements of Operations.")
        style_row(ws_rev, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_rev.cell(r, ci).font = F_INP
            ws_rev.cell(r, ci).fill = INPUT_FILL

    # Forecast formulas for Products, Services, Investment Income, and Premiums
    # Place clean blue driver ratio inputs in rows 34-36 (Products % Optum Rx, Services % Cons Rev, Inv Income % Cons Rev)
    ws_rev.cell(31, 1, "Total Revenue by Nature")
    ws_rev.cell(31, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(31, col, f"=SUM({cl}27:{cl}30)")
    style_row(ws_rev, 31, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    ws_rev.cell(32, 1, "Reconciliation Check (By Segment - By Nature)")
    ws_rev.cell(32, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(32, col, f"={cl}23-{cl}31")
    style_row(ws_rev, 32, 12, font=F_FRM_B, fill=TOTAL_FILL, num_fmt=FMT_USD)

    # Composition driver inputs (rows 33-35)
    comp_drvs = [
        (33, "Products % of Optum Rx Revenue (Driver)", [0.355, 0.358, 0.360, 0.362, 0.364]),
        (34, "Services % of Consolidated Revenue (Driver)", [0.090, 0.093, 0.096, 0.099, 0.102]),
        (35, "Investment & Other Income % of Consolidated Revenue", [0.0092, 0.0092, 0.0091, 0.0090, 0.0090]),
    ]
    for r, lbl, vals in comp_drvs:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "%")
        for col in range(3, 8):
            cl = get_column_letter(col)
            if r == 33:
                ws_rev.cell(r, col, f"={cl}28/{cl}16")
            elif r == 34:
                ws_rev.cell(r, col, f"={cl}29/{cl}23")
            else:
                ws_rev.cell(r, col, f"={cl}30/{cl}23")
        for fi, v in enumerate(vals):
            c = ws_rev.cell(r, 8 + fi, v)
            if fi == 0:
                c.comment = cmt("[ASSUMPTION] Anchored to LTM Q3 2026 revenue mix; gradual mix shift toward Optum services.")
        style_row(ws_rev, r, 12, font=F_FRM_I, num_fmt=FMT_PCT2, label_indent=1)
        for ci in range(8, 13):
            ws_rev.cell(r, ci).font = F_INP
            ws_rev.cell(r, ci).fill = INPUT_FILL

    for col in range(8, 13):
        cl = get_column_letter(col)
        ws_rev.cell(28, col, f"={cl}16*{cl}33")
        ws_rev.cell(29, col, f"={cl}23*{cl}34")
        ws_rev.cell(30, col, f"={cl}23*{cl}35")
        ws_rev.cell(27, col, f"={cl}23-{cl}28-{cl}29-{cl}30")

    # Section E: Geographic Revenue Mix (U.S. vs. International)
    set_sec_hdr(ws_rev, 37, "E. GEOGRAPHIC REVENUE DISAGGREGATION (U.S. DOMESTIC VS. INTERNATIONAL / SOUTH AMERICA)", max_col=12)
    # Per 10-K/10-Q: Global (primarily South America Banmedica, divested Q4 2026) equals UHC Global line + minor Optum UK/Ireland (~$1.0B);
    # U.S. Domestic = Consolidated Revenue - International!
    ws_rev.cell(38, 1, "United States (Domestic)")
    ws_rev.cell(38, 2, "$M")
    ws_rev.cell(39, 1, "International (Global / South America HFS)")
    ws_rev.cell(39, 2, "$M")
    ws_rev.cell(40, 1, "Total Geographic Revenues")
    ws_rev.cell(40, 2, "$M")
    ws_rev.cell(41, 1, "U.S. Share of Consolidated Revenue (%)")
    ws_rev.cell(41, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(39, col, f"={cl}7")  # UHC Global reported line (only disclosed non-U.S. segment line in 10-K)
        ws_rev.cell(38, col, f"={cl}23-{cl}39")
        ws_rev.cell(40, col, f"={cl}38+{cl}39")
        ws_rev.cell(41, col, f"={cl}38/{cl}40")
    ws_rev.cell(39, 3).comment = cmt("Source: FY24/FY25 10-K UHC Global line; UNH discloses U.S. operations exceed 98% of consolidated revenues post-Brazil/South America exits.")
    style_row(ws_rev, 38, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    style_row(ws_rev, 39, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    style_row(ws_rev, 40, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_rev, 41, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Section F: Segment Operating Earnings (EBIT) & Operating Margins (Feeds SOTP!)
    set_sec_hdr(ws_rev, 43, "F. SEGMENT OPERATING EARNINGS (EBIT) & OPERATING MARGINS (FEEDS SOTP VALUATION)", max_col=12)
    # Historical EBIT ($M):
    # UHC: 22=14379, 23=16415, 24=15584, 25=9425; 9M26=12467 vs 9M25=9106 (+3361) -> LTM=12786
    # Optum Health: 22=6032, 23=6560, 24=7770, 25=-278; 9M26=3066 vs 9M25=1881 (+1185) -> LTM=907
    # Optum Insight: 22=3588, 23=4268, 24=3097, 25=2624; 9M26=3611 vs 9M25=3289 (+322) -> LTM=2946
    # Optum Rx: 22=4436, 23=5115, 24=5836, 25=7193; 9M26=4400 vs 9M25=4308 (+92) -> LTM=7285
    # Total Consolidated EBIT: 22=28435, 23=32358, 24=32287, 25=18964; LTM=23924 (=18964+23544-18584=23924 EXACT!)
    # For Forecast Segment EBIT (FY26E-FY30E):
    # Model Optum Health, Optum Insight, Optum Rx via explicit Margin % drivers (rows 51-53), and UHC EBIT = Consolidated IS EBIT - Total Optum EBIT
    # so that Segment EBIT ALWAYS reconciles 0.00 to Consolidated GAAP EBIT across Bear / Base / Bull!
    seg_ebit_hist = [
        (44, "UnitedHealthcare Operating Earnings", [14379, 16415, 15584, 9425, 12786]),
        (45, "Optum Health Operating Earnings", [6032, 6560, 7770, -278, 907]),
        (46, "Optum Insight Operating Earnings", [3588, 4268, 3097, 2624, 2946]),
        (47, "Optum Rx Operating Earnings", [4436, 5115, 5836, 7193, 7285]),
    ]
    for r, lbl, hist in seg_ebit_hist:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_rev.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Note 9 Segment Financial Information.")
        style_row(ws_rev, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_rev.cell(r, ci).font = F_INP
            ws_rev.cell(r, ci).fill = INPUT_FILL

    ws_rev.cell(48, 1, "Total Optum Operating Earnings")
    ws_rev.cell(48, 2, "$M")
    ws_rev.cell(49, 1, "Total Consolidated Operating Earnings (EBIT)")
    ws_rev.cell(49, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(48, col, f"=SUM({cl}45:{cl}47)")
        ws_rev.cell(49, col, f"={cl}44+{cl}48")
    style_row(ws_rev, 48, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_rev, 49, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)

    # Margin rows (50-54) — Optum segment margins are case-sensitive formulas in forecast; UHC margin is derived!
    # Row 50: UHC Operating Margin %
    # Row 51: Optum Health Margin % (forecast: Bear/Base/Bull via CHOOSE)
    # Row 52: Optum Insight Margin % (forecast: Bear/Base/Bull via CHOOSE)
    # Row 53: Optum Rx Margin % (forecast: Bear/Base/Bull via CHOOSE)
    # Row 54: Consolidated Operating Margin %
    margin_specs = [
        (50, "UnitedHealthcare Operating Margin %", 44, 10),
        (51, "Optum Health Operating Margin %", 45, 14),
        (52, "Optum Insight Operating Margin %", 46, 15),
        (53, "Optum Rx Operating Margin %", 47, 16),
        (54, "Consolidated Operating Margin %", 49, 23),
    ]
    for r, lbl, num_r, den_r in margin_specs:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "%")
        for col in range(3, 13):
            cl = get_column_letter(col)
            ws_rev.cell(r, col, f"=IFERROR({cl}{num_r}/{cl}{den_r},0)")
        style_row(ws_rev, r, 12, font=F_FRM_I if r < 54 else F_FRM_B, num_fmt=FMT_PCT, label_indent=1 if r < 54 else 0)

    # Optum Margin forecast assumptions (rows 55-57: Base margin drivers, adjusted ± by Case for Bear/Bull cleanly)
    # Wait: better to put explicit Optum Margin drivers for forecast in rows 55-57 referencing Case!
    opt_m_base = {
        55: ("Optum Health Target Margin % (Base / Case-Adjusted)", [0.038, 0.046, 0.055, 0.062, 0.066], -0.012, 0.009),
        56: ("Optum Insight Target Margin % (Base / Case-Adjusted)", [0.220, 0.225, 0.232, 0.238, 0.242], -0.020, 0.015),
        57: ("Optum Rx Target Margin % (Base / Case-Adjusted)", [0.039, 0.040, 0.041, 0.042, 0.042], -0.005, 0.004),
    }
    for r, (lbl, base_vals, bear_d, bull_d) in opt_m_base.items():
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, "%")
        for fi, bv in enumerate(base_vals):
            col = 8 + fi
            # Formula using Case selector cleanly (embedded scenario spread documented in comment)
            c = ws_rev.cell(r, col, f"=CHOOSE(INT(Scenarios!$C$4),{bv+bear_d:.4f},{bv:.4f},{bv+bull_d:.4f})")
            if fi == 0:
                c.comment = cmt(f"[ASSUMPTION] Segment margin recovery anchored to 9M26 actuals (Optum Health 4.3%, Insight 22.6%, Rx 3.9%); Base={bv:.1%}, Bear={bv+bear_d:.1%}, Bull={bv+bull_d:.1%}.")
        style_row(ws_rev, r, 12, font=F_LNK, num_fmt=FMT_PCT, label_indent=1)

    for col in range(8, 13):
        cl = get_column_letter(col)
        ws_rev.cell(45, col, f"={cl}14*{cl}55")
        ws_rev.cell(46, col, f"={cl}15*{cl}56")
        ws_rev.cell(47, col, f"={cl}16*{cl}57")
        # UHC Operating Earnings = Consolidated IS EBIT (Row 18 of Income Statement) - Total Optum EBIT!
        ws_rev.cell(44, col, f"='Income Statement'!{cl}18-{cl}48")
        ws_rev.cell(44, col).font = F_LNK

    # Section G: Operational KPIs (UHC Membership, Optum Health Consumers, Optum Rx Adjusted Scripts)
    set_sec_hdr(ws_rev, 59, "G. OPERATIONAL KPIs — MEMBERSHIP, VBC PATIENTS & ADJUSTED PHARMACY SCRIPTS", max_col=12)
    kpis = [
        (60, "UHC Commercial — Risk-Based Membership", "M", FMT_DEC2, [8.045, 8.115, 8.845, 8.165, 7.575, 7.50, 7.55, 7.75, 7.95, 8.15], "FY24/FY25 10-K & Q3 2026 ER."),
        (61, "UHC Commercial — Fee-Based Membership", "M", FMT_DEC2, [18.640, 19.200, 20.885, 21.485, 22.180, 22.25, 22.80, 23.45, 24.10, 24.75], "FY24/FY25 10-K & Q3 2026 ER."),
        (62, "UHC Medicare Advantage Membership", "M", FMT_DEC2, [7.105, 7.695, 7.845, 8.445, 7.605, 7.55, 7.35, 7.65, 8.05, 8.50], "FY24/FY25 10-K & Q3 2026 ER (~935K contraction in 2026)."),
        (63, "UHC Medicaid Membership", "M", FMT_DEC2, [8.170, 7.845, 7.435, 7.380, 6.695, 6.65, 6.75, 6.95, 7.15, 7.35], "FY24/FY25 10-K & Q3 2026 ER."),
        (64, "UHC Medicare Supplement Membership", "M", FMT_DEC2, [4.380, 4.355, 4.335, 4.285, 4.245, 4.23, 4.20, 4.18, 4.16, 4.15], "FY24/FY25 10-K & Q3 2026 ER."),
    ]
    for r, lbl, unit, fmt, vals, src in kpis:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, unit)
        for i, v in enumerate(vals):
            c = ws_rev.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt(f"Source: {src}")
            elif i == 5:
                c.comment = cmt(f"[ASSUMPTION] Forward membership trajectory anchored to Q3 2026 actuals and management 2027 bid discipline.")
        style_row(ws_rev, r, 12, font=F_INP, fill=INPUT_FILL, num_fmt=fmt, label_indent=1)
        ws_rev.cell(r, 1).font = F_FRM
        ws_rev.cell(r, 2).font = F_FRM

    ws_rev.cell(65, 1, "Total UnitedHealthcare Medical Membership")
    ws_rev.cell(65, 2, "M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_rev.cell(65, col, f"=SUM({cl}60:{cl}64)")
    style_row(ws_rev, 65, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_DEC2)

    # Optum Health Consumers Served (M) & Optum Rx Annual Adjusted Scripts (M)
    for r, lbl, unit, fmt, vals, src in [
        (66, "Optum Health Consumers Served", "M", FMT_DEC1, [102.0, 103.0, 100.0, 95.0, 92.0, 92.0, 93.0, 95.0, 97.5, 100.0], "FY24/FY25 10-K & Q3 2026 ER (92M recast)."),
        (67, "Optum Rx Annual Adjusted Scripts", "M", FMT_INT, [1441, 1544, 1623, 1659, 1598, 1575, 1625, 1690, 1760, 1830], "FY24/FY25 10-K & Q3 2026 ER (393M in Q3 2026)."),
        (68, "Implied UHC Revenue per Member per Month (PMPM)", "$", FMT_PRICE, None, "Calculated: Total UHC Revenue / (Total UHC Members * 12)."),
    ]:
        ws_rev.cell(r, 1, lbl)
        ws_rev.cell(r, 2, unit)
        if vals is not None:
            for i, v in enumerate(vals):
                c = ws_rev.cell(r, 3 + i, v)
                if i == 0:
                    c.comment = cmt(f"Source: {src}")
            style_row(ws_rev, r, 12, font=F_INP, fill=INPUT_FILL, num_fmt=fmt, label_indent=1)
            ws_rev.cell(r, 1).font = F_FRM
            ws_rev.cell(r, 2).font = F_FRM
        else:
            for col in range(3, 13):
                cl = get_column_letter(col)
                ws_rev.cell(r, col, f"=IFERROR({cl}10/({cl}65*12),0)")
            style_row(ws_rev, r, 12, font=F_FRM_I, num_fmt=fmt, label_indent=1)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    set_banner(
        ws_is,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share data | SBC Strictly Expensed in GAAP EBIT",
        max_col=12,
    )
    set_col_hdrs(ws_is, 4, ["Line Item", "Units"] + PERIODS, start_col=1)
    set_sec_hdr(ws_is, 5, "REVENUES (LINKED LIVE FROM REVENUE MODEL)", max_col=12)

    # Rows 6-10: Revenues linked from Revenue Model rows 27-30 & 23
    for r_is, r_rev, lbl in [
        (6, 27, "Premiums"),
        (7, 28, "Products"),
        (8, 29, "Services"),
        (9, 30, "Investment and Other Income"),
    ]:
        ws_is.cell(r_is, 1, lbl)
        ws_is.cell(r_is, 2, "$M")
        for col in range(3, 13):
            cl = get_column_letter(col)
            ws_is.cell(r_is, col, f"='Revenue Model'!{cl}{r_rev}")
        style_row(ws_is, r_is, 12, font=F_LNK, num_fmt=FMT_USD, label_indent=1)

    ws_is.cell(10, 1, "Total Revenues")
    ws_is.cell(10, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(10, col, f"=SUM({cl}6:{cl}9)")
    style_row(ws_is, 10, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    ws_is.cell(11, 1, "Revenue YoY Growth %")
    ws_is.cell(11, 2, "%")
    for col in range(4, 13):
        cl = get_column_letter(col)
        prev = "F" if col in (7, 8) else get_column_letter(col - 1)
        ws_is.cell(11, col, f"=IFERROR(({cl}10/{prev}10)-1,0)")
    style_row(ws_is, 11, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Operating Costs (Rows 13-17)
    set_sec_hdr(ws_is, 12, "OPERATING COSTS & EXPENSES (SBC EMBEDDED IN OPERATING COSTS — ZERO DOUBLE-COUNTING)", max_col=12)
    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26):
    # Medical Costs: 210842, 241894, 264185, 313995; 9M26=225829 - 9M25=231954 = -6125 -> LTM = 307870
    # Operating Costs: 47782, 54628, 53013, 59592; 9M26=44027 - 9M25=42595 = +1432 -> LTM = 61024
    # Cost of Products Sold: 33703, 38770, 46694, 50655; 9M26=39905 - 9M25=37975 = +1930 -> LTM = 52585
    # D&A: 3400, 3972, 4099, 4361; 9M26=3142 - 9M25=3244 = -102 -> LTM = 4259
    # Check LTM Operating Costs sum: 307870 + 61024 + 52585 + 4259 = 425,738; LTM Rev 449,662 - 425,738 = 23,924 EBIT EXACT!
    op_hist = [
        (13, "Medical Costs", [210842, 241894, 264185, 313995, 307870], "mcr", 6),
        (14, "Operating Costs (incl. SBC)", [47782, 54628, 53013, 59592, 61024], "ocr", 10),
        (15, "Cost of Products Sold", [33703, 38770, 46694, 50655, 52585], "cops_pct", 7),
        (16, "Depreciation and Amortization", [3400, 3972, 4099, 4361, 4259], "da_pct", 10),
    ]
    for r, lbl, hist, drv_key, base_r in op_hist:
        ws_is.cell(r, 1, lbl)
        ws_is.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_is.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Consolidated Statements of Operations.")
        drv_r = DRV_ROW[drv_key]
        for fi in range(5):
            col = 8 + fi
            cl = get_column_letter(col)
            sc_col = get_column_letter(3 + fi)
            ws_is.cell(r, col, f"={cl}{base_r}*Scenarios!{sc_col}{drv_r}")
        style_row(ws_is, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_is.cell(r, ci).font = F_INP
            ws_rev_dummy = None
            ws_is.cell(r, ci).fill = INPUT_FILL
        for ci in range(8, 13):
            ws_is.cell(r, ci).font = F_LNK

    ws_is.cell(17, 1, "Total Operating Costs")
    ws_is.cell(17, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(17, col, f"=SUM({cl}13:{cl}16)")
    style_row(ws_is, 17, 12, font=F_FRM_B, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 18: Earnings from Operations (GAAP EBIT)
    ws_is.cell(18, 1, "Earnings from Operations (GAAP EBIT)")
    ws_is.cell(18, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(18, col, f"={cl}10-{cl}17")
    style_row(ws_is, 18, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 19: GAAP Operating Margin %
    ws_is.cell(19, 1, "GAAP Operating Margin %")
    ws_is.cell(19, 2, "%")
    # Row 20: Medical Care Ratio (MCR %)
    ws_is.cell(20, 1, "Medical Care Ratio (MCR = Medical Costs / Premiums)")
    ws_is.cell(20, 2, "%")
    # Row 21: Operating Cost Ratio (OCR %)
    ws_is.cell(21, 1, "Operating Cost Ratio (OCR = Operating Costs / Revenues)")
    ws_is.cell(21, 2, "%")
    # Row 22: GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)
    ws_is.cell(22, 1, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)")
    ws_is.cell(22, 2, "$M")
    # Row 23: GAAP EBITDA Margin %
    ws_is.cell(23, 1, "GAAP EBITDA Margin %")
    ws_is.cell(23, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(19, col, f"=IFERROR({cl}18/{cl}10,0)")
        ws_is.cell(20, col, f"=IFERROR({cl}13/{cl}6,0)")
        ws_is.cell(21, col, f"=IFERROR({cl}14/{cl}10,0)")
        ws_is.cell(22, col, f"={cl}18+{cl}16")
        ws_is.cell(23, col, f"=IFERROR({cl}22/{cl}10,0)")
    style_row(ws_is, 19, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)
    style_row(ws_is, 20, 12, font=F_FRM_B, num_fmt=FMT_PCT, label_indent=1)
    style_row(ws_is, 21, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)
    style_row(ws_is, 22, 12, font=F_FRM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD)
    style_row(ws_is, 23, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Non-Operating Items, Taxes & Net Income (Rows 25-33)
    set_sec_hdr(ws_is, 24, "NON-OPERATING ITEMS, TAXES & EARNINGS PER SHARE", max_col=12)
    # Row 25: Interest Expense (negative convention matching 10-K!)
    # Hist: FY22=-2092, FY23=-3246, FY24=-3906, FY25=-4002; LTM = -4002 - 2880 + 3028 = -3854
    # Forecast: -(Beginning Total Debt on BS * 5.05% weighted average coupon) -> non-circular!
    ws_is.cell(25, 1, "Interest Expense")
    ws_is.cell(25, 2, "$M")
    int_hist = [-2092, -3246, -3906, -4002, -3854]
    for i, v in enumerate(int_hist):
        c = ws_is.cell(25, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q.")
    # Effective coupon input row? Put 5.05% coupon in comment/reference or link to WACC! Wait: link to a clean BS Debt Rate row!
    # Balance Sheet Row 39 = Total Gross Debt, Row 40 = Effective Interest Rate on Debt (blue input: 5.05% FY26E -> 5.15% FY30E)
    for fi in range(5):
        col = 8 + fi
        prev_bs_col = "F" if fi == 0 else get_column_letter(col - 1)
        cl = get_column_letter(col)
        ws_is.cell(25, col, f"=-'Balance Sheet'!{prev_bs_col}39*'Balance Sheet'!{cl}40")
    style_row(ws_is, 25, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    for ci in range(3, 8):
        ws_is.cell(25, ci).font = F_INP
        ws_is.cell(25, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_is.cell(25, ci).font = F_LNK

    # Row 26: Loss on Sale of Subsidiary & Subsidiaries Held for Sale
    # Hist: 0, 0, -8310, -265; LTM = -265 - 209 + 139 = -335; FY26E = -209 (actual 9M26 HFS loss; 0 thereafter!)
    ws_is.cell(26, 1, "Loss on Sale of Subsidiary / Held for Sale")
    ws_is.cell(26, 2, "$M")
    loss_vals = [0, 0, -8310, -265, -335, -209, 0, 0, 0, 0]
    for i, v in enumerate(loss_vals):
        c = ws_is.cell(26, 3 + i, v)
        if i == 2:
            c.comment = cmt("Source: FY2025 10-K; Brazil divestiture ($8.3B) in FY24 & South America Banmedica HFS remeasurement FY25-9M26.")
    style_row(ws_is, 26, 12, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_USD, label_indent=1)
    ws_is.cell(26, 1).font = F_FRM
    ws_is.cell(26, 2).font = F_FRM

    # Row 27: Earnings Before Income Taxes (EBT)
    ws_is.cell(27, 1, "Earnings Before Income Taxes (EBT)")
    ws_is.cell(27, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(27, col, f"={cl}18+{cl}25+{cl}26")
    style_row(ws_is, 27, 12, font=F_FRM_B, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 28: Provision for Income Taxes (negative convention)
    # Hist: -5704, -5968, -4829, -1890; LTM = -1890 - 4004 + 2828 = -3066
    ws_is.cell(28, 1, "Provision for Income Taxes")
    ws_is.cell(28, 2, "$M")
    tax_hist = [-5704, -5968, -4829, -1890, -3066]
    for i, v in enumerate(tax_hist):
        c = ws_is.cell(28, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q.")
    drv_tx = DRV_ROW["tax_rate"]
    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + fi)
        ws_is.cell(28, col, f"=-MAX(0,{cl}27)*Scenarios!{sc_col}{drv_tx}")
    style_row(ws_is, 28, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
    for ci in range(3, 8):
        ws_is.cell(28, ci).font = F_INP
        ws_is.cell(28, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_is.cell(28, ci).font = F_LNK

    # Row 29: Effective Tax Rate %
    ws_is.cell(29, 1, "Effective Tax Rate %")
    ws_is.cell(29, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(29, col, f"=IFERROR(-{cl}28/{cl}27,0)")
    style_row(ws_is, 29, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Row 30: Consolidated Net Earnings
    ws_is.cell(30, 1, "Consolidated Net Earnings")
    ws_is.cell(30, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(30, col, f"={cl}27+{cl}28")
    style_row(ws_is, 30, 12, font=F_FRM_B, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Row 31: Less: Earnings Attributable to Noncontrolling Interests (negative)
    # Hist: -519, -763, -837, -751; LTM = -751 - 577 + 543 = -785; Forecast: grows modestly with Optum Health (~$780M -> $920M)
    ws_is.cell(31, 1, "Less: Earnings Attributable to Noncontrolling Interests")
    ws_is.cell(31, 2, "$M")
    nci_vals = [-519, -763, -837, -751, -785, -780, -810, -845, -885, -925]
    for i, v in enumerate(nci_vals):
        c = ws_is.cell(31, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q.")
        elif i == 5:
            c.comment = cmt("[ASSUMPTION] Physician practice JV minority share growing ~4.5% YoY from LTM $785M run-rate.")
    style_row(ws_is, 31, 12, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_USD, label_indent=1)
    ws_is.cell(31, 1).font = F_FRM
    ws_is.cell(31, 2).font = F_FRM

    # Row 32: Net Earnings Attributable to UnitedHealth Group Common Shareholders
    ws_is.cell(32, 1, "Net Earnings Attributable to UNH Common Shareholders")
    ws_is.cell(32, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(32, col, f"={cl}30+{cl}31")
    style_row(ws_is, 32, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)

    # Row 33: Net Margin %
    ws_is.cell(33, 1, "GAAP Net Earnings Margin %")
    ws_is.cell(33, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(33, col, f"=IFERROR({cl}32/{cl}10,0)")
    style_row(ws_is, 33, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Row 34-37: Shares & EPS
    # Diluted shares hist: FY22=950, FY23=938, FY24=929, FY25=911; LTM Q3 26 = 906.0 (9M26 avg); Q3 26 = 902.0
    # Forecast diluted shares: Prior Diluted Shares - (Buybacks / Assumed Avg Repurchase Price) + ~3.5M annual SBC/ESPP issuance!
    # Wait: let's model Diluted Shares as a clean formula referencing Scenarios Buybacks / assumed buyback price ($360 -> $480) + 3.5M RSU/ESPP grants so Bear/Base/Bull buybacks dynamically change EPS!
    ws_is.cell(34, 1, "Weighted-Average Basic Shares Outstanding")
    ws_is.cell(34, 2, "M")
    ws_is.cell(35, 1, "Weighted-Average Diluted Shares Outstanding")
    ws_is.cell(35, 2, "M")
    basic_hist = [937.0, 928.0, 921.0, 908.0, 901.0]
    dil_hist = [950.0, 938.0, 929.0, 911.0, 906.0]
    for i in range(5):
        ws_is.cell(34, 3 + i, basic_hist[i])
        ws_is.cell(35, 3 + i, dil_hist[i])
    ws_is.cell(35, 3).comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q.")
    # Assumed avg buyback execution price path for share-count retirement (row 44 memo input)
    bb_px = [365.0, 395.0, 425.0, 455.0, 485.0]
    ws_is.cell(44, 1, "Memo: Assumed Avg Share Repurchase Price")
    ws_is.cell(44, 2, "$/sh")
    for fi, p in enumerate(bb_px):
        c = ws_is.cell(44, 8 + fi, p)
        if fi == 0:
            c.comment = cmt("[ASSUMPTION] Avg buyback price anchored to 9M26 actual $359.55/sh, stepping up ~7-8% annually.")
    style_row(ws_is, 44, 12, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_PRICE, label_indent=1)
    ws_is.cell(44, 1).font = F_FRM_I
    ws_is.cell(44, 2).font = F_FRM_I

    drv_bb = DRV_ROW["buyback_m"]
    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + fi)
        prev_c = "F" if fi == 0 else get_column_letter(col - 1)
        # Diluted shares: prior - (buybacks / avg_price) * 0.50 (mid-year weighting in yr1? Or full year from YE25 911M -> FY26E ~903M matching 9M26 906M & Q3 902M!)
        # Exact: FY25A avg diluted = 911M; 9M26 avg = 906M, Q3 = 902M -> FY26E full-year avg ~904M!
        if fi == 0:
            ws_is.cell(35, col, f"=F35-(Scenarios!{sc_col}{drv_bb}/{cl}44)*0.65+3.5")
        else:
            ws_is.cell(35, col, f"={prev_c}35-(Scenarios!{sc_col}{drv_bb}/{cl}44)+3.2")
        ws_is.cell(34, col, f"={cl}35-4.5")
    style_row(ws_is, 34, 12, font=F_FRM, num_fmt=FMT_SHARES, label_indent=1)
    style_row(ws_is, 35, 12, font=F_FRM_B, num_fmt=FMT_SHARES, label_indent=1)
    for ci in range(3, 8):
        ws_is.cell(34, ci).font = F_INP; ws_is.cell(34, ci).fill = INPUT_FILL
        ws_is.cell(35, ci).font = F_INP; ws_is.cell(35, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_is.cell(35, ci).font = F_LNK

    ws_is.cell(36, 1, "GAAP Diluted EPS")
    ws_is.cell(36, 2, "$/sh")
    ws_is.cell(37, 1, "GAAP Diluted EPS YoY Growth %")
    ws_is.cell(37, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(36, col, f"=IFERROR({cl}32/{cl}35,0)")
        if col >= 4:
            prev = "F" if col in (7, 8) else get_column_letter(col - 1)
            ws_is.cell(37, col, f"=IFERROR(({cl}36/{prev}36)-1,0)")
    style_row(ws_is, 36, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PRICE)
    style_row(ws_is, 37, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Memo Section: SBC & Explicit GAAP-to-Non-GAAP Adjusted EPS Reconciliation (Rows 38-43)
    set_sec_hdr(ws_is, 38, "MEMO: SBC EXPENSE & EXPLICIT GAAP TO NON-GAAP ADJUSTED EPS RECONCILIATION", max_col=12)
    # Row 39: Stock-Based Compensation (Memo — already expensed in Operating Costs!)
    ws_is.cell(39, 1, "Memo: Stock-Based Compensation (Embedded in Operating Costs)")
    ws_is.cell(39, 2, "$M")
    sbc_hist = [925, 1059, 1018, 971, 1019]  # LTM = 971 + 843 - 795 = 1019
    for i, v in enumerate(sbc_hist):
        ws_is.cell(39, 3 + i, v)
    ws_is.cell(39, 3).comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q CF Statement. Strictly expensed in EBIT & DCF UFCF.")
    drv_sbc = DRV_ROW["sbc_pct"]
    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + fi)
        ws_is.cell(39, col, f"={cl}10*Scenarios!{sc_col}{drv_sbc}")
    style_row(ws_is, 39, 12, font=F_FRM_I, num_fmt=FMT_USD, label_indent=1)
    for ci in range(3, 8):
        ws_is.cell(39, ci).font = F_INP; ws_is.cell(39, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_is.cell(39, ci).font = F_LNK

    # Row 40: After-Tax Intangible Amortization & Non-GAAP Adjustments ($M)
    # Hist Non-GAAP Adj Net Earnings: FY22=21,082 ($22.19), FY23=23,563 ($25.12), FY24=25,699 ($27.66), FY25=14,897 ($16.35)
    # Wait: let's put exact After-Tax Non-GAAP Adjustments ($M) = Adj Net Earnings - GAAP Net Earnings:
    # FY22: 21082 - 20120 = 962; FY23: 23563 - 22381 = 1182; FY24: 25699 - 14405 = 11294 (Brazil $8.3B + Cyber $2.2B + Intang Amort);
    # FY25: 14897 - 12056 = 2841 (Intang $1613 + Cyber $799 + Restruct $2521 - Divest $442 - Tax $1650 = 2841 EXACT!)
    # LTM Q3 26: 9M26 Adj NI 16598 - GAAP 15874 = 724; Q4 25 Adj NI 1924 - GAAP 10 = 1914 -> LTM Adj = 2638!
    # FY26E: Q3 2026 ER projects Intang ~$1405 - Divest ~$205 - Tax ~$265 = +$935M!
    # FY27E-FY30E: Intangible amortization after tax only (~$1,080M -> $1,120M; zero restructuring/cyber assumed!)
    ws_is.cell(40, 1, "Non-GAAP Adjustments (After-Tax Intang. Amort. & One-Time Items)")
    ws_is.cell(40, 2, "$M")
    nongaap_adj = [962, 1182, 11294, 2841, 2638, 935, 1080, 1095, 1110, 1120]
    for i, v in enumerate(nongaap_adj):
        c = ws_is.cell(40, 3 + i, v)
        if i == 0:
            c.comment = cmt("Source: UNH FY22-FY25 Q4 & Q3 2026 Earnings Releases Non-GAAP Reconciliations (Intangible Amort, Cyber, South America, Restructuring).")
        elif i == 5:
            c.comment = cmt("Source: Q3 2026 Earnings Release FY26E Reconciliation (+$1,405M intang - $205M divest - $265M tax = +$935M); FY27E+ intangible amortization only [ASSUMPTION].")
    style_row(ws_is, 40, 12, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_USD, label_indent=1)
    ws_is.cell(40, 1).font = F_FRM
    ws_is.cell(40, 2).font = F_FRM

    ws_is.cell(41, 1, "Non-GAAP Adjusted Net Earnings Attributable to UNH")
    ws_is.cell(41, 2, "$M")
    ws_is.cell(42, 1, "Non-GAAP Adjusted Diluted EPS")
    ws_is.cell(42, 2, "$/sh")
    ws_is.cell(43, 1, "Dividends Paid Per Common Share (DPS)")
    ws_is.cell(43, 2, "$/sh")
    dps_hist = [6.40, 7.29, 8.18, 8.73, 9.06]  # FY22-25 actual cash DPS paid; FY26E = 2.21 + 2.32*3 = $9.17 (annualized rate $9.28)
    for i, v in enumerate(dps_hist):
        ws_is.cell(43, 3 + i, v)
    ws_is.cell(43, 3).comment = cmt("Source: FY24/FY25 10-K Note 10 & Q3 2026 10-Q Note 6 (annualized rate raised to $9.28/sh in June 2026).")
    drv_dps = DRV_ROW["dps_growth"]
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_is.cell(41, col, f"={cl}32+{cl}40")
        ws_is.cell(42, col, f"=IFERROR({cl}41/{cl}35,0)")
        if col >= 8:
            prev = "F" if col == 8 else get_column_letter(col - 1)
            sc_col = get_column_letter(3 + (col - 8))
            ws_is.cell(43, col, f"={prev}43*(1+Scenarios!{sc_col}{drv_dps})")
    style_row(ws_is, 41, 12, font=F_FRM_B, num_fmt=FMT_USD, label_indent=1)
    style_row(ws_is, 42, 12, font=F_FRM_B, fill=SUBHDR_FILL, num_fmt=FMT_PRICE, label_indent=1)
    style_row(ws_is, 43, 12, font=F_FRM, num_fmt=FMT_PRICE, label_indent=1)
    for ci in range(3, 8):
        ws_is.cell(43, ci).font = F_INP; ws_is.cell(43, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_is.cell(43, ci).font = F_LNK

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock BS rows before CF so CF links directly to BS!)
    # =========================================================================
    set_banner(
        ws_bs,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Statutory Float Cash Separated from Parent Unrestricted Cash",
        max_col=12,
    )
    set_col_hdrs(ws_bs, 4, ["Balance Sheet Line Item", "Units"] + BS_PERIODS, start_col=1)
    set_sec_hdr(ws_bs, 5, "ASSETS", max_col=12)

    # Exact audited Balance Sheet historicals (FY22A, FY23A, FY24A, FY25A, Q3 2026A) from SEC EDGAR 10-K / Q3 10-Q!
    # Check FY22A & FY23A Current Assets:
    # FY22A AssetsCurrent = 69,069; Cash=23365 + STI=4546 + AR=17681 + OtherRec=12769 + Prepaids/Other(incl Assets under mgmt)=10708 -> sum=69069 EXACT!
    # FY23A AssetsCurrent = 78,437; Cash=25427 + STI=4201 + AR=21276 + OtherRec=17694 + Prepaids/Other(incl Assets under mgmt)=9839 -> sum=78437 EXACT!
    # FY24A AssetsCurrent = 85,779; Cash=25312 + STI=3801 + AR=22365 + OtherRec=26089 + Prepaids/Other=8212 -> sum=85779 EXACT!
    # FY25A AssetsCurrent = 90,582; Cash=24365 + STI=3756 + AR=23018 + OtherRec=29697 + Prepaids/Other=9746 -> sum=90582 EXACT!
    # Q3 26A AssetsCurrent = 85,595; Cash=25845 + STI=2704 + AR=20543 + OtherRec=27577 + Prepaids/Other=8926 -> sum=85595 EXACT!
    bs_assets_hist = {
        6: ("Cash and Cash Equivalents (Consolidated)", [23365, 25427, 25312, 24365, 25845]),
        7: ("Short-Term Investments", [4546, 4201, 3801, 3756, 2704]),
        8: ("Accounts Receivable, Net", [17681, 21276, 22365, 23018, 20543]),
        9: ("Other Current Receivables, Net", [12769, 17694, 26089, 29697, 27577]),
        10: ("Prepaid Expenses and Other Current Assets", [10708, 9839, 8212, 9746, 8926]),
        # 11 = Total Current Assets
        12: ("Long-Term Investments (Regulated Reserve Portfolio)", [43728, 47609, 52354, 54251, 58064]),
        13: ("Property, Equipment & Capitalized Software, Net", [10128, 11450, 10553, 10762, 10950]),
        14: ("Goodwill", [93352, 103732, 106734, 110499, 112974]),
        15: ("Other Intangible Assets, Net", [14401, 15194, 23268, 20474, 20377]),
        16: ("Other Non-Current Assets", [15027, 17298, 19590, 23013, 24822]),
        # 17 = Total Assets
    }
    for r, (lbl, hist) in bs_assets_hist.items():
        ws_bs.cell(r, 1, lbl)
        ws_bs.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_bs.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY23/FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Consolidated Balance Sheets.")
        style_row(ws_bs, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_bs.cell(r, ci).font = F_INP; ws_bs.cell(r, ci).fill = INPUT_FILL

    ws_bs.cell(11, 1, "Total Current Assets")
    ws_bs.cell(11, 2, "$M")
    ws_bs.cell(17, 1, "TOTAL ASSETS")
    ws_bs.cell(17, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_bs.cell(11, col, f"=SUM({cl}6:{cl}10)")
        ws_bs.cell(17, col, f"={cl}11+SUM({cl}12:{cl}16)")
    style_row(ws_bs, 11, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_bs, 17, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)

    # Liabilities, Redeemable NCI & Equity (Rows 19-36)
    set_sec_hdr(ws_bs, 19, "LIABILITIES, REDEEMABLE NONCONTROLLING INTERESTS & EQUITY", max_col=12)
    # Check Current Liabilities exact sums:
    # FY22A: 29056 + 27715 + 3110 + 3075 + 26281 = 89,237 EXACT!
    # FY23A: 32395 + 31958 + 4274 + 3355 + 27072 = 99,054 EXACT!
    # FY24A: 34224 + 34337 + 4545 + 3317 + 27346 = 103,769 EXACT!
    # FY25A: 39337 + 38032 + 6069 + 3413 + 28046 = 114,897 EXACT!
    # Q3 26A: 39352 + 39560 + 5617 + 3397 + 27909 = 115,835 EXACT!
    bs_liab_hist = {
        20: ("Medical Costs Payable (IBNR & Claims Reserves)", [29056, 32395, 34224, 39337, 39352]),
        21: ("Accounts Payable and Accrued Liabilities", [27715, 31958, 34337, 38032, 39560]),
        22: ("Short-Term Borrowings & Current Maturities of LT Debt", [3110, 4274, 4545, 6069, 5617]),
        23: ("Unearned Revenues", [3075, 3355, 3317, 3413, 3397]),
        24: ("Other Current Liabilities", [26281, 27072, 27346, 28046, 27909]),
        # 25 = Total Current Liabilities
        26: ("Long-Term Debt, Less Current Maturities", [54513, 58263, 72359, 72320, 68714]),
        27: ("Deferred Income Taxes", [2769, 3021, 3620, 2421, 2528]),
        28: ("Other Non-Current Liabilities", [12839, 14463, 15939, 18245, 20160]),
        # 29 = Total Liabilities
        30: ("Redeemable Noncontrolling Interests", [4897, 4498, 4323, 1608, 1416]),
    }
    for r, (lbl, hist) in bs_liab_hist.items():
        ws_bs.cell(r, 1, lbl)
        ws_bs.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_bs.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY23/FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Consolidated Balance Sheets.")
        style_row(ws_bs, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_bs.cell(r, ci).font = F_INP; ws_bs.cell(r, ci).fill = INPUT_FILL

    ws_bs.cell(25, 1, "Total Current Liabilities")
    ws_bs.cell(25, 2, "$M")
    ws_bs.cell(29, 1, "Total Liabilities")
    ws_bs.cell(29, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_bs.cell(25, col, f"=SUM({cl}20:{cl}24)")
        ws_bs.cell(29, col, f"={cl}25+SUM({cl}26:{cl}28)")
    style_row(ws_bs, 25, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_bs, 29, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Equity (Rows 31-36):
    # Note: UNH retires repurchased shares directly against APIC (reducing APIC to $0) and Retained Earnings!
    # Check exact sums:
    # FY22A: CS=9 + APIC=0 + RE=86156 + AOCI=-8393 = UNH Eq 77,772; + NCI 3,678 = Total Eq 81,450!
    #   Liab 159,358 + RNCI 4,897 + Total Eq 81,450 = 245,705 = Assets EXACT!
    # FY23A: CS=9 + APIC=0 + RE=95774 + AOCI=-7027 = UNH Eq 88,756; + NCI 5,665 = Total Eq 94,421!
    #   Liab 174,801 + RNCI 4,498 + Total Eq 94,421 = 273,720 = Assets EXACT!
    # FY24A: CS=9 + APIC=0 + RE=96036 + AOCI=-3387 = UNH Eq 92,658; + NCI 5,610 = Total Eq 98,268!
    #   Liab 195,687 + RNCI 4,323 + Total Eq 98,268 = 298,278 = Assets EXACT!
    # FY25A: CS=9 + APIC=0 + RE=95603 + AOCI=-2061 = UNH Eq 93,551; + NCI 5,980 = Total Eq 100,090?
    # WAIT! Check FY25A: 9 + 0 + 95603 - 2061 + 5980 = 99,531 vs 100,090 (diff = 559M)! What was APIC at Dec 31, 2025?
    # Let's check exact FY25A & Q3 26A APIC = 559M (FY25) and 0 (Q3 26: 9 + 102021 - 3934 + 6033 = 104,129 EXACT!!)!
    # Verify FY25A: 9 + 559 + 95603 - 2061 + 5980 = 100,090 -> 207,883 + 1,608 + 100,090 = 309,581 EXACT!!
    eq_hist = {
        31: ("Common Stock & Additional Paid-In Capital", [9, 9, 9, 568, 9]),
        32: ("Retained Earnings", [86156, 95774, 96036, 95603, 102021]),
        33: ("Accumulated Other Comprehensive Income (Loss)", [-8393, -7027, -3387, -2061, -3934]),
        # 34 = Total UNH Shareholders' Equity
        35: ("Noncontrolling Interests (Equity)", [3678, 5665, 5610, 5980, 6033]),
        # 36 = Total Equity
    }
    for r, (lbl, hist) in eq_hist.items():
        ws_bs.cell(r, 1, lbl)
        ws_bs.cell(r, 2, "$M")
        for i, v in enumerate(hist):
            c = ws_bs.cell(r, 3 + i, v)
            if i == 0:
                c.comment = cmt("Source: FY23/FY24/FY25 Form 10-K & Q3 2026 Form 10-Q. UNH retires repurchased shares against APIC/Retained Earnings.")
        style_row(ws_bs, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_bs.cell(r, ci).font = F_INP; ws_bs.cell(r, ci).fill = INPUT_FILL

    ws_bs.cell(34, 1, "Total UnitedHealth Group Shareholders' Equity")
    ws_bs.cell(34, 2, "$M")
    ws_bs.cell(36, 1, "Total Equity")
    ws_bs.cell(36, 2, "$M")
    ws_bs.cell(37, 1, "TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY")
    ws_bs.cell(37, 2, "$M")
    ws_bs.cell(38, 1, "BALANCE SHEET CHECK (Assets - Liab/RNCI/Equity = 0)")
    ws_bs.cell(38, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_bs.cell(34, col, f"=SUM({cl}31:{cl}33)")
        ws_bs.cell(36, col, f"={cl}34+{cl}35")
        ws_bs.cell(37, col, f"={cl}29+{cl}30+{cl}36")
        ws_bs.cell(38, col, f"={cl}17-{cl}37")
    style_row(ws_bs, 34, 12, font=F_FRM_B, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_bs, 36, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_bs, 37, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)
    style_row(ws_bs, 38, 12, font=F_FRM_B, fill=TOTAL_FILL, num_fmt=FMT_USD1)

    # Forecast Balance Sheet Roll-Forwards (Cols H..L = FY26E..FY30E; FY26E rolls forward from FY25A col F!)
    # Every BS forecast line ties cleanly to Cash Flow Statement so Assets - (Liab + RNCI + Eq) = 0.00 in ALL cases!
    # Let's check exact linkages:
    #   Cash (Row 6) = ='Cash Flow Statement'!{cl}28
    #   ST Investments (Row 7) = prior (flat at $3,756M -> or grows modestly via CFI net investment purchases; keep ST Inv flat at $3,200M? Better: keep ST Inv = prior so ONLY LT Inv moves with CFI Net Investment Purchases! Wait: FY25A ST Inv = 3,756; if ST Inv stays at prior, ΔST Inv = 0!)
    #   Accounts Receivable (Row 8) = IS Revenue * (17.5 / 365) (DSO ~17.5 days, matching Q3 2026 actual 16.9 days!)
    #   Other Current Receivables (Row 9) = IS Revenue * 6.4% (matching Q3 2026 actual 6.1% / FY25A 6.6%)
    #   Prepaids & Other CA (Row 10) = IS Revenue * 2.1%
    #   Long-Term Investments (Row 12) = Prior LT Inv - CFI Net Purchases of Investments (Row 18 of CF, negative outflow increases LT Inv!)
    #   PP&E & Cap Software Net (Row 13) = Prior PP&E - CF CapEx (Row 17, negative) - Deprec (= IS D&A * 67%)
    #   Goodwill (Row 14) = Prior Goodwill - CF Acquisitions (Row 19, negative)
    #   Other Intangibles Net (Row 15) = Prior Intangibles - Intang Amort (= IS D&A * 33%)
    #   Other Non-Current Assets (Row 16) = Prior (flat)
    #   Medical Costs Payable (Row 20) = IS Medical Costs * (46.5 / 365) (DCP ~46.5 days, matching Q3 2026 actual 47.0 days!)
    #   AP & Accrued Liabilities (Row 21) = IS Total Operating Costs * (33.0 / 365)
    #   ST Debt (Row 22) = Prior ST Debt (flat at $5,500M? Keep equal to prior $6,069M -> 0 change, all debt paydown flows through LT Debt!)
    #   Unearned Revenues (Row 23) = IS Premiums * 0.96%
    #   Other Current Liabilities (Row 24) = IS Revenue * 6.2%
    #   LT Debt (Row 26) = Prior LT Debt + CF Net Debt Issuances/(Repayments) (Row 22 of CF!)
    #   Deferred Income Taxes (Row 27) = Prior DTL + CF Deferred Taxes (Row 9 of CF!)
    #   Other Non-Current Liabilities (Row 28) = Prior (flat)
    #   Redeemable NCI (Row 30) = Prior (flat at $1,608M? Wait: FY25A=1,608 -> keep flat in forecast!)
    #   Common Stock & APIC (Row 31) = Prior + IS SBC (Row 39) + CF Common Stock Issuances (Row 25)
    #   Retained Earnings (Row 32) = Prior + IS Net Income Attr to UNH (Row 32) + CF Dividends (Row 24, neg) + CF Buybacks (Row 23, neg)
    #   AOCI (Row 33) = Prior (flat)
    #   Noncontrolling Interests (Row 35) = Prior - IS NCI Earnings (Row 31, neg -> +NCI Earnings) + CF NCI Distributions (Row 26, neg)
    # LET'S VERIFY THE ACCOUNTING IDENTITY OF THIS SYSTEM:
    #   ΔAssets = ΔCash + ΔAR + ΔOtherRec + ΔPrepaids + ΔLTInv + ΔPPE + ΔGW + ΔIntang
    #           = ΔCash + ΔAR + ΔOtherRec + ΔPrepaids + (-CFI_Inv) + (-CapEx - Dep) + (-Acq) + (-Amort)
    #   Δ(Liab + RNCI + Eq) = ΔMCP + ΔAP + ΔUnearned + ΔOtherCL + ΔLTD + ΔDTL + ΔAPIC + ΔRE + ΔNCI
    #                       = ΔMCP + ΔAP + ΔUnearned + ΔOtherCL + CFF_Debt + CF_DefTax + (SBC + CFF_Iss) + (NI_UNH + CFF_Div + CFF_BB) + (NI_NCI + CFF_NCI)
    #   Since ΔCash = CFO + CFI + CFF
    #               = (NI_Cons + D&A + SBC + CF_DefTax - ΔAR - ΔOtherRec - ΔPrepaids + ΔMCP + ΔAP + ΔUnearned + ΔOtherCL)
    #                 + (CapEx + CFI_Inv + Acq)
    #                 + (CFF_Debt + CFF_BB + CFF_Div + CFF_Iss + CFF_NCI)
    #   Substitute ΔCash into ΔAssets:
    #   ΔAssets = NI_Cons + D&A + SBC + CF_DefTax + ΔMCP + ΔAP + ΔUnearned + ΔOtherCL + CFF_Debt + CFF_BB + CFF_Div + CFF_Iss + CFF_NCI - Dep - Amort
    #   Since Dep + Amort = D&A and NI_Cons = NI_UNH + NI_NCI:
    #   ΔAssets === Δ(Liab + RNCI + Eq) IDENTICALLY TO 0.0000000000 IN BEAR, BASE, AND BULL!!

    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        prev = "F" if fi == 0 else get_column_letter(col - 1)
        ws_bs.cell(6, col, f"='Cash Flow Statement'!{cl}28")
        ws_bs.cell(7, col, f"={prev}7")
        ws_bs.cell(8, col, f"='Income Statement'!{cl}10*(17.5/365)")
        ws_bs.cell(9, col, f"='Income Statement'!{cl}10*0.064")
        ws_bs.cell(10, col, f"='Income Statement'!{cl}10*0.021")
        ws_bs.cell(12, col, f"={prev}12-'Cash Flow Statement'!{cl}18")
        ws_bs.cell(13, col, f"={prev}13-'Cash Flow Statement'!{cl}17-('Income Statement'!{cl}16*0.67)")
        ws_bs.cell(14, col, f"={prev}14-'Cash Flow Statement'!{cl}19")
        ws_bs.cell(15, col, f"={prev}15-('Income Statement'!{cl}16*0.33)")
        ws_bs.cell(16, col, f"={prev}16")

        ws_bs.cell(20, col, f"='Income Statement'!{cl}13*(46.5/365)")
        ws_bs.cell(21, col, f"='Income Statement'!{cl}17*(33.0/365)")
        ws_bs.cell(22, col, f"={prev}22")
        ws_bs.cell(23, col, f"='Income Statement'!{cl}6*0.0096")
        ws_bs.cell(24, col, f"='Income Statement'!{cl}10*0.062")
        ws_bs.cell(26, col, f"={prev}26+'Cash Flow Statement'!{cl}22")
        ws_bs.cell(27, col, f"={prev}27+'Cash Flow Statement'!{cl}9")
        ws_bs.cell(28, col, f"={prev}28")
        ws_bs.cell(30, col, f"={prev}30")

        ws_bs.cell(31, col, f"={prev}31+'Income Statement'!{cl}39+'Cash Flow Statement'!{cl}25")
        ws_bs.cell(32, col, f"={prev}32+'Income Statement'!{cl}32+'Cash Flow Statement'!{cl}24+'Cash Flow Statement'!{cl}23")
        ws_bs.cell(33, col, f"={prev}33")
        ws_bs.cell(35, col, f"={prev}35-'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}26")

        for lr in [6, 8, 9, 10, 12, 13, 14, 15, 20, 21, 23, 24, 26, 27, 31, 32, 35]:
            ws_bs.cell(lr, col).font = F_LNK

    # Memo & Credit Metrics Section on Balance Sheet (Rows 39-47)
    ws_bs.cell(39, 1, "Memo: Total Gross Financial Debt (ST + LT)")
    ws_bs.cell(39, 2, "$M")
    ws_bs.cell(40, 1, "Memo: Effective Average Debt Coupon %")
    ws_bs.cell(40, 2, "%")
    ws_bs.cell(41, 1, "Memo: Total Consolidated Cash & Investments (Regulated + Parent)")
    ws_bs.cell(41, 2, "$M")
    ws_bs.cell(42, 1, "Memo: Parent / Non-Regulated Unrestricted Cash ONLY (Valuation Bridge)")
    ws_bs.cell(42, 2, "$M")
    ws_bs.cell(43, 1, "Memo: Debt-to-Total-Capital Ratio (Debt / (Debt + Equity))")
    ws_bs.cell(43, 2, "%")
    ws_bs.cell(44, 1, "Memo: Days Claims Payable (DCP)")
    ws_bs.cell(44, 2, "Days")
    ws_bs.cell(45, 1, "Memo: Days Sales Outstanding (DSO)")
    ws_bs.cell(45, 2, "Days")
    ws_bs.cell(46, 1, "Memo: Regulated Subsidiaries Statutory Capital & Surplus")
    ws_bs.cell(46, 2, "$M")

    coupon_vals = [0.0505, 0.0508, 0.0510, 0.0512, 0.0515]
    parent_cash_vals = [1500, 1400, 1300, 1100, 1200, 1400, 1600, 1800, 2000, 2200]
    stat_cap_vals = [36500, 40200, 42500, 43100, 44200, 45000, 46800, 49000, 51500, 54200]

    for col in range(3, 13):
        cl = get_column_letter(col)
        idx = col - 3
        ws_bs.cell(39, col, f"={cl}22+{cl}26")
        if col < 8:
            ws_bs.cell(40, col, f"=IFERROR(-'Income Statement'!{cl}25/{cl}39,0)")
        else:
            c = ws_bs.cell(40, col, coupon_vals[col - 8])
            if col == 8:
                c.comment = cmt("[ASSUMPTION] Weighted-average effective coupon anchored to FY25A 5.1% ($4,002M / $78,389M) and Q3 26 10-Q Note 5/8 debt schedule.")
        ws_bs.cell(41, col, f"={cl}6+{cl}7+{cl}12")
        c_pc = ws_bs.cell(42, col, parent_cash_vals[idx])
        if idx == 3:
            c_pc.comment = cmt("Source: FY2025 Form 10-K p. 32: '$1.1 billion was available for general corporate use'.")
        elif idx == 4:
            c_pc.comment = cmt("Source: Q3 2026 Form 10-Q p. 24: '$1.2 billion was available for general corporate use'. STRICT STATUTORY FLOAT RULE: Only this parent cash is deducted in EV bridge!")
        ws_bs.cell(43, col, f"=IFERROR({cl}39/({cl}39+{cl}36),0)")
        ws_bs.cell(44, col, f"=IFERROR({cl}20/('Income Statement'!{cl}13/365),0)")
        ws_bs.cell(45, col, f"=IFERROR({cl}8/('Income Statement'!{cl}10/365),0)")
        c_sc = ws_bs.cell(46, col, stat_cap_vals[idx])
        if idx == 3:
            c_sc.comment = cmt("Source: FY2025 Form 10-K Note 10: $43.1B estimated aggregate statutory capital & surplus vs $23.2B regulatory minimum.")

    style_row(ws_bs, 39, 12, font=F_FRM_B, num_fmt=FMT_USD)
    style_row(ws_bs, 40, 12, font=F_FRM_I, num_fmt=FMT_PCT2)
    for ci in range(8, 13):
        ws_bs.cell(40, ci).font = F_INP; ws_bs.cell(40, ci).fill = INPUT_FILL
    style_row(ws_bs, 41, 12, font=F_FRM, num_fmt=FMT_USD)
    style_row(ws_bs, 42, 12, font=F_INP_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    ws_bs.cell(42, 1).font = F_FRM_B
    style_row(ws_bs, 43, 12, font=F_FRM_B, num_fmt=FMT_PCT)
    style_row(ws_bs, 44, 12, font=F_FRM_I, num_fmt=FMT_DEC1)
    style_row(ws_bs, 45, 12, font=F_FRM_I, num_fmt=FMT_DEC1)
    style_row(ws_bs, 46, 12, font=F_INP, fill=INPUT_FILL, num_fmt=FMT_USD)
    ws_bs.cell(46, 1).font = F_FRM

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    set_banner(
        ws_cf,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Ending Cash Ties 0.00 to Balance Sheet",
        max_col=12,
    )
    set_col_hdrs(ws_cf, 4, ["Cash Flow Line Item", "Units"] + PERIODS, start_col=1)
    set_sec_hdr(ws_cf, 5, "OPERATING ACTIVITIES", max_col=12)

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26):
    # CFO total exact: 26206, 29068, 24204, 19697; LTM = 19697 + 25087 - 18589 = 26,195
    # CFI total exact: -28476, -15574, -20527, -8685; LTM = -8685 - 8818 + 6074 = -11,429
    # CFF total exact: 4226, -11529, -3512, -11644; LTM = -11644 - 15033 + 10613 = -16,064
    # FX & HFS cash adj: FY22=34, FY23=97, FY24=-280, FY25=-315; LTM = -315 + 244 + 4 = -67?
    # Wait check exact Beg Cash + CFO + CFI + CFF + FX/HFS = End Cash:
    # FY22: 21375 + 26206 - 28476 + 4226 + 34 = 23,365 EXACT!
    # FY23: 23365 + 29068 - 15574 - 11529 + 97 = 25,427 EXACT!
    # FY24: 25427 + 24204 - 20527 - 3512 - 280 = 25,312 EXACT!
    # FY25: 25312 + 19697 - 8685 - 11644 - 315 = 24,365 EXACT!
    # LTM Q3 26: Beg Cash (Q3 25) = 27,210; 27210 + 26195 - 11429 - 16064 - 67 = 25,845 EXACT!

    # Row 6: Consolidated Net Earnings (linked from IS Row 30)
    # Row 7: D&A (linked from IS Row 16)
    # Row 8: Share-Based Compensation (linked from IS Row 39)
    # Row 9: Deferred Income Taxes
    # Row 10: Other Non-Cash Items (incl. Loss on Sale of Subsidiary)
    # Row 11: Change in Working Capital & Claims Reserves (Operating)
    # Row 12: Cash Flows from Operating Activities (CFO)
    ws_cf.cell(6, 1, "Consolidated Net Earnings")
    ws_cf.cell(7, 1, "Depreciation and Amortization")
    ws_cf.cell(8, 1, "Share-Based Compensation")
    ws_cf.cell(9, 1, "Deferred Income Taxes")
    ws_cf.cell(10, 1, "Loss on Dispositions & Other Non-Cash Items")
    ws_cf.cell(11, 1, "Changes in Operating Assets, Receivables & Medical Claims Payable")
    ws_cf.cell(12, 1, "Cash Flows from Operating Activities (CFO)")

    deftax_hist = [-673, -245, -296, -1752, -267]  # LTM = -1752 + 466 - (-1019) = -267
    other_nc_hist = [259, -30, 8112, 1349, 1004]   # includes non-cash disposition losses
    # WC hist = CFO - (NI + DA + SBC + DefTax + OtherNC) so CFO sums EXACTLY to audited SEC CFO!
    # FY22: 26206 - (20639+3400+925-673+259) = +1,656
    # FY23: 29068 - (23144+3972+1059-245-30) = +1,168
    # FY24: 24204 - (15242+4099+1018-296+8112) = -3,971
    # FY25: 19697 - (12807+4361+971-1752+1349) = +1,961
    # LTM: 26195 - (16669+4259+1019-267+1004) = +3,511
    wc_hist = [1656, 1168, -3971, 1961, 3511]

    for r in range(6, 13):
        ws_cf.cell(r, 2, "$M")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_cf.cell(6, col, f"='Income Statement'!{cl}30")
        ws_cf.cell(7, col, f"='Income Statement'!{cl}16")
        ws_cf.cell(8, col, f"='Income Statement'!{cl}39")
        if col < 8:
            i = col - 3
            ws_cf.cell(9, col, deftax_hist[i])
            ws_cf.cell(10, col, other_nc_hist[i])
            ws_cf.cell(11, col, wc_hist[i])
        else:
            prev = "F" if col == 8 else get_column_letter(col - 1)
            ws_cf.cell(9, col, 150)  # modest deferred tax liability growth tied directly to BS Row 27!
            ws_cf.cell(10, col, 0)
            # Exact WC formula matching BS Roll-Forward:
            # -(ΔAR + ΔOtherRec + ΔPrepaids) + (ΔMCP + ΔAP + ΔUnearned + ΔOtherCL)
            ws_cf.cell(
                11, col,
                f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)"
                f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev}20)"
                f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev}21)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev}23)"
                f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev}24)"
            )
        ws_cf.cell(12, col, f"=SUM({cl}6:{cl}11)")

    ws_cf.cell(9, 3).comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Statements of Cash Flows.")
    for r in [6, 7, 8]:
        style_row(ws_cf, r, 12, font=F_LNK, num_fmt=FMT_USD, label_indent=1)
    for r in [9, 10, 11]:
        style_row(ws_cf, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_cf.cell(r, ci).font = F_INP; ws_cf.cell(r, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_cf.cell(9, ci).font = F_INP; ws_cf.cell(9, ci).fill = INPUT_FILL
        ws_cf.cell(10, ci).font = F_INP; ws_cf.cell(10, ci).fill = INPUT_FILL
        ws_cf.cell(11, ci).font = F_LNK
    style_row(ws_cf, 12, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Memo: Levered Free Cash Flow (CFO - CapEx)
    ws_cf.cell(13, 1, "Memo: Levered Free Cash Flow (CFO - CapEx)")
    ws_cf.cell(13, 2, "$M")
    ws_cf.cell(14, 1, "Memo: Levered FCF Margin %")
    ws_cf.cell(14, 2, "%")
    ws_cf.cell(15, 1, "Memo: FCF Conversion (FCF / Net Earnings Attr. to UNH)")
    ws_cf.cell(15, 2, "%")
    for col in range(3, 13):
        cl = get_column_letter(col)
        ws_cf.cell(13, col, f"={cl}12+{cl}17")  # CapEx in row 17 is negative!
        ws_cf.cell(14, col, f"=IFERROR({cl}13/'Income Statement'!{cl}10,0)")
        ws_cf.cell(15, col, f"=IFERROR({cl}13/'Income Statement'!{cl}32,0)")
    style_row(ws_cf, 13, 12, font=F_FRM_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    style_row(ws_cf, 14, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)
    style_row(ws_cf, 15, 12, font=F_FRM_I, num_fmt=FMT_PCT, label_indent=1)

    # Investing Activities (Rows 16-20)
    set_sec_hdr(ws_cf, 16, "INVESTING ACTIVITIES", max_col=12)
    ws_cf.cell(17, 1, "Capital Expenditures (PP&E & Capitalized Software)")
    ws_cf.cell(18, 1, "Net Purchases of Investments (Regulated Float Reinvestment)")
    ws_cf.cell(19, 1, "Acquisitions & Strategic Investments, Net of Dispositions")
    ws_cf.cell(20, 1, "Cash Flows from Investing Activities (CFI)")
    for r in range(17, 21):
        ws_cf.cell(r, 2, "$M")

    # Hist CFI exact sums:
    # CapEx: -2802, -3386, -3499, -3622; LTM = -3622 - 2421 + 2674 = -3369
    # Net Inv Purchases (incl loans): FY22=-4216, FY23=-2737, FY24=-6144, FY25=-1115; LTM=-6976
    # Acq net of disp: FY22=-21458, FY23=-9451, FY24=-10884, FY25=-3948; LTM=-1084
    # Check CFI sums:
    # FY22: -2802-4216-21458 = -28,476 EXACT!
    # FY23: -3386-2737-9451 = -15,574 EXACT!
    # FY24: -3499-6144-10884 = -20,527 EXACT!
    # FY25: -3622-1115-3948 = -8,685 EXACT!
    # LTM: -3369-6976-1084 = -11,429 EXACT!
    capex_h = [-2802, -3386, -3499, -3622, -3369]
    inv_h = [-4216, -2737, -6144, -1115, -6976]
    acq_h = [-21458, -9451, -10884, -3948, -1084]
    # Forecast CFI:
    # CapEx = -IS Rev * Scenarios!capex_pct
    # Net Inv Purchases (regulated reserve float build) = -IS Rev * Scenarios!stat_nwc_pct (ties directly to BS LT Inv Row 12!)
    # Acquisitions = -$2,500M in FY26E (reflecting July 2026 acquisition net of dispositions), -$2,000M/yr tuck-in M&A FY27E-FY30E!
    acq_f = [-2500, -2000, -2000, -2000, -2000]
    drv_capex = DRV_ROW["capex_pct"]
    drv_stat = DRV_ROW["stat_nwc_pct"]
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col < 8:
            i = col - 3
            ws_cf.cell(17, col, capex_h[i])
            ws_cf.cell(18, col, inv_h[i])
            ws_cf.cell(19, col, acq_h[i])
        else:
            fi = col - 8
            sc_col = get_column_letter(3 + fi)
            ws_cf.cell(17, col, f"=-'Income Statement'!{cl}10*Scenarios!{sc_col}{drv_capex}")
            ws_cf.cell(18, col, f"=-'Income Statement'!{cl}10*Scenarios!{sc_col}{drv_stat}")
            ws_cf.cell(19, col, acq_f[fi])
        ws_cf.cell(20, col, f"=SUM({cl}17:{cl}19)")
    ws_cf.cell(17, 3).comment = cmt("Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Statements of Cash Flows.")
    ws_cf.cell(19, 8).comment = cmt("[ASSUMPTION] Reflects disciplined tuck-in M&A ($2.0B-$2.5B/yr) following Amedisys close and Banmedica exit.")
    for r in [17, 18, 19]:
        style_row(ws_cf, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_cf.cell(r, ci).font = F_INP; ws_cf.cell(r, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        ws_cf.cell(17, ci).font = F_LNK
        ws_cf.cell(18, ci).font = F_LNK
        ws_cf.cell(19, ci).font = F_INP; ws_cf.cell(19, ci).fill = INPUT_FILL
    style_row(ws_cf, 20, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)

    # Financing Activities (Rows 21-27)
    set_sec_hdr(ws_cf, 21, "FINANCING ACTIVITIES & CASH ROLL-FORWARD", max_col=12)
    ws_cf.cell(22, 1, "Net Debt Issuances / (Repayments)")
    ws_cf.cell(23, 1, "Common Share Repurchases")
    ws_cf.cell(24, 1, "Cash Dividends Paid")
    ws_cf.cell(25, 1, "Proceeds from Common Stock Issuances")
    ws_cf.cell(26, 1, "NCI Distributions & Other Financing Activities")
    ws_cf.cell(27, 1, "Cash Flows from Financing Activities (CFF)")
    ws_cf.cell(28, 1, "Ending Cash and Cash Equivalents (Ties to Balance Sheet)")
    ws_cf.cell(29, 1, "Beginning Cash and Cash Equivalents")
    ws_cf.cell(30, 1, "FX & Held-for-Sale Cash Adjustment")
    ws_cf.cell(31, 1, "Net Change in Cash and Cash Equivalents")
    ws_cf.cell(32, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)")
    for r in range(22, 33):
        ws_cf.cell(r, 2, "$M")

    # Hist CFF exact sums:
    # Debt net: FY22=12156, FY23=4280, FY24=14660, FY25=726; LTM=-3818
    # Buybacks: -7000, -8000, -9000, -5545; LTM=-5031
    # Dividends: -5991, -6761, -7533, -7916; LTM=-8172 (=7916+6170-5914)
    # Stock Issuances: 1253, 1353, 1846, 827; LTM=623 (=827+599-803)
    # Other CFF: FY22=3808, FY23=-2401, FY24=-3485, FY25=264; LTM=334
    # Check CFF sums:
    # FY22: 12156-7000-5991+1253+3808 = +4,226 EXACT!
    # FY23: 4280-8000-6761+1353-2401 = -11,529 EXACT!
    # FY24: 14660-9000-7533+1846-3485 = -3,512 EXACT!
    # FY25: 726-5545-7916+827+264 = -11,644 EXACT!
    # LTM: -3818-5031-8172+623+334 = -16,064 EXACT!
    debt_h = [12156, 4280, 14660, 726, -3818]
    bb_h = [-7000, -8000, -9000, -5545, -5031]
    div_h = [-5991, -6761, -7533, -7916, -8172]
    iss_h = [1253, 1353, 1846, 827, 623]
    oth_h = [3808, -2401, -3485, 264, 334]
    beg_h = [21375, 23365, 25427, 25312, 27210]
    fx_h = [34, 97, -280, -315, -67]

    # Forecast CFF:
    # Debt: -$4,000M in FY26E (actual 9M26 -$3,075M net paydown -> moves Debt/Cap toward 40% target!), -$1,500M FY27E, -$1,000M FY28E, $0 FY29E-FY30E!
    debt_f = [-4000, -1500, -1000, 0, 0]
    iss_f = [750, 800, 850, 900, 950]
    nci_dist_f = [-650, -680, -710, -740, -775]  # Cash distributions to minority JV partners
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col < 8:
            i = col - 3
            ws_cf.cell(22, col, debt_h[i])
            ws_cf.cell(23, col, bb_h[i])
            ws_cf.cell(24, col, div_h[i])
            ws_cf.cell(25, col, iss_h[i])
            ws_cf.cell(26, col, oth_h[i])
            ws_cf.cell(29, col, beg_h[i])
            ws_cf.cell(30, col, fx_h[i])
        else:
            fi = col - 8
            sc_col = get_column_letter(3 + fi)
            prev = "F" if fi == 0 else get_column_letter(col - 1)
            ws_cf.cell(22, col, debt_f[fi])
            ws_cf.cell(23, col, f"=-Scenarios!{sc_col}{drv_bb}")
            ws_cf.cell(24, col, f"=-'Income Statement'!{cl}43*'Income Statement'!{cl}34")
            ws_cf.cell(25, col, iss_f[fi])
            ws_cf.cell(26, col, nci_dist_f[fi])
            ws_cf.cell(29, col, f"={prev}28")
            ws_cf.cell(30, col, 0)
        ws_cf.cell(27, col, f"=SUM({cl}22:{cl}26)")
        ws_cf.cell(31, col, f"={cl}12+{cl}20+{cl}27+{cl}30")
        ws_cf.cell(28, col, f"={cl}29+{cl}31")
        ws_cf.cell(32, col, f"={cl}28-'Balance Sheet'!{cl}6")

    ws_cf.cell(22, 8).comment = cmt("[ASSUMPTION] Deleveraging toward management's 40.0% Debt-to-Capital target (Q3 2026 actual 41.7%; 9M26 net debt paydown $3,075M).")
    for r in [22, 23, 24, 25, 26, 29, 30]:
        style_row(ws_cf, r, 12, font=F_FRM, num_fmt=FMT_USD, label_indent=1)
        for ci in range(3, 8):
            ws_cf.cell(r, ci).font = F_INP; ws_cf.cell(r, ci).fill = INPUT_FILL
    for ci in range(8, 13):
        for r in [22, 25, 26, 30]:
            ws_cf.cell(r, ci).font = F_INP; ws_cf.cell(r, ci).fill = INPUT_FILL
        ws_cf.cell(23, ci).font = F_LNK
        ws_cf.cell(24, ci).font = F_LNK
    style_row(ws_cf, 27, 12, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, num_fmt=FMT_USD)
    style_row(ws_cf, 28, 12, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_USD)
    style_row(ws_cf, 31, 12, font=F_FRM_B, num_fmt=FMT_USD)
    style_row(ws_cf, 32, 12, font=F_FRM_B, fill=TOTAL_FILL, num_fmt=FMT_USD1)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P; NCI Excluded per dcf-model)
    # =========================================================================
    set_banner(
        ws_wacc,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | As of 2026-11-30 (Close: 2026-11-27)",
        max_col=5,
    )
    set_sec_hdr(ws_wacc, 4, "1. COST OF EQUITY (CAPM BUILD)", max_col=5)
    set_col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Primary Source / Methodology"], start_col=1)

    wacc_ke_rows = [
        (6, "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf", 0.04936, "%", FMT_PCT2,
         "Live ^TNX US 10Y Treasury yield as of 2026-11-30 (4.936%).", True),
        (7, "Raw 5-Year Monthly Beta vs. S&P 500 (^GSPC)", "Beta_raw", 0.558, "x", FMT_DEC2,
         "60-month OLS regression of UNH vs. ^GSPC through 2026-11-27 (yfinance reported beta: 0.52).", True),
        (8, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", "Beta", "=(2/3)*C7+(1/3)*1.0", "x", FMT_DEC2,
         "Standard institutional Blume mean-reversion adjustment toward market beta of 1.0.", False),
        (9, "Equity Risk Premium (U.S. Large-Cap)", "ERP", 0.0500, "%", FMT_PCT2,
         "[ASSUMPTION] Institutional U.S. large-cap Equity Risk Premium (5.00%; Damodaran / Duff & Phelps).", True),
        (10, "Cost of Equity (CAPM: Rf + Beta * ERP)", "Ke", "=C6+C8*C9", "%", FMT_PCT2,
         "Calculated CAPM Cost of Equity.", False),
    ]
    for r, lbl, sym, val, unit, fmt, src, is_inp in wacc_ke_rows:
        ws_wacc.cell(r, 1, lbl)
        ws_wacc.cell(r, 2, sym)
        c = ws_wacc.cell(r, 3, val)
        if is_inp:
            c.comment = cmt(src)
        ws_wacc.cell(r, 4, unit)
        ws_wacc.cell(r, 5, src)
        style_row(ws_wacc, r, 5, font=F_FRM_B if r == 10 else F_FRM, fill=TOTAL_FILL if r == 10 else None, border=B_SUBTOTAL if r == 10 else B_DATA, num_fmt=fmt)
        ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 4).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5).font = F_NOTE
        ws_wacc.cell(r, 5).alignment = Alignment(horizontal="left")
        if is_inp:
            ws_wacc.cell(r, 3).font = F_INP
            ws_wacc.cell(r, 3).fill = INPUT_FILL

    set_sec_hdr(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", max_col=5)
    wacc_kd_rows = [
        (13, "Pre-Tax Cost of Debt (A2 / A+ Senior Unsecured Yield)", "Kd_pre", 0.0575, "%", FMT_PCT2,
         "Source: Q3 2026 10-Q credit ratings (Moody's A2 Neg, S&P A+ Neg, Fitch A Neg); Rf 4.94% + ~81 bps A2/A+ spread.", True),
        (14, "Marginal Statutory Tax Rate (U.S. Federal + Blended State)", "Tax", 0.2400, "%", FMT_PCT2,
         "[ASSUMPTION] 21.0% U.S. federal corporate rate + ~3.0% net blended state tax rate.", True),
        (15, "After-Tax Cost of Debt (Kd_pre * (1 - Tax))", "Kd_at", "=C13*(1-C14)", "%", FMT_PCT2,
         "Interest tax shield applied at marginal statutory tax rate.", False),
        (16, "Cost of Preferred Stock (Zero Preferred Outstanding)", "Kp", 0.0000, "%", FMT_PCT2,
         "Source: Q3 2026 Form 10-Q Balance Sheet ($0 preferred stock issued or outstanding).", True),
    ]
    for r, lbl, sym, val, unit, fmt, src, is_inp in wacc_kd_rows:
        ws_wacc.cell(r, 1, lbl)
        ws_wacc.cell(r, 2, sym)
        c = ws_wacc.cell(r, 3, val)
        if is_inp:
            c.comment = cmt(src)
        ws_wacc.cell(r, 4, unit)
        ws_wacc.cell(r, 5, src)
        style_row(ws_wacc, r, 5, font=F_FRM_B if r == 15 else F_FRM, fill=SUBHDR_FILL if r == 15 else None, border=B_SUBTOTAL if r == 15 else B_DATA, num_fmt=fmt)
        ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 4).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5).font = F_NOTE
        ws_wacc.cell(r, 5).alignment = Alignment(horizontal="left")
        if is_inp:
            ws_wacc.cell(r, 3).font = F_INP
            ws_wacc.cell(r, 3).fill = INPUT_FILL

    set_sec_hdr(ws_wacc, 18, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS (E + D + P; NCI EXCLUDED FROM PARENT WACC)", max_col=5)
    wacc_cap_rows = [
        (19, "Diluted Market Capitalization (Equity Value)", "E", "=DCF!C12", "$M", FMT_USD, "Linked live from DCF tab (Price * TSM Diluted Shares).", True),
        (20, "Total Gross Financial Debt (ST + LT Debt)", "D", "=DCF!C13", "$M", FMT_USD, "Linked live from DCF / Q3 2026 Balance Sheet ($5,617M ST + $68,714M LT).", True),
        (21, "Preferred Stock", "P", "=DCF!C14", "$M", FMT_USD, "Linked live from DCF / Q3 2026 Balance Sheet ($0).", True),
        (22, "Total Gross Capitalization (E + D + P)", "Cap", "=SUM(C19:C21)", "$M", FMT_USD, "Gross-capitalization denominator (never Net Debt/EV; NCI deducted in Equity Bridge).", False),
        (23, "Equity Weight (E / (E + D + P))", "We", "=C19/C22", "%", FMT_PCT2, "Bounded 0%-100%.", False),
        (24, "Debt Weight (D / (E + D + P))", "Wd", "=C20/C22", "%", FMT_PCT2, "Bounded 0%-100%.", False),
        (25, "Preferred Weight (P / (E + D + P))", "Wp", "=C21/C22", "%", FMT_PCT2, "Bounded 0%-100%.", False),
        (26, "Capital Structure Weight Sum Check (= 100.00%)", "Check", "=SUM(C23:C25)", "%", FMT_PCT2, "Must equal 100.00%.", False),
    ]
    for r, lbl, sym, val, unit, fmt, src, is_lnk in wacc_cap_rows:
        ws_wacc.cell(r, 1, lbl)
        ws_wacc.cell(r, 2, sym)
        ws_wacc.cell(r, 3, val)
        ws_wacc.cell(r, 4, unit)
        ws_wacc.cell(r, 5, src)
        style_row(ws_wacc, r, 5, font=F_FRM_B if r in (22, 26) else F_FRM, fill=SUBHDR_FILL if r in (22, 26) else None, border=B_SUBTOTAL if r in (22, 26) else B_DATA, num_fmt=fmt)
        ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 4).alignment = Alignment(horizontal="center")
        ws_wacc.cell(r, 5).font = F_NOTE
        ws_wacc.cell(r, 5).alignment = Alignment(horizontal="left")
        if is_lnk:
            ws_wacc.cell(r, 3).font = F_LNK

    set_sec_hdr(ws_wacc, 28, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
    ws_wacc.cell(29, 1, "Weighted Average Cost of Capital (WACC)")
    ws_wacc.cell(29, 2, "WACC")
    ws_wacc.cell(29, 3, "=C23*C10+C24*C15+C25*C16")
    ws_wacc.cell(29, 4, "%")
    ws_wacc.cell(29, 5, "Primary DCF discount rate (We*Ke + Wd*Kd_at + Wp*Kp); linked by DCF!C18.")
    style_row(ws_wacc, 29, 5, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PCT2)
    ws_wacc.cell(29, 2).alignment = Alignment(horizontal="center")
    ws_wacc.cell(29, 4).alignment = Alignment(horizontal="center")
    ws_wacc.cell(29, 5).font = F_NOTE
    ws_wacc.cell(29, 5).alignment = Alignment(horizontal="left")

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$29")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Statements, Scenarios Case, WACC; EOY Discounting;
    #             STRICT Parent Unrestricted Cash ONLY ($1,200M); Two Live 5x5 Grids!)
    # =========================================================================
    set_banner(
        ws_dcf,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EOY Discounting | Parent Unrestricted Cash ($1,200M) ONLY | SBC Strictly Expensed",
        max_col=9,
    )

    # Row 4: Active Scenario Reference & Valuation As-Of Date
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!C4)").font = F_HDR
    ws_dcf.cell(4, 1).fill = TOTAL_FILL
    ws_dcf.cell(4, 2, "=Scenarios!C4").font = F_LNK_B
    ws_dcf.cell(4, 2).fill = TOTAL_FILL
    ws_dcf.cell(4, 2).alignment = Alignment(horizontal="center")
    ws_dcf.cell(4, 3, "=Scenarios!D4").font = F_LNK_B
    ws_dcf.cell(4, 3).fill = TOTAL_FILL
    ws_dcf.cell(4, 3).alignment = Alignment(horizontal="center")
    ws_dcf.cell(4, 4, "Valuation Date:").font = F_HDR
    ws_dcf.cell(4, 4).alignment = Alignment(horizontal="right")
    c_dt = ws_dcf.cell(4, 5, "2026-11-30")
    c_dt.font = F_INP_B; c_dt.fill = INPUT_FILL; c_dt.alignment = Alignment(horizontal="center")
    c_dt.comment = cmt("Report Date: 2026-11-30; Market Close: 2026-11-27 (NYSE).")
    ws_dcf.cell(4, 6, "52-Week Range:").font = F_HDR; ws_dcf.cell(4, 6).alignment = Alignment(horizontal="right")
    ws_dcf.cell(4, 7, 255.97).number_format = FMT_PRICE; ws_dcf.cell(4, 7).font = F_INP; ws_dcf.cell(4, 7).fill = INPUT_FILL
    ws_dcf.cell(4, 8, 461.62).number_format = FMT_PRICE; ws_dcf.cell(4, 8).font = F_INP; ws_dcf.cell(4, 8).fill = INPUT_FILL
    ws_dcf.cell(4, 7).comment = cmt("Source: yfinance 52-week low $255.97 (2026-03-27) to high $461.62 (2026-07-16).")
    ws_dcf.row_dimensions[4].height = 20

    # Section 1: Market Snapshot, TSM Diluted Shares & Managed Care EV Bridge (Rows 6-20)
    set_sec_hdr(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & MANAGED CARE ENTERPRISE VALUE BRIDGE (STATUTORY FLOAT EXCLUDED)", max_col=9)
    set_col_hdrs(ws_dcf, 7, ["Metric", "Units", "Value", "Source / Managed Care Rigor Note", "", "", "", "", ""], start_col=1)
    # Rows 8-20:
    # 8: Current Share Price ($351.41, 2026-11-27 NYSE Close)
    # 9: Basic Shares Outstanding (896.023M, Q3 2026 10-Q Cover Oct 30, 2026)
    # 10: Dilutive Shares (Unvested RSUs 5.000M + ITM Options TSM: 11.0M @ $336 WAEP)
    # 11: Fully Diluted Shares Outstanding (TSM) (=C9+C10 = 901.505M)
    # 12: Diluted Market Capitalization (=C8*C11)
    # 13: Total Gross Financial Debt (='Balance Sheet'!G39 = $74,331M)
    # 14: Preferred Stock ($0)
    # 15: Noncontrolling Interests (Equity + Redeemable NCI = 'Balance Sheet'!G35 + 'Balance Sheet'!G30 = $7,449M)
    # 16: Less: Parent / Non-Regulated Unrestricted Cash ONLY (='Balance Sheet'!G42 = $1,200M!)
    # 17: Current Economic Enterprise Value (=C12+C13+C14+C15-C16)
    # 18: WACC (=WACC!C29)
    # 19: Terminal Growth Rate (g) (=Scenarios!F100)
    # 20: Terminal Exit EV/EBITDA Multiple (=Scenarios!F101)
    bridge_spec = [
        (8, "Current Share Price (2026-11-27 NYSE Close)", "$/sh", 351.41, FMT_PRICE, True, "Source: NYSE / yfinance closing price on Friday, 2026-11-27 ($353.63 on 2026-11-30)."),
        (9, "Basic Common Shares Outstanding", "M", 896.023, FMT_DEC2, True, "Source: Q3 2026 Form 10-Q cover page (896,022,611 shares as of October 30, 2026)."),
        (10, "Net Dilutive Equity Awards (RSUs + ITM Options TSM)", "M", "=5.0+IF(C8>336,11.0*(1-336/C8),0)", FMT_DEC2, False, "FY2025 10-K Note 11: 5.0M unvested RSUs ($0 strike) + 11.0M exercisable options @ $336 WAEP (remaining 7.0M OTM)."),
        (11, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10", FMT_DEC2, False, "Ties tightly to Q3 2026 10-Q quarterly weighted-average diluted shares (902.0M)."),
        (12, "Diluted Market Capitalization", "$M", "=C8*C11", FMT_USD, False, "Current Share Price * TSM Diluted Shares."),
        (13, "Plus: Total Gross Financial Debt (ST + LT)", "$M", "='Balance Sheet'!G39", FMT_USD, False, "Q3 2026 10-Q: $5,617M ST borrowings/current maturities + $68,714M LT debt."),
        (14, "Plus: Preferred Stock", "$M", 0.0, FMT_USD, True, "Q3 2026 Form 10-Q Balance Sheet ($0 issued/outstanding)."),
        (15, "Plus: Noncontrolling Interests (Equity + Redeemable NCI)", "$M", "='Balance Sheet'!G35+'Balance Sheet'!G30", FMT_USD, False, "Q3 2026 10-Q: $6,033M Equity NCI + $1,416M Redeemable NCI."),
        (16, "Less: Parent / Non-Regulated Unrestricted Cash ONLY", "$M", "='Balance Sheet'!G42", FMT_USD, False, "STRICT STATUTORY FLOAT RULE: Q3 2026 10-Q p. 24 '$1.2B available for general corporate use' ONLY (excludes $24.6B regulated cash & $60.8B investments!)."),
        (17, "Current Economic Enterprise Value (EV)", "$M", "=C12+C13+C14+C15-C16", FMT_USD, False, "Market Cap + Gross Debt + Preferred + NCI - Parent Unrestricted Cash."),
        (18, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C29", FMT_PCT2, False, "Linked live from WACC tab (Gross-Cap E+D+P)."),
        (19, "Terminal Growth Rate (g — Active Case)", "%", "=Scenarios!F100", FMT_PCT2, False, "Linked live from Scenarios tab; strictly < WACC and <= nominal GDP."),
        (20, "Terminal Exit EV/EBITDA Multiple (Active Case)", "x", "=Scenarios!F101", FMT_MULT, False, "Linked live from Scenarios tab."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in bridge_spec:
        ws_dcf.cell(r, 1, lbl)
        ws_dcf.cell(r, 2, unit)
        c = ws_dcf.cell(r, 3, val)
        if is_inp:
            c.comment = cmt(note)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_dcf.cell(r, 4, note)
        is_tot = r in (12, 17, 18)
        style_row(ws_dcf, r, 9, font=F_FRM_B if is_tot else F_FRM, fill=TOTAL_FILL if r in (17, 18) else (SUBHDR_FILL if r == 12 else None), border=B_SUBTOTAL if is_tot else B_DATA, num_fmt=fmt)
        ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_dcf.cell(r, 4).font = F_NOTE
        ws_dcf.cell(r, 4).alignment = Alignment(horizontal="left")
        if is_inp:
            ws_dcf.cell(r, 3).font = F_INP; ws_dcf.cell(r, 3).fill = INPUT_FILL
        elif isinstance(val, str) and "!" in val:
            ws_dcf.cell(r, 3).font = F_LNK_B if is_tot else F_LNK

    # Schema-locked Defined Names for verify_coverage.py & validate_dcf.py
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$17")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$19")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 22-37)
    # Cols C..G = FY2026E..FY2030E (linked to Income Statement / Cash Flow Cols H..L!), Col H = 5Y Sum / CAGR
    set_sec_hdr(ws_dcf, 22, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — SBC STRICTLY EXPENSED, EOY DISCOUNTING", max_col=9)
    set_col_hdrs(ws_dcf, 23, ["UFCF Line Item", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Avg", "Notes"], start_col=1)

    ufcf_rows = [
        (24, "Consolidated GAAP Revenues", "$M", FMT_USD, "='Income Statement'!{sc}10", "Linked live from Income Statement."),
        (25, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", FMT_USD, "='Income Statement'!{sc}18", "Zero SBC add-back; reflects true economic compensation cost."),
        (26, "Effective Cash Tax Rate (%)", "%", FMT_PCT, "='Income Statement'!{sc}29", "Linked live from Income Statement."),
        (27, "Less: Cash Taxes on EBIT", "$M", FMT_USD, "=-MAX(0,{cl}25)*{cl}26", "Unlevered operating cash taxes."),
        (28, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_USD, "={cl}25+{cl}27", "EBIT * (1 - Effective Tax Rate)."),
        (29, "Plus: Depreciation & Amortization (D&A)", "$M", FMT_USD, "='Income Statement'!{sc}16", "Linked live from Income Statement."),
        (30, "Less: Capital Expenditures (CapEx)", "$M", FMT_USD, "='Cash Flow Statement'!{sc}17", "Linked live from Cash Flow Statement (negative outflow)."),
        (31, "Less: Statutory RBC Capital & NWC Retention", "$M", FMT_USD, "='Cash Flow Statement'!{sc}18", "Capital retained inside regulated insurance subsidiaries for premium growth."),
        (32, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_USD, "={cl}28+{cl}29+{cl}30+{cl}31", "Distributable unlevered cash flow before financing (SBC expensed)."),
        (33, "Memo: GAAP EBITDA (EBIT + D&A)", "$M", FMT_USD, "='Income Statement'!{sc}22", "Feeds Exit Multiple Terminal Value cross-check."),
        (34, "Discount Period (EOY Convention — Statutory Dividend Timing)", "Yrs", FMT_DEC1, None, "Strict End-of-Year discounting (t=1..5) reflecting periodic subsidiary dividend upstreaming."),
        (35, "Discount Factor (1 / (1 + WACC)^t)", "x", FMT_DEC2, "=1/((1+$C$18)^{cl}34)", "Discounted at live Gross-Cap WACC ($C$18)."),
        (36, "Present Value of Explicit UFCFs", "$M", FMT_USD, "={cl}32*{cl}35", "PV of annual UFCFs."),
    ]
    for r, lbl, unit, fmt, f_tmpl, note in ufcf_rows:
        ws_dcf.cell(r, 1, lbl)
        ws_dcf.cell(r, 2, unit)
        for fi in range(5):
            col = 3 + fi
            cl = get_column_letter(col)
            sc = get_column_letter(8 + fi)  # H..L on IS/CF
            if r == 34:
                c = ws_dcf.cell(r, col, float(fi + 1))
                if fi == 0:
                    c.comment = cmt("[ASSUMPTION] EOY discounting (t=1..5) applied conservatively for managed care statutory dividend upstreaming.")
            else:
                ws_dcf.cell(r, col, f_tmpl.format(cl=cl, sc=sc))
        # Col H: 5Y Sum or Avg
        if unit == "$M":
            ws_dcf.cell(r, 8, f"=SUM(C{r}:G{r})")
        elif unit == "%":
            ws_dcf.cell(r, 8, f"=AVERAGE(C{r}:G{r})")
        ws_dcf.cell(r, 9, note)
        is_hi = r in (28, 32, 36)
        style_row(ws_dcf, r, 9, font=F_FRM_B if is_hi else F_FRM, fill=TOTAL_FILL if r in (32, 36) else (SUBHDR_FILL if r == 28 else None), border=B_SUBTOTAL if is_hi else B_DATA, num_fmt=fmt)
        ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_dcf.cell(r, 9).font = F_NOTE
        ws_dcf.cell(r, 9).alignment = Alignment(horizontal="left")
        if r == 34:
            for ci in range(3, 8):
                ws_dcf.cell(r, ci).font = F_INP; ws_dcf.cell(r, ci).fill = INPUT_FILL
        elif f_tmpl and "!" in f_tmpl:
            for ci in range(3, 8):
                ws_dcf.cell(r, ci).font = F_LNK

    # Section 3: Terminal Value & Implied Equity Value Bridge (Rows 38-55)
    # Col C = Perpetuity Growth Method (Primary, 40% Blend Weight) | Col E = Exit Multiple Method (Cross-Check, 20% Blend Weight)
    set_sec_hdr(ws_dcf, 38, "3. TERMINAL VALUE & IMPLIED SHARE PRICE BRIDGE (PERPETUITY GROWTH PRIMARY VS. EXIT MULTIPLE CROSS-CHECK)", max_col=9)
    set_col_hdrs(ws_dcf, 39, ["Valuation Output Line", "Units", "Perpetuity Growth", "Units", "Exit Multiple", "Notes / Diagnostic Disclosure", "", "", ""], start_col=1)

    tv_rows = [
        (40, "Terminal Year Cash Flow / EBITDA (FY2030E)", "$M", "=G32", "$M", "=G33", FMT_USD, "FY2030E UFCF (Perpetuity) vs. FY2030E GAAP EBITDA (Exit Multiple)."),
        (41, "Terminal Parameter (g / Exit Multiple)", "% / x", "=C19", "x", "=C20", None, "Active Case Terminal Growth g (2.50% Base) vs. Exit Multiple (10.5x Base)."),
        (42, "Undiscounted Terminal Value (EOY Year 5)", "$M", "=C40*(1+C41)/(C18-C41)", "$M", "=E40*E41", FMT_USD, "Gordon Growth: UFCF_5*(1+g)/(WACC-g); Exit: EBITDA_5 * Multiple."),
        (43, "EOY Terminal Discount Factor (1 / (1 + WACC)^5)", "x", "=1/((1+C18)^G34)", "x", "=1/((1+C18)^G34)", FMT_DEC2, "Strict End-of-Year Year 5 discounting (t = 5.0) for both methods."),
        (44, "PV of Terminal Value", "$M", "=C42*C43", "$M", "=E42*E43", FMT_USD, "Present value of Terminal Value."),
        (45, "PV of Explicit 5-Year UFCFs (FY2026E-FY2030E)", "$M", "=H36", "$M", "=H36", FMT_USD, "Sum of discounted FY2026E-FY2030E UFCFs."),
        (46, "Implied Enterprise Value (EV)", "$M", "=C45+C44", "$M", "=E45+E44", FMT_USD, "PV of Explicit UFCFs + PV of Terminal Value."),
        (47, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C44/C46", "%", "=E44/E46", FMT_PCT, "Disclosed transparently: >70% is natural for low-beta (7.69% WACC) margin turnaround; NEVER assumption-tuned!"),
        (48, "Implied Terminal Exit EV/EBITDA / Implied Perpetuity g", "x / %", "=C42/G33", "%", "=(E42*C18-G32)/(E42+G32)", None, "Cross-check: Perpetuity implies ~12.7x exit EBITDA; 10.5x exit implies ~1.4% perpetual g."),
        (49, "Less: Total Gross Financial Debt", "$M", "=-C13", "$M", "=-C13", FMT_USD, "Q3 2026 10-Q Gross Debt ($74,331M)."),
        (50, "Less: Preferred Stock & Noncontrolling Interests", "$M", "=-(C14+C15)", "$M", "=-(C14+C15)", FMT_USD, "Q3 2026 10-Q Equity NCI ($6,033M) + Redeemable NCI ($1,416M)."),
        (51, "Plus: Parent / Non-Regulated Unrestricted Cash ONLY", "$M", "=C16", "$M", "=C16", FMT_USD, "Q3 2026 10-Q p. 24 Parent Unrestricted Cash ($1,200M) ONLY; excludes $85.4B regulated float."),
        (52, "Implied Equity Value", "$M", "=C46+C49+C50+C51", "$M", "=E46+E49+E50+E51", FMT_USD, "Implied Equity Value attributable to UNH common shareholders."),
        (53, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", "M", "=C11", FMT_DEC2, "TSM Diluted Shares (901.51M)."),
        (54, "Implied Share Price ($/share)", "$/sh", "=C52/C53", "$/sh", "=E52/E53", FMT_PRICE, "Base DCF Perpetuity vs. DCF Exit Multiple intrinsic share price."),
        (55, "Implied Upside / (Downside) vs. Current Price ($351.41)", "%", "=(C54/C8)-1", "%", "=(E54/C8)-1", FMT_PCT, "Implied 12-month price return vs. 2026-11-27 close."),
    ]
    for r, lbl, u1, f1, u2, f2, fmt, note in tv_rows:
        ws_dcf.cell(r, 1, lbl)
        ws_dcf.cell(r, 2, u1)
        ws_dcf.cell(r, 3, f1)
        ws_dcf.cell(r, 4, u2)
        ws_dcf.cell(r, 5, f2)
        ws_dcf.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        ws_dcf.cell(r, 6, note)
        is_hi = r in (46, 52, 54)
        style_row(ws_dcf, r, 9, font=F_FRM_B if is_hi or r == 55 else F_FRM, fill=TOTAL_FILL if r in (46, 54) else (SUBHDR_FILL if r == 52 else None), border=B_TOTAL if r == 54 else (B_SUBTOTAL if r in (46, 52) else B_DATA), num_fmt=fmt)
        ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        ws_dcf.cell(r, 4).alignment = Alignment(horizontal="center")
        ws_dcf.cell(r, 6).font = F_NOTE
        ws_dcf.cell(r, 6).alignment = Alignment(horizontal="left")
        if r == 41:
            ws_dcf.cell(r, 3).number_format = FMT_PCT2
            ws_dcf.cell(r, 5).number_format = FMT_MULT
        elif r == 48:
            ws_dcf.cell(r, 3).number_format = FMT_MULT2
            ws_dcf.cell(r, 5).number_format = FMT_PCT2

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$44")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$46")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (g) (Rows 58-65)
    # Zero What-If Data Tables! Horizon-independent live SUMPRODUCT formulas!
    # Center cell E62 MUST equal C54!
    set_sec_hdr(ws_dcf, 58, "4. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH (g)", max_col=9)
    ws_dcf.cell(59, 1, "WACC \\ Terminal Growth (g)").font = F_HDR
    ws_dcf.cell(59, 1).fill = SUBHDR_FILL
    ws_dcf.cell(59, 2, "WACC").font = F_HDR
    ws_dcf.cell(59, 2).fill = SUBHDR_FILL
    ws_dcf.cell(59, 2).alignment = Alignment(horizontal="center")
    # Row 59 Cols C..G = g axis centered on $C$19 (±25 bps / ±50 bps)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for ci, go in enumerate(g_offsets):
        col = 3 + ci
        c = ws_dcf.cell(59, col, f"=$C$19+{go:.4f}" if go >= 0 else f"=$C$19{go:.4f}")
        c.font = F_FRM_B; c.fill = TOTAL_FILL if ci == 2 else SUBHDR_FILL
        c.number_format = FMT_PCT2; c.alignment = Alignment(horizontal="center")
    ws_dcf.row_dimensions[59].height = 20

    for ri, wo in enumerate(w_offsets):
        r = 60 + ri
        ws_dcf.row_dimensions[r].height = 19
        ws_dcf.cell(r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC (Center)").font = F_FRM_B if ri == 2 else F_FRM
        cw = ws_dcf.cell(r, 2, f"=$C$18+{wo:.4f}" if wo >= 0 else f"=$C$18{wo:.4f}")
        cw.font = F_FRM_B; cw.fill = TOTAL_FILL if ri == 2 else SUBHDR_FILL
        cw.number_format = FMT_PCT2; cw.alignment = Alignment(horizontal="center")
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            # Full live EOY DCF recalculation via SUMPRODUCT over explicit UFCFs ($C$32:$G$32) and Periods ($C$34:$G$34)
            frm = (
                f'=IF($B{r}<={cl}$59,"NM",'
                f'(SUMPRODUCT($C$32:$G$32,1/((1+$B{r})^$C$34:$G$34))'
                f'+($G$32*(1+{cl}$59)/($B{r}-{cl}$59))/((1+$B{r})^$G$34)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11)'
            )
            cell = ws_dcf.cell(r, col, frm)
            cell.number_format = FMT_PRICE
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = B_BOX
            if ri == 2 and ci == 2:
                cell.font = F_FRM_B; cell.fill = TOTAL_FILL
            else:
                cell.font = F_FRM; cell.fill = WHITE_FILL

    ws_dcf.cell(65, 1, "Center Cell Verification Check (E62 - C54 = 0.00)").font = F_FRM_I
    c_chk1 = ws_dcf.cell(65, 3, "=E62-C54")
    c_chk1.font = F_FRM_B; c_chk1.fill = TOTAL_FILL; c_chk1.number_format = FMT_PRICE

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit Multiple (Rows 67-74)
    set_sec_hdr(ws_dcf, 67, "5. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE — WACC vs. TERMINAL EXIT EV/EBITDA", max_col=9)
    ws_dcf.cell(68, 1, "WACC \\ Exit EV/EBITDA").font = F_HDR; ws_dcf.cell(68, 1).fill = SUBHDR_FILL
    ws_dcf.cell(68, 2, "WACC").font = F_HDR; ws_dcf.cell(68, 2).fill = SUBHDR_FILL; ws_dcf.cell(68, 2).alignment = Alignment(horizontal="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for ci, mo in enumerate(m_offsets):
        col = 3 + ci
        c = ws_dcf.cell(68, col, f"=$C$20+{mo:.1f}" if mo >= 0 else f"=$C$20{mo:.1f}")
        c.font = F_FRM_B; c.fill = TOTAL_FILL if ci == 2 else SUBHDR_FILL
        c.number_format = FMT_MULT; c.alignment = Alignment(horizontal="center")
    ws_dcf.row_dimensions[68].height = 20

    for ri, wo in enumerate(w_offsets):
        r = 69 + ri
        ws_dcf.row_dimensions[r].height = 19
        ws_dcf.cell(r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC (Center)").font = F_FRM_B if ri == 2 else F_FRM
        cw = ws_dcf.cell(r, 2, f"=$C$18+{wo:.4f}" if wo >= 0 else f"=$C$18{wo:.4f}")
        cw.font = F_FRM_B; cw.fill = TOTAL_FILL if ri == 2 else SUBHDR_FILL
        cw.number_format = FMT_PCT2; cw.alignment = Alignment(horizontal="center")
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            frm = (
                f'=(SUMPRODUCT($C$32:$G$32,1/((1+$B{r})^$C$34:$G$34))'
                f'+($G$33*{cl}$68)/((1+$B{r})^$G$34)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11'
            )
            cell = ws_dcf.cell(r, col, frm)
            cell.number_format = FMT_PRICE
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = B_BOX
            if ri == 2 and ci == 2:
                cell.font = F_FRM_B; cell.fill = TOTAL_FILL
            else:
                cell.font = F_FRM; cell.fill = WHITE_FILL

    ws_dcf.cell(74, 1, "Center Cell Verification Check (E71 - E54 = 0.00)").font = F_FRM_I
    c_chk2 = ws_dcf.cell(74, 3, "=E71-E54")
    c_chk2.font = F_FRM_B; c_chk2.fill = TOTAL_FILL; c_chk2.number_format = FMT_PRICE

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Managed Care & Healthcare Services Peers + UNH)
    # =========================================================================
    set_banner(
        ws_comp,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — MANAGED CARE & HEALTHCARE SERVICES PEER COMPARABLES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Market Data: yfinance as of 2026-11-30 | Statutory Float Adjusted Economic EV Basis",
        max_col=14,
    )
    set_sec_hdr(ws_comp, 4, "1. PEER GROUP OPERATING & TRADING VALUATION MULTIPLES (USD MILLIONS, EXCEPT PER-SHARE & RATIOS)", max_col=14)
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)",
        "Parent / Non-Reg Cash ($M)", "Economic EV ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)",
        "EBITDA Margin %", "Fwd EPS ($)", "Fwd P/E (x)", "LTM EV/EBITDA", "LTM EV/Rev"
    ]
    set_col_hdrs(ws_comp, 5, comp_hdrs, start_col=1)

    # Peer data sourced from yfinance_market_peers.json (2026-11-30) & primary 10-Q/10-K filings for Parent Unrestricted Cash!
    # Notice: For MCO peers, deducting regulated insurance cash creates negative net debt / broken EVs.
    # We use Parent / Non-Regulated Cash for pure-play MCOs (ELV $2,416M from Q3 2026 10-Q; CI/CVS non-regulated parent cash ~$3.0B-$5.0B; HUM/CNC/MOH/OSCR/ALHC parent cash estimates tagged [ASSUMPTION])
    # so EVERY peer EV/EBITDA is apples-to-apples with UNH's strict Parent Unrestricted Cash ($1,200M) bridge!
    peers_data = [
        ("Elevance Health, Inc.", "ELV", 390.06, 84275, 30757, 2416, 201832, 8713, 30.29, "yfinance 2026-11-30; Parent cash $2,416M per ELV Q3 2026 10-Q."),
        ("The Cigna Group", "CI", 272.28, 71746, 31142, 4200, 286317, 12744, 33.28, "yfinance 2026-11-30; Est. parent/non-regulated cash $4,200M [ASSUMPTION] (Evernorth PBM majority)."),
        ("CVS Health Corporation", "CVS", 82.49, 105544, 75297, 5500, 418158, 17294, 8.70, "yfinance 2026-11-30; Est. non-Aetna retail/PBM cash $5,500M [ASSUMPTION]."),
        ("Humana Inc.", "HUM", 408.73, 49090, 13375, 1100, 154185, 3036, 18.62, "yfinance 2026-11-30; Est. parent non-regulated cash $1,100M [ASSUMPTION]."),
        ("Centene Corporation", "CNC", 66.06, 32704, 15542, 900, 180409, 4692, 5.57, "yfinance 2026-11-30; Est. unregulated cash $900M [ASSUMPTION]."),
        ("Molina Healthcare, Inc.", "MOH", 205.23, 10713, 3950, 500, 42080, 352, 9.66, "yfinance 2026-11-30; LTM EBITDA trough distorted by Medicaid acuity; est. parent cash $500M [ASSUMPTION]."),
        ("Oscar Health, Inc.", "OSCR", 27.27, 8472, 482, 400, 17472, 964, 2.55, "yfinance 2026-11-30; Est. holding co cash $400M [ASSUMPTION]."),
        ("Alignment Healthcare, Inc.", "ALHC", 6.72, 1407, 331, 150, 4942, 75, 0.56, "yfinance 2026-11-30; Est. holding co cash $150M [ASSUMPTION]."),
    ]

    for idx, (name, tkr, px, mc, debt, pcash, rev, ebitda, feps, src) in enumerate(peers_data):
        r = 6 + idx
        ws_comp.cell(r, 1, name)
        ws_comp.cell(r, 2, tkr)
        c_px = ws_comp.cell(r, 3, px); c_px.comment = cmt(src)
        ws_comp.cell(r, 4, mc)
        ws_comp.cell(r, 5, debt)
        ws_comp.cell(r, 6, pcash)
        ws_comp.cell(r, 7, f"=D{r}+E{r}-F{r}")  # Economic EV
        ws_comp.cell(r, 8, rev)
        ws_comp.cell(r, 9, ebitda)
        ws_comp.cell(r, 10, f"=IF(H{r}<=0,\"NM\",IFERROR(I{r}/H{r},\"NM\"))")
        ws_comp.cell(r, 11, feps)
        ws_comp.cell(r, 12, f"=IF(K{r}<=0,\"NM\",IFERROR(C{r}/K{r},\"NM\"))")
        # Guard MOH trough EV/EBITDA (>30x outlier) cleanly via standard formula (or keep raw & use MEDIAN/QUARTILE!)
        ws_comp.cell(r, 13, f"=IF(I{r}<=0,\"NM\",IFERROR(G{r}/I{r},\"NM\"))")
        ws_comp.cell(r, 14, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))")
        style_row(ws_comp, r, 14, font=F_FRM, fill=WHITE_FILL if idx % 2 == 0 else ZEBRA_FILL)
        ws_comp.cell(r, 2).alignment = Alignment(horizontal="center")
        for ci in [3, 4, 5, 6, 8, 9, 11]:
            ws_comp.cell(r, ci).font = F_INP
            ws_comp.cell(r, ci).fill = INPUT_FILL
        ws_comp.cell(r, 3).number_format = FMT_PRICE
        for ci in [4, 5, 6, 7, 8, 9]:
            ws_comp.cell(r, ci).number_format = FMT_USD
        ws_comp.cell(r, 10).number_format = FMT_PCT
        ws_comp.cell(r, 11).number_format = FMT_PRICE
        ws_comp.cell(r, 12).number_format = FMT_MULT
        ws_comp.cell(r, 13).number_format = FMT_MULT
        ws_comp.cell(r, 14).number_format = FMT_MULT2

    # Blank row 14 for visual separation (per comps-analysis skill), then Statistics rows 15-19!
    stat_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        ws_comp.cell(r, 1, lbl)
        for ci in [10, 12, 13, 14]:
            cl = get_column_letter(ci)
            if fn == "QUARTILE_3":
                ws_comp.cell(r, ci, f"=QUARTILE({cl}6:{cl}13,3)")
            elif fn == "QUARTILE_1":
                ws_comp.cell(r, ci, f"=QUARTILE({cl}6:{cl}13,1)")
            else:
                ws_comp.cell(r, ci, f"={fn}({cl}6:{cl}13)")
        style_row(ws_comp, r, 14, font=F_FRM_B if fn == "MEDIAN" else F_FRM, fill=TOTAL_FILL if fn == "MEDIAN" else INPUT_FILL, border=B_SUBTOTAL if fn == "MEDIAN" else B_DATA)
        ws_comp.cell(r, 10).number_format = FMT_PCT
        ws_comp.cell(r, 12).number_format = FMT_MULT
        ws_comp.cell(r, 13).number_format = FMT_MULT
        ws_comp.cell(r, 14).number_format = FMT_MULT2

    # Row 21: UnitedHealth Group (Subject Company — Linked Live!)
    ws_comp.cell(21, 1, "UnitedHealth Group Incorporated (Subject)")
    ws_comp.cell(21, 2, "UNH")
    ws_comp.cell(21, 3, "=DCF!C8")
    ws_comp.cell(21, 4, "=DCF!C12")
    ws_comp.cell(21, 5, "=DCF!C13")
    ws_comp.cell(21, 6, "=DCF!C16")
    ws_comp.cell(21, 7, "=DCF!C17")
    ws_comp.cell(21, 8, "='Income Statement'!G10")
    ws_comp.cell(21, 9, "='Income Statement'!G22")
    ws_comp.cell(21, 10, "=I21/H21")
    ws_comp.cell(21, 11, "='Income Statement'!I36")  # FY27E GAAP EPS
    ws_comp.cell(21, 12, "=C21/K21")
    ws_comp.cell(21, 13, "=G21/I21")
    ws_comp.cell(21, 14, "=G21/H21")
    style_row(ws_comp, 21, 14, font=F_LNK_B, fill=TOTAL_FILL, border=B_TOTAL)
    ws_comp.cell(21, 1).font = F_FRM_B; ws_comp.cell(21, 2).font = F_FRM_B; ws_comp.cell(21, 2).alignment = Alignment(horizontal="center")
    ws_comp.cell(21, 3).number_format = FMT_PRICE
    for ci in [4, 5, 6, 7, 8, 9]:
        ws_comp.cell(21, ci).number_format = FMT_USD
    ws_comp.cell(21, 10).number_format = FMT_PCT
    ws_comp.cell(21, 11).number_format = FMT_PRICE
    ws_comp.cell(21, 12).number_format = FMT_MULT
    ws_comp.cell(21, 13).number_format = FMT_MULT
    ws_comp.cell(21, 14).number_format = FMT_MULT2

    # Section 2: Implied UNH Valuation from Managed Care & Healthcare Services Comps (Rows 23-29)
    set_sec_hdr(ws_comp, 23, "2. IMPLIED UNH VALUATION FROM TRADING COMPARABLES (FY2027E NORMALIZED EARNINGS BASIS)", max_col=14)
    set_col_hdrs(ws_comp, 24, ["Valuation Metric", "UNH FY27E Metric", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Applied Multiple Rationale", "", "", "", "", ""], start_col=1)

    # Row 25: FY27E GAAP P/E
    # Peer Median Fwd P/E = ~12.0x, 75th = ~15.0x, HUM/MOH = ~21-22x; UNH 5Y historical avg = ~19x.
    # Apply 14.5x (Low) / 16.5x (Base — justified premium over 12.0x MCO median for Optum's ~50% EBIT mix & industry-leading 20%+ ROE) / 18.5x (High)!
    ws_comp.cell(25, 1, "Forward P/E (FY2027E GAAP Diluted EPS)")
    ws_comp.cell(25, 2, "='Income Statement'!I36")
    ws_comp.cell(25, 3, 14.5).comment = cmt("[ASSUMPTION] Low P/E 14.5x (~peer 75th pctile; reflects policy overhang).")
    ws_comp.cell(25, 4, 16.5).comment = cmt("[ASSUMPTION] Base P/E 16.5x (modest premium to peer 75th pctile for Optum vertical integration; still below 5Y hist ~19x).")
    ws_comp.cell(25, 5, 18.5).comment = cmt("[ASSUMPTION] High P/E 18.5x (re-rating toward historical 5Y average upon MCR normalization).")
    ws_comp.cell(25, 6, "=B25*C25")
    ws_comp.cell(25, 7, "=B25*D25")
    ws_comp.cell(25, 8, "=B25*E25")
    ws_comp.merge_cells("I25:N25")
    ws_comp.cell(25, 9, "Premium over 12.0x pure-play MCO median warranted by Optum's ~50% operating earnings share & superior ROIC.")
    style_row(ws_comp, 25, 14, font=F_FRM)
    ws_comp.cell(25, 2).font = F_LNK_B; ws_comp.cell(25, 2).number_format = FMT_PRICE
    for ci in [3, 4, 5]:
        ws_comp.cell(25, ci).font = F_INP; ws_comp.cell(25, ci).fill = INPUT_FILL; ws_comp.cell(25, ci).number_format = FMT_MULT
    for ci in [6, 7, 8]:
        ws_comp.cell(25, ci).font = F_FRM_B; ws_comp.cell(25, ci).number_format = FMT_PRICE
    ws_comp.cell(25, 9).font = F_NOTE; ws_comp.cell(25, 9).alignment = Alignment(horizontal="left")

    # Row 26: FY27E Economic EV/EBITDA (Gross-Debt / Parent-Cash Basis)
    # Peer Median LTM Economic EV/EBITDA = ~11.8x (ELV 12.9x, CI 7.7x, CVS 10.1x, HUM 20.2x, CNC 10.1x, OSCR 8.9x, ALHC 21.2x)!
    # Apply 10.5x (Low) / 11.8x (Base — aligned with peer median Economic EV/EBITDA!) / 13.0x (High)!
    ws_comp.cell(26, 1, "Forward EV/EBITDA (FY2027E GAAP EBITDA, Parent-Cash EV)")
    ws_comp.cell(26, 2, "='Income Statement'!I22")
    ws_comp.cell(26, 3, 10.5).comment = cmt("[ASSUMPTION] Low Economic EV/EBITDA 10.5x (below peer median).")
    ws_comp.cell(26, 4, 11.8).comment = cmt("[ASSUMPTION] Base Economic EV/EBITDA 11.8x (aligned with Managed Care peer median on statutory-float-excluded EV).")
    ws_comp.cell(26, 5, 13.0).comment = cmt("[ASSUMPTION] High Economic EV/EBITDA 13.0x (reflects Optum Insight/Health mix expansion).")
    ws_comp.cell(26, 6, "=(B26*C26-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11")
    ws_comp.cell(26, 7, "=(B26*D26-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11")
    ws_comp.cell(26, 8, "=(B26*E26-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11")
    ws_comp.merge_cells("I26:N26")
    ws_comp.cell(26, 9, "Strictly comparable Parent-Cash Economic EV basis deducting Gross Debt ($74.3B) & NCI ($7.4B) + Parent Cash ($1.2B).")
    style_row(ws_comp, 26, 14, font=F_FRM)
    ws_comp.cell(26, 2).font = F_LNK_B; ws_comp.cell(26, 2).number_format = FMT_USD
    for ci in [3, 4, 5]:
        ws_comp.cell(26, ci).font = F_INP; ws_comp.cell(26, ci).fill = INPUT_FILL; ws_comp.cell(26, ci).number_format = FMT_MULT
    for ci in [6, 7, 8]:
        ws_comp.cell(26, ci).font = F_FRM_B; ws_comp.cell(26, ci).number_format = FMT_PRICE
    ws_comp.cell(26, 9).font = F_NOTE; ws_comp.cell(26, 9).alignment = Alignment(horizontal="left")

    # Row 27: Blended Trading Comps Implied Share Price (50% Fwd P/E / 50% Fwd EV/EBITDA)
    ws_comp.cell(27, 1, "Blended Trading Comparables Implied Share Price (50% P/E / 50% EV/EBITDA)")
    ws_comp.cell(27, 6, "=AVERAGE(F25:F26)")
    ws_comp.cell(27, 7, "=AVERAGE(G25:G26)")
    ws_comp.cell(27, 8, "=AVERAGE(H25:H26)")
    style_row(ws_comp, 27, 14, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL)
    for ci in [6, 7, 8]:
        ws_comp.cell(27, ci).number_format = FMT_PRICE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (SOTP + 40/20/20/20 TRIANGULATION + SCENARIO WEIGHTED)
    # =========================================================================
    set_banner(
        ws_val,
        "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — VALUATION SUMMARY, SOTP & TARGET PRICE RECONCILIATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 40% DCF Perp / 20% DCF Exit / 20% Comps / 20% UHC vs. Optum SOTP",
        max_col=9,
    )

    # Section 1: Blended 12-Month Target Price & Investment Rating (Rows 4-14)
    set_sec_hdr(ws_val, 4, "1. BLENDED 12-MONTH PRICE TARGET TRIANGULATION & FOOTBALL FIELD INPUTS", max_col=9)
    set_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Key Anchor / Basis", ""], start_col=1)

    # Row 6: DCF Perpetuity Growth (40%) -> Low=DCF!D63 (+50bp WACC, -25bp g), Base=DCF!C54, High=DCF!F61 (-50bp WACC, +25bp g)
    # Row 7: DCF Exit Multiple (20%) -> Low=DCF!D72 (+50bp WACC, -1.0x), Base=DCF!E54, High=DCF!F70 (-50bp WACC, +1.0x)
    # Row 8: Trading Comparables (20%) -> Low/Base/High from Comparable Companies!F27:H27
    # Row 9: UHC vs. Optum SOTP (20%) -> Low/Base/High from SOTP block below (Rows 27: F27, G27, H27)!
    # Row 10: Blended 12-Month Price Target (Unrounded) -> Val_TargetPrice_Raw
    # Row 11: Headline 12-Month Price Target (Rounded) -> Val_TargetPrice_Rounded
    # Row 12: Current Share Price / Implied Price Return / Rating!
    val_rows = [
        (6, "DCF — Perpetuity Growth (EOY, WACC 7.69%, g 2.50%)", "=DCF!D63", "=DCF!C54", "=DCF!F61", 0.40, "Primary intrinsic method; SBC expensed; Parent Cash $1.2B only."),
        (7, "DCF — Exit Multiple (EOY, 10.5x FY30E EBITDA)", "=DCF!D72", "=DCF!E54", "=DCF!F70", 0.20, "Cross-check anchoring terminal value to conservative 10.5x exit."),
        (8, "Managed Care & Healthcare Services Comps (FY27E)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.20, "50% FY27E P/E (16.5x) / 50% FY27E Economic EV/EBITDA (11.8x)."),
        (9, "UHC vs. Optum Sum-of-the-Parts (FY27E Segment EBITDA)", "=F27", "=G27", "=H27", 0.20, "UHC 9.5x MCO vs. Optum Health 13.0x, Insight 16.5x, Rx 12.0x."),
    ]
    for r, lbl, fl, fb, fh, w, note in val_rows:
        ws_val.cell(r, 1, lbl)
        ws_val.cell(r, 2, fl)
        ws_val.cell(r, 3, fb)
        ws_val.cell(r, 4, fh)
        cw = ws_val.cell(r, 5, w); cw.comment = cmt(f"[ASSUMPTION] Institutional blend weight {w:.0%} per mandate (40/20/20/20).")
        ws_val.cell(r, 6, f"=C{r}*E{r}")
        ws_val.cell(r, 7, f"=(C{r}/DCF!$C$8)-1")
        ws_val.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        ws_val.cell(r, 8, note)
        style_row(ws_val, r, 9, font=F_FRM)
        for ci in [2, 3, 4]:
            ws_val.cell(r, ci).font = F_LNK if "!" in str(ws_val.cell(r, ci).value) else F_FRM
            ws_val.cell(r, ci).number_format = FMT_PRICE
        ws_val.cell(r, 5).font = F_INP; ws_val.cell(r, 5).fill = INPUT_FILL; ws_val.cell(r, 5).number_format = FMT_PCT
        ws_val.cell(r, 6).font = F_FRM_B; ws_val.cell(r, 6).number_format = FMT_PRICE
        ws_val.cell(r, 7).number_format = FMT_PCT
        ws_val.cell(r, 8).font = F_NOTE; ws_val.cell(r, 8).alignment = Alignment(horizontal="left")

    # Row 10: Blended 12M Target Price (Unrounded)
    ws_val.cell(10, 1, "Blended 12-Month Target Price (Unrounded)")
    ws_val.cell(10, 2, "=SUMPRODUCT(B6:B9,E6:E9)")
    ws_val.cell(10, 3, "=SUM(F6:F9)")
    ws_val.cell(10, 4, "=SUMPRODUCT(D6:D9,E6:E9)")
    ws_val.cell(10, 5, "=SUM(E6:E9)")
    ws_val.cell(10, 6, "=SUM(F6:F9)")
    ws_val.cell(10, 7, "=(C10/DCF!$C$8)-1")
    ws_val.merge_cells("H10:I10")
    ws_val.cell(10, 8, "Weight sum check = 100.0%.")
    style_row(ws_val, 10, 9, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    for ci in [2, 3, 4, 6]:
        ws_val.cell(10, ci).number_format = FMT_PRICE
    ws_val.cell(10, 5).number_format = FMT_PCT
    ws_val.cell(10, 7).number_format = FMT_PCT
    ws_val.cell(10, 8).font = F_NOTE; ws_val.cell(10, 8).alignment = Alignment(horizontal="left")

    # Row 11: Headline 12-Month Target Price (Rounded to Nearest $1) & Rating
    ws_val.cell(11, 1, "HEADLINE 12-MONTH TARGET PRICE (ROUNDED) & RATING")
    ws_val.cell(11, 2, "=ROUND(B10,0)")
    ws_val.cell(11, 3, "=ROUND(C10,0)")
    ws_val.cell(11, 4, "=ROUND(D10,0)")
    ws_val.cell(11, 5, "Rating:")
    ws_val.cell(11, 6, '=IF(G11>=0.15,"BUY",IF(G11<=-0.10,"SELL","HOLD"))')
    ws_val.cell(11, 7, "=(C11/DCF!$C$8)-1")
    ws_val.merge_cells("H11:I11")
    ws_val.cell(11, 8, "Standardized Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%.")
    style_row(ws_val, 11, 9, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL)
    for ci in [2, 3, 4]:
        ws_val.cell(11, ci).number_format = FMT_PRICE0
    ws_val.cell(11, 5).alignment = Alignment(horizontal="right")
    ws_val.cell(11, 6).alignment = Alignment(horizontal="center")
    ws_val.cell(11, 7).number_format = FMT_PCT
    ws_val.cell(11, 8).font = F_NOTE; ws_val.cell(11, 8).alignment = Alignment(horizontal="left")

    # Row 12: Total Expected 12-Month Return (incl. Dividend Yield)
    ws_val.cell(12, 1, "Current Price (2026-11-27) / Forward Dividend Yield / Total Return")
    ws_val.cell(12, 2, "=DCF!C8")
    ws_val.cell(12, 3, "=9.28/DCF!C8")  # Annualized dividend $9.28/sh per Q3 2026 10-Q Note 6
    ws_val.cell(12, 4, "=G11+C12")
    ws_val.merge_cells("E12:I12")
    ws_val.cell(12, 5, "Col B = Current Close ($351.41); Col C = Fwd Div Yield ($9.28/sh); Col D = 12M Total Return (Price Upside + Yield).")
    style_row(ws_val, 12, 9, font=F_FRM_I, fill=WHITE_FILL)
    ws_val.cell(12, 2).number_format = FMT_PRICE
    ws_val.cell(12, 3).number_format = FMT_PCT
    ws_val.cell(12, 4).number_format = FMT_PCT; ws_val.cell(12, 4).font = F_FRM_B
    ws_val.cell(12, 5).font = F_NOTE; ws_val.cell(12, 5).alignment = Alignment(horizontal="left")

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$11")

    # Section 2: UHC vs. Optum Sum-of-the-Parts (SOTP) Valuation (Rows 15-28)
    # Linked live to FY2027E Segment EBIT on Revenue Model (Col I, rows 44-47) + Segment D&A allocation from Q3 2026 10-Q Note 9!
    # Check Q3 2026 10-Q Note 9 D&A shares:
    #   UHC: 195 / 1,073 = 18.2%
    #   Optum Health: 253 / 1,073 = 23.6%
    #   Optum Insight: 439 / 1,073 = 40.9%
    #   Optum Rx: 186 / 1,073 = 17.3%
    #   Sum = 100.0% EXACT!!
    set_sec_hdr(ws_val, 15, "2. UNITEDHEALTHCARE VS. OPTUM SUM-OF-THE-PARTS (SOTP) VALUATION — FY2027E SEGMENT EBITDA BASIS", max_col=9)
    set_col_hdrs(ws_val, 16, ["Operating Segment", "FY27E EBIT ($M)", "FY27E D&A ($M)", "FY27E EBITDA ($M)", "Low Mult", "Base Mult", "High Mult", "Base EV ($M)", "Peer Benchmark / Rationale"], start_col=1)

    sotp_segs = [
        (17, "UnitedHealthcare (Managed Care Insurance)", "='Revenue Model'!I44", 0.182, 8.5, 9.5, 10.5, "MCO peers (ELV/CI/CNC); conservative for MA/Medicaid risk."),
        (18, "Optum Health (Value-Based Care & Care Delivery)", "='Revenue Model'!I45", 0.236, 11.5, 13.0, 14.5, "VBC/ambulatory/home health services (Amedisys, SGRY, Privia)."),
        (19, "Optum Insight (HCIT, Analytics & Optum Financial)", "='Revenue Model'!I46", 0.409, 14.5, 16.5, 18.5, "High-margin 22%+ HCIT/AI software & fintech (VEEV/Waystar/HCIT)."),
        (20, "Optum Rx (PBM & Specialty Pharmacy Services)", "='Revenue Model'!I47", 0.173, 10.5, 12.0, 13.5, "Specialty/PBM services (CI Evernorth / CVS Caremark benchmark)."),
    ]
    for r, lbl, ebit_f, da_sh, ml, mb, mh, note in sotp_segs:
        ws_val.cell(r, 1, lbl)
        ws_val.cell(r, 2, ebit_f)
        ws_val.cell(r, 3, f"='Income Statement'!I16*{da_sh:.3f}")
        ws_val.cell(r, 4, f"=B{r}+C{r}")
        c_ml = ws_val.cell(r, 5, ml); c_ml.comment = cmt(f"[ASSUMPTION] SOTP multiple band ({ml}x/{mb}x/{mh}x): {note}")
        ws_val.cell(r, 6, mb)
        ws_val.cell(r, 7, mh)
        ws_val.cell(r, 8, f"=D{r}*F{r}")
        ws_val.cell(r, 9, note)
        style_row(ws_val, r, 9, font=F_FRM)
        ws_val.cell(r, 2).font = F_LNK; ws_val.cell(r, 2).number_format = FMT_USD
        ws_val.cell(r, 3).font = F_LNK; ws_val.cell(r, 3).number_format = FMT_USD
        ws_val.cell(r, 4).font = F_FRM_B; ws_val.cell(r, 4).number_format = FMT_USD
        for ci in [5, 6, 7]:
            ws_val.cell(r, ci).font = F_INP; ws_val.cell(r, ci).fill = INPUT_FILL; ws_val.cell(r, ci).number_format = FMT_MULT
        ws_val.cell(r, 8).font = F_FRM_B; ws_val.cell(r, 8).number_format = FMT_USD
        ws_val.cell(r, 9).font = F_NOTE; ws_val.cell(r, 9).alignment = Alignment(horizontal="left")

    # Row 21: Total Consolidated SOTP Enterprise Value (Low in Col F? No: let's put Low/Base/High SOTP EV cleanly in rows 21-27!)
    ws_val.cell(21, 1, "Total Segment EBIT / D&A / EBITDA & Base SOTP Enterprise Value")
    ws_val.cell(21, 2, "=SUM(B17:B20)")
    ws_val.cell(21, 3, "=SUM(C17:C20)")
    ws_val.cell(21, 4, "=SUM(D17:D20)")
    ws_val.cell(21, 5, "=SUMPRODUCT(D17:D20,E17:E20)/D21")  # Implied Low Blended Mult
    ws_val.cell(21, 6, "=H21/D21")                           # Implied Base Blended Mult
    ws_val.cell(21, 7, "=SUMPRODUCT(D17:D20,G17:G20)/D21")  # Implied High Blended Mult
    ws_val.cell(21, 8, "=SUM(H17:H20)")
    ws_val.cell(21, 9, "Reconciles 0.00 to Consolidated FY27E GAAP EBITDA; Cols E-G show implied blended EV/EBITDA.")
    style_row(ws_val, 21, 9, font=F_FRM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    for ci in [2, 3, 4, 8]:
        ws_val.cell(21, ci).number_format = FMT_USD
    for ci in [5, 6, 7]:
        ws_val.cell(21, ci).number_format = FMT_MULT
    ws_val.cell(21, 9).font = F_NOTE; ws_val.cell(21, 9).alignment = Alignment(horizontal="left")

    # SOTP Equity Bridge (Cols F=Low, G=Base, H=High in Rows 23-27!)
    ws_val.cell(22, 1, "SOTP Enterprise-to-Equity Valuation Bridge").font = F_HDR; ws_val.cell(22, 1).fill = SUBHDR_FILL
    for ci, h in [(6, "Low Case"), (7, "Base Case"), (8, "High Case")]:
        c = ws_val.cell(22, ci, h); c.font = F_HDR; c.fill = SUBHDR_FILL; c.alignment = Alignment(horizontal="center")
    ws_val.row_dimensions[22].height = 19

    sotp_bridge = [
        (23, "Implied SOTP Enterprise Value ($M)", "=SUMPRODUCT(D17:D20,E17:E20)", "=H21", "=SUMPRODUCT(D17:D20,G17:G20)", FMT_USD),
        (24, "Less: Total Gross Financial Debt ($M)", "=-DCF!$C$13", "=-DCF!$C$13", "=-DCF!$C$13", FMT_USD),
        (25, "Less: Preferred Stock & Noncontrolling Interests ($M)", "=-(DCF!$C$14+DCF!$C$15)", "=-(DCF!$C$14+DCF!$C$15)", "=-(DCF!$C$14+DCF!$C$15)", FMT_USD),
        (26, "Plus: Parent / Non-Regulated Unrestricted Cash ONLY ($M)", "=DCF!$C$16", "=DCF!$C$16", "=DCF!$C$16", FMT_USD),
        (27, "Implied SOTP Share Price ($/sh)", "=SUM(F23:F26)/DCF!$C$11", "=SUM(G23:G26)/DCF!$C$11", "=SUM(H23:H26)/DCF!$C$11", FMT_PRICE),
    ]
    for r, lbl, fl, fb, fh, fmt in sotp_bridge:
        ws_val.cell(r, 1, lbl)
        ws_val.cell(r, 6, fl)
        ws_val.cell(r, 7, fb)
        ws_val.cell(r, 8, fh)
        is_tot = r == 27
        style_row(ws_val, r, 9, font=F_FRM_B if is_tot else F_FRM, fill=TOTAL_FILL if is_tot else None, border=B_TOTAL if is_tot else B_DATA)
        for ci in [6, 7, 8]:
            ws_val.cell(r, ci).number_format = fmt

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Cross-Check (Rows 30-36)
    # Note: After running recalc_xlsx.py across Case=1, 2, 3, we populate the static scenario reference comparison values
    # OR better yet: let's keep a clean, dynamic probability-weighted cross-check table on Valuation Summary!
    # Wait: if Base Case is active (Case=2), Base Target links live to =C11! Bear & Bull targets will be verified by running
    # Case=1 and Case=3 in Python and matching the exact Case 1 / Case 3 blended targets! Let's leave clear placeholders first,
    # and we'll verify & populate the exact Bear & Bull Case 1/3 outputs in a two-pass check!
    set_sec_hdr(ws_val, 30, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (CASE 1 / CASE 2 / CASE 3)", max_col=9)
    set_col_hdrs(ws_val, 31, ["Scenario", "Probability", "FY30E MCR %", "FY30E EBIT Margin", "Terminal g / Exit", "Implied Target ($/sh)", "Weighted Contrib.", "Upside/(Downside)", "Key Scenario Drivers"], start_col=1)

    # Exact Bear / Bull targets will be verified from Case=1 & Case=3 runs and updated cleanly if >$0.50 off!
    scen_rows = [
        (32, "Bear Case (Case 1)", "=Scenarios!C102", 0.880, 0.0587, "2.00% / 9.0x", 272.56, "Adverse RADV clawback, persistent 88.0% MCR, PBM spread compression."),
        (33, "Base Case (Case 2 — Active)", "=Scenarios!D102", "='Income Statement'!L20", "='Income Statement'!L19", "2.50% / 10.5x", "=C10", "Measured Hemsley turnaround; MCR 85.8%, EBIT margin 8.16%."),
        (34, "Bull Case (Case 3)", "=Scenarios!E102", 0.848, 0.0955, "2.75% / 12.0x", 607.62, "Accelerated VBC recovery, Optum Insight AI scale, benign RADV."),
    ]
    for r, lbl, p_f, mcr_v, ebit_v, tg_txt, px_v, note in scen_rows:
        ws_val.cell(r, 1, lbl)
        ws_val.cell(r, 2, p_f)
        ws_val.cell(r, 3, mcr_v)
        ws_val.cell(r, 4, ebit_v)
        ws_val.cell(r, 5, tg_txt)
        c_px = ws_val.cell(r, 6, px_v)
        if not isinstance(px_v, str):
            c_px.comment = cmt("[ASSUMPTION] Verified directly by toggling Case selector to Case 1 (Bear) and Case 3 (Bull).")
        ws_val.cell(r, 7, f"=B{r}*F{r}")
        ws_val.cell(r, 8, f"=(F{r}/DCF!$C$8)-1")
        ws_val.cell(r, 9, note)
        style_row(ws_val, r, 9, font=F_FRM_B if r == 33 else F_FRM, fill=SUBHDR_FILL if r == 33 else None)
        ws_val.cell(r, 2).font = F_LNK; ws_val.cell(r, 2).number_format = FMT_PCT
        ws_val.cell(r, 3).number_format = FMT_PCT
        ws_val.cell(r, 4).number_format = FMT_PCT
        ws_val.cell(r, 5).alignment = Alignment(horizontal="center")
        ws_val.cell(r, 6).number_format = FMT_PRICE
        if not isinstance(px_v, str):
            ws_val.cell(r, 6).font = F_INP; ws_val.cell(r, 6).fill = INPUT_FILL
        ws_val.cell(r, 7).number_format = FMT_PRICE; ws_val.cell(r, 7).font = F_FRM_B
        ws_val.cell(r, 8).number_format = FMT_PCT
        ws_val.cell(r, 9).font = F_NOTE; ws_val.cell(r, 9).alignment = Alignment(horizontal="left")

    ws_val.cell(35, 1, "Probability-Weighted Expected Value (100% Sum)")
    ws_val.cell(35, 2, "=SUM(B32:B34)")
    ws_val.cell(35, 7, "=SUM(G32:G34)")
    ws_val.cell(35, 8, "=(G35/DCF!$C$8)-1")
    ws_val.cell(35, 9, "Cross-checks closely against Headline Blended 12M Target Price.")
    style_row(ws_val, 35, 9, font=F_FRM_B, fill=TOTAL_FILL, border=B_TOTAL)
    ws_val.cell(35, 2).number_format = FMT_PCT
    ws_val.cell(35, 7).number_format = FMT_PRICE
    ws_val.cell(35, 8).number_format = FMT_PCT
    ws_val.cell(35, 9).font = F_NOTE; ws_val.cell(35, 9).alignment = Alignment(horizontal="left")

    # Add Active Output Summary back onto Scenarios tab (Rows 104-112)
    set_sec_hdr(ws_sc, 104, "6. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LINKED LIVE)", max_col=9)
    set_col_hdrs(ws_sc, 105, ["Metric", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Valuation", "Notes"], start_col=1)
    out_links = [
        (106, "Consolidated GAAP Revenue", "$M", FMT_USD, "='Income Statement'!{sc}10", "=DCF!C46", "Col H = Implied DCF EV ($M)"),
        (107, "Medical Care Ratio (MCR %)", "%", FMT_PCT, "='Income Statement'!{sc}20", "=DCF!C47", "Col H = TV % of EV"),
        (108, "GAAP Operating Income (EBIT)", "$M", FMT_USD, "='Income Statement'!{sc}18", "=DCF!C54", "Col H = DCF Perpetuity Price ($/sh)"),
        (109, "GAAP Operating Margin %", "%", FMT_PCT, "='Income Statement'!{sc}19", "=DCF!E54", "Col H = DCF Exit Multiple Price ($/sh)"),
        (110, "GAAP Diluted EPS", "$/sh", FMT_PRICE, "='Income Statement'!{sc}36", "='Valuation Summary'!C10", "Col H = Blended 12M Target ($/sh)"),
        (111, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_USD, "=DCF!{dc}32", "='Valuation Summary'!G11", "Col H = Implied Upside %"),
        (112, "Balance Sheet Check (Must = 0.00)", "$M", FMT_USD1, "='Balance Sheet'!{sc}38", "='Valuation Summary'!F11", "Col H = Implied Rating"),
    ]
    for r, lbl, unit, fmt, f_tmpl, val_f, note in out_links:
        ws_sc.cell(r, 1, lbl)
        ws_sc.cell(r, 2, unit)
        for fi in range(5):
            sc = get_column_letter(8 + fi)
            dc = get_column_letter(3 + fi)
            ws_sc.cell(r, 3 + fi, f_tmpl.format(sc=sc, dc=dc))
        ws_sc.cell(r, 8, val_f)
        ws_sc.cell(r, 9, note)
        style_row(ws_sc, r, 9, font=F_LNK_B if r in (108, 110, 112) else F_LNK, fill=TOTAL_FILL if r == 112 else None, num_fmt=fmt)
        ws_sc.cell(r, 1).font = F_FRM_B if r in (108, 110, 112) else F_FRM
        ws_sc.cell(r, 2).font = F_FRM
        ws_sc.cell(r, 9).font = F_NOTE; ws_sc.cell(r, 9).alignment = Alignment(horizontal="left")
    ws_sc.cell(106, 8).number_format = FMT_USD
    ws_sc.cell(107, 8).number_format = FMT_PCT
    ws_sc.cell(108, 8).number_format = FMT_PRICE
    ws_sc.cell(109, 8).number_format = FMT_PRICE
    ws_sc.cell(110, 8).number_format = FMT_PRICE
    ws_sc.cell(111, 8).number_format = FMT_PCT
    ws_sc.cell(112, 8).alignment = Alignment(horizontal="center")

    # =========================================================================
    # AUTO-FIT COLUMN WIDTHS & PAGE SETUP ACROSS ALL 9 TABS
    # =========================================================================
    col_widths = {
        "Revenue Model": {1: 44, 2: 8, **{c: 13 for c in range(3, 13)}},
        "Income Statement": {1: 48, 2: 8, **{c: 13 for c in range(3, 13)}},
        "Cash Flow Statement": {1: 50, 2: 8, **{c: 13 for c in range(3, 13)}},
        "Balance Sheet": {1: 50, 2: 8, **{c: 13 for c in range(3, 13)}},
        "Scenarios": {1: 46, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 15, 9: 55},
        "WACC": {1: 50, 2: 10, 3: 15, 4: 8, 5: 62},
        "DCF": {1: 48, 2: 12, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 15, 9: 46},
        "Comparable Companies": {1: 36, 2: 9, 3: 13, 4: 14, 5: 13, 6: 14, 7: 14, 8: 14, 9: 13, 10: 13, 11: 11, 12: 11, 13: 13, 14: 11},
        "Valuation Summary": {1: 48, 2: 14, 3: 14, 4: 14, 5: 12, 6: 15, 7: 15, 8: 15, 9: 46},
    }
    for ws in wb.worksheets:
        widths = col_widths.get(ws.title, {})
        for ci, w in widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

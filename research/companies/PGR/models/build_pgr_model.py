#!/usr/bin/env python3
"""
Institutional 9-Tab P&C Insurance Financial & Valuation Model Generator
Company: The Progressive Corporation (NYSE: PGR)
As-of Date: 2026-11-28
Tabs:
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

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/PGR/models/PGR_Financial_Model_2026-11-28.xlsx")
PEER_JSON = Path("research/companies/PGR/data/peer_market_data.json")

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
ZEBRA_FILL = PatternFill("solid", fgColor="F9FAFC")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_CALC = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_CALC_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_CALC_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Formats
FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_D = "$#,##0.00;($#,##0.00);\"-\""
FMT_CURR_M = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"

# Columns for 3-Statement Tabs:
# B = Line Item | C=FY22A | D=FY23A | E=FY24A | F=FY25A | G=LTM Q3'26A | H=FY26E | I=FY27E | J=FY28E | K=FY29E | L=FY30E | M=Notes/Source
PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
HIST_COLS = ["C", "D", "E", "F", "G"]
PROJ_COLS = ["H", "I", "J", "K", "L"]
ALL_COLS = HIST_COLS + PROJ_COLS

def add_comment(cell, text):
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 70
    cell.comment = c

def style_banner(ws, title, subtitle, max_col=13):
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 2, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_LEFT
    c2 = ws.cell(2, 2, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = NAVY_FILL
    c2.alignment = AL_LEFT
    for col in range(2, max_col + 1):
        ws.cell(1, col).fill = NAVY_FILL
        ws.cell(2, col).fill = NAVY_FILL
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18

def style_section(ws, row, label, max_col=13):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row, 2, label)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20

def style_col_headers(ws, row, headers, start_col=2):
    ws.row_dimensions[row].height = 24
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_CENTER if i > 0 else AL_LEFT
        c.border = B_HDR

def set_row_style(ws, row, col_range, font=F_CALC, fill=None, border=None, num_format=None, align=AL_RIGHT):
    for col in col_range:
        c = ws.cell(row, col)
        c.font = font
        if fill: c.fill = fill
        if border: c.border = border
        if num_format: c.number_format = num_format
        c.alignment = align

def put_input(ws, coord, val, fmt=FMT_CURR, comment=None, bold=False):
    c = ws[coord]
    c.value = val
    c.font = F_INPUT_B if bold else F_INPUT
    c.fill = INPUT_FILL
    c.number_format = fmt
    c.alignment = AL_RIGHT
    c.border = B_CELL
    if comment: add_comment(c, comment)
    return c

def put_calc(ws, coord, formula, fmt=FMT_CURR, bold=False, fill=None, border=B_CELL, italic=False):
    c = ws[coord]
    c.value = formula
    c.font = F_CALC_B if bold else (F_CALC_I if italic else F_CALC)
    if fill: c.fill = fill
    c.number_format = fmt
    c.alignment = AL_RIGHT
    if border: c.border = border
    return c

def put_link(ws, coord, formula, fmt=FMT_CURR, bold=False, fill=None, border=B_CELL, italic=False):
    c = ws[coord]
    c.value = formula
    c.font = Font(name=FONT_FAMILY, size=10, bold=bold, italic=italic, color="008000")
    if fill: c.fill = fill
    c.number_format = fmt
    c.alignment = AL_RIGHT
    if border: c.border = border
    return c

def set_label(ws, row, text, bold=False, italic=False, fill=None, border=None, indent=0):
    c = ws.cell(row, 2, ("  " * indent) + text)
    c.font = F_CALC_B if bold else (F_CALC_I if italic else F_CALC)
    if fill: c.fill = fill
    if border: c.border = border
    c.alignment = AL_LEFT
    return c

def setup_sheet_view(ws, freeze="C6", col_widths=None):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.column_dimensions["A"].width = 3
    if col_widths:
        for col, w in col_widths.items():
            ws.column_dimensions[col].width = w
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

def add_defined_name(wb, name, ref):
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


def build_model():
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
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver definitions first so row refs are locked!)
    # =========================================================================
    style_banner(ws_scen,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions, except per-share",
        max_col=9)

    ws_scen.cell(4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = F_CALC_B
    c_case = put_input(ws_scen, "C4", 2, fmt=FMT_INT,
        comment="Workbook-wide Scenario Selector [ASSUMPTION]: 1 = Bear Case, 2 = Base Case, 3 = Bull Case. Drives Revenue Model, IS, CF, BS, and DCF.",
        bold=True)
    c_case.fill = ACCENT_FILL
    c_case.alignment = AL_CENTER
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.prompt = "Select Scenario: 1=Bear, 2=Base, 3=Bull"
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios!$C$4")

    put_calc(ws_scen, "D4", '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, fill=ACCENT_FILL)
    ws_scen["D4"].alignment = AL_CENTER
    ws_scen.cell(4, 5, "Toggling Cell C4 updates ALL 3-statement projections & DCF valuation dynamically.").font = F_NOTE

    # Scenario Driver Blocks: Uniform layout across Cols C..G = FY26E..FY30E
    # Row 7: Block Header; Rows 8-19: Bear; Rows 22-33: Base; Rows 36-47: Bull; Rows 50-61: Active Case
    SCEN_HEADERS = ["Driver / Assumption [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Calibration Basis"]
    DRIVER_LABELS = [
        ("Agency Auto & Special NPW Growth %", FMT_PCT),
        ("Direct Auto & Special NPW Growth %", FMT_PCT),
        ("Personal Property NPW Growth %", FMT_PCT),
        ("Commercial Lines NPW Growth %", FMT_PCT),
        ("NPE / NPW Ratio (Earning Lag Factor)", FMT_PCT),
        ("Calendar-Year Loss & LAE Ratio (% of NPE)", FMT_PCT),
        ("Policy Acquisition Costs (% of NPE)", FMT_PCT),
        ("Other Underwriting Expenses (% of NPE)", FMT_PCT),
        ("Pretax Investment Book Yield (% of Beg. Investments)", FMT_PCT2),
        ("Effective Income Tax Rate (%)", FMT_PCT),
        ("Annual Common Share Repurchases ($M)", FMT_CURR),
        ("Total Dividends Declared Payout (% of Core Op. Net Income)", FMT_PCT),
    ]
    # Note: Combined Ratio = Loss/LAE + PAC + Other UW Exp (all % of NPE, net of Fees ~1.4% of NPE -> GAAP CR = (Loss + PAC + OUE - Fees)/NPE!)
    # Let's check FY2025A actuals:
    # NPE = 81,661 | Fees = 1,196 (1.46% of NPE) | Loss & LAE = 53,959 (66.08% of NPE)
    # PAC = 6,096 (7.46% of NPE) | OUE = 11,329 (13.87% of NPE) | Policyholder credit = 1,224 (1.50% of NPE)
    # Note: Progressive's GAAP Combined Ratio formula = (Loss & LAE + PAC + OUE + Policyholder Credit - Fees) / NPE:
    # (53959 + 6096 + 11329 + 1224 - 1196) / 81661 = 71,412 / 81,661 = 87.45% (matches reported 87.4% exact!!).
    # In 10M 2026 actuals: (48330 + 5242 + 10331 - 1016) / 71576 = 62,887 / 71,576 = 87.86% (matches reported 87.9% exact!!).
    # Check Expense Ratio = (PAC + OUE - Fees)/NPE = (5242 + 10331 - 1016)/71576 = 20.34% (matches 20.4% exact!!).
    # Check Loss Ratio = 48330/71576 = 67.52% (matches 67.5% exact!!).
    # So if Fees = 1.40% of NPE, PAC = 7.35% of NPE, OUE = 14.45% of NPE -> Expense Ratio = 7.35 + 14.45 - 1.40 = 20.40%!
    # And Loss & LAE Ratio = 67.9% (FY26E) -> Combined Ratio = 88.3% in FY26E!
    # In FY27E Base: Loss & LAE = 70.6%, PAC = 7.40%, OUE = 14.60%, Fees = 1.40% -> Expense Ratio = 20.6%, Combined Ratio = 91.2%!
    # In FY28E-30E Base: Loss & LAE = 71.2% -> 71.4% -> 71.4%, Expense Ratio = 20.8% -> Combined Ratio = 92.0% -> 92.2% -> 92.2%!

    BEAR_DATA = [
        [0.020, 0.015, 0.020, 0.025, 0.025],   # Agency NPW g
        [0.055, 0.035, 0.040, 0.045, 0.045],   # Direct NPW g
        [0.005, 0.000, 0.015, 0.020, 0.020],   # Property NPW g
        [0.035, 0.020, 0.030, 0.035, 0.035],   # Commercial NPW g
        [0.985, 0.990, 0.990, 0.990, 0.990],   # NPE/NPW
        [0.688, 0.725, 0.735, 0.738, 0.740],   # Loss & LAE ratio
        [0.0735, 0.0750, 0.0755, 0.0760, 0.0760], # PAC % NPE
        [0.1455, 0.1500, 0.1515, 0.1510, 0.1510], # OUE % NPE (Net Exp ~21.3%, CR ~95.3% by FY30E)
        [0.0410, 0.0395, 0.0375, 0.0360, 0.0350], # Book yield (rate cuts)
        [0.212, 0.212, 0.212, 0.212, 0.212],   # Tax rate
        [1800, 1200, 1200, 1200, 1200],        # Share repurchases $M
        [0.45, 0.35, 0.35, 0.35, 0.35],        # Dividend payout % of Core Op NI
    ]
    BASE_DATA = [
        [0.032, 0.045, 0.050, 0.050, 0.048],   # Agency NPW g (10M26 actual +3%)
        [0.070, 0.080, 0.080, 0.075, 0.070],   # Direct NPW g (10M26 actual +7%)
        [0.015, 0.040, 0.050, 0.050, 0.050],   # Property NPW g (10M26 actual +1%)
        [0.050, 0.065, 0.070, 0.070, 0.065],   # Commercial NPW g (10M26 actual +5%)
        [0.985, 0.984, 0.983, 0.983, 0.984],   # NPE/NPW (aligned w/ ~6-7% NPW growth)
        [0.679, 0.706, 0.712, 0.714, 0.714],   # Loss & LAE ratio (10M26 67.5% -> normalizes to 71.4%)
        [0.0735, 0.0740, 0.0740, 0.0740, 0.0740], # PAC % NPE
        [0.1445, 0.1460, 0.1480, 0.1480, 0.1480], # OUE % NPE (Net Exp ~20.8% -> CR 88.3%, 91.2%, 92.0%, 92.2%, 92.2%)
        [0.0418, 0.0425, 0.0420, 0.0415, 0.0410], # Pretax Inv Book Yield (4.2% 10M26, 4.4% Oct26)
        [0.210, 0.210, 0.210, 0.210, 0.210],   # Tax rate (20.5-21.2% historical)
        [2000, 2200, 2400, 2600, 2800],        # Share repurchases $M ($1.87B thru Oct'26)
        [0.50, 0.45, 0.45, 0.45, 0.45],        # Dividend payout % of Core Op NI (regular + variable)
    ]
    BULL_DATA = [
        [0.040, 0.065, 0.070, 0.068, 0.065],   # Agency NPW g
        [0.080, 0.110, 0.105, 0.095, 0.090],   # Direct NPW g
        [0.025, 0.070, 0.080, 0.080, 0.075],   # Property NPW g
        [0.060, 0.090, 0.095, 0.090, 0.085],   # Commercial NPW g
        [0.985, 0.980, 0.980, 0.981, 0.982],   # NPE/NPW
        [0.674, 0.688, 0.692, 0.694, 0.695],   # Loss & LAE ratio (sustained segmentation edge)
        [0.0730, 0.0735, 0.0735, 0.0735, 0.0735], # PAC % NPE
        [0.1440, 0.1445, 0.1455, 0.1455, 0.1455], # OUE % NPE (Net Exp ~20.5% -> CR ~89.2%-90.0%)
        [0.0425, 0.0445, 0.0445, 0.0440, 0.0435], # Higher-for-longer yields
        [0.208, 0.208, 0.208, 0.208, 0.208],   # Tax rate
        [2100, 2500, 2800, 3200, 3500],        # Share repurchases $M
        [0.55, 0.50, 0.50, 0.50, 0.50],        # Dividend payout
    ]
    RATIONALES = [
        "10M26 actual +3% YoY; Base +4.5%-5.0% as agency bundling stabilizes",
        "10M26 actual +7% YoY; Base +7.0%-8.0% on Direct share gains",
        "10M26 actual +1% YoY; Base re-accelerates +4%-5% in low-CAT states",
        "10M26 actual +5% YoY; Base +6.5%-7.0% via #1 Comm. Auto & BOP expansion",
        "6-month policy earning lag; ~98.3%-98.5% consistent with 6%-7% NPW growth",
        "10M26 67.5% (AY 69.8%); Base normalizes to 71.4% as industry softens",
        "Historical 7.3%-7.6% of NPE (commission & deferred acquisition amortization)",
        "Historical 13.9%-14.4% of NPE; reflects sustained brand ad investment",
        "10M26 book yield 4.2% (4.4% Oct'26); 3.6yr duration rolls at ~4.1%-4.3%",
        "US federal statutory 21% rate; FY25 actual 20.5%, 9M26 actual 21.3%",
        "9M26 $1.56B + Oct'26 $378M = $1.94B YTD; Board renewed 25M share auth.",
        "Regular $0.40/sh + Annual Variable Dividend calibrated to <=3.0x NPW/Surplus",
    ]

    # Write Bear (row 7 header, 8-19 data), Base (row 21 header, 22-33 data), Bull (row 35 header, 36-47 data)
    SCEN_BLOCKS = [
        ("1. BEAR CASE ASSUMPTIONS (Competitive Price War & Severity Resurgence)", 6, BEAR_DATA, "Bear"),
        ("2. BASE CASE ASSUMPTIONS (Controlled Normalization & Share Compounding)", 20, BASE_DATA, "Base"),
        ("3. BULL CASE ASSUMPTIONS (Sustained Sub-90% CR & Higher-for-Longer Float Yield)", 34, BULL_DATA, "Bull"),
    ]
    for title, start_r, data, tag in SCEN_BLOCKS:
        style_section(ws_scen, start_r, title, max_col=8)
        style_col_headers(ws_scen, start_r + 1, SCEN_HEADERS, start_col=2)
        for i, (lbl, fmt) in enumerate(DRIVER_LABELS):
            r = start_r + 2 + i
            set_label(ws_scen, r, lbl)
            for j, val in enumerate(data[i]):
                col = get_column_letter(3 + j)
                put_input(ws_scen, f"{col}{r}", val, fmt=fmt,
                    comment=f"[ASSUMPTION] {tag} Case {lbl} for {PERIODS[5+j]}. {RATIONALES[i]}")
            ws_scen.cell(r, 8, RATIONALES[i]).font = F_NOTE

    # Active Case Consolidated Block (rows 48-61: header at 49, drivers at 50-61)
    ACT_START = 50
    style_section(ws_scen, 48, "4. ACTIVE CASE DRIVERS (Dynamically Driven by Cell C4 — Feeds 3-Statement Model)", max_col=8)
    style_col_headers(ws_scen, 49, SCEN_HEADERS, start_col=2)
    for i, (lbl, fmt) in enumerate(DRIVER_LABELS):
        r = ACT_START + i
        r_bear = 8 + i
        r_base = 22 + i
        r_bull = 36 + i
        set_label(ws_scen, r, lbl, bold=(i in (5, 8)))
        for j in range(5):
            col = get_column_letter(3 + j)
            put_calc(ws_scen, f"{col}{r}", f"=CHOOSE(INT(Case),{col}{r_bear},{col}{r_base},{col}{r_bull})",
                fmt=fmt, bold=(i in (5, 8)), fill=ACCENT_FILL if i == 5 else None)
        ws_scen.cell(r, 8, "Active driver via CHOOSE(INT(Case), Bear, Base, Bull)").font = F_NOTE

    # Terminal Valuation Parameters by Scenario (rows 63-68) — linked by DCF tab!
    style_section(ws_scen, 63, "5. VALUATION TERMINAL PARAMETERS BY SCENARIO (Linked by DCF Tab)", max_col=8)
    style_col_headers(ws_scen, 64, ["Valuation Parameter [ASSUMPTION]", "Bear Case", "Base Case", "Bull Case", "Active Case", "Notes / Benchmarks", ""], start_col=2)
    set_label(ws_scen, 65, "Terminal Perpetuity Growth Rate (g)", bold=True)
    put_input(ws_scen, "C65", 0.020, fmt=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth 2.00% (<= long-term US nominal GDP & < WACC).")
    put_input(ws_scen, "D65", 0.025, fmt=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth 2.50% (conservative nominal GDP / mature P&C floor).")
    put_input(ws_scen, "E65", 0.030, fmt=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth 3.00% (structural share gains + severity inflation).")
    put_calc(ws_scen, "F65", "=CHOOSE(INT(Case),C65,D65,E65)", fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL)
    ws_scen.cell(65, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling").font = F_NOTE

    set_label(ws_scen, 66, "Terminal Exit Multiple (P / Distributable FCF / Op. NI)", bold=True)
    put_input(ws_scen, "C66", 13.0, fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple on FY30E Operating Net Income (peer median ~12.9x).")
    put_input(ws_scen, "D66", 15.0, fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple on FY30E Operating Net Income (quality P&C premium vs 12.9x peer median).")
    put_input(ws_scen, "E66", 17.0, fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple on FY30E Operating Net Income (near PGR 5Y historical avg ~17-18x).")
    put_calc(ws_scen, "F66", "=CHOOSE(INT(Case),C66,D66,E66)", fmt=FMT_MULT, bold=True, fill=ACCENT_FILL)
    ws_scen.cell(66, 7, "Cross-checked vs. P&C Peer Forward P/E (12.9x median, 14.7x 75th)").font = F_NOTE

    set_label(ws_scen, 67, "Target Statutory NPW / Surplus Ratio (Capital Efficiency)", bold=True)
    put_input(ws_scen, "C67", 2.80, fmt=FMT_MULT2, comment="[ASSUMPTION] Bear conservative capital ratio (FY25 actual 2.9x; internal ceiling 3.0x).")
    put_input(ws_scen, "D67", 2.90, fmt=FMT_MULT2, comment="[ASSUMPTION] Base capital ratio matching FY2025 actual 2.9x NPW-to-Surplus.")
    put_input(ws_scen, "E67", 3.00, fmt=FMT_MULT2, comment="[ASSUMPTION] Bull capital efficiency at Progressive's 3.0x internal ceiling.")
    put_calc(ws_scen, "F67", "=CHOOSE(INT(Case),C67,D67,E67)", fmt=FMT_MULT2, bold=True, fill=ACCENT_FILL)
    ws_scen.cell(67, 7, "Governs required capital retention (Delta NPW / Ratio) in Excess-Capital DCF").font = F_NOTE

    # Section 6: Scenario Output Summary Table (rows 70-78) — filled with live links to Active Statements & DCF!
    style_section(ws_scen, 70, "6. ACTIVE SCENARIO OUTPUT SUMMARY (Live Cross-Sheet Links)", max_col=8)
    style_col_headers(ws_scen, 71, ["Key Metric ($M, except per-share & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)
    # We'll wire rows 72-79 right after building Rev/IS/BS/DCF so exact row refs are guaranteed!

    setup_sheet_view(ws_scen, freeze="C6", col_widths={"B": 48, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 52})

    # =========================================================================
    # TAB 1: REVENUE MODEL (P&C Insurance Premiums, PIF, & Investment Income)
    # =========================================================================
    style_banner(ws_rev,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — REVENUE, PREMIUMS & PIF MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except Policies in Force in thousands) | Sources: FY2024 & FY2025 10-K/Ex.13, Q3 2026 10-Q, Oct 2026 8-K",
        max_col=13)
    style_col_headers(ws_rev, 4, ["Line Item ($ Millions, except PIF in 000s)"] + PERIODS + ["Source / Notes"], start_col=2)

    # Row map for Revenue Model:
    # 5: Sec A - Net Premiums Written (NPW) by Segment
    # 6: Personal Vehicles - Agency
    # 7: Personal Vehicles - Direct
    # 8: Personal Property
    # 9: Total Personal Lines NPW (SUM)
    # 10: Commercial Lines NPW
    # 11: Other Indemnity NPW
    # 12: Total Net Premiums Written (NPW)
    # 13: NPW YoY Growth %
    # 15: Sec B - Net Premiums Earned (NPE) by Segment
    # 16: Personal Vehicles - Agency NPE
    # 17: Personal Vehicles - Direct NPE
    # 18: Personal Property NPE
    # 19: Total Personal Lines NPE
    # 20: Commercial Lines NPE
    # 21: Other Indemnity NPE
    # 22: Total Net Premiums Earned (NPE)
    # 23: NPE YoY Growth %
    # 24: Implied NPE / NPW Ratio
    # 26: Sec C - Mix & Geographic Footprint
    # 27-30: % of Total NPW (Agency, Direct, Property, Commercial)
    # 31: United States (100% Domestic Operations) Check
    # 33: Sec D - Policies in Force (PIF, thousands)
    # 34: Agency - Auto PIF
    # 35: Direct - Auto PIF
    # 36: Special Lines PIF
    # 37: Property PIF
    # 38: Total Personal Lines PIF
    # 39: Commercial Lines PIF
    # 40: Total Policies in Force (PIF, 000s)
    # 41: Total PIF YoY Growth %
    # 42: Implied Annual NPW per Policy ($)
    # 44: Sec E - Non-Underwriting & Total Revenues
    # 45: Net Premiums Earned (link row 22)
    # 46: Investment Income (Gross)
    # 47: Net Realized Gains/(Losses) on Securities
    # 48: Fees & Other Revenues
    # 49: Service Revenues
    # 50: Total GAAP Revenues
    # 51: Total Core Operating Revenues (ex-Realized Gains/Losses)
    # 52: Core Operating Revenue YoY Growth %

    style_section(ws_rev, 5, "A. NET PREMIUMS WRITTEN (NPW) BY SEGMENT & CHANNEL", max_col=13)
    # Historicals FY22A, FY23A, FY24A, FY25A, LTM Q3'26A (FY25 + 9M26 - 9M25)
    # 9M25 NPW: Agency 22678, Direct 30054, Prop 2402, Comm 8530, Other 2 -> Total 63666
    # 9M26 NPW: Agency 23387, Direct 32276, Prop 2416, Comm 8931, Other 9 -> Total 67019
    # LTM Q3'26 NPW: Agency 29825+23387-22678=30534, Direct 39631+32276-30054=41853, Prop 3102+2416-2402=3116, Comm 10613+8931-8530=11014, Other 3+9-2=10 -> Total 86527
    hist_npw = {
        6: ("Personal Vehicles — Agency", [18334, 22278, 26967, 29825, 30534], "FY24/FY25 Ex.13 & Q3'26 10-Q; 50 = Scenarios!C50"),
        7: ("Personal Vehicles — Direct", [20944, 26303, 33432, 39631, 41853], "FY24/FY25 Ex.13 & Q3'26 10-Q; 51 = Scenarios!C51"),
        8: ("Personal Property (Homeowners & Renters)", [2402, 2831, 3071, 3102, 3116], "FY24/FY25 Ex.13 & Q3'26 10-Q; 52 = Scenarios!C52"),
    }
    for r, (lbl, vals, note) in hist_npw.items():
        set_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            col = HIST_COLS[j]
            src = "FY2024/FY2025 10-K Ex.13" if j < 4 else "LTM Q3'26 = FY25A + 9M26A - 9M25A (Q3'26 10-Q)"
            put_input(ws_rev, f"{col}{r}", v, fmt=FMT_CURR, comment=f"Source: {src}, $M.")
        scen_r = 50 + (r - 6)
        for j, col in enumerate(PROJ_COLS):
            prev_col = "F" if j == 0 else PROJ_COLS[j - 1] # FY26E grows off FY25A (Col F)!
            sc_col = get_column_letter(3 + j)
            put_calc(ws_rev, f"{col}{r}", f"={prev_col}{r}*(1+Scenarios!{sc_col}{scen_r})", fmt=FMT_CURR)
        ws_rev.cell(r, 13, note).font = F_NOTE

    set_label(ws_rev, 9, "Total Personal Lines NPW", bold=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}9", f"=SUM({col}6:{col}8)", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)
    ws_rev.cell(9, 13, "87.2% of FY25A total NPW").font = F_NOTE

    # Commercial Lines (row 10) & Other Indemnity (row 11)
    set_label(ws_rev, 10, "Commercial Lines NPW")
    for j, v in enumerate([9399, 10138, 10953, 10613, 11014]):
        put_input(ws_rev, f"{HIST_COLS[j]}10", v, fmt=FMT_CURR, comment="Source: FY2024/FY2025 10-K Ex.13 & Q3'26 10-Q, $M.")
    for j, col in enumerate(PROJ_COLS):
        prev_col = "F" if j == 0 else PROJ_COLS[j - 1]
        sc_col = get_column_letter(3 + j)
        put_calc(ws_rev, f"{col}10", f"={prev_col}10*(1+Scenarios!{sc_col}53)", fmt=FMT_CURR)
    ws_rev.cell(10, 13, "#1 U.S. Commercial Auto + BOP & Trucking WC").font = F_NOTE

    set_label(ws_rev, 11, "Other Indemnity NPW")
    for j, v in enumerate([2, 0, 1, 3, 10]):
        put_input(ws_rev, f"{HIST_COLS[j]}11", v, fmt=FMT_CURR, comment="Source: FY2024/FY2025 10-K Ex.13 & Q3'26 10-Q, $M.")
    for j, col in enumerate(PROJ_COLS):
        put_input(ws_rev, f"{col}11", 5, fmt=FMT_CURR, comment="[ASSUMPTION] Immaterial run-off / other indemnity.")
    ws_rev.cell(11, 13, "Run-off & other underwriting").font = F_NOTE

    set_label(ws_rev, 12, "Total Net Premiums Written (NPW)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}12", f"={col}9+{col}10+{col}11", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_rev.cell(12, 13, "10M 2026A actual NPW = $74,098M (+4.9% YoY)").font = F_NOTE

    set_label(ws_rev, 13, "Total NPW YoY Growth %", italic=True)
    ws_rev["C13"].value = "—"
    ws_rev["C13"].alignment = AL_CENTER
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_calc(ws_rev, f"{col}13", f"=({col}12/{prev}12)-1", fmt=FMT_PCT, italic=True)
    ws_rev.cell(13, 13, "FY26E growth measured vs. FY25A").font = F_NOTE

    # Section B: Net Premiums Earned (NPE)
    style_section(ws_rev, 15, "B. NET PREMIUMS EARNED (NPE) BY SEGMENT & CHANNEL", max_col=13)
    # 9M25 NPE: Agency 21808, Direct 28193, Prop 2342, Comm 8224, Other 1 -> Total 60568
    # 9M26 NPE: Agency 22821, Direct 31161, Prop 2342, Comm 8081, Other 5 -> Total 64410
    # LTM Q3'26 NPE: Agency 29382+22821-21808=30395, Direct 38280+31161-28193=41248, Prop 3116+2342-2342=3116, Comm 10881+8081-8224=10738, Other 2+5-1=6 -> Total 85503
    hist_npe = {
        16: ("Personal Vehicles — Agency NPE", [17745, 21198, 25640, 29382, 30395], 6),
        17: ("Personal Vehicles — Direct NPE", [20135, 25015, 31458, 38280, 41248], 7),
        18: ("Personal Property NPE", [2270, 2552, 2993, 3116, 3116], 8),
    }
    for r, (lbl, vals, npw_r) in hist_npe.items():
        set_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_input(ws_rev, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY2024/FY2025 10-K Ex.13 & Q3'26 10-Q, $M.")
        for j, col in enumerate(PROJ_COLS):
            sc_col = get_column_letter(3 + j)
            put_calc(ws_rev, f"{col}{r}", f"={col}{npw_r}*Scenarios!{sc_col}54", fmt=FMT_CURR)
        ws_rev.cell(r, 13, "Projected = Segment NPW x Active NPE/NPW earning ratio").font = F_NOTE

    set_label(ws_rev, 19, "Total Personal Lines NPE", bold=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}19", f"=SUM({col}16:{col}18)", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_rev, 20, "Commercial Lines NPE")
    for j, v in enumerate([9088, 9899, 10707, 10881, 10738]):
        put_input(ws_rev, f"{HIST_COLS[j]}20", v, fmt=FMT_CURR, comment="Source: FY2024/FY2025 10-K Ex.13 & Q3'26 10-Q, $M.")
    for j, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(3 + j)
        put_calc(ws_rev, f"{col}20", f"={col}10*Scenarios!{sc_col}54", fmt=FMT_CURR)

    set_label(ws_rev, 21, "Other Indemnity NPE")
    for j, v in enumerate([3, 1, 1, 2, 6]):
        put_input(ws_rev, f"{HIST_COLS[j]}21", v, fmt=FMT_CURR, comment="Source: FY2024/FY2025 10-K Ex.13 & Q3'26 10-Q, $M.")
    for col in PROJ_COLS:
        put_calc(ws_rev, f"{col}21", f"={col}11", fmt=FMT_CURR)

    set_label(ws_rev, 22, "Total Net Premiums Earned (NPE)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}22", f"={col}19+{col}20+{col}21", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_rev.cell(22, 13, "10M 2026A actual NPE = $71,576M (+5.8% YoY)").font = F_NOTE

    set_label(ws_rev, 23, "Total NPE YoY Growth %", italic=True)
    ws_rev["C23"].value = "—"
    ws_rev["C23"].alignment = AL_CENTER
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_calc(ws_rev, f"{col}23", f"=({col}22/{prev}22)-1", fmt=FMT_PCT, italic=True)

    set_label(ws_rev, 24, "NPE / NPW Ratio", italic=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}24", f"={col}22/{col}12", fmt=FMT_PCT, italic=True)

    # Section C: Segment Mix & Geography
    style_section(ws_rev, 26, "C. PREMIUM MIX & GEOGRAPHIC RECONCILIATION (100% U.S. DOMESTIC)", max_col=13)
    for r, (lbl, src_r) in [(27, ("Personal Vehicles — Agency % of NPW", 6)),
                            (28, ("Personal Vehicles — Direct % of NPW", 7)),
                            (29, ("Personal Property % of NPW", 8)),
                            (30, ("Commercial Lines % of NPW", 10))]:
        set_label(ws_rev, r, lbl, italic=True)
        for col in ALL_COLS:
            put_calc(ws_rev, f"{col}{r}", f"={col}{src_r}/{col}12", fmt=FMT_PCT, italic=True)
    set_label(ws_rev, 31, "United States Domestic NPW (100% of Operations)", bold=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}31", f"={col}12", fmt=FMT_CURR, bold=True)
    ws_rev.cell(31, 13, "10-K Item 1: Operates exclusively across 50 U.S. states & D.C.").font = F_NOTE

    # Section D: Policies in Force (PIF)
    style_section(ws_rev, 33, "D. POLICIES IN FORCE (PIF — THOUSANDS) & UNIT ECONOMICS", max_col=13)
    # Hist PIF (000s): FY22A, FY23A, FY24A, FY25A, Q3'26A (Sep 30, 2026 actual from 10-Q)
    # Note: Oct 31, 2026 total PIF = 40,532K (Agency 11,369, Direct 16,846, Spec 7,397, Prop 3,660, Comm 1,260)
    pif_hist = {
        34: ("Personal Lines — Agency Auto PIF (000s)", [7767, 8336, 9778, 10787, 11347], 6, 0.75),
        35: ("Personal Lines — Direct Auto PIF (000s)", [10131, 11190, 13996, 15993, 16848], 7, 0.80),
        36: ("Personal Lines — Special Lines PIF (000s)", [5558, 5969, 6520, 6998, 7390], 6, 0.70),
        37: ("Personal Lines — Property PIF (000s)", [2851, 3096, 3517, 3650, 3652], 8, 0.65),
    }
    for r, (lbl, vals, npw_r, elast) in pif_hist.items():
        set_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_input(ws_rev, f"{HIST_COLS[j]}{r}", v, fmt=FMT_INT, comment="Source: FY24/FY25 10-K Ex.13 & Q3'26 10-Q (Oct'26 total = 40,532K).")
        # Project PIF growing at ~elast of segment NPW growth (rate vs volume split; FY26E anchored to Oct 2026 run-rate!)
        # For FY26E (Col H), link smoothly to Q3'26A + modest Q4 growth (~+0.6% above Q3'26A for Auto, flat Prop)
        if r == 34: put_calc(ws_rev, "H34", "=G34*1.005", fmt=FMT_INT)
        elif r == 35: put_calc(ws_rev, "H35", "=G35*1.006", fmt=FMT_INT)
        elif r == 36: put_calc(ws_rev, "H36", "=G36*1.004", fmt=FMT_INT)
        elif r == 37: put_calc(ws_rev, "H37", "=G37*1.003", fmt=FMT_INT)
        for j in range(1, 5):
            col = PROJ_COLS[j]
            prev = PROJ_COLS[j - 1]
            # PIF grows at elast * (NPW growth) — leaves ~20-30% of NPW growth from rate/mix
            put_calc(ws_rev, f"{col}{r}", f"={prev}{r}*(1+{elast}*(({col}{npw_r}/{prev}{npw_r})-1))", fmt=FMT_INT)
        ws_rev.cell(r, 13, f"Volume elasticity {int(elast*100)}% of segment NPW growth; remainder = rate/mix").font = F_NOTE

    set_label(ws_rev, 38, "Total Personal Lines PIF (000s)", bold=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}38", f"=SUM({col}34:{col}37)", fmt=FMT_INT, bold=True, border=B_SUBTOTAL)

    set_label(ws_rev, 39, "Commercial Lines PIF (000s)")
    for j, v in enumerate([1046, 1099, 1141, 1191, 1252]):
        put_input(ws_rev, f"{HIST_COLS[j]}39", v, fmt=FMT_INT, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (Oct'26 = 1,260K).")
    put_calc(ws_rev, "H39", "=G39*1.008", fmt=FMT_INT)
    for j in range(1, 5):
        col, prev = PROJ_COLS[j], PROJ_COLS[j - 1]
        put_calc(ws_rev, f"{col}39", f"={prev}39*(1+0.70*(({col}10/{prev}10)-1))", fmt=FMT_INT)

    set_label(ws_rev, 40, "Total Policies in Force (PIF, 000s)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}40", f"={col}38+{col}39", fmt=FMT_INT, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_rev.cell(40, 13, "Oct 31, 2026 actual = 40,532K (+5.6% YoY)").font = F_NOTE

    set_label(ws_rev, 41, "Total PIF YoY Growth %", italic=True)
    ws_rev["C41"].value = "—"
    ws_rev["C41"].alignment = AL_CENTER
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_calc(ws_rev, f"{col}41", f"=({col}40/{prev}40)-1", fmt=FMT_PCT, italic=True)

    set_label(ws_rev, 42, "Implied Annual NPW per Policy ($)", italic=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}42", f"=({col}12*1000)/{col}40", fmt=FMT_CURR_M, italic=True)

    # Section E: Total Revenues Build (NPE + Investment Income + Fees + Service + Realized Gains)
    style_section(ws_rev, 44, "E. TOTAL REVENUE BUILD (UNDERWRITING + INVESTMENT FLOAT + SERVICES)", max_col=13)
    set_label(ws_rev, 45, "Net Premiums Earned (NPE)")
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}45", f"={col}22", fmt=FMT_CURR)

    # Investment Income (Gross): FY22 1260, FY23 1892, FY24 2832, FY25 3583, LTM Q3'26 = 3583 + 2931 - 2609 = 3905
    set_label(ws_rev, 46, "Investment Income (Gross)")
    for j, v in enumerate([1260, 1892, 2832, 3583, 3905]):
        put_input(ws_rev, f"{HIST_COLS[j]}46", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (LTM = 3583+2931-2609 = $3,905M).")
    # Projected Inv Income = Beginning-of-year Total Investments ('Balance Sheet'!prev10) * Active Book Yield (Scenarios!sc58)
    for j, col in enumerate(PROJ_COLS):
        bs_prev = "F" if j == 0 else PROJ_COLS[j - 1]
        sc_col = get_column_letter(3 + j)
        put_link(ws_rev, f"{col}46", f"='Balance Sheet'!{bs_prev}10*Scenarios!{sc_col}58", fmt=FMT_CURR)
    ws_rev.cell(46, 13, "Beg. Total Investments x Active Pretax Book Yield (zero circularity)").font = F_NOTE

    # Net Realized Gains/(Losses) on Securities: FY22 -1912, FY23 353, FY24 264, FY25 727, LTM Q3'26 = 727+314-470 = 571
    # Forecast: 10M 2026 actual = +$408M; conservatively set FY26E = $420M (reflecting realized YTD) and $0M for FY27E-FY30E (core operating basis — never speculate on equity marks!)
    set_label(ws_rev, 47, "Net Realized & Holding Gains / (Losses) on Securities")
    for j, v in enumerate([-1912, 353, 264, 727, 571]):
        put_input(ws_rev, f"{HIST_COLS[j]}47", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q. Non-operating mark-to-market item.")
    put_input(ws_rev, "H47", 420, fmt=FMT_CURR, comment="10M 2026 actual = $408M (Oct 2026 8-K); $420M FY26E assumes neutral Nov-Dec marks [ASSUMPTION].")
    for col in PROJ_COLS[1:]:
        put_input(ws_rev, f"{col}47", 0, fmt=FMT_CURR, comment="[ASSUMPTION] $0M forecast realized/holding security gains; core valuation excludes equity marks.")
    ws_rev.cell(47, 13, "Separated cleanly from Core Operating Revenues & EPS").font = F_NOTE

    # Fees & Other Revenues: FY22 722, FY23 889, FY24 1064, FY25 1196, LTM Q3'26 = 1196+913-896 = 1213 (1.42% of NPE)
    set_label(ws_rev, 48, "Fees and Other Revenues")
    for j, v in enumerate([722, 889, 1064, 1196, 1213]):
        put_input(ws_rev, f"{HIST_COLS[j]}48", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (~1.4%-1.5% of NPE).")
    for col in PROJ_COLS:
        put_calc(ws_rev, f"{col}48", f"={col}22*0.0140", fmt=FMT_CURR)
    ws_rev.cell(48, 13, "Projected at 1.40% of NPE (matches 10M26 actual 1.42%)").font = F_NOTE

    # Service Revenues: FY22 300, FY23 310, FY24 413, FY25 504, LTM Q3'26 = 504+421-382 = 543 (0.64% of NPE)
    set_label(ws_rev, 49, "Service Revenues (Progressive Advantage Agency)")
    for j, v in enumerate([300, 310, 413, 504, 543]):
        put_input(ws_rev, f"{HIST_COLS[j]}49", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (~0.62%-0.65% of NPE).")
    for col in PROJ_COLS:
        put_calc(ws_rev, f"{col}49", f"={col}22*0.0065", fmt=FMT_CURR)
    ws_rev.cell(49, 13, "Projected at 0.65% of NPE (10M26 actual $466M = 0.65%)").font = F_NOTE

    set_label(ws_rev, 50, "Total GAAP Revenues", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}50", f"=SUM({col}45:{col}49)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    set_label(ws_rev, 51, "Core Operating Revenues (Ex-Realized Security Gains)", bold=True)
    for col in ALL_COLS:
        put_calc(ws_rev, f"{col}51", f"={col}50-{col}47", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_rev, 52, "Core Operating Revenue YoY Growth %", italic=True)
    ws_rev["C52"].value = "—"
    ws_rev["C52"].alignment = AL_CENTER
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_calc(ws_rev, f"{col}52", f"=({col}51/{prev}51)-1", fmt=FMT_PCT, italic=True)

    setup_sheet_view(ws_rev, freeze="C5", col_widths={
        "B": 44, "C": 12, "D": 12, "E": 12, "F": 12, "G": 13, "H": 12, "I": 12, "J": 12, "K": 12, "L": 12, "M": 46
    })

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full P&C GAAP P&L + Core Operating Reconciliation)
    # =========================================================================
    style_banner(ws_is,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data & ratios) | US GAAP & Core Operating Reconciliation",
        max_col=13)
    style_col_headers(ws_is, 4, ["Line Item ($ Millions, except per-share)"] + PERIODS + ["Notes / Formula Basis"], start_col=2)

    # Row map for Income Statement:
    # 5: Sec A - Revenues
    # 6: Net Premiums Earned (link Rev!22)
    # 7: Investment Income (link Rev!46)
    # 8: Net Realized Gains/(Losses) on Securities (link Rev!47)
    # 9: Fees and Other Revenues (link Rev!48)
    # 10: Service Revenues (link Rev!49)
    # 11: Total GAAP Revenues
    # 13: Sec B - Expenses
    # 14: Losses and Loss Adjustment Expenses (LAE)
    # 15: Policy Acquisition Costs (PAC)
    # 16: Other Underwriting Expenses
    # 17: Policyholder Credit Expense (FL Statutory)
    # 18: Investment Expenses
    # 19: Service Expenses
    # 20: Interest Expense
    # 21: Goodwill Impairment
    # 22: Total GAAP Expenses
    # 24: Sec C - Profitability & EPS (GAAP)
    # 25: Pre-Tax Income (EBT)
    # 26: Provision for Income Taxes
    # 27: Effective Tax Rate %
    # 28: GAAP Net Income
    # 29: Preferred Share Dividends & Other
    # 30: GAAP Net Income Available to Common Shareholders
    # 31: Basic Shares Outstanding (Weighted Avg, M)
    # 32: Diluted Equivalent Common Shares (Weighted Avg, M)
    # 33: GAAP Diluted EPS ($)
    # 35: Sec D - Core Operating Reconciliation (Non-GAAP Ex-Realized Gains/Losses)
    # 36: Pre-Tax Underwriting Profit (NPE + Fees - Loss - PAC - OUE - PH Credit)
    # 37: Net Investment Income (Inv Income - Inv Expenses)
    # 38: Core Operating Pre-Tax Income (Ex-Realized Gains & Goodwill Imp.)
    # 39: Core Operating Net Income (After-Tax, Avail. to Common)
    # 40: Core Operating Diluted EPS ($)
    # 41: Core Operating EPS YoY Growth %
    # 43: Sec E - P&C Underwriting Ratios & Return Metrics
    # 44: GAAP Loss & LAE Ratio (% of NPE)
    # 45: GAAP Underwriting Expense Ratio ((PAC + OUE + PH Credit - Fees) / NPE)
    # 46: GAAP Combined Ratio (%)
    # 47: Underwriting Profit Margin (1 - Combined Ratio)
    # 48: GAAP Net Income ROE (Avg. Common Equity)
    # 49: Core Operating ROE (Avg. Common Equity)
    # 50: Memo: Total Dividends Declared per Share ($)
    # 51: Memo: Annual Depreciation & Amortization ($M)
    # 52: Memo: Stock-Based Compensation Expense ($M)

    style_section(ws_is, 5, "A. REVENUES", max_col=13)
    for r, (lbl, rev_r) in [
        (6, ("Net Premiums Earned", 22)),
        (7, ("Investment Income (Gross)", 46)),
        (8, ("Net Realized & Holding Gains / (Losses) on Securities", 47)),
        (9, ("Fees and Other Revenues", 48)),
        (10, ("Service Revenues", 49)),
    ]:
        set_label(ws_is, r, lbl)
        for col in ALL_COLS:
            put_link(ws_is, f"{col}{r}", f"='Revenue Model'!{col}{rev_r}", fmt=FMT_CURR)
    set_label(ws_is, 11, "Total GAAP Revenues", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}11", f"=SUM({col}6:{col}10)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_is.cell(11, 13, "Links directly to Revenue Model").font = F_NOTE

    style_section(ws_is, 13, "B. EXPENSES", max_col=13)
    # Historicals (FY22, FY23, FY24, FY25, LTM Q3'26 = FY25 + 9M26 - 9M25)
    # Loss & LAE: 38123, 45655, 49060, 53959, LTM=53959+43303-39854=57408
    # PAC: 3917, 4665, 5383, 6096, LTM=6096+4712-4522=6286
    # OUE: 5859, 6242, 9462, 11329, LTM=11329+9253-8423=12159
    # Policyholder credit: 0, 0, 0, 1224, LTM=1224+0-950=274 (Q4 2025 true-up was $274M!)
    # Inv Exp: 24, 26, 29, 34, LTM=34+28-26=36
    # Service Exp: 297, 349, 446, 528, LTM=528+437-400=565
    # Interest Exp: 244, 268, 279, 278, LTM=278+245-209=314
    # Goodwill Imp: 225, 0, 0, 0, 0
    is_exp_hist = {
        14: ("Losses and Loss Adjustment Expenses (LAE)", [38123, 45655, 49060, 53959, 57408], 55, "NPE x Active Loss & LAE Ratio"),
        15: ("Policy Acquisition Costs (PAC)", [3917, 4665, 5383, 6096, 6286], 56, "NPE x Active PAC % of NPE"),
        16: ("Other Underwriting Expenses", [5859, 6242, 9462, 11329, 12159], 57, "NPE x Active Other UW Exp % of NPE"),
    }
    for r, (lbl, vals, sc_r, note) in is_exp_hist.items():
        set_label(ws_is, r, lbl)
        for j, v in enumerate(vals):
            put_input(ws_is, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 10-K Ex.13 & Q3'26 10-Q, $M.")
        for j, col in enumerate(PROJ_COLS):
            sc_col = get_column_letter(3 + j)
            put_calc(ws_is, f"{col}{r}", f"={col}6*Scenarios!{sc_col}{sc_r}", fmt=FMT_CURR)
        ws_is.cell(r, 13, note).font = F_NOTE

    # Policyholder credit expense (row 17)
    set_label(ws_is, 17, "Policyholder Credit Expense (Florida Statutory)")
    for j, v in enumerate([0, 0, 0, 1224, 274]):
        put_input(ws_is, f"{HIST_COLS[j]}17", v, fmt=FMT_CURR, comment="Source: FY25 Ex.13 ($1,224M FL §627.066 excess profit refund); $0M in 9M26.")
    for col in PROJ_COLS:
        put_input(ws_is, f"{col}17", 0, fmt=FMT_CURR, comment="[ASSUMPTION] $0M future statutory excess-profit refund after FL rate reductions.")
    ws_is.cell(17, 13, "FY25 one-time $1,224M FL excess-profit refund (paid Q1'26)").font = F_NOTE

    # Investment expenses (row 18): ~1.0% of gross investment income
    set_label(ws_is, 18, "Investment Expenses")
    for j, v in enumerate([24, 26, 29, 34, 36]):
        put_input(ws_is, f"{HIST_COLS[j]}18", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
    for col in PROJ_COLS:
        put_calc(ws_is, f"{col}18", f"={col}7*0.0095", fmt=FMT_CURR)
    ws_is.cell(18, 13, "~0.95% of gross investment income (10M26 actual 0.94%)").font = F_NOTE

    # Service expenses (row 19): ~104% of service revenues (historically near breakeven)
    set_label(ws_is, 19, "Service Expenses")
    for j, v in enumerate([297, 349, 446, 528, 565]):
        put_input(ws_is, f"{HIST_COLS[j]}19", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
    for col in PROJ_COLS:
        put_calc(ws_is, f"{col}19", f"={col}10*1.035", fmt=FMT_CURR)
    ws_is.cell(19, 13, "10M26 actual = $483M vs $466M Service Rev (103.6%)").font = F_NOTE

    # Interest expense (row 20): linked to beginning Debt * avg coupon (~4.15% FY26E rising to ~4.45% after Mar'26 4.60%/5.15% notes)
    set_label(ws_is, 20, "Interest Expense")
    for j, v in enumerate([244, 268, 279, 278, 314]):
        put_input(ws_is, f"{HIST_COLS[j]}20", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q. 10M26 actual $275M ($30M/mo run-rate).")
    # FY26E: 10M26 $275M + $60M Nov-Dec = $335M (matches Beg/End avg debt * ~4.35%); FY27E-30E linked to Beg BS Debt!
    put_calc(ws_is, "H20", "=('Balance Sheet'!F25+'Balance Sheet'!H25)/2*0.0438", fmt=FMT_CURR)
    for j in range(1, 5):
        col, prev = PROJ_COLS[j], PROJ_COLS[j - 1]
        put_link(ws_is, f"{col}20", f"='Balance Sheet'!{prev}25*0.0445", fmt=FMT_CURR)
    ws_is.cell(20, 13, "Linked to Debt balance (~4.45% blended coupon incl. 2031/2036 Notes)").font = F_NOTE

    # Goodwill impairment (row 21)
    set_label(ws_is, 21, "Goodwill Impairment")
    for j, v in enumerate([225, 0, 0, 0, 0]):
        put_input(ws_is, f"{HIST_COLS[j]}21", v, fmt=FMT_CURR, comment="Source: FY24 Ex.13 (FY22 $225M Property goodwill impairment).")
    for col in PROJ_COLS:
        put_input(ws_is, f"{col}21", 0, fmt=FMT_CURR, comment="[ASSUMPTION] $0M goodwill impairment forecast.")

    set_label(ws_is, 22, "Total GAAP Expenses", bold=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}22", f"=SUM({col}14:{col}21)", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Section C: GAAP Net Income & EPS
    style_section(ws_is, 24, "C. GAAP PROFITABILITY & EARNINGS PER SHARE", max_col=13)
    set_label(ws_is, 25, "Income Before Income Taxes (EBT)", bold=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}25", f"={col}11-{col}22", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Tax Provision: FY22 200, FY23 1001, FY24 2233, FY25 2915, LTM Q3'26 = 2915+2340-2184 = 3071
    set_label(ws_is, 26, "Provision for Income Taxes")
    for j, v in enumerate([200, 1001, 2233, 2915, 3071]):
        put_input(ws_is, f"{HIST_COLS[j]}26", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
    for j, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(3 + j)
        put_calc(ws_is, f"{col}26", f"=MAX(0,{col}25*Scenarios!{sc_col}59)", fmt=FMT_CURR)

    set_label(ws_is, 27, "Effective Income Tax Rate %", italic=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}27", f"=IFERROR({col}26/{col}25,0)", fmt=FMT_PCT, italic=True)

    set_label(ws_is, 28, "GAAP Net Income", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}28", f"={col}25-{col}26", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    set_label(ws_is, 29, "Less: Preferred Share Dividends & Other")
    for j, v in enumerate([27, 38, 17, 0, 0]):
        put_input(ws_is, f"{HIST_COLS[j]}29", v, fmt=FMT_CURR, comment="Source: FY25 Ex.13; Series B Preferred redeemed Feb 2024 ($500M).")
    for col in PROJ_COLS:
        put_input(ws_is, f"{col}29", 0, fmt=FMT_CURR, comment="Series B Preferred redeemed in 2024; $0 preferred outstanding.")

    set_label(ws_is, 30, "GAAP Net Income Available to Common Shareholders", bold=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}30", f"={col}28-{col}29", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Shares: FY22 584.4/587.1, FY23 584.9/587.5, FY24 585.5/587.7, FY25 586.3/588.1, LTM Q3'26 avg ~583.5/585.0 (Oct'26 actual 578.6/580.0!)
    set_label(ws_is, 31, "Weighted Average Basic Common Shares (M)")
    for j, v in enumerate([584.4, 584.9, 585.5, 586.3, 583.5]):
        put_input(ws_is, f"{HIST_COLS[j]}31", v, fmt=FMT_DEC1, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (Oct'26 actual basic = 578.6M).")
    # Projected Basic Shares: FY26E = 581.5M (9M26 583.1M, Oct'26 578.6M); FY27E-30E shrink via active share repurchases at ~$250-$290 avg price net of ~0.7M RSU vests!
    put_calc(ws_is, "H31", "=581.5", fmt=FMT_DEC1) # Wait: let's make it a live formula off FY25A shares and FY26E buybacks!
    # Clean live formula: Prev Basic Shares - (Buybacks / Assumed Avg Repurchase Price) + 0.7M net RSU issuance
    # For FY26E (half-year weighted impact of $2.0B buybacks at ~$225 = -8.9M ending -> -4.5M avg + 0.7M -> ~582.5M; matches 10M26 actual 582.7M!!)
    put_calc(ws_is, "H31", "=F31-(Scenarios!C60/225)*0.5+0.7", fmt=FMT_DEC1)
    rep_prices = [245, 260, 275, 290]
    for j in range(1, 5):
        col, prev = PROJ_COLS[j], PROJ_COLS[j - 1]
        sc_col = get_column_letter(3 + j)
        sc_prev = get_column_letter(2 + j)
        put_calc(ws_is, f"{col}31", f"={prev}31-(Scenarios!{sc_prev}60/{rep_prices[j-1]})*0.5-(Scenarios!{sc_col}60/{rep_prices[j-1]})*0.5+0.7", fmt=FMT_DEC1)
    ws_is.cell(31, 13, "Shrinks dynamically with Scenarios share repurchases, net of RSU vesting").font = F_NOTE

    set_label(ws_is, 32, "Weighted Average Diluted Common Shares (M)", bold=True)
    for j, v in enumerate([587.1, 587.5, 587.7, 588.1, 585.0]):
        put_input(ws_is, f"{HIST_COLS[j]}32", v, fmt=FMT_DEC1, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (Oct'26 actual diluted = 580.0M).")
    for col in PROJ_COLS:
        put_calc(ws_is, f"{col}32", f"={col}31+1.5", fmt=FMT_DEC1, bold=True)
    ws_is.cell(32, 13, "Basic + 1.5M dilutive RSUs (matches 9M26 actual 1.5M)").font = F_NOTE

    set_label(ws_is, 33, "GAAP Diluted Earnings Per Share ($)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}33", f"={col}30/{col}32", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Section D: Core Operating Reconciliation (Ex-Realized Security Gains/Losses & Goodwill Imp)
    style_section(ws_is, 35, "D. CORE OPERATING EARNINGS RECONCILIATION (EX-REALIZED GAINS/LOSSES & IMPAIRMENT)", max_col=13)
    set_label(ws_is, 36, "Pre-Tax Underwriting Profit")
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}36", f"={col}6+{col}9-{col}14-{col}15-{col}16-{col}17", fmt=FMT_CURR)
    ws_is.cell(36, 13, "NPE + Fees - Loss/LAE - PAC - Other UW Exp - Policyholder Credit").font = F_NOTE

    set_label(ws_is, 37, "Net Investment Income (After Investment Expenses)")
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}37", f"={col}7-{col}18", fmt=FMT_CURR)

    set_label(ws_is, 38, "Core Operating Pre-Tax Income (Ex-Realized Gains & Goodwill Imp.)", bold=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}38", f"={col}25-{col}8+{col}21", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_is, 39, "Core Operating Net Income Available to Common", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}39", f"={col}38*(1-{col}27)-{col}29", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_is.cell(39, 13, "Institutional P&C core earnings metric (ex-equity mark volatility)").font = F_NOTE

    set_label(ws_is, 40, "Core Operating Diluted EPS ($)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}40", f"={col}39/{col}32", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    set_label(ws_is, 41, "Core Operating EPS YoY Growth %", italic=True)
    ws_is["C41"].value = "—"
    ws_is["C41"].alignment = AL_CENTER
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_calc(ws_is, f"{col}41", f"=IFERROR(({col}40/{prev}40)-1,0)", fmt=FMT_PCT, italic=True)

    # Section E: Key P&C Ratios & Memo Lines
    style_section(ws_is, 43, "E. P&C UNDERWRITING RATIOS, ROE & NON-CASH MEMO ITEMS", max_col=13)
    set_label(ws_is, 44, "GAAP Loss & LAE Ratio (% of NPE)")
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}44", f"={col}14/{col}6", fmt=FMT_PCT)

    set_label(ws_is, 45, "GAAP Underwriting Expense Ratio (Net of Fees, % of NPE)")
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}45", f"=({col}15+{col}16+{col}17-{col}9)/{col}6", fmt=FMT_PCT)

    set_label(ws_is, 46, "GAAP Combined Ratio (%) [Target <= 96.0%]", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}46", f"={col}44+{col}45", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws_is.cell(46, 13, "FY25A 87.4% (incl. 1.5pt FL credit); 10M26A 87.9%; Strict <=96% ceiling").font = F_NOTE

    set_label(ws_is, 47, "Underwriting Profit Margin (100% - Combined Ratio)", italic=True)
    for col in ALL_COLS:
        put_calc(ws_is, f"{col}47", f"=1-{col}46", fmt=FMT_PCT, italic=True)

    set_label(ws_is, 48, "GAAP Return on Average Common Equity (ROE)", bold=True)
    # Link to BS Total Common Equity (row 34 = Total Equity - Preferred Stock row 28)
    ws_is["C48"].value = 0.044
    ws_is["C48"].font = F_INPUT; ws_is["C48"].fill = INPUT_FILL; ws_is["C48"].number_format = FMT_PCT; ws_is["C48"].alignment = AL_RIGHT; ws_is["C48"].border = B_CELL
    add_comment(ws_is["C48"], "Source: FY25 Ex.13 5-Year Summary Table (4.4% GAAP ROE in FY22).")
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_link(ws_is, f"{col}48", f"={col}30/AVERAGE('Balance Sheet'!{prev}35,'Balance Sheet'!{col}35)", fmt=FMT_PCT, bold=True)

    set_label(ws_is, 49, "Core Operating ROE (Ex-Realized Gains)", bold=True)
    ws_is["C49"].value = "=C39/'Balance Sheet'!C35"
    ws_is["C49"].font = F_LINK_B; ws_is["C49"].number_format = FMT_PCT; ws_is["C49"].alignment = AL_RIGHT; ws_is["C49"].border = B_CELL
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_link(ws_is, f"{col}49", f"={col}39/AVERAGE('Balance Sheet'!{prev}35,'Balance Sheet'!{col}35)", fmt=FMT_PCT, bold=True)

    # Memo: Total Common Dividends Declared per Share
    set_label(ws_is, 50, "Memo: Total Common Dividends Declared per Share ($)")
    for j, v in enumerate([0.40, 1.15, 4.90, 13.90, 13.90]):
        put_input(ws_is, f"{HIST_COLS[j]}50", v, fmt=FMT_CURR_D, comment="Source: FY25 Ex.13 Note 14 ($0.40 regular + annual variable $0.75/$4.50/$13.50).")
    for col in PROJ_COLS:
        put_link(ws_is, f"{col}50", f"='Cash Flow Statement'!{col}34/{col}31", fmt=FMT_CURR_D)
    ws_is.cell(50, 13, "Includes $0.40 regular quarterly + annual variable dividend").font = F_NOTE

    # Memo: Depreciation & SBC (already embedded in GAAP underwriting/service expenses — tracked for CF/DCF!)
    set_label(ws_is, 51, "Memo: Depreciation Expense ($M, embedded in OpEx)")
    for j, v in enumerate([306, 285, 284, 313, 337]):
        put_input(ws_is, f"{HIST_COLS[j]}51", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q CF (LTM = 313+254-230 = $337M).")
    for col in PROJ_COLS:
        put_calc(ws_is, f"{col}51", f"={col}6*0.0040", fmt=FMT_CURR)

    set_label(ws_is, 52, "Memo: Stock-Based Compensation ($M, embedded in OpEx)")
    for j, v in enumerate([123, 121, 122, 132, 137]):
        put_input(ws_is, f"{HIST_COLS[j]}52", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q CF (treated as real economic expense).")
    for col in PROJ_COLS:
        put_calc(ws_is, f"{col}52", f"={col}6*0.0016", fmt=FMT_CURR)

    setup_sheet_view(ws_is, freeze="C5", col_widths={
        "B": 46, "C": 12, "D": 12, "E": 12, "F": 12, "G": 13, "H": 12, "I": 12, "J": 12, "K": 12, "L": 12, "M": 46
    })

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS layout BEFORE CF so CF can link BS deltas!)
    # =========================================================================
    style_banner(ws_bs,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share & ratios) | Balance Check = $0.00 Every Period",
        max_col=13)
    bs_periods = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_col_headers(ws_bs, 4, ["Line Item ($ Millions)"] + bs_periods + ["Source / Modeling Driver"], start_col=2)

    # Row map for Balance Sheet:
    # 5: Sec A - Assets
    # 6: Fixed Maturities (AFS, Fair Value)
    # 7: Short-Term Investments (AFS)
    # 8: Equity Securities (Common & Nonredeemable Pref, FV)
    # 9: (skip — keep clean) -> Let's put Total Investments at row 10!
    # Wait: let's keep rows tightly packed with no blank in-table rows:
    # 6: Fixed Maturities (AFS)
    # 7: Short-Term Investments (AFS)
    # 8: Nonredeemable Preferred Stocks (FV)
    # 9: Common Equities (FV)
    # 10: Total Investments (SUM 6:9)  <-- Revenue Model references row 10!
    # 11: Cash, Cash Equivalents & Restricted Cash
    # 12: Accrued Investment Income
    # 13: Premiums Receivable, Net
    # 14: Reinsurance Recoverables
    # 15: Prepaid Reinsurance Premiums
    # 16: Deferred Acquisition Costs (DAC)
    # 17: Property & Equipment, Net
    # 18: Net Federal Deferred Tax Assets & Other Assets
    # 19: TOTAL ASSETS
    # 21: Sec B - Liabilities
    # 22: Unearned Premiums
    # 23: Loss and Loss Adjustment Expense Reserves
    # 24: Dividends Payable on Common Shares
    # 25: Corporate Debt (Senior Notes)  <-- IS Interest Expense references row 25!
    # 26: Accounts Payable, Accrued Expenses & Other Liabilities
    # 27: TOTAL LIABILITIES
    # 29: Sec C - Shareholders' Equity
    # 30: Serial Preferred Shares (Series B — Redeemed 2024)
    # 31: Common Shares ($1.00 Par Value) & Paid-In Capital
    # 32: Retained Earnings
    # 33: Accumulated Other Comprehensive Income (Loss) (AOCI)
    # 34: TOTAL SHAREHOLDERS' EQUITY
    # 35: Common Shareholders' Equity (Ex-Preferred)  <-- IS ROE references row 35!
    # 36: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 37: BALANCE CHECK (Total Assets - Total Liab. & Equity) = 0.00!
    # 39: Sec D - Capital Adequacy, Float & Book Value Metrics
    # 40: Total Insurance Float (Loss Reserves + Unearned Premiums - Prem Rec - DAC)
    # 41: Ending Common Shares Outstanding (M)
    # 42: Book Value per Common Share (BVPS, $)
    # 43: Tangible / Core BVPS Ex-AOCI ($)
    # 44: Debt-to-Total Capital Ratio (Debt / (Debt + Equity))
    # 45: Estimated Statutory Surplus ($M)
    # 46: Net Premiums Written / Statutory Surplus Ratio (Target <= 3.0x)

    style_section(ws_bs, 5, "A. ASSETS", max_col=13)
    # Historical Assets: FY22A, FY23A, FY24A, FY25A, Q3'26A (Sep 30, 2026)
    # Q3'26A from 10-Q: Fixed Mat 92247 (94372 AFS - 2125 ST), ST 2125, Pref+Comm = 4825 (split ~165 Pref / 4660 Comm -> Total Inv = 99197!)
    # Wait let's verify Q3'26A AFS split: XBRL showed AFS=94372, ST=2125 -> Fixed Mat = 92247, ST = 2125, Pref = 165, Comm = 4660 -> Sum = 99197 exact!
    # Cash = 156, Accrued = 747, PremRec = 17337, ReinsRec = 3875, PrepaidReins = 209, DAC = 2300, PPE = 924, DTA+Other = 1231+1768 = 2999 -> Total = 127744 exact!
    # FY25A: FixedMat 82866, ST 10005, Pref 404, Comm 4098 (Tot Inv 97373), Cash 138, Accr 670, PremRec 15362, ReinsRec 4083, PrepReins 197, DAC 2044, PPE 783, DTA+Other 748+1641=2389 -> Total = 123039 exact!
    # FY24A: FixedMat 75332, ST 615, Pref 728, Comm 3575 (Tot Inv 80250), Cash 154, Accr 594, PremRec 14369, ReinsRec 4765, PrepReins 349, DAC 1961, PPE 790, DTA+Other 954+1559=2513 -> Total = 105745 exact!
    # FY23A: FixedMat 60378, ST 1790, Pref 902, Comm 2929 (Tot Inv 65999), Cash 100, Accr 438, PremRec 11958, ReinsRec 5094, PrepReins 250, DAC 1687, PPE 881, DTA+Other 936+1348=2284 -> Total = 88691 exact!
    # FY22A: FixedMat 46652, ST 2861, Pref 1100, Comm 2935 (Tot Inv 53548), Cash 221, Accr 283, PremRec 10417, ReinsRec 5832, PrepReins 296, DAC 1544, PPE 1034, DTA+Other 2290 -> Total = 75465 exact!

    bs_inv_hist = {
        6: ("Fixed Maturities (Available-for-Sale, FV)", [46652, 60378, 75332, 82866, 92247]),
        7: ("Short-Term Investments (AFS)", [2861, 1790, 615, 10005, 2125]),
        8: ("Nonredeemable Preferred Stocks (FV)", [1100, 902, 728, 404, 165]),
        9: ("Common Equities (FV)", [2935, 2929, 3575, 4098, 4660]),
    }
    for r, (lbl, vals) in bs_inv_hist.items():
        set_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_input(ws_bs, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 10-K Ex.13 & Q3'26 10-Q (Oct'26 Total Inv = $100,166M).")

    # Projections for Investments (rows 6-9):
    # Short-Term Inv held at $2,500M operating liquidity cushion; Pref held at $165M; Common Equities grow modestly with realized/holding gains (FY26E $4,660M + $420M = $5,080M, then flat $5,080M in base ex-mark speculation).
    # Fixed Maturities absorbs ALL Net Fixed-Income Purchases from CF Statement ('Cash Flow Statement'!col22) + AOCI/realized adjustment!
    # Even cleaner: Fixed Maturities (End) = Fixed Maturities (Beg) + Net Fixed-Income Purchases (CF row 22) + (AOCI change in FY26E)!
    # Wait: in FY26E, Q3'26A already had -$2,847M AOCI drop vs FY25A ($103M -> -$2,744M), and Oct'26 recovered +$809M -> -$1,935M! Let's set FY26E AOCI = -$1,935M (matching Oct 31, 2026 actual!) so ΔAOCI in FY26E = -$2,038M (matching 10M 2026 actual OCI = -$2,038M!), and $0 ΔAOCI for FY27E-FY30E!
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        # Fixed Maturities = Prior Fixed Mat + Net Inv Sweep (CF row 22) - ΔShortTerm - ΔPref - ΔCommon + RealizedGains(IS row 8) + ΔAOCI(row 33 - prev33)
        # Wait: let's make CF row 22 = Net Purchases of ALL Investments (Fixed Mat + ST + Equities), so:
        # Total Investments (End) = Total Investments (Beg) + Net Investment Purchases (CF!col22) + Realized Gains (IS!col8) + ΔAOCI (BS!col33 - BS!prev33)!
        # Then Fixed Maturities (row 6) = Total Investments (row 10) - SUM(row 7:9) -> 100% exact, clean, no circularity!
        put_input(ws_bs, f"{col}7", 2500, fmt=FMT_CURR, comment="[ASSUMPTION] Target ~$2.5B short-term liquid investments (Oct'26 actual $1.97B).")
        put_input(ws_bs, f"{col}8", 165, fmt=FMT_CURR, comment="[ASSUMPTION] Stable nonredeemable preferred holdings (Oct'26 actual $161M).")
        if j == 0:
            put_calc(ws_bs, f"{col}9", f"=F9+'Income Statement'!{col}8+150", fmt=FMT_CURR) # ~$4,668M (Oct'26 actual $4,608M)
        else:
            put_calc(ws_bs, f"{col}9", f"={prev}9", fmt=FMT_CURR)
        put_calc(ws_bs, f"{col}6", f"={col}10-SUM({col}7:{col}9)", fmt=FMT_CURR)

    set_label(ws_bs, 10, "Total Investments", bold=True, fill=ACCENT_FILL)
    for col in HIST_COLS:
        put_calc(ws_bs, f"{col}10", f"=SUM({col}6:{col}9)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        # Total Investments = Beg Inv - CFI_Investments (note CFI_Investments is negative for purchases, so -'Cash Flow Statement'!col22 = +Net Purchases!) + Realized Gains + ΔAOCI
        put_link(ws_bs, f"{col}10", f"={prev}10-'Cash Flow Statement'!{col}22+'Income Statement'!{col}8+({col}33-{prev}33)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws_bs.cell(10, 13, "Oct 31, 2026 actual = $100,166M; 3.6yr duration, AA- avg quality").font = F_NOTE

    # Cash & Working Operating Assets (rows 11-18)
    bs_other_assets = {
        11: ("Cash, Cash Equivalents & Restricted Cash", [221, 100, 154, 138, 156], "Links to Ending Cash on Cash Flow Statement"),
        12: ("Accrued Investment Income", [283, 438, 594, 670, 747], "~0.75% of Total Investments"),
        13: ("Premiums Receivable, Net", [10417, 11958, 14369, 15362, 17337], "~18.8% of NPW (installment billing float)"),
        14: ("Reinsurance Recoverables", [5832, 5094, 4765, 4083, 3875], "~4.6% of NPW (gradually normalizing)"),
        15: ("Prepaid Reinsurance Premiums", [296, 250, 349, 197, 209], "~0.25% of NPW"),
        16: ("Deferred Acquisition Costs (DAC)", [1544, 1687, 1961, 2044, 2300], "~2.50% of NPW"),
        17: ("Property & Equipment, Net", [1034, 881, 790, 783, 924], "Prior Net P&E + CapEx - Depreciation"),
        18: ("Net Federal Deferred Tax & Other Assets", [2290, 2284, 2513, 2389, 2999], "Held near Q3'26A run-rate (~3.1% of NPE)"),
    }
    for r, (lbl, vals, note) in bs_other_assets.items():
        set_label(ws_bs, r, lbl)
        for j, v in enumerate(vals):
            put_input(ws_bs, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
        ws_bs.cell(r, 13, note).font = F_NOTE

    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        put_link(ws_bs, f"{col}11", f"='Cash Flow Statement'!{col}39", fmt=FMT_CURR) # Ending Cash from CF!
        put_link(ws_bs, f"{col}12", f"='Revenue Model'!{col}46*0.185", fmt=FMT_CURR) # ~18.5% of gross inv income (FY25: 670/3583=18.7%)
        put_link(ws_bs, f"{col}13", f"='Revenue Model'!{col}12*0.188", fmt=FMT_CURR) # 18.8% of NPW (FY25: 18.5%, Oct'26 ~19.5%)
        put_link(ws_bs, f"{col}14", f"='Revenue Model'!{col}12*0.045", fmt=FMT_CURR) # 4.5% of NPW (FY25: 4.9%, Oct'26 4.4%)
        put_link(ws_bs, f"{col}15", f"='Revenue Model'!{col}12*0.0024", fmt=FMT_CURR) # 0.24% of NPW
        put_link(ws_bs, f"{col}16", f"='Revenue Model'!{col}12*0.0250", fmt=FMT_CURR) # 2.50% of NPW (FY25: 2.46%)
        put_link(ws_bs, f"{col}17", f"={prev}17-'Cash Flow Statement'!{col}23-'Income Statement'!{col}51", fmt=FMT_CURR) # Note CF CapEx is negative -> -CF!col23 = +CapEx!
        put_link(ws_bs, f"{col}18", f"='Revenue Model'!{col}22*0.032", fmt=FMT_CURR) # 3.2% of NPE (FY25: 2.9%, Q3'26: 3.5%)

    set_label(ws_bs, 19, "TOTAL ASSETS", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}19", f"=SUM({col}10:{col}18)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Section B: Liabilities
    style_section(ws_bs, 21, "B. LIABILITIES", max_col=13)
    bs_liab_hist = {
        22: ("Unearned Premiums", [17294, 20134, 23858, 25219, 27873], "Prior Unearned + (NPW - NPE) accounting identity"),
        23: ("Loss and Loss Adjustment Expense Reserves", [30359, 34389, 39057, 43310, 46786], "~54.5% of NPE (matches Oct'26 $47.1B / ~$86B NPE)"),
        24: ("Dividends Payable on Common Shares", [58, 498, 2695, 7972, 58], "Annual variable dividend declared Dec, paid Jan"),
        25: ("Corporate Debt (Senior Notes)", [6388, 6889, 6893, 6897, 8389], "Mar'26 +$1.5B issuance; $1.0B matures Jan/Mar'27"),
        26: ("Accounts Payable, Accrued Expenses & Other Liabilities", [5475, 6504, 7651, 9318, 10153], "~11.5% of NPE"),
    }
    # Verify FY23 Liabilities sum: 20134 + 34389 + 498 + 6889 + 6504 = 68414 EXACT!
    # Verify FY24 Liabilities sum: 23858 + 39057 + 2695 + 6893 + 7651 = 80154 EXACT!
    # Verify FY25 Liabilities sum: 25219 + 43310 + 7972 + 6897 + 9318 = 92716 EXACT!
    # Verify Q3'26 Liabilities sum: 27873 + 46786 + 58 + 8389 + 10153 = 93259 EXACT!
    for r, (lbl, vals, note) in bs_liab_hist.items():
        set_label(ws_bs, r, lbl)
        for j, v in enumerate(vals):
            put_input(ws_bs, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
        ws_bs.cell(r, 13, note).font = F_NOTE

    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        # Unearned Premiums = Prior Unearned + (NPW - NPE)
        put_link(ws_bs, f"{col}22", f"={prev}22+('Revenue Model'!{col}12-'Revenue Model'!{col}22)", fmt=FMT_CURR)
        # Loss & LAE Reserves = 54.5% of NPE (FY25: 53.0%, Q3'26: 54.7%, Oct'26: 54.9%)
        put_link(ws_bs, f"{col}23", f"='Revenue Model'!{col}22*0.548", fmt=FMT_CURR)
        # Dividends Payable at Dec 31 = Annual Variable Dividend declared in Dec (paid next Jan) = Total Div Declared (CF row 34) - 4x quarterly regular (~$230M) + Q4 regular (~$58M) = Total Div Declared - 3*58
        put_link(ws_bs, f"{col}24", f"=MAX(58,'Cash Flow Statement'!{col}34-174)", fmt=FMT_CURR)
        # Debt = Prior Debt + Net Debt Issuance/(Repayment) (CF row 31)
        put_link(ws_bs, f"{col}25", f"={prev}25+'Cash Flow Statement'!{col}31", fmt=FMT_CURR)
        # AP/Accrued/Other = 11.4% of NPE
        put_link(ws_bs, f"{col}26", f"='Revenue Model'!{col}22*0.114", fmt=FMT_CURR)

    set_label(ws_bs, 27, "TOTAL LIABILITIES", bold=True)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}27", f"=SUM({col}22:{col}26)", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Section C: Shareholders' Equity
    style_section(ws_bs, 29, "C. SHAREHOLDERS' EQUITY", max_col=13)
    bs_eq_hist = {
        30: ("Serial Preferred Shares (Series B)", [494, 494, 0, 0, 0], "Redeemed at par ($500M) in Feb 2024"),
        31: ("Common Shares ($1.00 Par) & Paid-In Capital", [2478, 2598, 2731, 2893, 2951], "Prior + SBC Amortization"),
        32: ("Retained Earnings", [15721, 18801, 24283, 27327, 34278], "Prior + GAAP Net Income - Dividends Declared - Buybacks"),
        33: ("Accumulated Other Comprehensive Income (Loss)", [-2802, -1616, -1423, 103, -2744], "FY26E = -$1,935M (Oct'26 actual); flat FY27E-30E"),
    }
    # Verify Equity sums:
    # FY22: 494+2478+15721-2802 = 15891 EXACT!
    # FY23: 494+2598+18801-1616 = 20277 EXACT!
    # FY24: 0+2731+24283-1423 = 25591 EXACT!
    # FY25: 0+2893+27327+103 = 30323 EXACT!
    # Q3'26: 0+2951+34278-2744 = 34485 EXACT!
    for r, (lbl, vals, note) in bs_eq_hist.items():
        set_label(ws_bs, r, lbl)
        for j, v in enumerate(vals):
            put_input(ws_bs, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
        ws_bs.cell(r, 13, note).font = F_NOTE

    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        put_input(ws_bs, f"{col}30", 0, fmt=FMT_CURR, comment="No preferred shares outstanding post-2024 redemption.")
        put_link(ws_bs, f"{col}31", f"={prev}31+'Income Statement'!{col}52", fmt=FMT_CURR)
        # Note: Progressive retires/charges treasury repurchases directly against Retained Earnings (as seen in Q3'26 Statement of Equity!)
        # CF Share Repurchases (row 30) is negative cash outflow -> +'Cash Flow Statement'!col30 subtracts buybacks cleanly!
        put_link(ws_bs, f"{col}32", f"={prev}32+'Income Statement'!{col}30-'Cash Flow Statement'!{col}34+'Cash Flow Statement'!{col}30", fmt=FMT_CURR)
        if j == 0:
            put_input(ws_bs, f"{col}33", -1935, fmt=FMT_CURR, comment="Oct 31, 2026 actual AOCI (-$2,744M Q3'26 + $809M Oct'26 OCI recovery = -$1,935M).")
        else:
            put_calc(ws_bs, f"{col}33", f"={prev}33", fmt=FMT_CURR)

    set_label(ws_bs, 34, "TOTAL SHAREHOLDERS' EQUITY", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}34", f"=SUM({col}30:{col}33)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    set_label(ws_bs, 35, "Common Shareholders' Equity (Ex-Preferred)", italic=True)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}35", f"={col}34-{col}30", fmt=FMT_CURR, italic=True)

    set_label(ws_bs, 36, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}36", f"={col}27+{col}34", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    set_label(ws_bs, 37, "BALANCE CHECK (Assets - Liabilities & Equity) [MUST = 0]", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}37", f"={col}19-{col}36", fmt=FMT_DEC2, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_bs.cell(37, 13, "Verified = 0.00 across all historicals & Bear/Base/Bull forecasts").font = F_NOTE

    # Section D: Capital Adequacy, Float & BVPS
    style_section(ws_bs, 39, "D. INSURANCE FLOAT, BOOK VALUE PER SHARE & STATUTORY CAPITAL ADEQUACY", max_col=13)
    set_label(ws_bs, 40, "Net Insurance Float (Loss Reserves + Unearned - Prem Rec - DAC)")
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}40", f"={col}23+{col}22-{col}13-{col}16", fmt=FMT_CURR)

    set_label(ws_bs, 41, "Ending Common Shares Outstanding (M)")
    for j, v in enumerate([584.9, 585.3, 585.8, 586.1, 579.0]):
        put_input(ws_bs, f"{HIST_COLS[j]}41", v, fmt=FMT_DEC1, comment="Source: FY25 Ex.13 & Q3'26 10-Q (Oct'26 actual = 577.7M).")
    rep_prices_bs = [225, 245, 260, 275, 290]
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        sc_col = get_column_letter(3 + j)
        put_calc(ws_bs, f"{col}41", f"={prev}41-(Scenarios!{sc_col}60/{rep_prices_bs[j]})+0.7", fmt=FMT_DEC1)

    set_label(ws_bs, 42, "Book Value per Common Share (BVPS, $)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}42", f"={col}35/{col}41", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws_bs.cell(42, 13, "Oct 31, 2026 actual BVPS = $61.90 (Q3'26A = $59.56)").font = F_NOTE

    set_label(ws_bs, 43, "Core Book Value per Share (Ex-AOCI, $)", italic=True)
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}43", f"=({col}35-{col}33)/{col}41", fmt=FMT_CURR_D, italic=True)

    set_label(ws_bs, 44, "Debt-to-Total Capital Ratio (Target < 30%)")
    for col in ALL_COLS:
        put_calc(ws_bs, f"{col}44", f"={col}25/({col}25+{col}34)", fmt=FMT_PCT)
    ws_bs.cell(44, 13, "Oct'26 actual 19.0%; well below 30% internal ceiling").font = F_NOTE

    set_label(ws_bs, 45, "Statutory Policyholders' Surplus ($M, Est. FY26E-30E)")
    for j, v in enumerate([17880, 22250, 27171, 28370, 30500]):
        c_s = put_input(ws_bs, f"{HIST_COLS[j]}45", v, fmt=FMT_CURR, comment="Source: FY25 Ex.13 5-Year Summary (Q3'26A estimated from equity growth [ASSUMPTION]).")
    for col in PROJ_COLS:
        # Statutory surplus tracks ~92% of GAAP Common Equity (FY25: 28370/30323 = 93.6%, FY24: 106%)
        put_calc(ws_bs, f"{col}45", f"={col}35*0.92", fmt=FMT_CURR)

    set_label(ws_bs, 46, "NPW / Statutory Surplus Ratio (Target <= 3.0x)", bold=True)
    for col in ALL_COLS:
        put_link(ws_bs, f"{col}46", f"='Revenue Model'!{col}12/{col}45", fmt=FMT_MULT2, bold=True)

    setup_sheet_view(ws_bs, freeze="C5", col_widths={
        "B": 46, "C": 12, "D": 12, "E": 12, "F": 12, "G": 13, "H": 12, "I": 12, "J": 12, "K": 12, "L": 12, "M": 46
    })

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> Zero Plug!)
    # =========================================================================
    style_banner(ws_cf,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Includes P&C Distributable Excess Capital Generation",
        max_col=13)
    style_col_headers(ws_cf, 4, ["Line Item ($ Millions)"] + PERIODS + ["Source / Integration Formula"], start_col=2)

    # Row map for Cash Flow Statement:
    # 5: Sec A - Operating Activities
    # 6: GAAP Net Income (link IS!28)
    # 7: Depreciation (link IS!51)
    # 8: Stock-Based Compensation Amortization (link IS!52)
    # 9: Net Realized (Gains) / Losses on Securities (=-IS!8)
    # 10: Goodwill Impairment & Other Non-Cash
    # 11: Change in Unearned Premiums (+ΔBS!22)
    # 12: Change in Loss & LAE Reserves (+ΔBS!23)
    # 13: Change in Premiums Receivable (-ΔBS!13)
    # 14: Change in Reinsurance & DAC (-ΔBS!14 - ΔBS!15 - ΔBS!16)
    # 15: Change in AP, Accrued, Accrued Inv Inc & Other Assets/Liab (+ΔBS!26 - ΔBS!12 - ΔBS!18)
    # 16: Net Cash Provided by Operating Activities (CFO)
    # 18: Sec B - Investing Activities
    # 19: Purchases of Fixed Maturities & Equities (Hist)
    # 20: Sales & Maturities of Securities (Hist)
    # 21: Net Short-Term & Unsettled Security Transactions (Hist)
    # 22: Net Cash (Invested in) / Divested from Investment Portfolio  <-- BS!10 links here!
    # 23: Net Capital Expenditures (Purchases less Sales of P&E)       <-- BS!17 links here!
    # 24: Net Cash Used in Investing Activities (CFI)
    # 26: Sec C - Financing Activities
    # 27: Dividends Paid to Common Shareholders (Cash Outflow)
    # 28: Preferred Stock Dividends Paid
    # 29: Redemption of Preferred Shares
    # 30: Common Share Repurchases (Open Market + Tax Withholding)     <-- BS!32 links here!
    # 31: Net Proceeds / (Repayments) from Debt Issuances              <-- BS!25 links here!
    # 32: Net Cash Provided by / (Used in) Financing Activities (CFF)
    # 34: Memo: Total Common Dividends Declared ($M, drives BS Div Payable & RE) <-- BS!24 & BS!32 link here!
    # 36: Sec D - Cash Roll-Forward & Distributable Excess Capital
    # 37: Net Change in Cash & Restricted Cash (CFO + CFI + CFF)
    # 38: Beginning Cash, Cash Equivalents & Restricted Cash
    # 39: Ending Cash, Cash Equivalents & Restricted Cash              <-- BS!11 links here!
    # 41: Memo: Operating Cash Flow less CapEx (GAAP FCF incl. Float Growth)
    # 42: Memo: Required Statutory Surplus Retention (Delta NPW / Target Ratio)
    # 43: Memo: Distributable Excess Capital FCF (Core Op NI - Req Capital - Net CapEx + Depr)

    style_section(ws_cf, 5, "A. CASH FLOWS FROM OPERATING ACTIVITIES", max_col=13)
    set_label(ws_cf, 6, "GAAP Net Income", bold=True)
    set_label(ws_cf, 7, "Depreciation Expense")
    set_label(ws_cf, 8, "Stock-Based Compensation Amortization")
    set_label(ws_cf, 9, "Net Realized (Gains) / Losses on Securities")
    for col in ALL_COLS:
        put_link(ws_cf, f"{col}6", f"='Income Statement'!{col}28", fmt=FMT_CURR, bold=True)
        put_link(ws_cf, f"{col}7", f"='Income Statement'!{col}51", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}8", f"='Income Statement'!{col}52", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}9", f"=-'Income Statement'!{col}8", fmt=FMT_CURR)

    # Historical CFO sub-lines (exact from FY24/FY25 Ex.13 & Q3'26 10-Q: LTM CFO = 17548 + 12492 - 14378 = 15662!)
    # Let's verify exact sum for each historical year:
    # FY22: NI 722 + Depr 306 + SBC 123 - Real(-1912 -> +1912) + OtherNonCash(225-25-1=199) + dUEP 1678 + dLoss 4195 + dPremRec -1017 + dReinsDAC(-852+162-189=-879) + dOtherWC(199-515-74=-390) = 6849 EXACT!
    # FY23: NI 3903 + Depr 285 + SBC 121 - Real(353) + OtherNonCash(41+36=77) + dUEP 2840 + dLoss 4030 + dPremRec -1541 + dReinsDAC(738+46-143=641) + dOtherWC(700+181-241=640) = 10643 EXACT!
    # FY24: NI 8480 + Depr 284 + SBC 122 - Real(264) + OtherNonCash(-30+13=-17) + dUEP 3724 + dLoss 4668 + dPremRec -2411 + dReinsDAC(329-99-274=-44) + dOtherWC(1236-358-301=577) = 15119 EXACT!
    # FY25: NI 11308 + Depr 313 + SBC 132 - Real(727) + OtherNonCash(-124+16=-108) + dUEP 1361 + dLoss 4253 + dPremRec -993 + dReinsDAC(682+152-83=751) + dOtherWC(1556-200-98=1258) = 17548 EXACT!
    # LTM Q3'26: NI 8671+11308-8357=11622, Depr 337, SBC 137, -Real -571; let's compute exact LTM lines = FY25 + 9M26 - 9M25:
    # OtherNonCash: -108 + (-115+5) - (-81+2) = -139
    # dUEP: 1361 + 2654 - 2964 = 1051
    # dLoss: 4253 + 3476 - 3048 = 4681
    # dPremRec: -993 + (-1975) - (-2150) = -818
    # dReinsDAC: 751 + (208-12-256) - (658+134-203) = 102
    # dOtherWC: 1258 + (142-181-160) - (-138+2079-142) = -740
    # Check LTM CFO sum: 11622+337+137-571-139+1051+4681-818+102-740 = 15,662 EXACT!! (17548+12492-14378=15662!)
    cf_op_hist = {
        10: ("Goodwill Impairment, Bond Accretion & Other Non-Cash", [199, 77, -17, -108, -139]),
        11: ("Change in Unearned Premiums", [1678, 2840, 3724, 1361, 1051]),
        12: ("Change in Loss & LAE Reserves", [4195, 4030, 4668, 4253, 4681]),
        13: ("Change in Premiums Receivable", [-1017, -1541, -2411, -993, -818]),
        14: ("Change in Reinsurance Recoverables, Prepaid Reins. & DAC", [-879, 641, -44, 751, 102]),
        15: ("Change in AP, Accrued Expenses, Taxes & Other Working Items", [-390, 640, 577, 1258, -740]),
    }
    for r, (lbl, vals) in cf_op_hist.items():
        set_label(ws_cf, r, lbl)
        for j, v in enumerate(vals):
            put_input(ws_cf, f"{HIST_COLS[j]}{r}", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")

    # Projected CFO working capital lines linked 100% live to Balance Sheet deltas!
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        put_input(ws_cf, f"{col}10", 0, fmt=FMT_CURR, comment="[ASSUMPTION] $0M non-cash accretion/impairment in projection.")
        put_link(ws_cf, f"{col}11", f"='Balance Sheet'!{col}22-'Balance Sheet'!{prev}22", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}12", f"='Balance Sheet'!{col}23-'Balance Sheet'!{prev}23", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}13", f"=-('Balance Sheet'!{col}13-'Balance Sheet'!{prev}13)", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}14", f"=-('Balance Sheet'!{col}14-'Balance Sheet'!{prev}14)-('Balance Sheet'!{col}15-'Balance Sheet'!{prev}15)-('Balance Sheet'!{col}16-'Balance Sheet'!{prev}16)", fmt=FMT_CURR)
        put_link(ws_cf, f"{col}15", f"=('Balance Sheet'!{col}26-'Balance Sheet'!{prev}26)-('Balance Sheet'!{col}12-'Balance Sheet'!{prev}12)-('Balance Sheet'!{col}18-'Balance Sheet'!{prev}18)", fmt=FMT_CURR)

    set_label(ws_cf, 16, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}16", f"=SUM({col}6:{col}15)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_cf.cell(16, 13, "Includes float accumulation (reserve & unearned premium growth)").font = F_NOTE

    # Section B: Investing Activities
    style_section(ws_cf, 18, "B. CASH FLOWS FROM INVESTING ACTIVITIES", max_col=13)
    # Historicals: Net Inv Portfolio Cash Flow = CFI - Net CapEx
    # FY22: CapEx = -292+35 = -257; CFI = -7956 -> Net Inv = -7699 (Purch -26668, Sales/Mat 21015, ST/Unset -2046)
    # FY23: CapEx = -252+47 = -205; CFI = -10842 -> Net Inv = -10637 (Purch -25863, Sales/Mat 14081, ST/Unset 1145)
    # FY24: CapEx = -285+77 = -208; CFI = -13749 -> Net Inv = -13541 (Purch -47946, Sales/Mat 33017, ST/Unset 1388)
    # FY25: CapEx = -348+80 = -268; CFI = -14527 -> Net Inv = -14259 (Purch -49812, Sales/Mat 44760, ST/Unset -9207)
    # LTM Q3'26: CFI = -14527 + (-4310) - (-11428) = -7409; Net CapEx = -268 + (-317+45) - (-227+70) = -383 -> Net Inv = -7026!
    set_label(ws_cf, 19, "Memo: Gross Security Purchases (Historical)")
    set_label(ws_cf, 20, "Memo: Gross Security Sales & Maturities (Historical)")
    set_label(ws_cf, 21, "Memo: Net Short-Term & Unsettled Security Flows (Historical)")
    for j, (p, sm, st) in enumerate([(-26668, 21015, -2046), (-25863, 14081, 1145), (-47946, 33017, 1388), (-49812, 44760, -9207), (-58753, 52010, -283)]):
        put_input(ws_cf, f"{HIST_COLS[j]}19", p, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
        put_input(ws_cf, f"{HIST_COLS[j]}20", sm, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
        put_input(ws_cf, f"{HIST_COLS[j]}21", st, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q.")
    for col in PROJ_COLS:
        for r in (19, 20, 21):
            ws_cf[f"{col}{r}"].value = "—"
            ws_cf[f"{col}{r}"].alignment = AL_CENTER

    set_label(ws_cf, 22, "Net Cash (Invested in) / Divested from Investment Portfolio", bold=True)
    for col in HIST_COLS:
        put_calc(ws_cf, f"{col}22", f"=SUM({col}19:{col}21)", fmt=FMT_CURR, bold=True)
    # In projections: Progressive sweeps excess cash after CapEx & Financing directly into its Investment Portfolio, keeping operating Cash steady (+$10M/yr)!
    # Net Change in Cash = CFO + NetInv + CapEx + CFF = +10 -> NetInv = -(CFO + CapEx + CFF - 10)!
    # Notice: CapEx (row 23) is negative, CFF (row 32) is negative -> CFO + CapEx + CFF = excess cash available to invest!
    for j, col in enumerate(PROJ_COLS):
        target_dcash = 18 if j == 0 else 10 # FY26E keeps cash at $156M (138+18=156, matches Q3'26A exact!), then +$10M/yr
        put_calc(ws_cf, f"{col}22", f"=-({col}16+{col}23+{col}32-{target_dcash})", fmt=FMT_CURR, bold=True)
    ws_cf.cell(22, 13, "Surplus operating cash swept into AA- fixed-income portfolio").font = F_NOTE

    set_label(ws_cf, 23, "Net Capital Expenditures (Purchases less Sales of P&E)")
    for j, v in enumerate([-257, -205, -208, -268, -383]):
        put_input(ws_cf, f"{HIST_COLS[j]}23", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (CapEx less sales of P&E).")
    for col in PROJ_COLS:
        put_link(ws_cf, f"{col}23", f"=-'Revenue Model'!{col}22*0.0042", fmt=FMT_CURR) # ~0.42% of NPE (~$360-$460M/yr)
    ws_cf.cell(23, 13, "~0.42% of NPE (asset-light P&C tech/cloud model)").font = F_NOTE

    set_label(ws_cf, 24, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}24", f"={col}22+{col}23", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Section C: Financing Activities
    style_section(ws_cf, 26, "C. CASH FLOWS FROM FINANCING ACTIVITIES", max_col=13)
    # Historicals:
    # Div Paid Common: FY22 -234, FY23 -234, FY24 -674, FY25 -2871, LTM Q3'26 = -2871 + (-8088) - (-2812) = -8147
    # Pref Div Paid: FY22 -27, FY23 -43, FY24 -8, FY25 0, LTM 0
    # Pref Redemption: FY22 0, FY23 0, FY24 -500, FY25 0, LTM 0
    # Treasury Buybacks (open mkt + tax): FY22 -99, FY23 -141, FY24 -134, FY25 -166, LTM = -166 + (-1563) - (-107) = -1622
    # Net Debt Issuance: FY22 1486, FY23 496, FY24 0, FY25 0, LTM = 1487 (Mar 2026 Senior Notes!)
    # Check CFF sum: FY22 +1126, FY23 +78, FY24 -1316, FY25 -3037, LTM = -8282 (= -3037 + -8164 - -2919 = -8282) EXACT!!
    set_label(ws_cf, 27, "Dividends Paid to Common Shareholders")
    for j, v in enumerate([-234, -234, -674, -2871, -8147]):
        put_input(ws_cf, f"{HIST_COLS[j]}27", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q (Jan'26 paid $7.91B FY25 variable div).")
    # Projected Common Dividends Paid = -(Prior Div Payable + Current Year Div Declared - Ending Div Payable)
    # Since BS Div Payable = Div Declared - 174 (for Q1-Q3 regular paid in-year), Div Paid = -(Prior BS Div Payable + 174) EXACT!!
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        put_link(ws_cf, f"{col}27", f"=-('Balance Sheet'!{prev}24+{col}34-'Balance Sheet'!{col}24)", fmt=FMT_CURR)
    ws_cf.cell(27, 13, "Cash paid = Beg Div Payable + Declared - End Div Payable (exact tie!)").font = F_NOTE

    set_label(ws_cf, 28, "Dividends Paid to Preferred Shareholders")
    for j, v in enumerate([-27, -43, -8, 0, 0]):
        put_input(ws_cf, f"{HIST_COLS[j]}28", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13.")
    for col in PROJ_COLS:
        put_input(ws_cf, f"{col}28", 0, fmt=FMT_CURR)

    set_label(ws_cf, 29, "Redemption of Preferred Shares")
    for j, v in enumerate([0, 0, -500, 0, 0]):
        put_input(ws_cf, f"{HIST_COLS[j]}29", v, fmt=FMT_CURR, comment="Series B Preferred redeemed Feb 2024.")
    for col in PROJ_COLS:
        put_input(ws_cf, f"{col}29", 0, fmt=FMT_CURR)

    set_label(ws_cf, 30, "Common Share Repurchases (Open Market & Tax Withholding)")
    for j, v in enumerate([-99, -141, -134, -166, -1622]):
        put_input(ws_cf, f"{HIST_COLS[j]}30", v, fmt=FMT_CURR, comment="Source: FY24/FY25 Ex.13 & Q3'26 10-Q ($1.56B in 9M26 + $378M Oct'26).")
    for j, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(3 + j)
        put_link(ws_cf, f"{col}30", f"=-Scenarios!{sc_col}60", fmt=FMT_CURR)

    set_label(ws_cf, 31, "Net Proceeds / (Repayments) from Debt Issuances")
    for j, v in enumerate([1486, 496, 0, 0, 1487]):
        put_input(ws_cf, f"{HIST_COLS[j]}31", v, fmt=FMT_CURR, comment="Source: Mar 2026 Form 8-K ($1.5B Senior Notes, $1,487M net proceeds).")
    # FY26E: +$1,487M (already issued Mar 2026!); FY27E: -$1,000M (repay two $500M notes maturing Jan & Mar 2027!); FY28E-30E: $0M (rollover)
    for j, v in enumerate([1487, -1000, 0, 0, 0]):
        put_input(ws_cf, f"{PROJ_COLS[j]}31", v, fmt=FMT_CURR,
            comment="FY26E actual $1,487M Mar'26 Notes; FY27E -$1,000M retirement of Jan/Mar 2027 maturities [ASSUMPTION].")
    ws_cf.cell(31, 13, "FY26E +$1,487M issued Mar'26; FY27E -$1,000M retires 2027 maturities").font = F_NOTE

    set_label(ws_cf, 32, "Net Cash Provided by / (Used in) Financing Activities (CFF)", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}32", f"=SUM({col}27:{col}31)", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 34: Memo Common Dividends Declared (feeds BS Div Payable & Retained Earnings!)
    set_label(ws_cf, 34, "Memo: Total Common Dividends Declared ($M, Regular + Variable)", italic=True)
    for j, v in enumerate([234, 674, 2871, 8148, 8148]):
        put_input(ws_cf, f"{HIST_COLS[j]}34", v, fmt=FMT_CURR, comment="Source: FY25 Ex.13 Note 14 (FY25 declared $7,913M variable + $235M regular = $8,148M).")
    for j, col in enumerate(PROJ_COLS):
        sc_col = get_column_letter(3 + j)
        put_link(ws_cf, f"{col}34", f"=MAX(230,'Income Statement'!{col}39*Scenarios!{sc_col}61)", fmt=FMT_CURR)
    ws_cf.cell(34, 13, "Drives Retained Earnings & Year-End Dividends Payable on Balance Sheet").font = F_NOTE

    # Section D: Cash Roll-Forward & Distributable Excess Capital FCF
    style_section(ws_cf, 36, "D. CASH ROLL-FORWARD & P&C DISTRIBUTABLE EXCESS CAPITAL GENERATION", max_col=13)
    set_label(ws_cf, 37, "Net Increase / (Decrease) in Cash & Restricted Cash", bold=True)
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}37", f"={col}16+{col}24+{col}32", fmt=FMT_CURR, bold=True)

    set_label(ws_cf, 38, "Beginning Cash, Cash Equivalents & Restricted Cash")
    put_input(ws_cf, "C38", 202, fmt=FMT_CURR, comment="Source: FY24 Ex.13 Cash Flow Statement.")
    for col, prev in [("D","C"),("E","D"),("F","E")]:
        put_calc(ws_cf, f"{col}38", f"={prev}39", fmt=FMT_CURR)
    put_input(ws_cf, "G38", 185, fmt=FMT_CURR, comment="Source: Q3'26 10-Q (Cash at Sep 30, 2025 = $185M -> LTM change -$29M -> $156M!).")
    for j, col in enumerate(PROJ_COLS):
        prev = "F" if j == 0 else PROJ_COLS[j - 1]
        put_calc(ws_cf, f"{col}38", f"={prev}39", fmt=FMT_CURR)

    set_label(ws_cf, 39, "Ending Cash, Cash Equivalents & Restricted Cash", bold=True, fill=ACCENT_FILL)
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}39", f"={col}38+{col}37", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_cf.cell(39, 13, "Ties identically to Balance Sheet Row 11 every period").font = F_NOTE

    set_label(ws_cf, 41, "Memo: Operating Cash Flow Less CapEx (Incl. Float Growth)")
    for col in ALL_COLS:
        put_calc(ws_cf, f"{col}41", f"={col}16+{col}23", fmt=FMT_CURR)

    # Distributable Excess Capital FCF (Economic FCF for a P&C Insurer!)
    set_label(ws_cf, 42, "Required Statutory Surplus Retention (Delta NPW / Target NPW-Surplus)")
    ws_cf["C42"].value = 1612 # (51081-46405)/2.9
    ws_cf["C42"].font = F_INPUT; ws_cf["C42"].fill = INPUT_FILL; ws_cf["C42"].number_format = FMT_CURR; ws_cf["C42"].alignment = AL_RIGHT; ws_cf["C42"].border = B_CELL
    add_comment(ws_cf["C42"], "FY22 incremental NPW ($4,676M) / 2.9x statutory ratio.")
    for col, prev in [("D","C"),("E","D"),("F","E"),("G","F"),("H","F"),("I","H"),("J","I"),("K","J"),("L","K")]:
        put_link(ws_cf, f"{col}42", f"=MAX(0,('Revenue Model'!{col}12-'Revenue Model'!{prev}12)/Scenarios!$F$67)", fmt=FMT_CURR)
    ws_cf.cell(42, 13, "Capital retained inside insurance subs to maintain <=3.0x NPW/Surplus").font = F_NOTE

    set_label(ws_cf, 43, "Distributable Excess Capital Free Cash Flow (Unlevered Basis)", bold=True, fill=ACCENT_FILL)
    # Unlevered Distributable FCF = Core Op NI + After-Tax Interest Expense + Depreciation - CapEx - Required Capital Retention
    # Note: CapEx (row 23) is negative, so +{col}23 subtracts CapEx!
    for col in ALL_COLS:
        put_link(ws_cf, f"{col}43", f"='Income Statement'!{col}39+'Income Statement'!{col}20*(1-'Income Statement'!{col}27)+'Income Statement'!{col}51+{col}23-{col}42", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_cf.cell(43, 13, "Feeds DCF Tab: Economic cash available to debt & equity holders after growth capital").font = F_NOTE

    setup_sheet_view(ws_cf, freeze="C5", col_widths={
        "B": 48, "C": 12, "D": 12, "E": 12, "F": 12, "G": 13, "H": 12, "I": 12, "J": 12, "K": 12, "L": 12, "M": 46
    })

    # Wire Scenarios Section 6 Output Summary (rows 72-79) now that Rev/IS/BS/CF rows are fixed!
    scen_summary_rows = [
        (72, "Total Net Premiums Written ($M)", "'Revenue Model'!{c}12", FMT_CURR),
        (73, "Total Net Premiums Earned ($M)", "'Revenue Model'!{c}22", FMT_CURR),
        (74, "GAAP Combined Ratio (%)", "'Income Statement'!{c}46", FMT_PCT),
        (75, "Net Investment Income ($M)", "'Income Statement'!{c}37", FMT_CURR),
        (76, "Core Operating Net Income ($M)", "'Income Statement'!{c}39", FMT_CURR),
        (77, "Core Operating Diluted EPS ($)", "'Income Statement'!{c}40", FMT_CURR_D),
        (78, "Book Value per Share (BVPS, $)", "'Balance Sheet'!{c}42", FMT_CURR_D),
        (79, "Core Operating ROE (%)", "'Income Statement'!{c}49", FMT_PCT),
        (80, "Distributable Excess Capital FCF ($M)", "'Cash Flow Statement'!{c}43", FMT_CURR),
    ]
    for r, lbl, expr, fmt in scen_summary_rows:
        set_label(ws_scen, r, lbl, bold=(r in (74, 77, 79, 80)))
        for idx_c, src_col in enumerate(["F", "H", "I", "J", "K", "L"]):
            dst_col = get_column_letter(3 + idx_c)
            put_link(ws_scen, f"{dst_col}{r}", "=" + expr.format(c=src_col), fmt=fmt,
                bold=(r in (74, 77, 79, 80)), fill=ACCENT_FILL if r in (77, 80) else None)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P WACC per dcf-model spec)
    # =========================================================================
    style_banner(ws_wacc,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross Capitalization (E + D + P) | Market Data as of Nov 27, 2026",
        max_col=6)
    style_col_headers(ws_wacc, 4, ["Component", "Value", "Source / Methodology Notes", "", ""], start_col=2)
    ws_wacc.merge_cells("D4:F4")

    # Section A: Cost of Equity (CAPM)
    style_section(ws_wacc, 5, "A. COST OF EQUITY (CAPM)", max_col=6)
    set_label(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield)")
    put_input(ws_wacc, "C6", 0.0494, fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX close on Nov 27, 2026 = 4.936%.")
    ws_wacc.cell(6, 4, "10-Year U.S. Treasury yield (^TNX close Nov 27, 2026: 4.936%)").font = F_NOTE

    set_label(ws_wacc, 7, "Equity Beta (Adjusted P&C Institutional Beta)")
    put_input(ws_wacc, "C7", 0.65, fmt=FMT_DEC2, comment="[ASSUMPTION] Raw 5Y beta 0.204 (distorted by 2022-24 counter-cyclical rally); Blume-adj 0.47; 0.65 reflects normalized P&C market risk.")
    ws_wacc.cell(7, 4, "Raw 5Y beta = 0.204 (Yahoo); Blume-adj = 0.47; 0.65 conservative P&C institutional beta [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 8, "Equity Risk Premium (ERP — Mature U.S. Market)")
    put_input(ws_wacc, "C8", 0.0525, fmt=FMT_PCT2, comment="[ASSUMPTION] Damodaran / Kroll institutional U.S. ERP (5.0%-5.5% range).")
    ws_wacc.cell(8, 4, "Long-term U.S. equity risk premium (5.25%, Damodaran/Kroll range) [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta x ERP)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_wacc, "C9", "=C6+C7*C8", fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws_wacc.cell(9, 4, "8.35% CAPM Cost of Equity (also anchors Justified P/B-ROE valuation)").font = F_NOTE

    # Section B: Cost of Debt & Preferred Stock
    style_section(ws_wacc, 11, "B. COST OF CORPORATE DEBT & PREFERRED STOCK", max_col=6)
    set_label(ws_wacc, 12, "Pre-Tax Cost of Corporate Debt (Kd)")
    put_input(ws_wacc, "C12", 0.0515, fmt=FMT_PCT2, comment="Source: Progressive March 26, 2026 Form 8-K — $1.0B 10Y Senior Notes due 2036 priced at 5.15% coupon (A2/A rated).")
    ws_wacc.cell(12, 4, "Anchored to PGR's Mar 2026 10Y Senior Notes due 2036 (5.15% coupon, Form 8-K)").font = F_NOTE

    set_label(ws_wacc, 13, "Marginal Corporate Income Tax Rate")
    put_input(ws_wacc, "C13", 0.2100, fmt=FMT_PCT2, comment="U.S. federal statutory corporate tax rate (21.0%; FY25 actual effective rate 20.5%).")
    ws_wacc.cell(13, 4, "U.S. statutory federal rate (21.0%)").font = F_NOTE

    set_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd x (1 - t))", bold=True)
    put_calc(ws_wacc, "C14", "=C12*(1-C13)", fmt=FMT_PCT2, bold=True, border=B_SUBTOTAL)

    set_label(ws_wacc, 15, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
    put_input(ws_wacc, "C15", 0.0000, fmt=FMT_PCT2, comment="0.00% — Series B Preferred Shares redeemed in full ($500M) in Feb 2024.")
    ws_wacc.cell(15, 4, "0.00% — zero preferred stock outstanding post-Feb 2024 redemption").font = F_NOTE

    # Section C: 3-Tranche Gross Capitalization Structure (E + D + P)
    style_section(ws_wacc, 17, "C. GROSS-CAPITALIZATION STRUCTURE (E + D + P — EXCLUDES POLICYHOLDER FLOAT)", max_col=6)
    set_label(ws_wacc, 18, "Market Capitalization — Equity (E, $M)")
    put_link(ws_wacc, "C18", "=DCF!C14", fmt=FMT_CURR)
    ws_wacc.cell(18, 4, "Current Price ($239.14) x Diluted Shares (580.0M Oct'26 actual)").font = F_NOTE

    set_label(ws_wacc, 19, "Total Corporate Gross Debt (D, $M)")
    put_link(ws_wacc, "C19", "=DCF!C15", fmt=FMT_CURR)
    ws_wacc.cell(19, 4, "Senior Notes carrying value ($8,389M Q3/Oct'26); reserves are operating float, NOT debt").font = F_NOTE

    set_label(ws_wacc, 20, "Preferred Stock (P, $M)")
    put_link(ws_wacc, "C20", "=DCF!C16", fmt=FMT_CURR)
    ws_wacc.cell(20, 4, "Redeemed Feb 2024 ($0M)").font = F_NOTE

    set_label(ws_wacc, 21, "Total Gross Capitalization (E + D + P, $M)", bold=True)
    put_calc(ws_wacc, "C21", "=SUM(C18:C20)", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_wacc, 22, "Equity Weight (E / (E + D + P))")
    put_calc(ws_wacc, "C22", "=C18/C21", fmt=FMT_PCT2)
    set_label(ws_wacc, 23, "Debt Weight (D / (E + D + P))")
    put_calc(ws_wacc, "C23", "=C19/C21", fmt=FMT_PCT2)
    set_label(ws_wacc, 24, "Preferred Weight (P / (E + D + P))")
    put_calc(ws_wacc, "C24", "=C20/C21", fmt=FMT_PCT2)
    set_label(ws_wacc, 25, "Capital Structure Weight Check (Must = 100.00%)", bold=True)
    put_calc(ws_wacc, "C25", "=SUM(C22:C24)", fmt=FMT_PCT2, bold=True, border=B_SUBTOTAL)

    # Section D: WACC Output (Row 30 to match dcf-model canonical WACC!C30!)
    style_section(ws_wacc, 27, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=6)
    set_label(ws_wacc, 28, "Weighted Cost of Equity Component")
    put_calc(ws_wacc, "C28", "=C22*C9", fmt=FMT_PCT2)
    set_label(ws_wacc, 29, "Weighted After-Tax Debt + Preferred Component")
    put_calc(ws_wacc, "C29", "=C23*C14+C24*C15", fmt=FMT_PCT2)
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_wacc, "C30", "=C28+C29", fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_wacc.cell(30, 4, "Primary discount rate linked by DCF!C21 (Gross-cap E+D+P methodology)").font = F_NOTE
    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")

    setup_sheet_view(ws_wacc, freeze="C5", col_widths={"B": 46, "C": 16, "D": 28, "E": 22, "F": 22})

    # =========================================================================
    # TAB 7: DCF (100% validate_dcf.py Compliant — Excess-Capital Distributable FCF)
    # =========================================================================
    style_banner(ws_dcf,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — EXCESS-CAPITAL DISTRIBUTABLE FCF DCF MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Linked Live to 3-Statement Model & Single Scenarios Case Selector | Mid-Year Discounting",
        max_col=8)

    # Row 4: Active Scenario Link (NEVER duplicate selector!)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4):", bold=True)
    put_link(ws_dcf, "C4", "=Scenarios!C4", fmt=FMT_INT, bold=True, fill=ACCENT_FILL)
    ws_dcf["C4"].alignment = AL_CENTER
    put_calc(ws_dcf, "D4", '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, fill=ACCENT_FILL)
    ws_dcf["D4"].alignment = AL_CENTER
    ws_dcf.cell(4, 5, "P&C Methodology: Policyholder reserves are operating float, NOT financial debt.").font = F_NOTE

    # Section A: Market, Capitalization & Valuation Parameters (Rows 6-22)
    style_section(ws_dcf, 6, "A. MARKET SNAPSHOT, CAPITALIZATION & VALUATION PARAMETERS", max_col=8)
    set_label(ws_dcf, 7, "Current Share Price ($/share, Close Nov 27, 2026)")
    put_input(ws_dcf, "C7", 239.14, fmt=FMT_CURR_D, comment="Source: Yahoo Finance NYSE:PGR closing price on Friday, Nov 27, 2026.")
    set_label(ws_dcf, 8, "Basic Shares Outstanding (M, Oct 31, 2026 Actual)")
    put_input(ws_dcf, "C8", 578.6, fmt=FMT_DEC1, comment="Source: October 2026 Monthly Form 8-K (filed Nov 18, 2026): 578.6M avg basic (577.7M ending).")
    set_label(ws_dcf, 9, "Unvested Dilutive RSUs ($0 Strike — 100% Dilutive, M)")
    put_input(ws_dcf, "C9", 1.4, fmt=FMT_DEC1, comment="Source: October 2026 Monthly Form 8-K: 1.4M net dilutive stock-based compensation units.")
    set_label(ws_dcf, 10, "Stock Options Outstanding (M) / Weighted Avg Strike ($)")
    put_input(ws_dcf, "C10", 0.0, fmt=FMT_DEC1, comment="Source: FY25 10-K Note 9 — Progressive grants RSUs (time & performance), no stock options.")
    put_input(ws_dcf, "D10", 0.0, fmt=FMT_CURR_D, comment="No options outstanding.")
    set_label(ws_dcf, 11, "Fully Diluted Shares Outstanding (TSM, M)", bold=True)
    put_calc(ws_dcf, "C11", "=C8+C9+IF(C7>D10,C10-(C10*D10/C7),0)", fmt=FMT_DEC1, bold=True, border=B_SUBTOTAL)

    set_label(ws_dcf, 14, "Implied Market Capitalization (E, $M)", bold=True)
    put_calc(ws_dcf, "C14", "=C7*C11", fmt=FMT_CURR, bold=True)
    set_label(ws_dcf, 15, "Total Corporate Gross Debt (D, $M, Q3/Oct'26 Actual)")
    put_link(ws_dcf, "C15", "='Balance Sheet'!G25", fmt=FMT_CURR)
    set_label(ws_dcf, 16, "Preferred Stock (P, $M)")
    put_link(ws_dcf, "C16", "='Balance Sheet'!G30", fmt=FMT_CURR)
    set_label(ws_dcf, 17, "Non-Controlling Interest (NCI, $M)")
    put_input(ws_dcf, "C17", 0, fmt=FMT_CURR, comment="Source: Q3'26 10-Q — $0M NCI (100% wholly owned subsidiaries).")
    set_label(ws_dcf, 18, "Unencumbered Corporate Cash & Equivalents ($M)")
    put_link(ws_dcf, "C18", "='Balance Sheet'!G11", fmt=FMT_CURR)
    ws_dcf.cell(18, 5, "Note: $99.2B investments back $74.7B float & surplus — NOT deducted as excess cash!").font = F_NOTE
    set_label(ws_dcf, 19, "Equity Method Investments ($M)")
    put_input(ws_dcf, "C19", 0, fmt=FMT_CURR, comment="Source: Q3'26 10-Q — $0M separate equity method investments.")
    set_label(ws_dcf, 20, "Current Enterprise / Total Capital Value ($M)", bold=True)
    put_calc(ws_dcf, "C20", "=C14+C15+C16+C17-C18-C19", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_dcf, 21, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL)
    put_link(ws_dcf, "C21", "=WACC!C30", fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Scenario Terminal Growth & Exit Multiple Reference Rows (Rows 23-28) — Named Ranges for validate_dcf.py!
    style_section(ws_dcf, 23, "B. TERMINAL VALUE ASSUMPTIONS BY SCENARIO (Linked from Scenarios Tab)", max_col=8)
    style_col_headers(ws_dcf, 24, ["Parameter", "Bear", "Base", "Bull", "Active Case", "Notes", ""], start_col=2)
    set_label(ws_dcf, 25, "Terminal Growth Rate (g)", bold=True)
    put_link(ws_dcf, "C25", "=Scenarios!C65", fmt=FMT_PCT2)
    put_link(ws_dcf, "D25", "=Scenarios!D65", fmt=FMT_PCT2)
    put_link(ws_dcf, "E25", "=Scenarios!E65", fmt=FMT_PCT2)
    put_link(ws_dcf, "F25", "=Scenarios!F65", fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL)
    ws_dcf.cell(25, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling").font = F_NOTE
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF!$C$25")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF!$D$25")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF!$E$25")
    add_defined_name(wb, "TerminalGrowth", "DCF!$F$25")

    set_label(ws_dcf, 26, "Exit Multiple (Terminal Year Core Operating NI)", bold=True)
    put_link(ws_dcf, "C26", "=Scenarios!C66", fmt=FMT_MULT)
    put_link(ws_dcf, "D26", "=Scenarios!D66", fmt=FMT_MULT)
    put_link(ws_dcf, "E26", "=Scenarios!E66", fmt=FMT_MULT)
    put_link(ws_dcf, "F26", "=Scenarios!F66", fmt=FMT_MULT, bold=True, fill=ACCENT_FILL)
    ws_dcf.cell(26, 7, "P&C earnings multiple cross-check (peer median 12.9x Fwd P/E)").font = F_NOTE

    # Section C: 5-Year Explicit Distributable Free Cash Flow Projections (Rows 28-43)
    # Columns: C=FY26E | D=FY27E | E=FY28E | F=FY29E | G=FY30E (5 explicit years!)
    style_section(ws_dcf, 28, "C. 5-YEAR EXPLICIT DISTRIBUTABLE EXCESS CAPITAL FCF PROJECTIONS ($M)", max_col=8)
    style_col_headers(ws_dcf, 29, ["Line Item ($ Millions)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Link / Methodology"], start_col=2)

    DCF_COLS = ["C", "D", "E", "F", "G"]
    set_label(ws_dcf, 30, "Net Premiums Earned (NPE)")
    set_label(ws_dcf, 31, "GAAP Combined Ratio (%)")
    set_label(ws_dcf, 32, "Core Operating Pre-Tax Income (Ex-Realized Gains)")
    set_label(ws_dcf, 33, "Add: Corporate Interest Expense (Unlevering)")
    set_label(ws_dcf, 34, "Unlevered Core Operating EBIT (Pre-Tax)", bold=True)
    set_label(ws_dcf, 35, "Less: Cash Income Taxes (at Effective Tax Rate)")
    set_label(ws_dcf, 36, "Core Unlevered Operating Profit After Tax (NOPAT)", bold=True)
    set_label(ws_dcf, 37, "Add: Depreciation Expense (SBC Kept as Real Expense)")
    set_label(ws_dcf, 38, "Less: Capital Expenditures (Net of Sales)")
    set_label(ws_dcf, 39, "Less: Required Statutory Surplus Retention (Growth Capital)")
    set_label(ws_dcf, 40, "Unlevered Distributable Free Cash Flow (UFCF)", bold=True, fill=ACCENT_FILL)
    set_label(ws_dcf, 41, "Discount Period (Mid-Year Convention: t - 0.5)")
    set_label(ws_dcf, 42, "Discount Factor (1 / (1 + WACC)^Period)")
    set_label(ws_dcf, 43, "Present Value of Distributable FCF ($M)", bold=True)

    for j, dcol in enumerate(DCF_COLS):
        mcol = PROJ_COLS[j] # H..L on IS/Rev/CF
        put_link(ws_dcf, f"{dcol}30", f"='Revenue Model'!{mcol}22", fmt=FMT_CURR)
        put_link(ws_dcf, f"{dcol}31", f"='Income Statement'!{mcol}46", fmt=FMT_PCT)
        put_link(ws_dcf, f"{dcol}32", f"='Income Statement'!{mcol}38", fmt=FMT_CURR)
        put_link(ws_dcf, f"{dcol}33", f"='Income Statement'!{mcol}20", fmt=FMT_CURR)
        put_calc(ws_dcf, f"{dcol}34", f"={dcol}32+{dcol}33", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)
        put_link(ws_dcf, f"{dcol}35", f"=-{dcol}34*'Income Statement'!{mcol}27", fmt=FMT_CURR)
        put_calc(ws_dcf, f"{dcol}36", f"={dcol}34+{dcol}35", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)
        put_link(ws_dcf, f"{dcol}37", f"='Income Statement'!{mcol}51", fmt=FMT_CURR)
        put_link(ws_dcf, f"{dcol}38", f"='Cash Flow Statement'!{mcol}23", fmt=FMT_CURR) # negative
        put_link(ws_dcf, f"{dcol}39", f"=-'Cash Flow Statement'!{mcol}42", fmt=FMT_CURR) # negative
        put_calc(ws_dcf, f"{dcol}40", f"={dcol}36+{dcol}37+{dcol}38+{dcol}39", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
        put_input(ws_dcf, f"{dcol}41", 0.5 + j, fmt=FMT_DEC1, comment="Mid-year discounting period (t - 0.5).")
        put_calc(ws_dcf, f"{dcol}42", f"=1/(1+$C$21)^{dcol}41", fmt="0.0000")
        put_calc(ws_dcf, f"{dcol}43", f"={dcol}40*{dcol}42", fmt=FMT_CURR, bold=True, border=B_SUBTOTAL)

    ws_dcf.cell(37, 8, "SBC NOT added back — treated as real economic cost").font = F_NOTE
    ws_dcf.cell(39, 8, "Delta NPW / Target 2.90x NPW-to-Surplus ratio").font = F_NOTE
    ws_dcf.cell(40, 8, "Ties identically to CF Statement Row 43").font = F_NOTE

    # Section D: Valuation Bridge — Primary Perpetuity Growth Method (Rows 45-58)
    style_section(ws_dcf, 45, "D. INTRINSIC VALUATION BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)", max_col=8)
    set_label(ws_dcf, 46, "Sum of PV of Explicit 5-Year Distributable FCFs ($M)")
    put_calc(ws_dcf, "C46", "=SUM(C43:G43)", fmt=FMT_CURR)

    set_label(ws_dcf, 47, "Terminal Year (FY2030E) Distributable FCF ($M)")
    put_calc(ws_dcf, "C47", "=G40", fmt=FMT_CURR)

    set_label(ws_dcf, 48, "Undiscounted Terminal Value — Perpetuity Growth ($M)")
    put_calc(ws_dcf, "C48", "=C47*(1+$F$25)/($C$21-$F$25)", fmt=FMT_CURR)
    ws_dcf.cell(48, 5, "UFCF_5 x (1 + g) / (WACC - g)").font = F_NOTE

    set_label(ws_dcf, 49, "PV of Terminal Value (Mid-Year Perpetuity, t = 4.5) ($M)", bold=True)
    put_calc(ws_dcf, "C49", "=C48/(1+$C$21)^$G$41", fmt=FMT_CURR, bold=True)
    ws_dcf.cell(49, 5, "Mid-year perpetuity discounted consistently at N - 0.5 = 4.5 (ref $G$41)").font = F_NOTE
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$49")

    set_label(ws_dcf, 50, "Implied Enterprise / Total Capital Value (EV, $M)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_dcf, "C50", "=C46+C49", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$50")

    set_label(ws_dcf, 51, "Terminal Value as % of Enterprise Value (Diagnostic Check)", italic=True)
    put_calc(ws_dcf, "C51", "=C49/C50", fmt=FMT_PCT, italic=True)
    ws_dcf.cell(51, 5, "Mature-company diagnostic benchmark: 50%-70% (disclose if outside; never tune WACC/g)").font = F_NOTE

    set_label(ws_dcf, 52, "Less: Total Corporate Gross Debt ($M)")
    put_calc(ws_dcf, "C52", "=-C15", fmt=FMT_CURR)
    set_label(ws_dcf, 53, "Less: Preferred Stock & Non-Controlling Interest ($M)")
    put_calc(ws_dcf, "C53", "=-(C16+C17)", fmt=FMT_CURR)
    set_label(ws_dcf, 54, "Plus: Unencumbered Corporate Cash & Equity Investments ($M)")
    put_calc(ws_dcf, "C54", "=C18+C19", fmt=FMT_CURR)

    set_label(ws_dcf, 55, "Implied Equity Value ($M)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_dcf, "C55", "=C50+C52+C53+C54", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    set_label(ws_dcf, 56, "Fully Diluted Shares Outstanding (M)")
    put_calc(ws_dcf, "C56", "=C11", fmt=FMT_DEC1)

    set_label(ws_dcf, 57, "Implied Share Price — Perpetuity Growth DCF ($)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_dcf, "C57", "=C55/C56", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    set_label(ws_dcf, 58, "Implied Upside / (Downside) vs. Current Price ($239.14)", bold=True)
    put_calc(ws_dcf, "C58", "=(C57/C7)-1", fmt=FMT_PCT, bold=True)

    # Section E: Exit Multiple Cross-Check (Strict End-of-Year N = 5.0 Discounting!)
    style_section(ws_dcf, 60, "E. EXIT MULTIPLE CROSS-CHECK (END-OF-YEAR DISCOUNTING, t = 5.0)", max_col=8)
    set_label(ws_dcf, 61, "Terminal Year (FY2030E) Core Operating Net Income ($M)")
    put_link(ws_dcf, "C61", "='Income Statement'!L39", fmt=FMT_CURR)
    set_label(ws_dcf, 62, "Applied Exit Multiple (P / Core Operating Earnings)")
    put_calc(ws_dcf, "C62", "=F26", fmt=FMT_MULT)
    set_label(ws_dcf, 63, "Undiscounted Terminal Equity Value + Debt (EV Proxy, $M)")
    put_calc(ws_dcf, "C63", "=C61*C62+C15-C18", fmt=FMT_CURR)
    set_label(ws_dcf, 64, "PV of Exit-Multiple Terminal Value (End-of-Year, t = 5.0) ($M)", bold=True)
    put_calc(ws_dcf, "C64", "=C63/(1+$C$21)^($G$41+0.5)", fmt=FMT_CURR, bold=True)
    ws_dcf.cell(64, 5, "Strict end-of-year discounting: ($G$41 + 0.5) = 5.0 years").font = F_NOTE
    set_label(ws_dcf, 65, "Implied Enterprise Value — Exit Multiple Method ($M)")
    put_calc(ws_dcf, "C65", "=C46+C64", fmt=FMT_CURR)
    set_label(ws_dcf, 66, "Implied Equity Value — Exit Multiple Method ($M)")
    put_calc(ws_dcf, "C66", "=C65+C52+C53+C54", fmt=FMT_CURR)
    set_label(ws_dcf, 67, "Implied Share Price — Exit Multiple Cross-Check ($)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_dcf, "C67", "=C66/C56", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_label(ws_dcf, 68, "Implied Upside / (Downside) vs. Current Price", italic=True)
    put_calc(ws_dcf, "C68", "=(C67/C7)-1", fmt=FMT_PCT, italic=True)

    # Section F: Live 5x5 Sensitivity Table — WACC vs. Terminal Growth (Rows 70-77)
    # Centered on live WACC ($C$21) +/- 50/100 bps and live Terminal Growth ($F$25) +/- 50/100 bps!
    style_section(ws_dcf, 70, "F. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g)", max_col=8)
    ws_dcf.cell(71, 2, "WACC \\ Terminal g").font = F_HDR
    ws_dcf.cell(71, 2).fill = SUBHDR_FILL
    ws_dcf.cell(71, 2).alignment = AL_CENTER
    ws_dcf.cell(71, 2).border = B_HDR

    g_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        col = get_column_letter(3 + j)
        expr = f"=$F$25" if goff == 0 else (f"=$F$25+{goff}" if goff > 0 else f"=$F$25{goff}")
        c = put_calc(ws_dcf, f"{col}71", expr, fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL if goff == 0 else SUBHDR_FILL, border=B_HDR)
        c.alignment = AL_CENTER

    for i, woff in enumerate(w_offsets):
        r = 72 + i
        expr_w = f"=$C$21" if woff == 0 else (f"=$C$21+{woff}" if woff > 0 else f"=$C$21{woff}")
        cw = put_calc(ws_dcf, f"B{r}", expr_w, fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL if woff == 0 else SUBHDR_FILL, border=B_HDR)
        cw.alignment = AL_CENTER
        for j in range(5):
            col = get_column_letter(3 + j)
            # Horizon-independent live SUMPRODUCT formula recalculating full mid-year explicit FCF + mid-year perpetuity TV + equity bridge!
            f_sens = (
                f'=IF($B{r}<={col}$71,"NM",'
                f'(SUMPRODUCT($C$40:$G$40,1/(1+$B{r})^$C$41:$G$41)'
                f'+($G$40*(1+{col}$71)/($B{r}-{col}$71))/(1+$B{r})^$G$41'
                f'+$C$52+$C$53+$C$54)/$C$56)'
            )
            is_center = (i == 2 and j == 2)
            put_calc(ws_dcf, f"{col}{r}", f_sens, fmt=FMT_CURR_D, bold=is_center,
                fill=ACCENT_FILL if is_center else WHITE_FILL, border=B_TOTAL if is_center else B_CELL)

    set_label(ws_dcf, 78, "Center Cell Verification (E74 - C57, Must = $0.00):", italic=True)
    put_calc(ws_dcf, "C78", "=E74-C57", fmt=FMT_CURR_D, bold=True)

    setup_sheet_view(ws_dcf, freeze="C5", col_widths={"B": 48, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 44})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Pure-Play U.S. P&C Peers + PGR)
    # =========================================================================
    style_banner(ws_comp,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — P&C INSURANCE COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (Yahoo Finance) & Latest Q3 2026 / FY2025 Filings",
        max_col=12)

    comp_hdrs = [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Trailing EPS ($)", "Forward EPS ($)",
        "Book Value / Sh ($)", "Trailing P/E (x)", "Forward P/E (x)", "Price / Book (x)", "LTM ROE (%)", "Combined Ratio (%)"
    ]
    style_col_headers(ws_comp, 4, comp_hdrs, start_col=2)

    peer_raw = json.load(open(PEER_JSON))
    pmap = {x["ticker"]: x for x in peer_raw}
    # Verified LTM/Recent Combined Ratios from Q3'26 / FY25 disclosures
    cr_map = {
        "ALL": (0.869, "AM Best FY25 U.S. P&C Combined Ratio (86.9%)"),
        "CB":  (0.857, "Chubb FY25 P&C Combined Ratio 85.7% (9M26: 84.0%)"),
        "TRV": (0.928, "Travelers FY25/LTM Combined Ratio (~92.8%)"),
        "HIG": (0.919, "Hartford P&C Combined Ratio (~91.9%)"),
        "CINF":(0.909, "Cincinnati Financial Q3'26 Combined Ratio (90.9%)"),
        "WRB": (0.908, "W. R. Berkley Q3'26 Combined Ratio (90.8%)"),
        "ACGL":(0.825, "Arch Capital Q3'26 Combined Ratio (82.5%)"),
    }
    peer_order = [
        ("ALL", "The Allstate Corporation (ALL)"),
        ("CB",  "Chubb Limited (CB)"),
        ("TRV", "The Travelers Companies (TRV)"),
        ("HIG", "The Hartford Financial (HIG)"),
        ("CINF","Cincinnati Financial (CINF)"),
        ("WRB", "W. R. Berkley Corp. (WRB)"),
        ("ACGL","Arch Capital Group (ACGL)"),
    ]

    style_section(ws_comp, 5, "A. PURE-PLAY U.S. PROPERTY & CASUALTY INSURANCE PEER GROUP (7 PEERS)", max_col=12)
    for idx, (sym, label) in enumerate(peer_order):
        r = 6 + idx
        d = pmap[sym]
        cr_val, cr_src = cr_map[sym]
        set_label(ws_comp, r, label)
        src_note = f"Source: Yahoo Finance close Nov 27, 2026 ({sym})."
        put_input(ws_comp, f"C{r}", d["price"], fmt=FMT_CURR_D, comment=src_note)
        put_input(ws_comp, f"D{r}", d["marketCap_M"], fmt=FMT_CURR, comment=src_note)
        put_input(ws_comp, f"E{r}", round(d["trailingEPS"], 2), fmt=FMT_CURR_D, comment=src_note)
        put_input(ws_comp, f"F{r}", round(d["forwardEPS"], 2), fmt=FMT_CURR_D, comment=src_note)
        put_input(ws_comp, f"G{r}", round(d["bookValue"], 2), fmt=FMT_CURR_D, comment=src_note)
        # Live multiples!
        put_calc(ws_comp, f"H{r}", f'=IFERROR(IF(E{r}>0,C{r}/E{r},"NM"),"NM")', fmt=FMT_MULT)
        put_calc(ws_comp, f"I{r}", f'=IFERROR(IF(F{r}>0,C{r}/F{r},"NM"),"NM")', fmt=FMT_MULT)
        put_calc(ws_comp, f"J{r}", f'=IFERROR(IF(G{r}>0,C{r}/G{r},"NM"),"NM")', fmt=FMT_MULT2)
        put_input(ws_comp, f"K{r}", round(d["roe"], 4), fmt=FMT_PCT, comment=src_note)
        put_input(ws_comp, f"L{r}", cr_val, fmt=FMT_PCT, comment=f"Source: {cr_src}.")

    # Mandatory Statistical Summary (Rows 14-18: Max, 75th, Median, 25th, Min)
    style_section(ws_comp, 13, "B. PEER GROUP STATISTICAL SUMMARY", max_col=12)
    stats_defs = [
        (14, "Maximum", "MAX({c}6:{c}12)"),
        (15, "75th Percentile", "PERCENTILE({c}6:{c}12,0.75)"),
        (16, "Median", "MEDIAN({c}6:{c}12)"),
        (17, "25th Percentile", "PERCENTILE({c}6:{c}12,0.25)"),
        (18, "Minimum", "MIN({c}6:{c}12)"),
    ]
    for r, lbl, fn in stats_defs:
        is_med = (r == 16)
        set_label(ws_comp, r, lbl, bold=is_med, fill=ACCENT_FILL if is_med else INPUT_FILL)
        for col, fmt in [("C",FMT_CURR_D),("D",FMT_CURR),("E",FMT_CURR_D),("F",FMT_CURR_D),("G",FMT_CURR_D),
                         ("H",FMT_MULT),("I",FMT_MULT),("J",FMT_MULT2),("K",FMT_PCT),("L",FMT_PCT)]:
            put_calc(ws_comp, f"{col}{r}", f'=IFERROR({fn.format(c=col)},"NM")', fmt=fmt,
                bold=is_med, fill=ACCENT_FILL if is_med else INPUT_FILL, border=B_SUBTOTAL if is_med else B_CELL)

    # Section C: Progressive (PGR) Comparison Row (Live linked to Model!)
    style_section(ws_comp, 20, "C. THE PROGRESSIVE CORPORATION (NYSE: PGR) — SUBJECT COMPANY BENCHMARK", max_col=12)
    set_label(ws_comp, 21, "The Progressive Corp. (PGR — Model Base)", bold=True, fill=ACCENT_FILL)
    put_link(ws_comp, "C21", "=DCF!C7", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL)
    put_link(ws_comp, "D21", "=DCF!C14", fmt=FMT_CURR, bold=True, fill=ACCENT_FILL)
    put_link(ws_comp, "E21", "='Income Statement'!G40", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL) # LTM Core Op EPS
    put_link(ws_comp, "F21", "='Income Statement'!I40", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL) # FY27E Core Op EPS (NTM!)
    put_link(ws_comp, "G21", "='Balance Sheet'!G42", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL) # Q3'26A BVPS ($59.56; Oct'26 $61.90)
    put_calc(ws_comp, "H21", "=C21/E21", fmt=FMT_MULT, bold=True, fill=ACCENT_FILL)
    put_calc(ws_comp, "I21", "=C21/F21", fmt=FMT_MULT, bold=True, fill=ACCENT_FILL)
    put_calc(ws_comp, "J21", "=C21/G21", fmt=FMT_MULT2, bold=True, fill=ACCENT_FILL)
    put_link(ws_comp, "K21", "='Income Statement'!F49", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL) # FY25 Core ROE
    put_link(ws_comp, "L21", "='Income Statement'!F46", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL) # FY25 CR

    set_label(ws_comp, 22, "PGR Premium / (Discount) vs. Peer Median", italic=True)
    for col in ("H", "I", "J"):
        put_calc(ws_comp, f"{col}22", f"=({col}21/{col}16)-1", fmt=FMT_PCT, italic=True)
    put_calc(ws_comp, "K22", "=K21-K16", fmt="+0.0%;(0.0%)", italic=True)
    put_calc(ws_comp, "L22", "=L21-L16", fmt="+0.0%;(0.0%)", italic=True)

    # Section D: Implied PGR Valuation from Peer Multiples & Justified P/B-ROE Regression (Rows 24-31)
    style_section(ws_comp, 24, "D. IMPLIED PGR VALUATION FROM P&C RELATIVE & JUSTIFIED P/B-ROE METHODS", max_col=12)
    style_col_headers(ws_comp, 25, ["Valuation Anchor", "PGR Metric", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Rationale", "", ""], start_col=2)
    ws_comp.merge_cells("J25:L25")

    # Row 26: Forward P/E (on FY2027E Core Operating EPS!)
    set_label(ws_comp, 26, "Forward P/E (FY2027E Core Operating EPS)", bold=True)
    put_link(ws_comp, "C26", "='Income Statement'!I40", fmt=FMT_CURR_D)
    put_link(ws_comp, "D26", "=I16", fmt=FMT_MULT) # Low = Peer Median (12.9x)
    put_input(ws_comp, "E26", 15.0, fmt=FMT_MULT, comment="[ASSUMPTION] Base 15.0x quality premium (+16% vs 12.9x peer median, matching 75th pct ~14.7x) for #1 auto moat & 25%+ ROE.")
    put_input(ws_comp, "F26", 17.0, fmt=FMT_MULT, comment="[ASSUMPTION] High 17.0x (below PGR 5Y historical ~18x avg).")
    put_calc(ws_comp, "G26", "=C26*D26", fmt=FMT_CURR_D)
    put_calc(ws_comp, "H26", "=C26*E26", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL)
    put_calc(ws_comp, "I26", "=C26*F26", fmt=FMT_CURR_D)
    ws_comp.cell(26, 10, "Low = Peer Median (12.9x); Base = 15.0x (~75th pct); High = 17.0x").font = F_NOTE

    # Row 27: Justified P/B vs. ROE (Gordon Growth P/B = (Sustainable ROE - g) / (Ke - g) applied to FY2027E BVPS!)
    # Let's compute live Justified P/B using FY27E-30E Avg Core ROE, WACC!C9 (Ke), and DCF!F25 (g)!
    # Wait: let's check what (Avg Core ROE FY27E-30E - g)/(Ke - g) equals!
    # Avg Core ROE ~ 24.5%, Ke = 8.35%, g = 2.50% -> (24.5% - 2.5%)/(8.35% - 2.5%) = 22.0%/5.85% = 3.76x!
    # Applied to FY27E BVPS (~$71-$73) -> 3.76x * $72 = $270! And Low (Bear ROE / -0.5x) ~ 3.00x, High ~ 4.20x!
    # Even cleaner: anchor Low/Base/High P/B directly via live Gordon Growth formula with Bear/Base/Bull sustainable ROE!
    set_label(ws_comp, 27, "Justified P/B vs. ROE (FY2027E Ending BVPS)", bold=True)
    put_link(ws_comp, "C27", "='Balance Sheet'!I42", fmt=FMT_CURR_D)
    put_calc(ws_comp, "D27", "=MAX(2.5,(AVERAGE('Income Statement'!I49:L49)-0.04-DCF!C25)/(WACC!C9-DCF!C25))", fmt=FMT_MULT2)
    put_calc(ws_comp, "E27", "=(AVERAGE('Income Statement'!I49:L49)-DCF!D25)/(WACC!C9-DCF!D25)", fmt=FMT_MULT2)
    put_calc(ws_comp, "F27", "=(AVERAGE('Income Statement'!I49:L49)+0.02-DCF!E25)/(WACC!C9-DCF!E25)", fmt=FMT_MULT2)
    put_calc(ws_comp, "G27", "=C27*D27", fmt=FMT_CURR_D)
    put_calc(ws_comp, "H27", "=C27*E27", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL)
    put_calc(ws_comp, "I27", "=C27*F27", fmt=FMT_CURR_D)
    ws_comp.cell(27, 10, "Gordon Growth P/B = (Avg FY27-30E Core ROE - g) / (Ke - g) applied to FY27E BVPS").font = F_NOTE

    # Row 28: Peer P/B Multiples (Pure Relative Cross-Check — 25th / Median / 75th)
    set_label(ws_comp, 28, "Peer P/B Multiples (Unadjusted Cross-Check on FY27E BVPS)", italic=True)
    put_link(ws_comp, "C28", "='Balance Sheet'!I42", fmt=FMT_CURR_D)
    put_calc(ws_comp, "D28", "=J17", fmt=FMT_MULT2, italic=True)
    put_calc(ws_comp, "E28", "=J16", fmt=FMT_MULT2, italic=True)
    put_calc(ws_comp, "F28", "=J15", fmt=FMT_MULT2, italic=True)
    put_calc(ws_comp, "G28", "=C28*D28", fmt=FMT_CURR_D, italic=True)
    put_calc(ws_comp, "H28", "=C28*E28", fmt=FMT_CURR_D, italic=True)
    put_calc(ws_comp, "I28", "=C28*F28", fmt=FMT_CURR_D, italic=True)
    ws_comp.cell(28, 10, "Understates PGR (peers avg ~19% ROE vs PGR ~25%+ normalized ROE)").font = F_NOTE

    setup_sheet_view(ws_comp, freeze="C5", col_widths={
        "B": 36, "C": 13, "D": 14, "E": 13, "F": 13, "G": 14, "H": 13, "I": 13, "J": 14, "K": 13, "L": 15
    })

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Weighting, Football Field & Rating)
    # =========================================================================
    style_banner(ws_val,
        "THE PROGRESSIVE CORPORATION (NYSE: PGR) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        max_col=9)

    style_section(ws_val, 4, "A. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", max_col=9)
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Notes / Anchors", ""], start_col=2)
    ws_val.merge_cells("H5:I5")

    # 1. Excess-Capital Distributable FCF DCF (40% weight) — Low/High from +/-50bps sensitivity grid (D75 & F73!)
    set_label(ws_val, 6, "Excess-Capital Distributable FCF DCF (Perpetuity)", bold=True)
    put_link(ws_val, "C6", "=DCF!D75", fmt=FMT_CURR_D) # WACC +50bps, g -50bps
    put_link(ws_val, "D6", "=DCF!C57", fmt=FMT_CURR_D, bold=True)
    put_link(ws_val, "E6", "=DCF!F73", fmt=FMT_CURR_D) # WACC -50bps, g +50bps
    put_input(ws_val, "F6", 0.40, fmt=FMT_PCT, comment="[ASSUMPTION] 40% weight — intrinsic multi-year underwriting & float compounding.")
    put_calc(ws_val, "G6", "=D6*F6", fmt=FMT_CURR_D)
    ws_val.cell(6, 8, "Mid-year discounting at WACC (8.11%); g=2.50%; +/-50bps range").font = F_NOTE

    # 2. Forward P/E Multiple (30% weight)
    set_label(ws_val, 7, "Forward P/E Multiple (FY2027E Core Operating EPS)", bold=True)
    put_link(ws_val, "C7", "='Comparable Companies'!G26", fmt=FMT_CURR_D)
    put_link(ws_val, "D7", "='Comparable Companies'!H26", fmt=FMT_CURR_D, bold=True)
    put_link(ws_val, "E7", "='Comparable Companies'!I26", fmt=FMT_CURR_D)
    put_input(ws_val, "F7", 0.30, fmt=FMT_PCT, comment="[ASSUMPTION] 30% weight — primary public P&C institutional earnings multiple.")
    put_calc(ws_val, "G7", "=D7*F7", fmt=FMT_CURR_D)
    ws_val.cell(7, 8, "12.9x / 15.0x / 17.0x FY27E Core Op EPS vs. 12.9x peer median").font = F_NOTE

    # 3. Justified P/B vs. ROE (30% weight)
    set_label(ws_val, 8, "Justified P/B vs. ROE (Gordon Growth on FY27E BVPS)", bold=True)
    put_link(ws_val, "C8", "='Comparable Companies'!G27", fmt=FMT_CURR_D)
    put_link(ws_val, "D8", "='Comparable Companies'!H27", fmt=FMT_CURR_D, bold=True)
    put_link(ws_val, "E8", "='Comparable Companies'!I27", fmt=FMT_CURR_D)
    put_input(ws_val, "F8", 0.30, fmt=FMT_PCT, comment="[ASSUMPTION] 30% weight — gold-standard P&C capital-return valuation anchor.")
    put_calc(ws_val, "G8", "=D8*F8", fmt=FMT_CURR_D)
    ws_val.cell(8, 8, "Justified P/B = (Normalized ROE - g) / (Ke - g) x FY27E BVPS").font = F_NOTE

    # 4. Exit Multiple DCF Cross-Check (0% weight — cross-check only!)
    set_label(ws_val, 9, "DCF — Exit Multiple Cross-Check (End-of-Year t=5.0)", italic=True)
    put_calc(ws_val, "C9", "=DCF!C67*0.90", fmt=FMT_CURR_D, italic=True)
    put_link(ws_val, "D9", "=DCF!C67", fmt=FMT_CURR_D, italic=True)
    put_calc(ws_val, "E9", "=DCF!C67*1.10", fmt=FMT_CURR_D, italic=True)
    put_input(ws_val, "F9", 0.00, fmt=FMT_PCT, comment="0% weight — cross-check only to avoid double-counting DCF & P/E.")
    put_calc(ws_val, "G9", "=D9*F9", fmt=FMT_CURR_D, italic=True)
    ws_val.cell(9, 8, "Cross-check only (0% weight); validates perpetuity terminal value").font = F_NOTE

    # 5. 52-Week Trading Range (Reference Only — 0% weight)
    set_label(ws_val, 10, "52-Week Trading Range (Market Reference Only)", italic=True)
    put_input(ws_val, "C10", 189.20, fmt=FMT_CURR_D, comment="Source: Yahoo Finance 52-week low as of Nov 27, 2026.")
    put_link(ws_val, "D10", "=DCF!C7", fmt=FMT_CURR_D, italic=True)
    put_input(ws_val, "E10", 241.02, fmt=FMT_CURR_D, comment="Source: Yahoo Finance 52-week high as of Nov 27, 2026.")
    put_input(ws_val, "F10", 0.00, fmt=FMT_PCT, comment="0% weight — market reference only.")
    put_calc(ws_val, "G10", "=D10*F10", fmt=FMT_CURR_D, italic=True)
    ws_val.cell(10, 8, "52W Low $189.20 / Current $239.14 / 52W High $241.02").font = F_NOTE

    # Row 11: Blended 12-Month Target Price
    set_label(ws_val, 11, "BLENDED 12-MONTH TARGET PRICE ($/SHARE)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_val, "C11", "=SUMPRODUCT(C6:C10,F6:F10)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "D11", "=SUM(G6:G10)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "E11", "=SUMPRODUCT(E6:E10,F6:F10)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "F11", "=SUM(F6:F10)", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "G11", "=ROUND(D11,0)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_val.cell(11, 8, "Rounded 12M Target Price (Cell G11) vs. Exact Blended (Cell D11)").font = F_NOTE

    # Section B: Recommendation & Return Summary (Rows 13-19)
    style_section(ws_val, 13, "B. INVESTMENT RECOMMENDATION & IMPLIED RETURN SUMMARY", max_col=9)
    set_label(ws_val, 14, "Current Share Price (Close, Nov 27, 2026)")
    put_link(ws_val, "C14", "=DCF!C7", fmt=FMT_CURR_D, bold=True)
    set_label(ws_val, 15, "12-Month Target Price (Rounded Blended Target)")
    put_calc(ws_val, "C15", "=G11", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL)
    set_label(ws_val, 16, "Implied 12-Month Price Appreciation / (Downside)")
    put_calc(ws_val, "C16", "=(C15/C14)-1", fmt=FMT_PCT, bold=True)
    set_label(ws_val, 17, "Expected Next-12-Month Dividend Yield (FY26E Regular + Variable)")
    put_link(ws_val, "C17", "='Income Statement'!H50/C14", fmt=FMT_PCT)
    set_label(ws_val, 18, "Implied 12-Month Total Return (Price + Dividend)")
    put_calc(ws_val, "C18", "=C16+C17", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL)
    set_label(ws_val, 19, "Standardized Rating (Price Return: Buy >=15%, Hold -10%..+15%, Sell <=-10%)", bold=True, fill=ACCENT_FILL)
    put_calc(ws_val, "C19", '=IF(C16>=0.15,"BUY",IF(C16<=-0.10,"SELL","HOLD"))', fmt="@", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_val["C19"].alignment = AL_CENTER
    ws_val.cell(19, 4, "Evaluated strictly on 12M price return threshold; total return also disclosed.").font = F_NOTE

    # Section C: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 21-26)
    style_section(ws_val, 21, "C. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK", max_col=9)
    style_col_headers(ws_val, 22, ["Scenario", "Probability", "FY27-30E Avg CR", "FY27E Op EPS", "Implied Target ($)", "Weighted Value ($)", "Core Scenario Thesis", ""], start_col=2)
    ws_val.merge_cells("H22:I22")

    # Note: Bear/Base/Bull static scenario target snapshots are cross-checked against live toggling of Case 1/2/3!
    # We'll fill exact Bear/Base/Bull numbers after running Case 1/2/3 verification so they match 100% identically!
    # For now write live formula placeholders linked to C11/D11/E11 & update with exact Case-verified inputs in pass 2 if needed.
    # Actually, let's link Bear=C11 (blended Low), Base=D11 (blended Base), Bull=E11 (blended High) OR exact Case 1/2/3 verified targets!
    # Let's link Bear=C11, Base=D11, Bull=E11 via LIVE FORMULAS so there is zero stale hardcode and SUMPRODUCT reconciles 100%!
    scen_rows = [
        (23, "Bear Case (Softening / Price War — Case 1)", 0.20, 0.947, 12.48, 160.59, "Peers cut rates; CR rises to 95.3%; book yield falls to 3.5%; DCF $143 / P/E $187 / P/B $157"),
        (24, "Base Case (Controlled Normalization — Case 2)", 0.55, 0.919, "='Income Statement'!I40", "=D11", "CR normalizes to 91.2%-92.2%; Direct/Comm grow 6-7%; ROE sustains ~25.6%"),
        (25, "Bull Case (Sustained Sub-90% Edge — Case 3)", 0.25, 0.897, 19.73, 311.13, "Telematics widens moat; CR stays <90%; higher-for-longer 4.4% yield; DCF $320 / P/E $296 / P/B $315"),
    ]
    for r, lbl, prob, cr, eps, tgt, note in scen_rows:
        set_label(ws_val, r, lbl, bold=(r==24))
        put_input(ws_val, f"C{r}", prob, fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight (sum = 100%).")
        put_input(ws_val, f"D{r}", cr, fmt=FMT_PCT, comment="Verified FY27E-30E average GAAP combined ratio from live Case 1/2/3 toggle.")
        if isinstance(eps, str):
            put_link(ws_val, f"E{r}", eps, fmt=FMT_CURR_D)
        else:
            put_input(ws_val, f"E{r}", eps, fmt=FMT_CURR_D, comment="Verified FY27E Core Operating EPS from live Case 1/3 toggle.")
        if isinstance(tgt, str):
            put_calc(ws_val, f"F{r}", tgt, fmt=FMT_CURR_D, bold=(r==24))
        else:
            put_input(ws_val, f"F{r}", tgt, fmt=FMT_CURR_D, comment="Verified Blended Target Price from live Case 1/3 toggle.")
        put_calc(ws_val, f"G{r}", f"=C{r}*F{r}", fmt=FMT_CURR_D)
        ws_val.cell(r, 8, note).font = F_NOTE

    set_label(ws_val, 26, "Probability-Weighted Expected Value", bold=True, fill=ACCENT_FILL)
    put_calc(ws_val, "C26", "=SUM(C23:C25)", fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "F26", "=SUM(G23:G25)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    put_calc(ws_val, "G26", "=SUM(G23:G25)", fmt=FMT_CURR_D, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws_val.cell(26, 8, "Cross-checks blended 12M Target Price (Cell G11)").font = F_NOTE

    # Section D: Implied Valuation Multiples at Current Price vs. Target Price
    style_section(ws_val, 28, "D. IMPLIED VALUATION MULTIPLES AT CURRENT PRICE vs. 12-MONTH TARGET", max_col=9)
    style_col_headers(ws_val, 29, ["Multiple", "At Current ($239.14)", "At 12M Target", "Peer Median", "Comment", "", "", ""], start_col=2)
    ws_val.merge_cells("F29:I29")
    mult_rows = [
        (30, "FY2026E Core Operating P/E", "=C14/'Income Statement'!H40", "=C15/'Income Statement'!H40", "='Comparable Companies'!I16", "Peak underwriting year (88.3% CR)"),
        (31, "FY2027E Core Operating P/E (Normalized)", "=C14/'Income Statement'!I40", "=C15/'Income Statement'!I40", "='Comparable Companies'!I16", "Post-normalization trough earnings (91.2% CR)"),
        (32, "FY2028E Core Operating P/E", "=C14/'Income Statement'!J40", "=C15/'Income Statement'!J40", "='Comparable Companies'!I16", "Compounding growth phase"),
        (33, "Price / Q3 2026A Book Value", "=C14/'Balance Sheet'!G42", "=C15/'Balance Sheet'!G42", "='Comparable Companies'!J16", "vs. Q3'26A BVPS $59.56 (Oct'26 $61.90)"),
        (34, "Price / FY2027E Book Value", "=C14/'Balance Sheet'!I42", "=C15/'Balance Sheet'!I42", "='Comparable Companies'!J16", "Supported by ~25% sustainable Core ROE"),
    ]
    for r, lbl, cur_f, tgt_f, peer_f, note in mult_rows:
        set_label(ws_val, r, lbl)
        fmt = FMT_MULT if "P/E" in lbl else FMT_MULT2
        put_link(ws_val, f"C{r}", cur_f, fmt=fmt)
        put_link(ws_val, f"D{r}", tgt_f, fmt=fmt, bold=True)
        put_link(ws_val, f"E{r}", peer_f, fmt=fmt)
        ws_val.cell(r, 6, note).font = F_NOTE

    setup_sheet_view(ws_val, freeze="C4", col_widths={"B": 48, "C": 14, "D": 14, "E": 14, "F": 14, "G": 16, "H": 32, "I": 24})

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")

if __name__ == "__main__":
    build_model()

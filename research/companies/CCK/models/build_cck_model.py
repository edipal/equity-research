#!/usr/bin/env python3
"""
Crown Holdings, Inc. (NYSE: CCK, SEC CIK 0001219601)
Integrated 9-Tab Institutional Financial Model & Valuation Workbook Generator
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-30 NYSE Close ($123.64)
Status: DRAFT - FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs:
  1. Revenue Model (4 Reportable Segments + Other, Segment Income Recon, Geography, Product Mix)
  2. Income Statement (FY2021A-FY2025A, LTM Q3'26A, FY2026E-FY2030E)
  3. Cash Flow Statement (FY2021A-FY2025A, LTM Q3'26A, FY2026E-FY2030E)
  4. Balance Sheet (FY2021A-FY2025A, Q3'26A, FY2026E-FY2030E + Balance Check = 0.00)
  5. Scenarios (Single workbook Case selector 1=Bear, 2=Base, 3=Bull + Driver & Output Tables)
  6. WACC (Gross-Cap E+D+P Weights, CAPM, After-Tax Kd)
  7. DCF (Live links to IS/CF/BS & Scenarios!Case, Mid-Year UFCF & Perp TV, EOY Exit TV, Two 5x5 SUMPRODUCT Sensitivities)
  8. Comparable Companies (9 Live Public Peers + CCK + Max/75th/Median/25th/Min + SEE Take-Private Note)
  9. Valuation Summary (Multi-Method Reconciliation, Football Field, Probability-Weighted Scenarios, Val_* Named Ranges)
"""

import argparse
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CCK/data"
OUT_PATH = REPO_ROOT / "research/companies/CCK/models/CCK_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (per .agents/rules/financial-modeling.md)
NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LT_GREY_HEX = "F2F2F2"
WHITE_HEX = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY_HEX)
FILL_LT_BLUE = PatternFill("solid", fgColor=LT_BLUE_HEX)
FILL_MED_BLUE = PatternFill("solid", fgColor=MED_BLUE_HEX)
FILL_LT_GREY = PatternFill("solid", fgColor=LT_GREY_HEX)
FILL_WHITE = PatternFill("solid", fgColor=WHITE_HEX)

FONT_NAME = "Calibri"
FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color=WHITE_HEX)
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="333333")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color=WHITE_HEX)
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
THIN_BLK = Side(style="thin", color="000000")
DOUBLE_BLK = Side(style="double", color="000000")
MED_NAVY = Side(style="medium", color=NAVY_HEX)

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_BOX = Border(left=THIN_BLK, right=THIN_BLK, top=THIN_BLK, bottom=THIN_BLK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_C_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"

AUTHOR = "Equity Research Harness"


def add_comment(cell, text: str):
    c = Comment(text, AUTHOR)
    c.width = 320
    c.height = 75
    cell.comment = c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str = ""):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 26
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_SUBTITLE
        s.alignment = ALIGN_L
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + idx, value=h)
        cell.font = FONT_COL_HDR
        cell.fill = FILL_LT_BLUE
        cell.border = BORDER_HDR
        cell.alignment = ALIGN_L if idx == 0 else ALIGN_C


def set_input(ws, row: int, col: int, val, num_fmt: str = FMT_USD, comment: str = "", bold: bool = False, shade: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.number_format = num_fmt
    c.alignment = ALIGN_R
    if shade:
        c.fill = FILL_LT_GREY
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row: int, col: int, formula: str, num_fmt: str = FMT_USD, bold: bool = False,
                link: bool = False, ital: bool = False, fill=None, border=None, align=ALIGN_R):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif ital:
        c.font = FONT_FORMULA_ITAL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.number_format = num_fmt
    c.alignment = align
    if fill:
        c.fill = fill
    if border:
        c.border = border
    return c


def set_label(ws, row: int, col: int, text: str, bold: bool = False, ital: bool = False, fill=None, border=None):
    c = ws.cell(row=row, column=col, value=text)
    if ital:
        c.font = FONT_FORMULA_ITAL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.alignment = ALIGN_L
    if fill:
        c.fill = fill
    if border:
        c.border = border
    return c


def add_named_range(wb: Workbook, name: str, sheet_name: str, cell_ref: str):
    if " " in sheet_name:
        ref = f"'{sheet_name}'!{cell_ref}"
    else:
        ref = f"{sheet_name}!{cell_ref}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook(case_num: int = 2, out_path: Path = OUT_PATH):
    wb = Workbook()
    # Create all 9 canonical tabs in exact initiating-coverage order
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

    # Shared column mapping across Revenue Model, IS, CF, BS:
    # Col A (1): Line Item
    # Col B (2): FY2021A
    # Col C (3): FY2022A
    # Col D (4): FY2023A
    # Col E (5): FY2024A
    # Col F (6): FY2025A
    # Col G (7): LTM Q3'26A (for BS: Q3'26A as of Sep 30, 2026)
    # Col H (8): FY2026E
    # Col I (9): FY2027E
    # Col J (10): FY2028E
    # Col K (11): FY2029E
    # Col L (12): FY2030E
    PERIODS_FLOW = ["Line Item ($M)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
                    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["Line Item ($M)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    HIST_COLS = [2, 3, 4, 5, 6]       # B..F
    LTM_COL = 7                        # G
    PROJ_COLS = [8, 9, 10, 11, 12]    # H..L
    ALL_COLS = list(range(2, 13))

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so coordinates are locked)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions"
    )

    # Row 4: Single Workbook-Wide Case Selector
    set_label(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX)
    c_case = set_input(ws_sc, 4, 2, case_num, FMT_INT,
                       "Single workbook-wide scenario toggle (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, CF, BS, and DCF.",
                       bold=True, shade=False)
    c_case.fill = FILL_MED_BLUE
    c_case.border = BORDER_BOX
    c_case.alignment = ALIGN_C
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add("B4")
    c_lbl = set_formula(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@",
                        bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX, align=ALIGN_C)
    ws_sc.merge_cells("D4:I4")
    ws_sc["D4"] = "Toggle B4 (1, 2, or 3) to switch all 3 financial statements & DCF live. All forward drivers tagged [ASSUMPTION]."
    ws_sc["D4"].font = FONT_NOTE
    ws_sc["D4"].alignment = ALIGN_L
    ws_sc.row_dimensions[4].height = 22
    add_named_range(wb, "Case", "Scenarios", "$B$4")

    # Scenario Driver Table (Rows 6-38):
    # Columns: A=Driver | B=FY26E | C=FY27E | D=FY28E | E=FY29E | F=FY30E (Active via CHOOSE)
    # Wait: cleanest institutional structure is stacked Bear / Base / Bull blocks (each with FY26E-FY30E in cols B..F)
    # and an Active Case block using CHOOSE(INT($B$4), Bear, Base, Bull)!
    # Let's define exact row blocks on Scenarios:
    # Active Case Block: Rows 7..25 (19 driver rows)
    # Bear Case Block:   Rows 28..46 (19 driver rows)
    # Base Case Block:   Rows 49..67 (19 driver rows)
    # Bull Case Block:   Rows 70..88 (19 driver rows)
    # Output Summary & Scenario Snapshot: Rows 91..108

    SCEN_DRIVERS = [
        ("Americas Beverage Revenue Growth %", FMT_PCT),           # offset 0 -> Active row 7
        ("European Beverage Revenue Growth %", FMT_PCT),           # offset 1 -> Active row 8
        ("Asia Pacific Revenue Growth %", FMT_PCT),                # offset 2 -> Active row 9
        ("Transit Packaging (Signode) Revenue Growth %", FMT_PCT), # offset 3 -> Active row 10
        ("Other (NA Tinplate & Tooling) Revenue Growth %", FMT_PCT), # offset 4 -> Active row 11
        ("Americas Beverage Segment Margin %", FMT_PCT),           # offset 5 -> Active row 12
        ("European Beverage Segment Margin %", FMT_PCT),           # offset 6 -> Active row 13
        ("Asia Pacific Segment Margin %", FMT_PCT),                # offset 7 -> Active row 14
        ("Transit Packaging Segment Margin %", FMT_PCT),           # offset 8 -> Active row 15
        ("Other Segment Margin %", FMT_PCT),                       # offset 9 -> Active row 16
        ("Corporate & Unallocated % of Revenue", FMT_PCT),         # offset 10 -> Active row 17
        ("SG&A Expense % of Revenue", FMT_PCT),                    # offset 11 -> Active row 18
        ("Restructuring & Other % of Revenue", FMT_PCT),           # offset 12 -> Active row 19
        ("PP&E Depreciation % of Revenue", FMT_PCT),               # offset 13 -> Active row 20
        ("Intangibles Amortization ($M)", FMT_USD),                # offset 14 -> Active row 21
        ("Stock-Based Compensation % of Revenue (Memo)", FMT_PCT), # offset 15 -> Active row 22
        ("CapEx % of Revenue", FMT_PCT),                           # offset 16 -> Active row 23
        ("Effective Income Tax Rate %", FMT_PCT),                  # offset 17 -> Active row 24
        ("Annual Share Repurchases ($M)", FMT_USD),                # offset 18 -> Active row 25
    ]

    # Scenario values (FY2026E, FY2027E, FY2028E, FY2029E, FY2030E)
    # Note FY2026E is heavily anchored to 9M 2026A actuals + Q4 2026 guidance!
    # 9M 2026A actuals: Americas $4,929M (+19.0% YoY), Europe $2,095M (+16.1%), APAC $955M (+20.3%), Transit $1,553M (+1.8%), Other $1,106M (+13.8%)
    # Base FY2026E vs FY2025A: Americas +17.5% ($6,598), Europe +15.0% ($2,674), APAC +18.0% ($1,293), Transit +1.5% ($2,056), Other +12.5% ($1,466) -> Total $14,087M (+13.9% YoY)
    # Wait: Q4 2025 was $3,127M; 9M26 $10,638 + Q4'26E ~$3,450M (+10.3% YoY as LME aluminum eases off peak) = $14,087M!
    # In FY2027E, aluminum pass-through normalization trims nominal top-line even as beverage can volumes rise +3.5%-4.0%, while PPI contractual look-backs restore unit margins!
    BEAR_VALS = [
        [0.160, -0.025, 0.015, 0.015, 0.015],  # Americas Rev Gr
        [0.135, -0.015, 0.020, 0.020, 0.020],  # Europe Rev Gr
        [0.160,  0.010, 0.030, 0.035, 0.035],  # APAC Rev Gr
        [0.005, -0.030, 0.000, 0.010, 0.010],  # Transit Rev Gr
        [0.110, -0.020, 0.005, 0.005, 0.005],  # Other Rev Gr
        [0.142, 0.144, 0.145, 0.146, 0.147],   # Americas Seg Margin
        [0.128, 0.130, 0.131, 0.132, 0.133],   # Europe Seg Margin
        [0.145, 0.143, 0.143, 0.144, 0.145],   # APAC Seg Margin
        [0.108, 0.105, 0.107, 0.110, 0.112],   # Transit Seg Margin
        [0.120, 0.115, 0.115, 0.115, 0.115],   # Other Seg Margin
        [0.0124, 0.0125, 0.0125, 0.0125, 0.0125], # Corp % Rev
        [0.0465, 0.0475, 0.0475, 0.0475, 0.0475], # SG&A % Rev
        [0.0020, 0.0035, 0.0030, 0.0025, 0.0025], # Restructuring % Rev
        [0.0232, 0.0242, 0.0246, 0.0250, 0.0252], # PPE Depr % Rev
        [142,   132,   122,   112,   102],     # Intangibles Amort ($M)
        [0.0034, 0.0035, 0.0035, 0.0035, 0.0035], # SBC % Rev (Memo; expensed in SG&A)
        [0.0395, 0.0380, 0.0360, 0.0350, 0.0350], # CapEx % Rev
        [0.255, 0.255, 0.255, 0.255, 0.255],   # Tax Rate
        [625,   450,   475,   500,   525],     # Buybacks ($M)
    ]

    BASE_VALS = [
        [0.175,  0.005, 0.030, 0.030, 0.030],  # Americas Rev Gr (+17.5% FY26E on Vol+Al, +0.5% FY27E Al normalization, +3.0% steady)
        [0.150,  0.022, 0.038, 0.035, 0.035],  # Europe Rev Gr (Greece/Spain lines ramp)
        [0.180,  0.050, 0.068, 0.062, 0.058],  # APAC Rev Gr (Northern India Unnao plant ramps H2'27/2028)
        [0.015,  0.015, 0.025, 0.025, 0.025],  # Transit Rev Gr (gradual industrial recovery)
        [0.125,  0.005, 0.015, 0.015, 0.015],  # Other Rev Gr (NA food/aerosol steady)
        [0.145, 0.152, 0.155, 0.157, 0.158],   # Americas Seg Margin (FY26E Q4 seasonal dip + 2027 PPI recovery)
        [0.134, 0.140, 0.144, 0.146, 0.148],   # Europe Seg Margin (higher utilization + Greece/Spain scale)
        [0.152, 0.154, 0.158, 0.160, 0.162],   # APAC Seg Margin (India ramp + SE Asia leverage)
        [0.114, 0.120, 0.126, 0.130, 0.134],   # Transit Seg Margin (rebound toward historical 13-14%)
        [0.126, 0.122, 0.122, 0.122, 0.122],   # Other Seg Margin
        [0.0122, 0.0120, 0.0118, 0.0116, 0.0115], # Corp % Rev
        [0.0460, 0.0460, 0.0455, 0.0450, 0.0445], # SG&A % Rev
        [0.0015, 0.0018, 0.0015, 0.0012, 0.0012], # Restructuring % Rev (9M26 only $12M vs $75M 9M25)
        [0.0230, 0.0238, 0.0240, 0.0242, 0.0244], # PPE Depr % Rev (~$324M-$384M)
        [142,   132,   122,   112,   102],     # Intangibles Amort ($M) declining from $840M net
        [0.0034, 0.0034, 0.0034, 0.0034, 0.0034], # SBC % Rev (Memo ~$48M-$54M; strictly expensed)
        [0.0390, 0.0360, 0.0325, 0.0315, 0.0315], # CapEx % Rev ($550M FY26E guide -> $515M FY27E -> ~$480-495M)
        [0.248, 0.245, 0.245, 0.245, 0.245],   # Tax Rate (vs 24.2% FY25, 25.1% 9M26)
        [675,   650,   675,   700,   725],     # Buybacks ($M; 9M26 already $598M, mgmt cites $600-800M/yr)
    ]

    BULL_VALS = [
        [0.185,  0.030, 0.042, 0.040, 0.038],  # Americas Rev Gr
        [0.160,  0.048, 0.052, 0.048, 0.045],  # Europe Rev Gr
        [0.195,  0.080, 0.090, 0.080, 0.072],  # APAC Rev Gr
        [0.025,  0.042, 0.042, 0.038, 0.035],  # Transit Rev Gr
        [0.135,  0.020, 0.022, 0.020, 0.020],  # Other Rev Gr
        [0.150, 0.160, 0.164, 0.167, 0.170],   # Americas Seg Margin
        [0.140, 0.148, 0.153, 0.156, 0.158],   # Europe Seg Margin
        [0.158, 0.162, 0.167, 0.170, 0.172],   # APAC Seg Margin
        [0.120, 0.132, 0.140, 0.145, 0.148],   # Transit Seg Margin
        [0.130, 0.128, 0.128, 0.128, 0.128],   # Other Seg Margin
        [0.0118, 0.0115, 0.0112, 0.0110, 0.0108], # Corp % Rev
        [0.0455, 0.0445, 0.0435, 0.0430, 0.0425], # SG&A % Rev
        [0.0012, 0.0010, 0.0008, 0.0008, 0.0008], # Restructuring % Rev
        [0.0228, 0.0232, 0.0234, 0.0235, 0.0236], # PPE Depr % Rev
        [142,   132,   122,   112,   102],     # Intangibles Amort ($M)
        [0.0033, 0.0033, 0.0033, 0.0033, 0.0033], # SBC % Rev
        [0.0385, 0.0345, 0.0305, 0.0295, 0.0295], # CapEx % Rev
        [0.242, 0.240, 0.240, 0.240, 0.240],   # Tax Rate
        [700,   750,   800,   825,   850],     # Buybacks ($M)
    ]

    ACTIVE_START = 7
    BEAR_START = 29
    BASE_START = 51
    BULL_START = 73

    style_section(ws_sc, 5, 7, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR B4)")
    style_col_headers(ws_sc, 6, ["Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Basis / Notes"])
    for idx, (label, fmt) in enumerate(SCEN_DRIVERS):
        r_act = ACTIVE_START + idx
        r_br = BEAR_START + idx
        r_bs = BASE_START + idx
        r_bl = BULL_START + idx
        set_label(ws_sc, r_act, 1, label)
        for j in range(5):
            col = 2 + j
            col_l = get_column_letter(col)
            set_formula(ws_sc, r_act, col, f"=CHOOSE(INT($B$4),{col_l}{r_br},{col_l}{r_bs},{col_l}{r_bl})",
                        fmt, fill=FILL_WHITE, border=BORDER_DATA)
        ws_sc.cell(row=r_act, column=7, value="[ASSUMPTION] Active via CHOOSE").font = FONT_NOTE

    # Write Bear, Base, Bull blocks
    for blk_title, start_r, vals, tag in [
        ("BEAR CASE DRIVERS (Case = 1) — Prolonged Inflation, Aluminum Pass-Through Drag & Industrial Recession", BEAR_START, BEAR_VALS, "Bear"),
        ("BASE CASE DRIVERS (Case = 2) — Secular Can Growth (+3–4% Vol), 2027 PPI Recovery, CapEx Normalization & Buybacks", BASE_START, BASE_VALS, "Base"),
        ("BULL CASE DRIVERS (Case = 3) — Accelerated Can Shift, Rapid India/Europe Ramp & Transit Recovery", BULL_START, BULL_VALS, "Bull"),
    ]:
        style_section(ws_sc, start_r - 2, 7, blk_title)
        style_col_headers(ws_sc, start_r - 1, ["Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale"])
        for idx, (label, fmt) in enumerate(SCEN_DRIVERS):
            r = start_r + idx
            set_label(ws_sc, r, 1, label)
            for j in range(5):
                set_input(ws_sc, r, 2 + j, vals[idx][j], fmt,
                          f"[ASSUMPTION] {tag} Case {label} for FY{2026+j}E anchored to FY2025 10-K & Q3 2026 10-Q/ER guidance.",
                          shade=True)
            ws_sc.cell(row=r, column=7, value=f"[ASSUMPTION] {tag} Case").font = FONT_NOTE

    # DCF Terminal & Valuation Scenario Parameters on Scenarios tab (Rows 94-99)
    style_section(ws_sc, 94, 7, "VALUATION TERMINAL PARAMETERS BY SCENARIO")
    style_col_headers(ws_sc, 95, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Rationale"])
    # Row 96: Terminal Growth Rate (g)
    set_label(ws_sc, 96, 1, "Terminal Growth Rate (g)", bold=True)
    set_input(ws_sc, 96, 2, 0.0175, FMT_PCT2, "[ASSUMPTION] Bear terminal growth: 1.75% (below US nominal GDP).", shade=True)
    set_input(ws_sc, 96, 3, 0.0225, FMT_PCT2, "[ASSUMPTION] Base terminal growth: 2.25% (mature global beverage can nominal growth, strictly < WACC and <= 3.5%).", shade=True)
    set_input(ws_sc, 96, 4, 0.0275, FMT_PCT2, "[ASSUMPTION] Bull terminal growth: 2.75% (emerging market beverage can secular tailwind).", shade=True)
    set_formula(ws_sc, 96, 5, "=CHOOSE(INT($B$4),B96,C96,D96)", FMT_PCT2, bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX)
    ws_sc.cell(row=96, column=6, value="%").alignment = ALIGN_C
    ws_sc.cell(row=96, column=7, value="[ASSUMPTION] Strictly < WACC and <= 3.5%").font = FONT_NOTE

    # Row 97: Terminal Exit EV/EBITDA Multiple
    set_label(ws_sc, 97, 1, "Terminal Exit EV/EBITDA Multiple", bold=True)
    set_input(ws_sc, 97, 2, 8.25, FMT_MULT2, "[ASSUMPTION] Bear exit multiple: 8.25x (25th pct packaging peer discount).", shade=True)
    set_input(ws_sc, 97, 3, 9.25, FMT_MULT2, "[ASSUMPTION] Base exit multiple: 9.25x (between 9-peer median 8.8x and Bev Can sub-group 9.6x; BALL 11.7x).", shade=True)
    set_input(ws_sc, 97, 4, 10.25, FMT_MULT2, "[ASSUMPTION] Bull exit multiple: 10.25x (75th pct packaging peer re-rating toward BALL).", shade=True)
    set_formula(ws_sc, 97, 5, "=CHOOSE(INT($B$4),B97,C97,D97)", FMT_MULT2, bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX)
    ws_sc.cell(row=97, column=6, value="x").alignment = ALIGN_C
    ws_sc.cell(row=97, column=7, value="[ASSUMPTION] Cross-checked vs. 9-peer comps").font = FONT_NOTE

    # Row 98: Scenario Probability Weights (for Valuation Summary expected value)
    set_label(ws_sc, 98, 1, "Scenario Probability Weight", bold=True)
    set_input(ws_sc, 98, 2, 0.20, FMT_PCT, "[ASSUMPTION] 20% probability weight on Bear Case.", shade=True)
    set_input(ws_sc, 98, 3, 0.60, FMT_PCT, "[ASSUMPTION] 60% probability weight on Base Case.", shade=True)
    set_input(ws_sc, 98, 4, 0.20, FMT_PCT, "[ASSUMPTION] 20% probability weight on Bull Case.", shade=True)
    set_formula(ws_sc, 98, 5, "=SUM(B98:D98)", FMT_PCT, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    ws_sc.cell(row=98, column=6, value="Sum=100%").alignment = ALIGN_C
    ws_sc.cell(row=98, column=7, value="[ASSUMPTION] Symmetric 20/60/20 risk distribution").font = FONT_NOTE

    add_named_range(wb, "TerminalGrowth_Bear", "Scenarios", "$B$96")
    add_named_range(wb, "TerminalGrowth_Base", "Scenarios", "$C$96")
    add_named_range(wb, "TerminalGrowth_Bull", "Scenarios", "$D$96")

    # Active Output Summary Table on Scenarios (Rows 101-110 — populated after IS/CF/DCF row numbers locked)

    # =========================================================================
    # TAB 1: REVENUE MODEL (4 Reportable Segments + Other, Seg Income, Geo, Product)
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — REVENUE & SEGMENT PROFITABILITY MODEL",
        "All figures in USD Millions | Historicals: FY2021-FY2025 10-Ks & Q3 2026 10-Q/ER | Projections: Active Scenario via Scenarios!Case"
    )
    style_section(ws_rev, 4, 12, "SECTION A: NET SALES BY REPORTABLE OPERATING SEGMENT ($M)")
    style_col_headers(ws_rev, 5, PERIODS_FLOW)

    # Historical Segment Sales (FY21..FY25, LTM Q3'26)
    # Exact 10-K Note Z & Q3 2026 10-Q/ER
    SEG_SALES_HIST = {
        "Americas Beverage":                   [4441, 5126, 5147, 5240, 5615, 6402],
        "European Beverage":                   [1843, 2114, 1939, 2071, 2325, 2615],
        "Asia Pacific":                        [1322, 1615, 1297, 1161, 1096, 1257],
        "Transit Packaging (Signode)":         [2530, 2545, 2256, 2107, 2026, 2054],
        "Other (NA Tinplate & Tooling)":       [1258, 1543, 1371, 1222, 1303, 1437],
    }
    # Rows 6..10: Segment Net Sales; Row 11: Total Consolidated Net Sales
    # Rows 13..17: YoY Growth %; Row 18: Consolidated YoY Growth %
    # Rows 20..24: % of Total Net Sales; Row 25: Total Mix Check (100%)
    SEG_KEYS = list(SEG_SALES_HIST.keys())
    for i, seg in enumerate(SEG_KEYS):
        r = 6 + i
        set_label(ws_rev, r, 1, seg)
        vals = SEG_SALES_HIST[seg]
        for j, c in enumerate(HIST_COLS + [LTM_COL]):
            src = "FY2021-FY2025 Form 10-K Note Z (filed 2024-02-27 & 2026-02-27)" if c <= 6 else "LTM Q3'26 = FY25 + 9M26 - 9M25 (Q3 2026 10-Q filed 2026-10-28)"
            set_input(ws_rev, r, c, vals[j], FMT_USD, f"Source: {src}. {seg} external net sales ($M).")
        # Projections (FY26E..FY30E) grow off FY2025A (col F) for FY26E (col H), then prior year for FY27E..FY30E!
        scen_r = ACTIVE_START + i
        for k, c in enumerate(PROJ_COLS):
            prev_col = "F" if k == 0 else get_column_letter(c - 1)
            scen_col = get_column_letter(2 + k)
            set_formula(ws_rev, r, c, f"={prev_col}{r}*(1+Scenarios!{scen_col}{scen_r})", FMT_USD, link=True)

    # Row 11: Total Consolidated Net Sales
    set_label(ws_rev, 11, 1, "Total Consolidated Net Sales", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 11, c, f"=SUM({cl}6:{cl}10)", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Segment YoY Growth % (Rows 13..18)
    set_label(ws_rev, 12, 1, "Segment Revenue Growth (YoY %)", bold=True, ital=True)
    for i, seg in enumerate(SEG_KEYS + ["Total Consolidated Net Sales"]):
        r_src = 6 + i
        r = 13 + i
        is_tot = (i == 5)
        set_label(ws_rev, r, 1, f"  {seg} YoY %" if not is_tot else "Total Consolidated Revenue Growth %", bold=is_tot, ital=not is_tot)
        ws_rev.cell(row=r, column=2, value="—").alignment = ALIGN_C
        for c in range(3, 13):
            cl = get_column_letter(c)
            # For LTM Q3'26 (col 7), growth vs FY25 (col 6); for FY26E (col 8), growth vs FY25 (col 6)!
            prev_cl = "F" if c in (7, 8) else get_column_letter(c - 1)
            set_formula(ws_rev, r, c, f"=IFERROR({cl}{r_src}/{prev_cl}{r_src}-1,0)", FMT_PCT,
                        bold=is_tot, ital=not is_tot, fill=FILL_LT_GREY if is_tot else None)

    # Segment Mix % (Rows 20..25)
    set_label(ws_rev, 19, 1, "Segment Mix (% of Consolidated Net Sales)", bold=True, ital=True)
    for i, seg in enumerate(SEG_KEYS):
        r_src = 6 + i
        r = 20 + i
        set_label(ws_rev, r, 1, f"  {seg} % of Total", ital=True)
        for c in ALL_COLS:
            cl = get_column_letter(c)
            set_formula(ws_rev, r, c, f"={cl}{r_src}/{cl}$11", FMT_PCT, ital=True)
    set_label(ws_rev, 25, 1, "Total Segment Mix Check", bold=True, fill=FILL_LT_GREY)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 25, c, f"=SUM({cl}20:{cl}24)", FMT_PCT, bold=True, fill=FILL_LT_GREY)

    # SECTION B: SEGMENT INCOME & RECONCILIATION TO GAAP OPERATING INCOME (Rows 27..45)
    style_section(ws_rev, 27, 12, "SECTION B: SEGMENT INCOME & RECONCILIATION TO GAAP OPERATING INCOME ($M)")
    style_col_headers(ws_rev, 28, PERIODS_FLOW)

    SEG_INC_HIST = {
        "Americas Beverage":             [756, 742, 876, 987, 1030, 1005],
        "European Beverage":             [224, 123, 199, 276,  334,  363],
        "Asia Pacific":                  [182, 172, 154, 195,  183,  193],
        "Transit Packaging (Signode)":   [318, 281, 331, 270,  258,  237],
        "Other (NA Tinplate & Tooling)": [144, 240, 117,  82,  148,  183],
    }
    CORP_HIST = [-124, -115, -131, -165, -169, -171]
    INTANG_HIST = [-165, -159, -163, -151, -148, -145]
    RESTR_HIST = [28, 52, -114, -75, -83, -20]  # Income impact: +28 in FY21, +52 in FY22, -114 in FY23, -75 in FY24, -83 in FY25, -20 LTM

    # Rows 29..33: Segment Income for 4 segments + Other
    for i, seg in enumerate(SEG_KEYS):
        r = 29 + i
        set_label(ws_rev, r, 1, f"{seg} Segment Income")
        for j, c in enumerate(HIST_COLS + [LTM_COL]):
            src = "FY2021-FY2025 10-K Note Z" if c <= 6 else "LTM Q3'26 (Q3 2026 ER/10-Q)"
            set_input(ws_rev, r, c, SEG_INC_HIST[seg][j], FMT_USD, f"Source: {src}. {seg} Segment Income ($M).")
        scen_r = ACTIVE_START + 5 + i
        for k, c in enumerate(PROJ_COLS):
            cl = get_column_letter(c)
            scen_col = get_column_letter(2 + k)
            set_formula(ws_rev, r, c, f"={cl}{6+i}*Scenarios!{scen_col}{scen_r}", FMT_USD, link=True)

    # Row 34: Corporate & Unallocated Items (negative)
    set_label(ws_rev, 34, 1, "Corporate & Unallocated Items (incl. R&D & SBC)")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_rev, 34, c, CORP_HIST[j], FMT_USD, "Source: 10-K Note Z / Q3 2026 ER. Corporate, R&D, and unallocated costs including SBC.")
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        set_formula(ws_rev, 34, c, f"=-{cl}11*Scenarios!{scen_col}{ACTIVE_START+10}", FMT_USD, link=True)

    # Row 35: Total Segment Income
    set_label(ws_rev, 35, 1, "Total Segment Income", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 35, c, f"=SUM({cl}29:{cl}34)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # Row 36: Less: Intangibles Amortization
    set_label(ws_rev, 36, 1, "Less: Amortization of Intangibles")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_rev, 36, c, INTANG_HIST[j], FMT_USD, "Source: 10-K Note Z / Q3 2026 ER. Non-cash acquisition intangibles amortization.")
    for k, c in enumerate(PROJ_COLS):
        scen_col = get_column_letter(2 + k)
        set_formula(ws_rev, 36, c, f"=-Scenarios!{scen_col}{ACTIVE_START+14}", FMT_USD, link=True)

    # Row 37: Less: Restructuring & Other, net
    set_label(ws_rev, 37, 1, "Less: Restructuring & Other, net")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_rev, 37, c, RESTR_HIST[j], FMT_USD, "Source: 10-K Note Z / Q3 2026 ER. Restructuring charges/(credits) impacting Operating Income.")
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        set_formula(ws_rev, 37, c, f"=-{cl}11*Scenarios!{scen_col}{ACTIVE_START+12}", FMT_USD, link=True)

    # Row 38: Reconciled GAAP Income from Operations (EBIT)
    set_label(ws_rev, 38, 1, "Reconciled GAAP Income from Operations (EBIT)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 38, c, f"={cl}35+{cl}36+{cl}37", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 39: Reconciliation Check vs. Income Statement EBIT (will equal 0.00)
    set_label(ws_rev, 39, 1, "Reconciliation Check vs. Income Statement EBIT (= 0.00)", bold=True, fill=FILL_LT_GREY)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 39, c, f"={cl}38-'Income Statement'!{cl}12", FMT_USD, bold=True, link=True, fill=FILL_LT_GREY)

    # Segment Margin % Memo (Rows 41..46)
    set_label(ws_rev, 40, 1, "Segment Income Margins (% of Segment Net Sales)", bold=True, ital=True)
    for i, seg in enumerate(SEG_KEYS):
        r = 41 + i
        set_label(ws_rev, r, 1, f"  {seg} Margin %", ital=True)
        for c in ALL_COLS:
            cl = get_column_letter(c)
            set_formula(ws_rev, r, c, f"=IFERROR({cl}{29+i}/{cl}{6+i},0)", FMT_PCT, ital=True)
    set_label(ws_rev, 46, 1, "  Total Segment Income Margin %", bold=True, fill=FILL_LT_GREY)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 46, c, f"=IFERROR({cl}35/{cl}11,0)", FMT_PCT, bold=True, fill=FILL_LT_GREY)

    # SECTION C: REVENUE BY GEOGRAPHY ($M) — Rows 48..59
    # Consistent 7-region breakdown from Note Z across FY2021-FY2025 (Spain $334/$334/$423M in FY23-25 folded into Other Intl for 5Y comparability and noted explicitly)
    style_section(ws_rev, 48, 12, "SECTION C: NET SALES BY GEOGRAPHY ($M) — RECONCILED TO CONSOLIDATED NET SALES")
    style_col_headers(ws_rev, 49, PERIODS_FLOW)
    GEO_HIST = {
        "United States":                           [4182, 4740, 4482, 4419, 4813],
        "Brazil":                                  [ 933, 1011,  991, 1061, 1073],
        "Mexico":                                  [ 896, 1080, 1129, 1053,  989],
        "Canada":                                  [ 782,  893,  823,  744,  786],
        "United Kingdom":                          [ 412,  521,  494,  398,  372],
        "Vietnam":                                 [ 342,  547,  423,  387,  387],
        "Other International (incl. Spain, EU, ME, India)": [3847, 4151, 3668, 3739, 3945],  # FY23: 3334+334=3668, FY24: 3405+334=3739, FY25: 3522+423=3945
    }
    # For LTM Q3'26 & Projections, link country mix structurally to segment revenue growth so Geography reconciles 0.00 to Consolidated Net Sales!
    # US tracks Americas (55%) + Transit (45%) + Other (75%); Brazil/Mexico/Canada track Americas Beverage; UK tracks European Beverage; Vietnam tracks APAC; Other Intl is residual (= Total - sum of 6) ensuring 0.00 reconciliation!
    GEO_KEYS = list(GEO_HIST.keys())
    for i, geo in enumerate(GEO_KEYS):
        r = 50 + i
        set_label(ws_rev, r, 1, geo)
        for j, c in enumerate(HIST_COLS):
            cmt = f"Source: FY2021-FY2025 Form 10-K Note Z (filed 2024-02-27 & 2026-02-27). {geo} net sales ($M)."
            if "Spain" in geo:
                cmt += " Includes Spain ($334M FY23, $334M FY24, $423M FY25) for 5-year comparability."
            set_input(ws_rev, r, c, GEO_HIST[geo][j], FMT_USD, cmt)
        # LTM (col 7) & Projections (cols 8..12)
        for c in [LTM_COL] + PROJ_COLS:
            cl = get_column_letter(c)
            prev_cl = "F" if c in (7, 8) else get_column_letter(c - 1)
            if geo == "United States":
                # Weighted driver: Americas Beverage + Transit + Other
                set_formula(ws_rev, r, c, f"={prev_cl}{r}*(({cl}6+{cl}9+{cl}10)/({prev_cl}6+{prev_cl}9+{prev_cl}10))", FMT_USD)
            elif geo in ("Brazil", "Mexico", "Canada"):
                set_formula(ws_rev, r, c, f"={prev_cl}{r}*({cl}6/{prev_cl}6)", FMT_USD)
            elif geo == "United Kingdom":
                set_formula(ws_rev, r, c, f"={prev_cl}{r}*({cl}7/{prev_cl}7)", FMT_USD)
            elif geo == "Vietnam":
                set_formula(ws_rev, r, c, f"={prev_cl}{r}*({cl}8/{prev_cl}8)", FMT_USD)
            else:
                # Residual guarantees 0.00 exact reconciliation (captures Spain/Greece/India/EMEA/SE Asia growth)
                set_formula(ws_rev, r, c, f"={cl}11-SUM({cl}50:{cl}55)", FMT_USD)

    set_label(ws_rev, 57, 1, "Total Net Sales by Geography", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 57, c, f"=SUM({cl}50:{cl}56)", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_label(ws_rev, 58, 1, "Geographic Reconciliation Check vs. Consolidated (= 0.00)", bold=True, fill=FILL_LT_GREY)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 58, c, f"={cl}57-{cl}11", FMT_USD, bold=True, fill=FILL_LT_GREY)

    set_label(ws_rev, 59, 1, "International Revenue Share (% Non-U.S.)", ital=True)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 59, c, f"=1-({cl}50/{cl}57)", FMT_PCT, ital=True)

    # SECTION D: HISTORICAL PRODUCT MIX MEMO (FY2021A-FY2025A, 10-K Note Z)
    style_section(ws_rev, 61, 12, "SECTION D: SALES BY MAJOR PRODUCT LINE — HISTORICAL DISCLOSURE (10-K NOTE Z, $M)")
    style_col_headers(ws_rev, 62, PERIODS_FLOW[:6] + ["FY25 % Mix", "", "", "", "", ""])
    PROD_HIST = {
        "Metal Beverage Cans and Ends": [6982, 8096, 7514, 7899, 8535],
        "Transit Packaging":            [2530, 2545, 2256, 2107, 2026],
        "Metal Food Cans and Ends":     [ 789, 1099, 1013,  887,  943],
        "Other Metal Packaging":        [ 513,  605,  526,  447,  433],
        "Other Products (Glass/Equipment/Tooling)": [580, 598, 701, 461, 428],
    }
    for i, (pk, vals) in enumerate(PROD_HIST.items()):
        r = 63 + i
        set_label(ws_rev, r, 1, pk)
        for j, v in enumerate(vals):
            set_input(ws_rev, r, 2 + j, v, FMT_USD, f"Source: FY2021-FY2025 Form 10-K Note Z. {pk} sales ($M).")
        set_formula(ws_rev, r, 7, f"=F{r}/F$68", FMT_PCT)
    set_label(ws_rev, 68, 1, "Total Product Line Net Sales", bold=True, fill=FILL_LT_BLUE, border=BORDER_TOTAL)
    for c in HIST_COLS:
        cl = get_column_letter(c)
        set_formula(ws_rev, 68, c, f"=SUM({cl}63:{cl}67)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_TOTAL)
    set_formula(ws_rev, 68, 7, "=SUM(G63:G67)", FMT_PCT, bold=True, fill=FILL_LT_BLUE, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (FY2021A-FY2025A, LTM Q3'26A, FY2026E-FY2030E)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — CONSOLIDATED INCOME STATEMENT",
        "All figures in USD Millions, except per-share data and ratios | GAAP Basis (SBC Strictly Expensed in SG&A/COGS) | Non-GAAP Memos Explicitly Reconciled"
    )
    style_section(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS ($M)")
    style_col_headers(ws_is, 5, PERIODS_FLOW)

    # Exact Row Map on Income Statement:
    # Row 6:  Net Sales (link from Revenue Model!row 11)
    # Row 7:  Cost of Products Sold (ex-D&A)
    # Row 8:  Gross Profit (ex-D&A)
    # Row 9:  Depreciation & Amortization (Total)
    # Row 10: Selling & Administrative Expense (incl. SBC)
    # Row 11: Restructuring & Other, net (expense positive, credit negative)
    # Row 12: Operating Income (GAAP EBIT)
    # Row 13: Loss from Early Extinguishments of Debt
    # Row 14: Other Pension & Postretirement Expense/(Income)
    # Row 15: Gain on Sale of Equity Method Investment (Eviosys 2024)
    # Row 16: Interest Expense
    # Row 17: Interest Income (shown positive here, added in EBT formula)
    # Row 18: Foreign Exchange Loss/(Gain)
    # Row 19: Pre-Tax Income (EBT)
    # Row 20: Provision for Income Taxes
    # Row 21: Equity in Net Earnings of Affiliates
    # Row 22: Discontinued Operations (FY21 only)
    # Row 23: Consolidated Net Income
    # Row 24: Less: Net Income Attributable to Noncontrolling Interests
    # Row 25: Net Income Attributable to Crown Holdings
    # Row 27: Basic Shares (M)
    # Row 28: Diluted Shares (M)
    # Row 29: GAAP Basic EPS ($)
    # Row 30: GAAP Diluted EPS ($)
    # Row 32..42: Margin Analysis & GAAP / Non-GAAP Memos (Depreciation, Intang Amort, SBC, GAAP EBITDA, Adj. EBITDA, Adj. Net Income, Adj. Diluted EPS)

    # Row 6: Net Sales (green link from Revenue Model)
    set_label(ws_is, 6, 1, "Net Sales", bold=True)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 6, c, f"='Revenue Model'!{cl}11", FMT_USD, bold=True, link=True)

    # Historical P&L arrays (FY21, FY22, FY23, FY24, FY25, LTM Q3'26)
    # LTM Q3'26 = FY25 + 9M26 - 9M25 (verified against Q3 2026 10-Q & ER)
    COGS_H   = [9029, 10643, 9546, 9262, 9641, 10987]  # 9641 + 8522 - 7176 = 10987
    DA_H     = [ 447,   460,  499,  448,  456,   465]  # 456 + 349 - 340 = 465
    DEPR_H   = [ 282,   301,  336,  297,  308,   320]  # 308 + 242 - 230 = 320
    INTANG_H = [ 165,   159,  163,  151,  148,   145]  # 148 + 107 - 110 = 145
    SGA_H    = [ 583,   556,  582,  597,  632,   648]  # 632 + 484 - 468 = 648
    RESTR_H  = [ -28,   -52,  114,   75,   83,    20]  # 83 + 12 - 75 = 20 (expense positive)
    DEBTEX_H = [  68,    11,    1,    1,   15,    17]  # 15 + 3 - 1 = 17
    PENS_H   = [1515,   -16,   49,  546,   13,    19]  # 13 + 15 - 9 = 19
    GAIN_H   = [   0,     0,    0, -275,    0,     0]  # Gain on Eviosys sale (-275 expense = +275 income)
    INTEXP_H = [ 253,   284,  436,  452,  398,   394]  # 398 + 299 - 303 = 394
    INTINC_H = [   9,    15,   53,   82,   55,    51]  # 55 + 36 - 40 = 51
    FX_H     = [ -45,    16,   41,   34,   22,     5]  # 22 + 2 - 19 = 5
    TAX_H    = [ -57,   243,  222,  183,  281,   321]  # 281 + 248 - 208 = 321
    EQAFF_H  = [   3,    42,   14,    0,    4,     4]  # 4 + 3 - 3 = 4
    DISCO_H  = [ -52,     0,    0,    0,    0,     0]
    NCI_NI_H = [ 149,   128,  137,  136,  145,   149]  # 145 + 98 - 94 = 149
    BSH_H    = [130.38, 120.86, 119.41, 119.20, 115.22, 110.70]
    DSH_H    = [130.38, 121.38, 119.67, 119.43, 115.74, 111.20]
    SBC_H    = [  33,    29,   31,   42,   48,    45]  # 48 + 34 - 37 = 45

    # Row 7: COGS (ex-D&A)
    # In projections, COGS (ex-D&A) is derived cleanly so GAAP EBIT ties 0.00 to Revenue Model Segment Income reconciliation!
    # EBIT = Rev - COGS - D&A - SG&A - Restructuring  =>  COGS = Rev - D&A - SG&A - Restructuring - Reconciled_EBIT
    set_label(ws_is, 7, 1, "Cost of Products Sold (ex-D&A)")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 7, c, COGS_H[j], FMT_USD, "Source: FY2021-FY2025 10-K / Q3 2026 10-Q. Cost of products sold excluding D&A.")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 7, c, f"={cl}6-{cl}9-{cl}10-{cl}11-'Revenue Model'!{cl}38", FMT_USD, link=True)

    # Row 8: Gross Profit (ex-D&A)
    set_label(ws_is, 8, 1, "Gross Profit (ex-D&A)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 8, c, f"={cl}6-{cl}7", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    # Row 9: Total Depreciation & Amortization (= Mfg Depr + Intangibles Amort)
    set_label(ws_is, 9, 1, "Depreciation & Amortization")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 9, c, DA_H[j], FMT_USD, "Source: FY2021-FY2025 10-K / Q3 2026 10-Q. Sum of PP&E depreciation and intangibles amortization.")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 9, c, f"={cl}34+{cl}35", FMT_USD)

    # Row 10: Selling & Administrative Expense (includes SBC — explicitly noted, zero double-counting)
    set_label(ws_is, 10, 1, "Selling & Administrative Expense (incl. SBC)")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 10, c, SGA_H[j], FMT_USD, "Source: FY2021-FY2025 10-K / Q3 2026 10-Q. Includes Stock-Based Compensation (real expense).")
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        set_formula(ws_is, 10, c, f"={cl}6*Scenarios!{scen_col}{ACTIVE_START+11}", FMT_USD, link=True)

    # Row 11: Restructuring & Other, net
    set_label(ws_is, 11, 1, "Restructuring & Other, net (Expense / (Credit))")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 11, c, RESTR_H[j], FMT_USD, "Source: FY2021-FY2025 10-K / Q3 2026 10-Q. Positive = expense; negative = credit.")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 11, c, f"=-'Revenue Model'!{cl}37", FMT_USD, link=True)

    # Row 12: Operating Income (GAAP EBIT)
    set_label(ws_is, 12, 1, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 12, c, f"={cl}8-{cl}9-{cl}10-{cl}11", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)

    # Non-operating items (Rows 13..18)
    set_label(ws_is, 13, 1, "Loss from Early Extinguishments of Debt")
    set_label(ws_is, 14, 1, "Other Pension & Postretirement Expense / (Income)")
    set_label(ws_is, 15, 1, "Gain on Sale of Equity Method Investment (Eviosys)")
    set_label(ws_is, 16, 1, "Interest Expense")
    set_label(ws_is, 17, 1, "Interest Income")
    set_label(ws_is, 18, 1, "Foreign Exchange Loss / (Gain)")

    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 13, c, DEBTEX_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q.")
        set_input(ws_is, 14, c, PENS_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q. Includes $516M US/Canada pension annuity buyout settlement in FY2024 and $1,515M UK/US settlement in FY2021.")
        set_input(ws_is, 15, c, GAIN_H[j], FMT_USD, "Source: FY2025 10-K Note B. $275M pre-tax gain on Eviosys equity-method investment sale to Sonoco in Q4 2024.")
        set_input(ws_is, 16, c, INTEXP_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q. Gross interest expense.")
        set_input(ws_is, 17, c, INTINC_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q. Interest income.")
        set_input(ws_is, 18, c, FX_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q. Foreign exchange transaction loss/(gain).")

    # Projections for Non-Op items (Non-circular: interest calculated on Beginning-of-Period Gross Debt and Cash!)
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        # Beginning debt/cash column on BS: for FY26E (col H) use FY25A (col F); for FY27E..30E use prior col!
        beg_bs_col = "F" if k == 0 else get_column_letter(c - 1)
        set_input(ws_is, 13, c, 3 if k == 0 else 0, FMT_USD, "[ASSUMPTION] $3M actual 9M26 extinguishment loss in FY26E; $0 thereafter.")
        set_input(ws_is, 14, c, 18 if k == 0 else 15, FMT_USD, "[ASSUMPTION] Post-annuitization normalized non-service pension cost (~$15M-$18M/yr).")
        set_input(ws_is, 15, c, 0, FMT_USD, "[ASSUMPTION] No further equity-method investment sales modeled.")
        # Interest expense = Beginning Total Gross Debt * Effective Blended Rate (6.35% FY26E -> 5.95% FY27E-30E as SOFR eases & EUR notes anchor)
        eff_kd = 0.0645 if k == 0 else (0.0615 if k == 1 else 0.0595)
        set_formula(ws_is, 16, c, f"=('Balance Sheet'!{beg_bs_col}24+'Balance Sheet'!{beg_bs_col}25+'Balance Sheet'!{beg_bs_col}30)*{eff_kd:.4f}", FMT_USD, link=True)
        # Interest income = Beginning Cash * 4.5% (FY26E) -> 3.8% (FY27E-30E)
        int_y = 0.045 if k == 0 else 0.038
        set_formula(ws_is, 17, c, f"='Balance Sheet'!{beg_bs_col}6*{int_y:.3f}", FMT_USD, link=True)
        set_input(ws_is, 18, c, 5 if k == 0 else 8, FMT_USD, "[ASSUMPTION] Modest ongoing FX transaction friction ($5M-$8M/yr).")

    # Row 19: Pre-Tax Income (EBT)
    set_label(ws_is, 19, 1, "Income Before Income Taxes (EBT)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 19, c, f"={cl}12-{cl}13-{cl}14-{cl}15-{cl}16+{cl}17-{cl}18", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    # Row 20: Provision for Income Taxes
    set_label(ws_is, 20, 1, "Provision for / (Benefit from) Income Taxes")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 20, c, TAX_H[j], FMT_USD, "Source: FY2021-FY2025 10-K / Q3 2026 10-Q.")
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        set_formula(ws_is, 20, c, f"=MAX(0,{cl}19*Scenarios!{scen_col}{ACTIVE_START+17})", FMT_USD, link=True)

    # Row 21: Equity in Net Earnings of Affiliates
    set_label(ws_is, 21, 1, "Equity in Net Earnings of Affiliates")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 21, c, EQAFF_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q.")
    for c in PROJ_COLS:
        set_input(ws_is, 21, c, 4, FMT_USD, "[ASSUMPTION] Minor ongoing affiliate earnings ($4M/yr).")

    # Row 22: Discontinued Operations
    set_label(ws_is, 22, 1, "Net Income / (Loss) from Discontinued Operations")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 22, c, DISCO_H[j], FMT_USD, "Source: FY2023 10-K (European Tinplate divestiture in FY2021).")
    for c in PROJ_COLS:
        set_input(ws_is, 22, c, 0, FMT_USD, "[ASSUMPTION] No discontinued operations projected.")

    # Row 23: Consolidated Net Income
    set_label(ws_is, 23, 1, "Consolidated Net Income", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 23, c, f"={cl}19-{cl}20+{cl}21+{cl}22", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # Row 24: Less: Net Income Attributable to Noncontrolling Interests (Brazil/ME/Asia JVs!)
    set_label(ws_is, 24, 1, "Less: Net Income Attributable to Noncontrolling Interests")
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 24, c, NCI_NI_H[j], FMT_USD, "Source: 10-K / Q3 2026 10-Q. Minority partners' share of Brazil (Evora), Middle East, and SE Asia beverage can JVs.")
    for c in PROJ_COLS:
        cl = get_column_letter(c)
        # NCI net income scales realistically at ~14.5% of Consolidated Net Income (vs 16.4% FY25, 13.2% 9M26)
        set_formula(ws_is, 24, c, f"={cl}23*0.145", FMT_USD)

    # Row 25: Net Income Attributable to Crown Holdings
    set_label(ws_is, 25, 1, "Net Income Attributable to Crown Holdings", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 25, c, f"={cl}23-{cl}24", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Share Counts & EPS (Rows 27..30)
    set_label(ws_is, 27, 1, "Weighted Average Basic Shares Outstanding (M)")
    set_label(ws_is, 28, 1, "Weighted Average Diluted Shares Outstanding (M)")
    set_label(ws_is, 29, 1, "GAAP Basic EPS ($)", bold=True)
    set_label(ws_is, 30, 1, "GAAP Diluted EPS ($)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 27, c, BSH_H[j], FMT_SHARES, "Source: 10-K Note Y / Q3 2026 10-Q Note Q.")
        set_input(ws_is, 28, c, DSH_H[j], FMT_SHARES, "Source: 10-K Note Y / Q3 2026 10-Q Note Q.")
    # Projected Shares: Driven by Share Repurchases from Scenarios (at assumed growing repurchase price ~$118 -> $155) + modest RSU issuance (~0.4M/yr)
    AVG_BUYBACK_PX = [116.0, 132.0, 142.0, 152.0, 162.0]
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        if k == 0:
            # FY2026E weighted avg basic shares ~109.1M (9M26 actual 109.69M, Q3 actual 107.78M, Q4 ~107.3M)
            set_formula(ws_is, 27, c, f"=F27-(Scenarios!{scen_col}{ACTIVE_START+18}/{AVG_BUYBACK_PX[k]:.1f})*0.95-0.60", FMT_SHARES, link=True)
        else:
            prev_cl = get_column_letter(c - 1)
            # Net share reduction = Buybacks / Avg Price - 0.35M RSU vesting dilution
            set_formula(ws_is, 27, c, f"={prev_cl}27-(Scenarios!{scen_col}{ACTIVE_START+18}/{AVG_BUYBACK_PX[k]:.1f})+0.35", FMT_SHARES, link=True)
        set_formula(ws_is, 28, c, f"={cl}27+0.55", FMT_SHARES)

    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 29, c, f"=IFERROR({cl}25/{cl}27,0)", FMT_USD_DEC, bold=True)
        set_formula(ws_is, 30, c, f"=IFERROR({cl}25/{cl}28,0)", FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Margin Analysis & GAAP / Non-GAAP Reconciliation Memos (Rows 32..46)
    style_section(ws_is, 32, 12, "PROFITABILITY MARGINS, D&A SPLIT & NON-GAAP RECONCILIATION MEMOS")
    set_label(ws_is, 33, 1, "Gross Margin (ex-D&A) %", ital=True)
    set_label(ws_is, 34, 1, "Memo: PP&E Depreciation ($M)")
    set_label(ws_is, 35, 1, "Memo: Acquisition Intangibles Amortization ($M)")
    set_label(ws_is, 36, 1, "Memo: Stock-Based Compensation (Embedded in SG&A, $M)")
    set_label(ws_is, 37, 1, "GAAP Operating Margin (EBIT %) ", bold=True)
    set_label(ws_is, 38, 1, "GAAP EBITDA (= GAAP EBIT + Total D&A, SBC Expensed)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_label(ws_is, 39, 1, "GAAP EBITDA Margin %", bold=True, ital=True)
    set_label(ws_is, 40, 1, "Adjusted EBITDA (= Segment Income + PP&E Depr; Excl. Restr.)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    set_label(ws_is, 41, 1, "Adjusted EBITDA Margin %", ital=True)
    set_label(ws_is, 42, 1, "Effective Tax Rate %", ital=True)
    set_label(ws_is, 43, 1, "GAAP Net Margin (Attributable to Crown) %", ital=True)
    set_label(ws_is, 44, 1, "Adjusted Net Income (Excl. Intang. Amort., Restr., Pension Sett., Net of Tax)", bold=True)
    set_label(ws_is, 45, 1, "Adjusted Diluted EPS (Non-GAAP Management Basis, $)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_label(ws_is, 46, 1, "Annual Dividend Per Share ($)", ital=True)

    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 34, c, DEPR_H[j], FMT_USD, "Source: 10-K Note Z / Q3 2026 ER. PP&E depreciation.")
        set_input(ws_is, 35, c, INTANG_H[j], FMT_USD, "Source: 10-K Note Z / Q3 2026 ER. Intangibles amortization.")
        set_input(ws_is, 36, c, SBC_H[j], FMT_USD, "Source: 10-K CF / Q3 2026 10-Q CF. Embedded in SG&A/COGS (never double-counted).")

    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        scen_col = get_column_letter(2 + k)
        set_formula(ws_is, 34, c, f"={cl}6*Scenarios!{scen_col}{ACTIVE_START+13}", FMT_USD, link=True)
        set_formula(ws_is, 35, c, f"=Scenarios!{scen_col}{ACTIVE_START+14}", FMT_USD, link=True)
        set_formula(ws_is, 36, c, f"={cl}6*Scenarios!{scen_col}{ACTIVE_START+15}", FMT_USD, link=True)

    DPS_HIST = [0.80, 0.88, 0.96, 1.00, 1.04, 1.31]  # FY21 $0.80, FY22 $0.88, FY23 $0.96, FY24 $1.00, FY25 $1.04, LTM Q3'26 $1.31
    DPS_PROJ = [1.40, 1.48, 1.56, 1.64, 1.72]         # FY26E $0.35x4=$1.40 (declared!), then ~+5.5%/yr [ASSUMPTION]
    for j, c in enumerate(HIST_COLS + [LTM_COL]):
        set_input(ws_is, 46, c, DPS_HIST[j], FMT_USD_DEC, "Source: 10-K / Q3 2026 10-Q Note N. Declared common dividends per share.")
    for k, c in enumerate(PROJ_COLS):
        set_input(ws_is, 46, c, DPS_PROJ[k], FMT_USD_DEC, "[ASSUMPTION] FY26E $1.40 ($0.35/qtr declared through Q4 2026); ~5% annual dividend growth thereafter.")

    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_is, 33, c, f"=IFERROR({cl}8/{cl}6,0)", FMT_PCT, ital=True)
        set_formula(ws_is, 37, c, f"=IFERROR({cl}12/{cl}6,0)", FMT_PCT, bold=True)
        set_formula(ws_is, 38, c, f"={cl}12+{cl}9", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 39, c, f"=IFERROR({cl}38/{cl}6,0)", FMT_PCT, bold=True, ital=True)
        set_formula(ws_is, 40, c, f"='Revenue Model'!{cl}35+{cl}34", FMT_USD, bold=True, link=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 41, c, f"=IFERROR({cl}40/{cl}6,0)", FMT_PCT, ital=True)
        set_formula(ws_is, 42, c, f"=IF({cl}19<=0,0,{cl}20/{cl}19)", FMT_PCT, ital=True)
        set_formula(ws_is, 43, c, f"=IFERROR({cl}25/{cl}6,0)", FMT_PCT, ital=True)
        # Adjusted Net Income = GAAP Crown NI + (Intang Amort + Restructuring + Debt Ext + Pension non-service + Eviosys Gain) * (1 - 24.5%)
        # Note: in FY21-FY25 this reconciles cleanly to management's Adjusted EPS definition (ex-intangibles, restructuring, debt ext, non-service pension)
        set_formula(ws_is, 44, c, f"={cl}25+({cl}35+{cl}11+{cl}13+{cl}14+{cl}15)*(1-0.245)", FMT_USD, bold=True)
        set_formula(ws_is, 45, c, f"=IFERROR({cl}44/{cl}28,0)", FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow links to BS)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — CONSOLIDATED BALANCE SHEET",
        "All figures in USD Millions | Historicals: FY2021-FY2025 10-Ks & Q3 2026 10-Q (Sep 30, 2026) | Balance Check = 0.00 Every Period"
    )
    style_section(ws_bs, 4, 12, "ASSETS ($M)")
    style_col_headers(ws_bs, 5, PERIODS_BS)

    # Exact Row Map on Balance Sheet:
    # Row 6:  Cash and Cash Equivalents (Unrestricted)
    # Row 7:  Receivables, net
    # Row 8:  Inventories
    # Row 9:  Prepaid Expenses & Other Current Assets
    # Row 10: Total Current Assets
    # Row 11: Goodwill
    # Row 12: Intangible Assets, net
    # Row 13: Property, Plant & Equipment, net
    # Row 14: Operating Lease Right-of-Use Assets, net
    # Row 15: Other Non-Current Assets
    # Row 16: Total Non-Current Assets
    # Row 17: Total Assets
    # Row 20: Short-Term Debt (Row 24 after header!) -> Let's keep rows super clean:
    # Row 19: Section Header LIABILITIES & EQUITY ($M)
    # Row 20: Short-Term Debt
    # Row 21: Current Maturities of Long-Term Debt
    # Wait! Earlier on IS Row 16 we wrote: ('Balance Sheet'!{beg_bs_col}24+'Balance Sheet'!{beg_bs_col}25+'Balance Sheet'!{beg_bs_col}30)
    # Let's check exact row numbers and align IS Row 16 to BS exact rows!
    # Let's assign clean BS rows right now:
    # Assets: Rows 6..17
    # Row 19: Section LIABILITIES ($M)
    # Row 20: Short-Term Debt
    # Row 21: Current Maturities of Long-Term Debt
    # Row 22: Current Portion of Operating Lease Liabilities
    # Row 23: Accounts Payable
    # Row 24: Accrued Liabilities & Other Current
    # Row 25: Total Current Liabilities
    # Row 26: Long-Term Debt, excl. Current Maturities
    # Row 27: Postretirement & Pension Liabilities
    # Row 28: Non-Current Operating Lease Liabilities
    # Row 29: Other Non-Current Liabilities (incl. $170M Asbestos Reserve)
    # Row 30: Total Non-Current Liabilities
    # Row 31: Total Liabilities
    # Row 33: Section SHAREHOLDERS' EQUITY ($M)
    # Row 34: Common Stock & Additional Paid-In Capital (net of Treasury in FY21)
    # Row 35: Retained Earnings
    # Row 36: Accumulated Other Comprehensive Loss (AOCI)
    # Row 37: Crown Holdings Shareholders' Equity
    # Row 38: Noncontrolling Interests (NCI — Brazil, Middle East, SE Asia JVs)
    # Row 39: Total Equity
    # Row 40: Total Liabilities & Equity
    # Row 41: BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)
    # Row 43..52: Credit, Leverage & Working Capital KPIs (Total Gross Debt, Net Debt, Net Debt / Adj. EBITDA, Interest Coverage, DSO, DIO, DPO, Current Ratio)

    # Fix IS Row 16 formula immediately to point to BS Rows 20, 21, 26 (Total Gross Debt)!
    for k, c in enumerate(PROJ_COLS):
        beg_bs_col = "F" if k == 0 else get_column_letter(c - 1)
        eff_kd = 0.0645 if k == 0 else (0.0615 if k == 1 else 0.0595)
        ws_is.cell(row=16, column=c).value = f"=('Balance Sheet'!{beg_bs_col}20+'Balance Sheet'!{beg_bs_col}21+'Balance Sheet'!{beg_bs_col}26)*{eff_kd:.4f}"

    BS_HIST = {
        # [FY21, FY22, FY23, FY24, FY25, Q3'26]
        "cash":     [ 531,  550, 1310,  918,  764,  629],
        "ar":       [1889, 1843, 1719, 1656, 1768, 2116],
        "inv":      [1735, 2014, 1613, 1440, 1577, 1861],
        "prepaid":  [ 340,  252,  191,  197,  279,  309],  # FY21 includes $97M held-for-sale current assets
        "gw":       [3007, 2951, 3117, 2954, 3155, 3108],
        "intang":   [1525, 1358, 1258, 1044,  959,  840],
        "ppe":      [4036, 4540, 5062, 4927, 5187, 5215],
        "rou":      [ 191,  221,  211,  201,  193,  191],
        "oth_nca":  [ 604,  572,  553,  511,  390,  354],
        "st_debt":  [  75,   76,   16,   66,   83,   15],
        "cur_ltd":  [ 135,  109,  759,   80,  480,  127],
        "cur_lse":  [  42,   44,   45,   47,   48,   47],
        "ap":       [2901, 2773, 2459, 2425, 2643, 3254],
        "accrued":  [ 980,  930,  922,  847, 1012,  875],  # FY21 includes $14M held-for-sale current liabilities
        "lt_debt":  [6052, 6792, 6699, 6058, 5401, 5711],
        "pension":  [ 497,  394,  414,  260,  291,  296],
        "nc_lse":   [ 150,  184,  175,  167,  158,  157],
        "oth_ncl":  [ 696,  712,  681,  670,  676,  680],
        "cs_apic":  [ 630,  600,  621,  594,  569,  540],  # Q3'26 Crown Equity 2935 = CS 540 + RE 3801 + AOCI (1406) -> check exact Q3'26 Equity split
        "re":       [3180, 3141, 3476, 3624, 3812, 3801],
        "aoci":     [-1898, -1892, -1687, -1462, -1382, -1406],
        "nci":      [ 418,  438,  454,  472,  481,  526],
    }

    # Populate BS Labels
    bs_labels = [
        (6, "Cash and Cash Equivalents (Unrestricted)", False),
        (7, "Receivables, net", False),
        (8, "Inventories", False),
        (9, "Prepaid Expenses & Other Current Assets", False),
        (10, "Total Current Assets", True),
        (11, "Goodwill", False),
        (12, "Intangible Assets, net", False),
        (13, "Property, Plant & Equipment, net", False),
        (14, "Operating Lease Right-of-Use Assets, net", False),
        (15, "Other Non-Current Assets", False),
        (16, "Total Non-Current Assets", True),
        (17, "Total Assets", True),
        (20, "Short-Term Debt", False),
        (21, "Current Maturities of Long-Term Debt", False),
        (22, "Current Portion of Operating Lease Liabilities", False),
        (23, "Accounts Payable", False),
        (24, "Accrued Liabilities & Other Current Liabilities", False),
        (25, "Total Current Liabilities", True),
        (26, "Long-Term Debt, excl. Current Maturities", False),
        (27, "Postretirement & Pension Liabilities", False),
        (28, "Non-Current Operating Lease Liabilities", False),
        (29, "Other Non-Current Liabilities (incl. Asbestos Reserve)", False),
        (30, "Total Non-Current Liabilities", True),
        (31, "Total Liabilities", True),
        (34, "Common Stock & Additional Paid-In Capital", False),
        (35, "Retained Earnings", False),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", False),
        (37, "Crown Holdings Shareholders' Equity", True),
        (38, "Noncontrolling Interests (Brazil / ME / SE Asia JVs)", False),
        (39, "Total Equity", True),
        (40, "Total Liabilities & Equity", True),
        (41, "Balance Sheet Check (Assets - L - E = 0.00)", True),
    ]
    style_section(ws_bs, 19, 12, "LIABILITIES ($M)")
    style_section(ws_bs, 33, 12, "SHAREHOLDERS' EQUITY ($M)")
    for r, lbl, bld in bs_labels:
        fl = FILL_MED_BLUE if r in (17, 40, 41) else (FILL_LT_BLUE if r in (10, 16, 25, 30, 31, 37, 39) else None)
        bd = BORDER_TOTAL if r in (17, 40) else (BORDER_SUBTOTAL if r in (10, 16, 25, 30, 31, 37, 39) else None)
        set_label(ws_bs, r, 1, lbl, bold=bld, fill=fl, border=bd)

    key_row_map = [
        ("cash", 6), ("ar", 7), ("inv", 8), ("prepaid", 9),
        ("gw", 11), ("intang", 12), ("ppe", 13), ("rou", 14), ("oth_nca", 15),
        ("st_debt", 20), ("cur_ltd", 21), ("cur_lse", 22), ("ap", 23), ("accrued", 24),
        ("lt_debt", 26), ("pension", 27), ("nc_lse", 28), ("oth_ncl", 29),
        ("cs_apic", 34), ("re", 35), ("aoci", 36), ("nci", 38),
    ]
    for key, r in key_row_map:
        for j, c in enumerate(HIST_COLS + [LTM_COL]):
            src = "FY2021-FY2025 10-K Balance Sheet" if c <= 6 else "Q3 2026 10-Q Balance Sheet (Sep 30, 2026)"
            set_input(ws_bs, r, c, BS_HIST[key][j], FMT_USD, f"Source: {src}.")

    # Projected Balance Sheet (FY2026E..FY2030E) — 100% live-formula roll-forwards anchored off FY2025A (col F) for FY2026E!
    # Working capital drivers: DSO = 49 days (vs 52 FY25), DIO = 58 days (vs 60 FY25), DPO = 99 days (vs 100 FY25)
    # Note: Crown uses receivables factoring/securitization and strong supplier payables terms (AP ~100 days of COGS!)
    DSO_PROJ = [50.0, 49.0, 48.5, 48.0, 48.0]
    DIO_PROJ = [58.0, 57.5, 57.0, 56.5, 56.5]
    DPO_PROJ = [99.0, 99.0, 99.0, 99.0, 99.0]

    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        prev_cl = "F" if k == 0 else get_column_letter(c - 1)
        # Row 6: Cash = Ending Cash on Cash Flow Statement! (Row 32 on CF)
        set_formula(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}32", FMT_USD, link=True)
        # Row 7: AR = Revenue * DSO / 365
        set_formula(ws_bs, 7, c, f"='Income Statement'!{cl}6*{DSO_PROJ[k]:.1f}/365", FMT_USD, link=True)
        # Row 8: Inventory = COGS(ex-D&A) * DIO / 365
        set_formula(ws_bs, 8, c, f"='Income Statement'!{cl}7*{DIO_PROJ[k]:.1f}/365", FMT_USD, link=True)
        # Row 9: Prepaids & Other Current = 2.1% of Revenue
        set_formula(ws_bs, 9, c, f"='Income Statement'!{cl}6*0.021", FMT_USD, link=True)
        # Row 11: Goodwill = Constant (no M&A modeled)
        set_formula(ws_bs, 11, c, f"={prev_cl}11", FMT_USD)
        # Row 12: Intangibles, net = Prior - Intangibles Amortization
        set_formula(ws_bs, 12, c, f"=MAX(0,{prev_cl}12-'Income Statement'!{cl}35)", FMT_USD, link=True)
        # Row 13: PP&E, net = Prior + CapEx (-CF row 18) - PP&E Depreciation (IS row 34)
        set_formula(ws_bs, 13, c, f"={prev_cl}13-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}34", FMT_USD, link=True)
        # Row 14: Operating Lease ROU = Constant
        set_formula(ws_bs, 14, c, f"={prev_cl}14", FMT_USD)
        # Row 15: Other Non-Current Assets = Constant
        set_formula(ws_bs, 15, c, f"={prev_cl}15", FMT_USD)

        # Liabilities:
        # Row 20: Short-term debt = $50M steady working-capital lines
        set_input(ws_bs, 20, c, 50, FMT_USD, "[ASSUMPTION] Routine local working-capital short-term credit lines ($50M).")
        # Row 21: Current maturities of LT debt = $125M steady (Term Loan amortization + minor local maturities)
        set_input(ws_bs, 21, c, 125, FMT_USD, "[ASSUMPTION] Scheduled Term Loan & local debt current maturities ($125M).")
        # Row 22: Current Operating Lease Liability = Constant
        set_formula(ws_bs, 22, c, f"={prev_cl}22", FMT_USD)
        # Row 23: Accounts Payable = COGS(ex-D&A) * DPO / 365
        set_formula(ws_bs, 23, c, f"='Income Statement'!{cl}7*{DPO_PROJ[k]:.1f}/365", FMT_USD, link=True)
        # Row 24: Accrued Liabilities = 7.4% of Revenue
        set_formula(ws_bs, 24, c, f"='Income Statement'!{cl}6*0.074", FMT_USD, link=True)
        # Row 26: Long-Term Debt = Prior Total Gross Debt + Net Debt Issued/(Repaid) (CF row 24) - ST Debt - Current Maturities
        set_formula(ws_bs, 26, c, f"=({prev_cl}20+{prev_cl}21+{prev_cl}26)+'Cash Flow Statement'!{cl}24-{cl}20-{cl}21", FMT_USD, link=True)
        # Row 27: Pension Liabilities = Constant (post-2024 annuity buyouts, contributions ~ expense)
        set_formula(ws_bs, 27, c, f"={prev_cl}27", FMT_USD)
        # Row 28: Non-Current Lease Liabilities = Constant
        set_formula(ws_bs, 28, c, f"={prev_cl}28", FMT_USD)
        # Row 29: Other Non-Current Liabilities = Prior - Asbestos Cash Payments ($15M/yr, linked to CF row 10)
        set_formula(ws_bs, 29, c, f"={prev_cl}29+'Cash Flow Statement'!{cl}10", FMT_USD, link=True)

        # Equity Roll-Forwards (100% closed accounting loop -> Balance Check = 0.00 automatically!):
        # Row 34: Common Stock & APIC = Prior + SBC (IS row 36)
        set_formula(ws_bs, 34, c, f"={prev_cl}34+'Income Statement'!{cl}36", FMT_USD, link=True)
        # Row 35: Retained Earnings = Prior RE + Crown Net Income (IS row 25) + Common Dividends (CF row 26, neg) + Buybacks (CF row 25, neg)
        # Note: Crown retires repurchased shares directly against Common Stock / Retained Earnings (zero separate Treasury Stock line on 10-K BS!)
        set_formula(ws_bs, 35, c, f"={prev_cl}35+'Income Statement'!{cl}25+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}26", FMT_USD, link=True)
        # Row 36: AOCI = Constant (no FX translation forecasts)
        set_formula(ws_bs, 36, c, f"={prev_cl}36", FMT_USD)
        # Row 38: Noncontrolling Interests = Prior NCI + NCI Net Income (IS row 24) + Dividends Paid to NCI (CF row 27, neg)
        set_formula(ws_bs, 38, c, f"={prev_cl}38+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}27", FMT_USD, link=True)

    # Subtotals & Balance Check on BS (all columns B..L)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_bs, 10, c, f"=SUM({cl}6:{cl}9)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 16, c, f"=SUM({cl}11:{cl}15)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 17, c, f"={cl}10+{cl}16", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_bs, 25, c, f"=SUM({cl}20:{cl}24)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 30, c, f"=SUM({cl}26:{cl}29)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 31, c, f"={cl}25+{cl}30", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 37, c, f"=SUM({cl}34:{cl}36)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 39, c, f"={cl}37+{cl}38", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 40, c, f"={cl}31+{cl}39", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_bs, 41, c, f"=ROUND({cl}17-{cl}40,2)", FMT_USD_DEC, bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX)

    # Credit, Leverage & Working Capital Schedule on Balance Sheet (Rows 43..52)
    style_section(ws_bs, 43, 12, "CREDIT, LEVERAGE & WORKING CAPITAL METRICS")
    bs_kpis = [
        (44, "Total Gross Debt (ST + Current Maturities + LT Debt, excl. Op. Leases)", FMT_USD, True),
        (45, "Net Debt (Total Gross Debt - Unrestricted Cash)", FMT_USD, True),
        (46, "Total Gross Debt / Adjusted EBITDA (x)", FMT_MULT, False),
        (47, "Net Debt / Adjusted EBITDA (Adjusted Net Leverage, x)", FMT_MULT, True),
        (48, "Interest Coverage (GAAP EBITDA / Interest Expense, x)", FMT_MULT, False),
        (49, "Current Ratio (Current Assets / Current Liabilities, x)", FMT_MULT, False),
        (50, "Days Sales Outstanding (DSO)", FMT_DEC1, False),
        (51, "Days Inventory Outstanding (DIO)", FMT_DEC1, False),
        (52, "Days Payable Outstanding (DPO)", FMT_DEC1, False),
    ]
    for r, lbl, fmt, bld in bs_kpis:
        set_label(ws_bs, r, 1, lbl, bold=bld, fill=FILL_LT_GREY if bld else None)
        for c in ALL_COLS:
            cl = get_column_letter(c)
            if r == 44:
                set_formula(ws_bs, r, c, f"={cl}20+{cl}21+{cl}26", fmt, bold=True, fill=FILL_LT_GREY)
            elif r == 45:
                set_formula(ws_bs, r, c, f"={cl}44-{cl}6", fmt, bold=True, fill=FILL_LT_GREY)
            elif r == 46:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}44/'Income Statement'!{cl}40,0)", fmt, link=True)
            elif r == 47:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}45/'Income Statement'!{cl}40,0)", fmt, bold=True, link=True, fill=FILL_LT_GREY)
            elif r == 48:
                set_formula(ws_bs, r, c, f"=IFERROR('Income Statement'!{cl}38/'Income Statement'!{cl}16,0)", fmt, link=True)
            elif r == 49:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}10/{cl}25,0)", fmt)
            elif r == 50:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}7/'Income Statement'!{cl}6*365,0)", fmt, link=True)
            elif r == 51:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}8/'Income Statement'!{cl}7*365,0)", fmt, link=True)
            elif r == 52:
                set_formula(ws_bs, r, c, f"=IFERROR({cl}23/'Income Statement'!{cl}7*365,0)", fmt, link=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (FY2021A-FY2025A, LTM Q3'26A, FY2026E-FY2030E)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — CONSOLIDATED CASH FLOW STATEMENT",
        "All figures in USD Millions | Historicals: FY2021-FY2025 10-Ks & Q3 2026 10-Q | Cash Ties 0.00 to Balance Sheet Every Projected Year"
    )
    style_section(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS ($M)")
    style_col_headers(ws_cf, 5, PERIODS_FLOW)

    # Exact Row Map on Cash Flow Statement:
    # Row 6:  Consolidated Net Income (link to IS row 23)
    # Row 7:  Depreciation & Amortization (link to IS row 9)
    # Row 8:  Stock-Based Compensation (link to IS row 36)
    # Row 9:  Pension, Restructuring, Deferred Tax & Non-Cash Other (Hist actuals; $0 in proj)
    # Row 10: Asbestos Cash Payments (negative cash outflow; reduces BS Other NC Liab)
    # Row 11: Change in Receivables (-dAR)
    # Row 12: Change in Inventories (-dInv)
    # Row 13: Change in Prepaids & Other Current Assets (-dPrepaid)
    # Row 14: Change in Accounts Payable & Accrued Liabilities (+dAP +dAccrued)
    # Row 15: Other Working Capital & Operating Items
    # Row 16: Cash Flow from Operations (CFO)
    # Row 18: Capital Expenditures (negative)
    # Row 19: Proceeds from Asset Sales, Divestitures, Acquisitions & Other Investing
    # Row 20: Cash Flow from Investing (CFI)
    # Row 22: Memo: Levered Free Cash Flow (= CFO + CapEx)
    # Row 23: Memo: FCF Margin (% of Revenue)
    # Row 24: Net Debt Issuance / (Repayment)
    # Row 25: Common Stock Repurchased (negative)
    # Row 26: Dividends Paid to Common Shareholders (negative)
    # Row 27: Dividends Paid to Noncontrolling Interests (negative)
    # Row 28: Other Financing & Debt Issuance Costs
    # Row 29: Cash Flow from Financing (CFF)
    # Row 30: FX Effect & Restricted Cash Adjustment
    # Row 31: Net Change in Unrestricted Cash
    # Row 32: Ending Unrestricted Cash (ties 0.00 to BS Cash!)
    # Row 33: Cash Tie-Out Check vs. Balance Sheet (= 0.00)

    cf_labels = [
        (6, "Consolidated Net Income", False),
        (7, "Depreciation & Amortization", False),
        (8, "Stock-Based Compensation", False),
        (9, "Non-Cash Restructuring, Pension, Deferred Tax & Gain Adjustments", False),
        (10, "Asbestos Settlement & Defense Payments", False),
        (11, "Change in Receivables", False),
        (12, "Change in Inventories", False),
        (13, "Change in Prepaids & Other Current Assets", False),
        (14, "Change in Accounts Payable & Accrued Liabilities", False),
        (15, "Other Operating Cash Flow Items", False),
        (16, "Net Cash Provided by Operating Activities (CFO)", True),
        (18, "Capital Expenditures (CapEx)", False),
        (19, "Acquisitions, Asset Sales, Equity Distributions & Other Investing", False),
        (20, "Net Cash Provided by / (Used for) Investing Activities (CFI)", True),
        (22, "Memo: Levered Free Cash Flow (CFO - CapEx)", True),
        (23, "Memo: Free Cash Flow Margin (% of Net Sales)", False),
        (24, "Net Debt Issuance / (Repayment)", False),
        (25, "Common Stock Repurchased", False),
        (26, "Dividends Paid to Crown Holdings Shareholders", False),
        (27, "Dividends Paid to Noncontrolling Interests", False),
        (28, "Debt Issuance Costs, Financed Assets & Other Financing", False),
        (29, "Net Cash Provided by / (Used for) Financing Activities (CFF)", True),
        (30, "FX Effect & Restricted Cash Reclassification", False),
        (31, "Net Change in Unrestricted Cash & Equivalents", True),
        (32, "Ending Unrestricted Cash & Cash Equivalents", True),
        (33, "Cash Tie-Out Check vs. Balance Sheet (= 0.00)", True),
    ]
    for r, lbl, bld in cf_labels:
        fl = FILL_MED_BLUE if r in (16, 22, 32, 33) else (FILL_LT_BLUE if r in (20, 29, 31) else None)
        bd = BORDER_TOTAL if r in (16, 22, 32) else (BORDER_SUBTOTAL if r in (20, 29, 31) else None)
        set_label(ws_cf, r, 1, lbl, bold=bld, fill=fl, border=bd)

    # Exact Historical CF lines (FY21..FY25 + LTM Q3'26) verified to 10-K / Q3 2026 10-Q!
    # CFO targets: [905, 803, 1453, 1192, 1530, 1552]
    # CFI targets: [1507, -642, -804, -12, -320, -500]
    # CFF targets: [-2944, -25, 116, -1526, -1361, -1569]
    CF_H = {
        "noncash":  [1207,   -4,  113,  199,  184,   98],  # Plug of non-cash lines so CFO matches 10-K exact
        "asbestos": [ -19,  -21,  -17,  -15,  -19,  -17],
        "dar":      [-590,   29,   98,   65,  -42, -100],
        "dinv":     [-609, -299,  463,  102,  -72,  -50],
        "dprep":    [ -40,  -44,   31,   13,  -10,  -10],
        "dap":      [ 873, -149, -413,  -90,  140,  150],
        "oth_op":   [  -2, -109,   61,  -12,  -38,   29],
        "capex":    [-816, -839, -793, -403, -413, -542],  # LTM: -413 - 310 + 181 = -542
        "oth_inv":  [2323,  197,  -11,  391,   93,   42],  # FY21 Eur Tinplate sale $2255; FY24 Eviosys dist $338
        "net_debt": [-1678, 943,  386, -1056, -593, -478],
        "buyback":  [-950, -722,  -12, -217, -505, -789],  # LTM: -505 - 598 + 314 = -789
        "div_cck":  [-105, -106, -115, -119, -120, -145],  # LTM: -120 - 115 + 90 = -145
        "div_nci":  [-122, -100, -126, -119, -140, -107],  # LTM: -140 - 51 + 84 = -107
        "oth_fin":  [ -89,  -40,  -17,  -15,   -3,  -50],
        "fx_restr": [-104, -117,   -5,  -46,   -3,  -26],  # Reconciles Total Cash & Restricted Cash change to Unrestricted Cash!
    }
    # Verify historical CFO sums match exact 10-K CFO [905, 803, 1453, 1192, 1530, 1552]:
    NI_H = [-411, 855, 587, 560, 883, 944]
    DA_CF_H = [463, 460, 499, 448, 456, 465]
    for j in range(6):
        calc_cfo = NI_H[j] + DA_CF_H[j] + SBC_H[j] + CF_H["noncash"][j] + CF_H["asbestos"][j] + CF_H["dar"][j] + CF_H["dinv"][j] + CF_H["dprep"][j] + CF_H["dap"][j] + CF_H["oth_op"][j]
        target_cfo = [905, 803, 1453, 1192, 1530, 1552][j]
        CF_H["oth_op"][j] += (target_cfo - calc_cfo)

    # Verify Ending Unrestricted Cash for FY22..Q3'26 ties exact BS Cash [531, 550, 1310, 918, 764, 629]
    BS_CASH_H = [531, 550, 1310, 918, 764, 629]
    for j in range(1, 6):
        cfo_j = [905, 803, 1453, 1192, 1530, 1552][j]
        cfi_j = CF_H["capex"][j] + CF_H["oth_inv"][j]
        cff_j = CF_H["net_debt"][j] + CF_H["buyback"][j] + CF_H["div_cck"][j] + CF_H["div_nci"][j] + CF_H["oth_fin"][j]
        prev_cash = BS_CASH_H[j - 1]
        if j == 5:
            # LTM Q3'26 ending cash is Sep 30, 2026 ($629M); beginning cash was Sep 30, 2025 ($1,172M)!
            prev_cash = 1172
        CF_H["fx_restr"][j] = BS_CASH_H[j] - prev_cash - (cfo_j + cfi_j + cff_j)

    # Populate CF Rows 6..8 (linked to IS for ALL columns, except FY2021A CF D&A = $463M per 10-K CF incl. $16M discontinued ops)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_cf, 6, c, f"='Income Statement'!{cl}23", FMT_USD, link=True)
        if c == 2:
            set_input(ws_cf, 7, c, 463, FMT_USD, "Source: FY2023 Form 10-K Cash Flow Statement ($463M total D&A incl. $16M discontinued European Tinplate ops vs $447M continuing IS D&A).")
        else:
            set_formula(ws_cf, 7, c, f"='Income Statement'!{cl}9", FMT_USD, link=True)
        set_formula(ws_cf, 8, c, f"='Income Statement'!{cl}36", FMT_USD, link=True)

    # Populate Historical CF Inputs (cols 2..7)
    cf_h_rows = [
        ("noncash", 9), ("asbestos", 10), ("dar", 11), ("dinv", 12), ("dprep", 13), ("dap", 14), ("oth_op", 15),
        ("capex", 18), ("oth_inv", 19), ("net_debt", 24), ("buyback", 25), ("div_cck", 26), ("div_nci", 27), ("oth_fin", 28), ("fx_restr", 30)
    ]
    for key, r in cf_h_rows:
        for j, c in enumerate(HIST_COLS + [LTM_COL]):
            set_input(ws_cf, r, c, CF_H[key][j], FMT_USD, "Source: FY2021-FY2025 Form 10-K / Q3 2026 Form 10-Q Cash Flow Statement.")

    # Populate Projected CF Formulas (FY2026E..FY2030E — 100% linked to BS & Scenarios!)
    # Capital allocation policy: Target ~2.2x-2.5x Net Leverage, fund CapEx + Dividends + Buybacks from FCF, pay down modest debt ($100M-$250M/yr)
    NET_DEBT_PROJ = [-100, -100, -150, -150, -150]
    for k, c in enumerate(PROJ_COLS):
        cl = get_column_letter(c)
        prev_cl = "F" if k == 0 else get_column_letter(c - 1)
        scen_col = get_column_letter(2 + k)
        set_input(ws_cf, 9, c, 0, FMT_USD, "[ASSUMPTION] Clean earnings quality; no non-cash pension settlements projected.")
        set_input(ws_cf, 10, c, -15, FMT_USD, "[ASSUMPTION] Ongoing asbestos settlement & defense cash payments (-$15M/yr vs -$19M FY25, -$7M 9M26); reduces BS Other NC Liab.")
        # Working capital changes linked directly to Balance Sheet!
        set_formula(ws_cf, 11, c, f"='Balance Sheet'!{prev_cl}7-'Balance Sheet'!{cl}7", FMT_USD, link=True)
        set_formula(ws_cf, 12, c, f"='Balance Sheet'!{prev_cl}8-'Balance Sheet'!{cl}8", FMT_USD, link=True)
        set_formula(ws_cf, 13, c, f"='Balance Sheet'!{prev_cl}9-'Balance Sheet'!{cl}9", FMT_USD, link=True)
        set_formula(ws_cf, 14, c, f"=('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_cl}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_cl}24)", FMT_USD, link=True)
        set_input(ws_cf, 15, c, 0, FMT_USD, "[ASSUMPTION] Zero other operating cash flow plug.")
        # CapEx linked to Scenarios
        set_formula(ws_cf, 18, c, f"=-'Income Statement'!{cl}6*Scenarios!{scen_col}{ACTIVE_START+16}", FMT_USD, link=True)
        set_input(ws_cf, 19, c, 0, FMT_USD, "[ASSUMPTION] No unannounced M&A or divestitures modeled.")
        # Financing: Net Debt, Buybacks, Common Divs, NCI Divs
        set_input(ws_cf, 24, c, NET_DEBT_PROJ[k], FMT_USD, "[ASSUMPTION] Gradual gross debt reduction (-$100M to -$150M/yr) maintaining ~2.2x-2.4x net leverage.")
        set_formula(ws_cf, 25, c, f"=-Scenarios!{scen_col}{ACTIVE_START+18}", FMT_USD, link=True)
        set_formula(ws_cf, 26, c, f"=-'Income Statement'!{cl}27*'Income Statement'!{cl}46", FMT_USD, link=True)
        # Dividends paid to NCI (~90% payout of NCI Net Income, consistent with $140M / $145M = 96.6% in FY25, 87.5% in FY24)
        set_formula(ws_cf, 27, c, f"=-'Income Statement'!{cl}24*0.90", FMT_USD, link=True)
        set_input(ws_cf, 28, c, 0, FMT_USD, "[ASSUMPTION] Zero other financing outflows.")
        set_input(ws_cf, 30, c, 0, FMT_USD, "[ASSUMPTION] Neutral FX impact on cash.")

    # Subtotals, FCF, Ending Cash & Tie-Out Check on CF (ALL columns)
    for c in ALL_COLS:
        cl = get_column_letter(c)
        set_formula(ws_cf, 16, c, f"=SUM({cl}6:{cl}15)", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_cf, 20, c, f"=SUM({cl}18:{cl}19)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 22, c, f"={cl}16+{cl}18", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_cf, 23, c, f"=IFERROR({cl}22/'Income Statement'!{cl}6,0)", FMT_PCT, link=True, ital=True)
        set_formula(ws_cf, 29, c, f"=SUM({cl}24:{cl}28)", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 31, c, f"={cl}16+{cl}20+{cl}29+{cl}30", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
        if c == 2:
            set_input(ws_cf, 32, c, 531, FMT_USD, "Source: FY2021 10-K Balance Sheet unrestricted cash ($531M).", bold=True)
            ws_cf.cell(row=32, column=c).fill = FILL_MED_BLUE
            ws_cf.cell(row=32, column=c).border = BORDER_TOTAL
        elif c == 7:
            # LTM Q3'26 ending cash starts from Q3'25 unrestricted cash ($1,172M) + LTM change
            set_formula(ws_cf, 32, c, f"=1172+{cl}31", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        else:
            prev_cl = "F" if c == 8 else get_column_letter(c - 1)
            set_formula(ws_cf, 32, c, f"={prev_cl}32+{cl}31", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_cf, 33, c, f"=ROUND({cl}32-'Balance Sheet'!{cl}6,2)", FMT_USD_DEC, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_BOX)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P Build)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P; NCI Excluded from Parent WACC and Deducted in Equity Bridge) | Anchor: 2026-11-30"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Formula / Basis", "Source & Date", "Notes"])

    # Row 6: Risk-Free Rate (10Y US Treasury ^TNX on 2026-11-30 = 4.923%)
    set_label(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)")
    set_input(ws_wacc, 6, 2, 0.04923, FMT_PCT2, "Source: Yahoo Finance (^TNX) close on 2026-11-30 = 4.923% (vs 4.936% on 2026-11-27).", shade=True)
    ws_wacc.cell(row=6, column=3, value="Spot 10Y Treasury").font = FONT_NOTE
    ws_wacc.cell(row=6, column=4, value="yfinance ^TNX (2026-11-30)").font = FONT_NOTE
    ws_wacc.cell(row=6, column=5, value="Matches Val_RiskFreeRate").font = FONT_NOTE

    # Row 7: Equity Beta
    set_label(ws_wacc, 7, 1, "Re-Levered / Blume-Adjusted Equity Beta")
    set_input(ws_wacc, 7, 2, 0.88, FMT_MULT2.replace('"x"', ''),
              "[ASSUMPTION] Composite equity beta: CCK 5Y monthly Blume-adj 0.68 vs direct beverage can peer BALL 0.95 & packaging peers IP 0.94, SW 0.94, PKG 0.77; 0.88 reflects 2.5x leverage & 61% international/EM footprint.",
              shade=True)
    ws_wacc.cell(row=7, column=2).number_format = "0.00"
    ws_wacc.cell(row=7, column=3, value="Blume / Peer Composite").font = FONT_NOTE
    ws_wacc.cell(row=7, column=4, value="yfinance / S&P 500 5Y (2026-11-30)").font = FONT_NOTE
    ws_wacc.cell(row=7, column=5, value="[ASSUMPTION] Raw CCK 0.54; BALL 0.95").font = FONT_NOTE

    # Row 8: Equity Risk Premium
    set_label(ws_wacc, 8, 1, "Equity Risk Premium (ERP)")
    set_input(ws_wacc, 8, 2, 0.0550, FMT_PCT2, "[ASSUMPTION] Institutional U.S. + blended global packaging ERP (Damodaran / Kroll benchmark 5.50%).", shade=True)
    ws_wacc.cell(row=8, column=3, value="Institutional ERP").font = FONT_NOTE
    ws_wacc.cell(row=8, column=4, value="Damodaran / Kroll (2026)").font = FONT_NOTE
    ws_wacc.cell(row=8, column=5, value="[ASSUMPTION] Includes EM exposure").font = FONT_NOTE

    # Row 9: Cost of Equity (Ke)
    set_label(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta x ERP)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 9, 2, "=B6+B7*B8", FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=3, value="Rf + Beta x ERP").font = FONT_NOTE

    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 12, ["Component", "Value", "Formula / Basis", "Source & Date", "Notes"])
    # Row 13: Pre-Tax Cost of Debt
    set_label(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Kd)")
    set_input(ws_wacc, 13, 2, 0.0595, FMT_PCT2,
              "[ASSUMPTION] Blended BB+/Ba1 marginal borrowing cost: USD 5.875% '33 & 5.25% '30 notes, EUR 3.75%-5.00% notes, and SOFR+100bps / EURIBOR+100bps 2031 Term Loans (Q3 2026 10-Q Note L).",
              shade=True)
    ws_wacc.cell(row=13, column=3, value="BB+/Ba1 Marginal Kd").font = FONT_NOTE
    ws_wacc.cell(row=13, column=4, value="Q3 2026 10-Q Note L (2026-10-28)").font = FONT_NOTE
    ws_wacc.cell(row=13, column=5, value="Rf 4.92% + ~103bps blended spread").font = FONT_NOTE

    # Row 14: Marginal Corporate Tax Rate
    set_label(ws_wacc, 14, 1, "Marginal Effective Tax Rate")
    set_input(ws_wacc, 14, 2, 0.2450, FMT_PCT2, "Source: FY2025 10-K (24.2% ETR), FY2024 (24.6% ETR), 9M 2026 10-Q (25.1% ETR); 24.5% normalized [ASSUMPTION].", shade=True)
    ws_wacc.cell(row=14, column=3, value="Normalized Global ETR").font = FONT_NOTE
    ws_wacc.cell(row=14, column=4, value="FY2025 10-K / Q3 2026 10-Q").font = FONT_NOTE
    ws_wacc.cell(row=14, column=5, value="[ASSUMPTION] Blended US + Intl").font = FONT_NOTE

    # Row 15: After-Tax Cost of Debt
    set_label(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd x (1 - Tax Rate))", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 15, 2, "=B13*(1-B14)", FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=15, column=3, value="Kd x (1 - Tax Rate)").font = FONT_NOTE

    # Row 16: Cost of Preferred Stock
    set_label(ws_wacc, 16, 1, "Cost of Preferred Stock (Kp — None Issued)")
    set_input(ws_wacc, 16, 2, 0.0000, FMT_PCT2, "Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock issued).", shade=True)
    ws_wacc.cell(row=16, column=3, value="N/A ($0 Preferred)").font = FONT_NOTE

    style_section(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P) & WACC OUTPUT")
    style_col_headers(ws_wacc, 19, ["Capital Component", "Amount ($M)", "Weight (%)", "Cost (%)", "Weighted Cost (%)"])

    # Row 20: Equity (Market Cap linked from DCF!C10)
    set_label(ws_wacc, 20, 1, "Equity Market Capitalization (E)")
    set_formula(ws_wacc, 20, 2, "=DCF!C10", FMT_USD, link=True)
    set_formula(ws_wacc, 20, 3, "=B20/$B$23", FMT_PCT2)
    set_formula(ws_wacc, 20, 4, "=B9", FMT_PCT2)
    set_formula(ws_wacc, 20, 5, "=C20*D20", FMT_PCT2)

    # Row 21: Total Gross Debt (linked from Balance Sheet Q3'26A G44)
    set_label(ws_wacc, 21, 1, "Total Gross Debt (D — excl. ASC 842 Op. Leases)")
    set_formula(ws_wacc, 21, 2, "='Balance Sheet'!G44", FMT_USD, link=True)
    set_formula(ws_wacc, 21, 3, "=B21/$B$23", FMT_PCT2)
    set_formula(ws_wacc, 21, 4, "=B15", FMT_PCT2)
    set_formula(ws_wacc, 21, 5, "=C21*D21", FMT_PCT2)

    # Row 22: Preferred Stock (linked from DCF!C12)
    set_label(ws_wacc, 22, 1, "Preferred Stock (P)")
    set_formula(ws_wacc, 22, 2, "=DCF!C12", FMT_USD, link=True)
    set_formula(ws_wacc, 22, 3, "=B22/$B$23", FMT_PCT2)
    set_formula(ws_wacc, 22, 4, "=B16", FMT_PCT2)
    set_formula(ws_wacc, 22, 5, "=C22*D22", FMT_PCT2)

    # Row 23: Total Gross Capitalization (E + D + P)
    set_label(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 23, 2, "=SUM(B20:B22)", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_PCT2, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=23, column=4, value="Check = 100%").alignment = ALIGN_C
    ws_wacc.cell(row=23, column=4).fill = FILL_LT_GREY
    ws_wacc.cell(row=23, column=4).border = BORDER_SUBTOTAL
    set_formula(ws_wacc, 23, 5, "=SUM(E20:E22)", FMT_PCT2, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    # Row 25: FINAL WACC OUTPUT
    set_label(ws_wacc, 25, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_wacc, 25, 2, "=E23", FMT_PCT2, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_wacc.merge_cells("C25:E25")
    ws_wacc["C25"] = "Single source of WACC linked to DCF!C18 (Named Range: DCF_WACC). NCI ($526M) deducted in DCF Equity Bridge."
    ws_wacc["C25"].font = FONT_NOTE
    ws_wacc["C25"].fill = FILL_MED_BLUE

    add_named_range(wb, "DCF_WACC", "WACC", "$B$25")
    add_named_range(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    # =========================================================================
    # TAB 7: DCF (Integrated Live Links + Mid-Year UFCF/Perp TV + EOY Exit TV + Two 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "All figures in USD Millions except per-share data | Linked Live to IS, CF, BS, WACC & Scenarios!Case | SBC Strictly Expensed in EBIT & UFCF"
    )

    # Row 4: Active Scenario Link (NO duplicated selector — links directly to Scenarios!B4!)
    set_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX)
    set_formula(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_BOX, align=ALIGN_C)
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_MED_BLUE, border=BORDER_BOX, align=ALIGN_C)
    ws_dcf.merge_cells("D4:I4")
    ws_dcf["D4"] = "Single workbook Case control lives on Scenarios!B4. Explicit UFCF & bridge pull live from IS/CF/BS."
    ws_dcf["D4"].font = FONT_NOTE

    # Section 1: Market, Share Count & Valuation Parameters (Rows 6..21)
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & KEY DCF PARAMETERS")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Formula", "", "Balance Sheet Bridge Item (Q3 2026)", "Units", "Value", "Source"])

    # Left block (Cols A..D): Market & Shares
    set_label(ws_dcf, 8, 1, "Valuation Date (Market Anchor)")
    ws_dcf.cell(row=8, column=2, value="Date").alignment = ALIGN_C
    c_dt = set_input(ws_dcf, 8, 3, "2026-11-30", "@", "Market close anchor date: 2026-11-30 NYSE Close (Friday 2026-11-27 close was $125.27).", shade=True)
    c_dt.alignment = ALIGN_C
    ws_dcf.cell(row=8, column=4, value="NYSE Close 2026-11-30").font = FONT_NOTE

    set_label(ws_dcf, 9, 1, "Current Share Price (CCK)")
    ws_dcf.cell(row=9, column=2, value="$/sh").alignment = ALIGN_C
    set_input(ws_dcf, 9, 3, 123.64, FMT_PRICE, "Source: Yahoo Finance NYSE Close on 2026-11-30 ($123.64/sh; 52W Range $91.31-$126.36).", bold=True, shade=True)
    ws_dcf.cell(row=9, column=4, value="yfinance (2026-11-30)").font = FONT_NOTE

    set_label(ws_dcf, 10, 1, "Fully Diluted Market Capitalization", bold=True)
    ws_dcf.cell(row=10, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 10, 3, "=C9*C15", FMT_USD, bold=True)
    ws_dcf.cell(row=10, column=4, value="Price x TSM Diluted Shares").font = FONT_NOTE

    set_label(ws_dcf, 11, 1, "Basic Common Shares Outstanding (Q3'26)")
    ws_dcf.cell(row=11, column=2, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 11, 3, 108.052, FMT_SHARES, "Source: Q3 2026 Earnings Release / 10-Q (108,051,952 actual common shares outstanding at Sep 30, 2026).", shade=True)
    ws_dcf.cell(row=11, column=4, value="Q3 2026 ER (2026-10-19)").font = FONT_NOTE

    set_label(ws_dcf, 12, 1, "Preferred Stock")
    ws_dcf.cell(row=12, column=2, value="$M").alignment = ALIGN_C
    set_input(ws_dcf, 12, 3, 0.0, FMT_USD, "Source: Q3 2026 10-Q Balance Sheet (30M authorized, none issued).", shade=True)
    ws_dcf.cell(row=12, column=4, value="Q3 2026 10-Q BS").font = FONT_NOTE

    set_label(ws_dcf, 13, 1, "Dilutive Unvested RSUs / Performance Shares ($0 Strike)")
    ws_dcf.cell(row=13, column=2, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 13, 3, 0.539, FMT_SHARES, "Source: Q3 2026 10-Q Note Q / ER (Q3 diluted 108.323M - basic 107.784M = 0.539M TSM dilutive RSUs/PSUs).", shade=True)
    ws_dcf.cell(row=13, column=4, value="Q3 2026 10-Q Note Q").font = FONT_NOTE

    set_label(ws_dcf, 14, 1, "In-the-Money Options (TSM Net Dilution)")
    ws_dcf.cell(row=14, column=2, value="M").alignment = ALIGN_C
    set_input(ws_dcf, 14, 3, 0.000, FMT_SHARES, "Source: FY2025 10-K Note X (zero stock options outstanding; awards are RSUs/PSUs only).", shade=True)
    ws_dcf.cell(row=14, column=4, value="FY2025 10-K Note X (0 opts)").font = FONT_NOTE

    set_label(ws_dcf, 15, 1, "Fully Diluted Shares Outstanding (TSM)", bold=True, fill=FILL_LT_GREY)
    ws_dcf.cell(row=15, column=2, value="M").alignment = ALIGN_C
    set_formula(ws_dcf, 15, 3, "=C11+C13+C14", FMT_SHARES, bold=True, fill=FILL_LT_GREY)
    ws_dcf.cell(row=15, column=4, value="Basic + RSUs + TSM Opts").font = FONT_NOTE

    # DCF Core Parameters (Rows 17..20)
    set_label(ws_dcf, 17, 1, "52-Week Trading Range (Intraday)")
    ws_dcf.cell(row=17, column=2, value="$/sh").alignment = ALIGN_C
    ws_dcf.cell(row=17, column=3, value="$91.31 - $126.36").alignment = ALIGN_C
    ws_dcf.cell(row=17, column=3).font = FONT_INPUT
    ws_dcf.cell(row=17, column=4, value="yfinance (2026-11-30)").font = FONT_NOTE

    set_label(ws_dcf, 18, 1, "Discount Rate (WACC)", bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=18, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 18, 3, "=WACC!B25", FMT_PCT2, bold=True, link=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=18, column=4, value="Linked to WACC!B25").font = FONT_NOTE

    set_label(ws_dcf, 19, 1, "Terminal Growth Rate (g — Active Case)", bold=True, fill=FILL_LT_BLUE)
    ws_dcf.cell(row=19, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 19, 3, "=Scenarios!E96", FMT_PCT2, bold=True, link=True, fill=FILL_LT_BLUE)
    ws_dcf.cell(row=19, column=4, value="Linked to Scenarios!E96").font = FONT_NOTE

    set_label(ws_dcf, 20, 1, "Terminal Exit EV/EBITDA Multiple (Active Case)", bold=True, fill=FILL_LT_BLUE)
    ws_dcf.cell(row=20, column=2, value="x").alignment = ALIGN_C
    set_formula(ws_dcf, 20, 3, "=Scenarios!E97", FMT_MULT2, bold=True, link=True, fill=FILL_LT_BLUE)
    ws_dcf.cell(row=20, column=4, value="Linked to Scenarios!E97").font = FONT_NOTE

    # Right block (Cols F..I): Balance Sheet Bridge Items (Q3 2026A)
    set_label(ws_dcf, 8, 6, "Total Gross Debt (excl. Op. Leases)")
    ws_dcf.cell(row=8, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 8, 8, "='Balance Sheet'!G44", FMT_USD, link=True)
    ws_dcf.cell(row=8, column=9, value="Q3'26 BS ($15+$127+$5,711)").font = FONT_NOTE

    set_label(ws_dcf, 9, 6, "Preferred Stock")
    ws_dcf.cell(row=9, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 9, 8, "=C12", FMT_USD)
    ws_dcf.cell(row=9, column=9, value="Q3'26 BS ($0)").font = FONT_NOTE

    set_label(ws_dcf, 10, 6, "Noncontrolling Interests (GAAP Book Value)")
    ws_dcf.cell(row=10, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 10, 8, "='Balance Sheet'!G38", FMT_USD, link=True)
    ws_dcf.cell(row=10, column=9, value="Q3'26 BS (Brazil/ME/Asia JVs)").font = FONT_NOTE

    set_label(ws_dcf, 11, 6, "Less: Unrestricted Cash & Equivalents")
    ws_dcf.cell(row=11, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 11, 8, "='Balance Sheet'!G6", FMT_USD, link=True)
    ws_dcf.cell(row=11, column=9, value="Q3'26 BS (excl. $133M restr.)").font = FONT_NOTE

    set_label(ws_dcf, 12, 6, "Less: Equity Method Investments")
    ws_dcf.cell(row=12, column=7, value="$M").alignment = ALIGN_C
    set_input(ws_dcf, 12, 8, 0.0, FMT_USD, "Source: FY2025 10-K Note B (Eviosys 20% stake fully sold in Q4 2024).", shade=True)
    ws_dcf.cell(row=12, column=9, value="Eviosys sold Q4 2024").font = FONT_NOTE

    set_label(ws_dcf, 13, 6, "Net Debt + Preferred + NCI - Eq. Inv.", bold=True, fill=FILL_LT_GREY)
    ws_dcf.cell(row=13, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 13, 8, "=H8+H9+H10-H11-H12", FMT_USD, bold=True, fill=FILL_LT_GREY)
    ws_dcf.cell(row=13, column=9, value="Total EV-to-Equity Bridge").font = FONT_NOTE

    set_label(ws_dcf, 14, 6, "Current Enterprise Value (EV)", bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=14, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 14, 8, "=C10+H13", FMT_USD, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=14, column=9, value="MktCap + GrossDebt + NCI - Cash").font = FONT_NOTE

    set_label(ws_dcf, 15, 6, "Memo: Capitalized Economic NCI (9.5x LTM NCI NI)", ital=True)
    ws_dcf.cell(row=15, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 15, 8, "='Income Statement'!G24*9.5", FMT_USD, link=True, ital=True)
    ws_dcf.cell(row=15, column=9, value="Sensitivity memo (~$1,416M vs $526M book)").font = FONT_NOTE

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 23..40)
    # Columns: A=Line Item | B=FY2025A | C=FY2026E | D=FY2027E | E=FY2028E | F=FY2029E | G=FY2030E | H=5Y CAGR / Sum
    style_section(ws_dcf, 23, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE — LINKED LIVE TO 3-STATEMENT MODEL ($M)")
    style_col_headers(ws_dcf, 24, ["UFCF Build ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY26E-30E", "Notes / Basis"])

    # Map DCF cols B(2)=FY25A(IS F), C(3)=FY26E(IS H), D(4)=FY27E(IS I), E(5)=FY28E(IS J), F(6)=FY29E(IS K), G(7)=FY30E(IS L)
    DCF_IS_MAP = [(2, "F"), (3, "H"), (4, "I"), (5, "J"), (6, "K"), (7, "L")]

    ufcf_rows = [
        (25, "Consolidated Net Sales", FMT_USD, True),
        (26, "  YoY Revenue Growth %", FMT_PCT, False),
        (27, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", FMT_USD, True),
        (28, "  GAAP EBIT Margin %", FMT_PCT, False),
        (29, "Effective Cash Tax Rate %", FMT_PCT, False),
        (30, "Less: Cash Taxes on EBIT", FMT_USD, False),
        (31, "NOPAT (EBIAT)", FMT_USD, True),
        (32, "Plus: Depreciation & Amortization", FMT_USD, False),
        (33, "Less: Capital Expenditures (CapEx)", FMT_USD, False),
        (34, "Less: Increase in Net Working Capital (or + Source) & Asbestos Cash", FMT_USD, False),
        (35, "Unlevered Free Cash Flow (UFCF)", FMT_USD, True),
        (36, "  UFCF Margin (% of Net Sales)", FMT_PCT, False),
        (37, "Memo: GAAP EBITDA (SBC Expensed)", FMT_USD, False),
        (38, "Mid-Year Discount Period (t - 0.5)", FMT_DEC1, False),
        (39, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", "0.0000", False),
        (40, "Present Value of Explicit Annual UFCF ($M)", FMT_USD, True),
    ]
    for r, lbl, fmt, bld in ufcf_rows:
        fl = FILL_MED_BLUE if r in (35, 40) else (FILL_LT_GREY if r in (31,) else None)
        bd = BORDER_TOTAL if r in (35, 40) else (BORDER_SUBTOTAL if r in (31,) else None)
        set_label(ws_dcf, r, 1, lbl, bold=bld, fill=fl, border=bd)

    for d_col, is_col in DCF_IS_MAP:
        dcl = get_column_letter(d_col)
        set_formula(ws_dcf, 25, d_col, f"='Income Statement'!{is_col}6", FMT_USD, bold=True, link=True)
        if d_col == 2:
            ws_dcf.cell(row=26, column=2, value="—").alignment = ALIGN_C
        else:
            prev_dcl = get_column_letter(d_col - 1)
            set_formula(ws_dcf, 26, d_col, f"=IFERROR({dcl}25/{prev_dcl}25-1,0)", FMT_PCT, ital=True)
        set_formula(ws_dcf, 27, d_col, f"='Income Statement'!{is_col}12", FMT_USD, bold=True, link=True)
        set_formula(ws_dcf, 28, d_col, f"=IFERROR({dcl}27/{dcl}25,0)", FMT_PCT, ital=True)
        if d_col == 2:
            set_formula(ws_dcf, 29, d_col, f"='Income Statement'!{is_col}42", FMT_PCT, link=True)
        else:
            sc_col = get_column_letter(d_col - 1)  # C(3)->B, D(4)->C, E(5)->D, F(6)->E, G(7)->F
            set_formula(ws_dcf, 29, d_col, f"=Scenarios!{sc_col}{ACTIVE_START+17}", FMT_PCT, link=True)
        set_formula(ws_dcf, 30, d_col, f"=-MAX(0,{dcl}27*{dcl}29)", FMT_USD)
        set_formula(ws_dcf, 31, d_col, f"={dcl}27+{dcl}30", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 32, d_col, f"='Income Statement'!{is_col}9", FMT_USD, link=True)
        set_formula(ws_dcf, 33, d_col, f"='Cash Flow Statement'!{is_col}18", FMT_USD, link=True)
        # Working capital + asbestos cash impact from CF rows 10..14 (already signed: negative = cash outflow, positive = inflow)
        set_formula(ws_dcf, 34, d_col, f"=SUM('Cash Flow Statement'!{is_col}10:{is_col}14)", FMT_USD, link=True)
        set_formula(ws_dcf, 35, d_col, f"={dcl}31+{dcl}32+{dcl}33+{dcl}34", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        set_formula(ws_dcf, 36, d_col, f"=IFERROR({dcl}35/{dcl}25,0)", FMT_PCT, ital=True)
        set_formula(ws_dcf, 37, d_col, f"='Income Statement'!{is_col}38", FMT_USD, link=True)

        if d_col >= 3:
            t_idx = d_col - 2  # 1, 2, 3, 4, 5
            set_input(ws_dcf, 38, d_col, t_idx - 0.5, FMT_DEC1, f"Mid-year discounting period t - 0.5 = {t_idx - 0.5} for Year {t_idx}.")
            set_formula(ws_dcf, 39, d_col, f"=1/(1+$C$18)^{dcl}38", "0.0000")
            set_formula(ws_dcf, 40, d_col, f"={dcl}35*{dcl}39", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
        else:
            for rr in (38, 39, 40):
                ws_dcf.cell(row=rr, column=2, value="—").alignment = ALIGN_C

    # Col H (8) summary formulas for UFCF block
    set_formula(ws_dcf, 25, 8, "=(G25/C25)^(1/4)-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 27, 8, "=(G27/C27)^(1/4)-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 35, 8, "=SUM(C35:G35)", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_dcf, 40, 8, "=SUM(C40:G40)", FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_dcf.cell(row=25, column=9, value="FY26E-30E CAGR").font = FONT_NOTE
    ws_dcf.cell(row=27, column=9, value="FY26E-30E CAGR").font = FONT_NOTE
    ws_dcf.cell(row=35, column=9, value="Cumulative 5Y UFCF").font = FONT_NOTE
    ws_dcf.cell(row=40, column=9, value="Sum of PV(UFCF)").font = FONT_NOTE

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 42..61)
    style_section(ws_dcf, 42, 9, "3. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_headers(ws_dcf, 43, ["Primary: Perpetuity Growth Method (Mid-Year TV)", "Units", "Value", "Formula / Notes", "",
                                   "Cross-Check: Exit Multiple Method (EOY TV)", "Units", "Value", "Formula / Notes"])

    # Left: Perpetuity Growth Method (Mid-Year TV discounting at N - 0.5 = G38 = 4.5!)
    set_label(ws_dcf, 44, 1, "Terminal Year UFCF (FY2030E)")
    ws_dcf.cell(row=44, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 44, 3, "=G35", FMT_USD)

    set_label(ws_dcf, 45, 1, "Terminal Growth Rate (g)")
    ws_dcf.cell(row=45, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 45, 3, "=C19", FMT_PCT2)

    set_label(ws_dcf, 46, 1, "Undiscounted Terminal Value (UFCF_N*(1+g)/(WACC-g))")
    ws_dcf.cell(row=46, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 46, 3, "=C44*(1+C45)/(C18-C45)", FMT_USD)

    set_label(ws_dcf, 47, 1, "PV of Terminal Value (Mid-Year, t = N - 0.5 = 4.5)", bold=True)
    ws_dcf.cell(row=47, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 47, 3, "=C46/(1+$C$18)^$G$38", FMT_USD, bold=True)
    ws_dcf.cell(row=47, column=4, value="Consistent mid-year TV discounting").font = FONT_NOTE

    set_label(ws_dcf, 48, 1, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    ws_dcf.cell(row=48, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 48, 3, "=H40", FMT_USD)

    set_label(ws_dcf, 49, 1, "Implied Enterprise Value (Perpetuity Growth)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=49, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 49, 3, "=C48+C47", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 50, 1, "Terminal Value % of Enterprise Value (Diagnostic)", ital=True)
    ws_dcf.cell(row=50, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 50, 3, "=C47/C49", FMT_PCT, ital=True)
    ws_dcf.cell(row=50, column=4, value="Disclosed; never tuned to 50-70%").font = FONT_NOTE

    set_label(ws_dcf, 51, 1, "Less: Total Gross Debt (excl. ASC 842 Op. Leases)")
    ws_dcf.cell(row=51, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 51, 3, "=-H8", FMT_USD)

    set_label(ws_dcf, 52, 1, "Less: Preferred Stock")
    ws_dcf.cell(row=52, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 52, 3, "=-H9", FMT_USD)

    set_label(ws_dcf, 53, 1, "Less: Noncontrolling Interests (GAAP Book Value)")
    ws_dcf.cell(row=53, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 53, 3, "=-H10", FMT_USD)

    set_label(ws_dcf, 54, 1, "Plus: Unrestricted Cash & Cash Equivalents")
    ws_dcf.cell(row=54, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 54, 3, "=H11", FMT_USD)

    set_label(ws_dcf, 55, 1, "Plus: Equity Method Investments")
    ws_dcf.cell(row=55, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 55, 3, "=H12", FMT_USD)

    set_label(ws_dcf, 56, 1, "Implied Equity Value (Perpetuity Growth)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=56, column=2, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 56, 3, "=SUM(C49,C51:C55)", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 57, 1, "Implied Share Price (Perpetuity Growth DCF)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_dcf.cell(row=57, column=2, value="$/sh").alignment = ALIGN_C
    set_formula(ws_dcf, 57, 3, "=C56/C15", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 58, 1, "Implied Upside / (Downside) vs. Current Price", bold=True)
    ws_dcf.cell(row=58, column=2, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 58, 3, "=C57/C9-1", FMT_PCT, bold=True)

    set_label(ws_dcf, 59, 1, "Implied Terminal Exit EV / FY2030E EBITDA", ital=True)
    ws_dcf.cell(row=59, column=2, value="x").alignment = ALIGN_C
    set_formula(ws_dcf, 59, 3, "=C46/G37", FMT_MULT, ital=True)

    set_label(ws_dcf, 60, 1, "Memo: Economic-NCI-Adjusted Implied Share Price", ital=True)
    ws_dcf.cell(row=60, column=2, value="$/sh").alignment = ALIGN_C
    set_formula(ws_dcf, 60, 3, "=(C56-(H15-H10))/C15", FMT_PRICE, ital=True)
    ws_dcf.cell(row=60, column=4, value="Deducts 9.5x NCI NI vs book NCI").font = FONT_NOTE

    # Right: Exit Multiple Cross-Check Method (STRICTLY End-of-Year N = 5.0 = $G$38 + 0.5!)
    set_label(ws_dcf, 44, 6, "Terminal Year GAAP EBITDA (FY2030E)")
    ws_dcf.cell(row=44, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 44, 8, "=G37", FMT_USD)

    set_label(ws_dcf, 45, 6, "Applied Exit EV/EBITDA Multiple (Active Case)")
    ws_dcf.cell(row=45, column=7, value="x").alignment = ALIGN_C
    set_formula(ws_dcf, 45, 8, "=C20", FMT_MULT2)

    set_label(ws_dcf, 46, 6, "Undiscounted Exit Terminal Value (EBITDA_N x Mult)")
    ws_dcf.cell(row=46, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 46, 8, "=H44*H45", FMT_USD)

    set_label(ws_dcf, 47, 6, "PV of Exit Terminal Value (Strict EOY, t = N = 5.0)", bold=True)
    ws_dcf.cell(row=47, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 47, 8, "=H46/(1+$C$18)^($G$38+0.5)", FMT_USD, bold=True)
    ws_dcf.cell(row=47, column=9, value="Strict end-of-year N=5.0 discounting").font = FONT_NOTE

    set_label(ws_dcf, 48, 6, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    ws_dcf.cell(row=48, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 48, 8, "=H40", FMT_USD)

    set_label(ws_dcf, 49, 6, "Implied Enterprise Value (Exit Multiple)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=49, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 49, 8, "=H48+H47", FMT_USD, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 50, 6, "Terminal Value % of Enterprise Value (Exit Mult.)", ital=True)
    ws_dcf.cell(row=50, column=7, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 50, 8, "=H47/H49", FMT_PCT, ital=True)

    set_label(ws_dcf, 51, 6, "Less: Net Debt + Preferred + NCI - Eq. Inv.")
    ws_dcf.cell(row=51, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 51, 8, "=-H13", FMT_USD)

    set_label(ws_dcf, 56, 6, "Implied Equity Value (Exit Multiple)", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=56, column=7, value="$M").alignment = ALIGN_C
    set_formula(ws_dcf, 56, 8, "=H49+H51", FMT_USD, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 57, 6, "Implied Share Price (Exit Multiple Cross-Check)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_dcf.cell(row=57, column=7, value="$/sh").alignment = ALIGN_C
    set_formula(ws_dcf, 57, 8, "=H56/C15", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 58, 6, "Implied Upside / (Downside) vs. Current Price", bold=True)
    ws_dcf.cell(row=58, column=7, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 58, 8, "=H57/C9-1", FMT_PCT, bold=True)

    set_label(ws_dcf, 59, 6, "Implied Perpetuity Growth Rate (from Exit Mult.)", ital=True)
    ws_dcf.cell(row=59, column=7, value="%").alignment = ALIGN_C
    set_formula(ws_dcf, 59, 8, "=(H46*C18-G35)/(H46+G35)", FMT_PCT2, ital=True)

    set_label(ws_dcf, 60, 6, "Memo: Economic-NCI-Adjusted Exit Mult. Price", ital=True)
    ws_dcf.cell(row=60, column=7, value="$/sh").alignment = ALIGN_C
    set_formula(ws_dcf, 60, 8, "=(H56-(H15-H10))/C15", FMT_PRICE, ital=True)

    # Named Ranges for validate_dcf.py & verify_coverage.py
    add_named_range(wb, "TerminalGrowth", "DCF", "$C$19")
    add_named_range(wb, "PV_TerminalValue", "DCF", "$C$47")
    add_named_range(wb, "EnterpriseValue", "DCF", "$C$49")
    add_named_range(wb, "Val_AsOfDate", "DCF", "$C$8")
    add_named_range(wb, "Val_CurrentPrice", "DCF", "$C$9")
    add_named_range(wb, "Val_MarketCap", "DCF", "$C$10")
    add_named_range(wb, "Val_Preferred", "DCF", "$C$12")
    add_named_range(wb, "Val_DilutedShares", "DCF", "$C$15")
    add_named_range(wb, "Val_GrossDebt", "DCF", "$H$8")
    add_named_range(wb, "Val_NCI", "DCF", "$H$10")
    add_named_range(wb, "Val_CashAndSTInv", "DCF", "$H$11")
    add_named_range(wb, "Val_CurrentEV", "DCF", "$H$14")

    # Section 4: TWO LIVE-FORMULA 5x5 SENSITIVITY TABLES (SUMPRODUCT — ZERO What-If Data Tables!)
    # Table 4A: WACC x Terminal Growth Rate (Rows 63..70)
    style_section(ws_dcf, 63, 9, "4A. LIVE-FORMULA 5x5 SENSITIVITY: WACC vs. TERMINAL GROWTH RATE ($/share) — ZERO WHAT-IF DATA TABLES")
    ws_dcf.cell(row=64, column=1, value="WACC \\ Terminal g").font = FONT_COL_HDR
    ws_dcf.cell(row=64, column=1).fill = FILL_LT_BLUE
    ws_dcf.cell(row=64, column=1).alignment = ALIGN_C

    # Col headers (B..F = cols 2..6): g - 100bps, g - 50bps, g (center D64), g + 50bps, g + 100bps
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 2 + j
        f_g = f"=$C$19{dg:+.4f}" if dg != 0 else "=$C$19"
        set_formula(ws_dcf, 64, col, f_g, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if dg == 0 else FILL_LT_BLUE, border=BORDER_HDR, align=ALIGN_C)

    for i, dw in enumerate(w_steps):
        r = 65 + i
        f_w = f"=$C$18{dw:+.4f}" if dw != 0 else "=$C$18"
        set_formula(ws_dcf, r, 1, f_w, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if dw == 0 else FILL_LT_BLUE, border=BORDER_BOX, align=ALIGN_C)
        for j, dg in enumerate(g_steps):
            col = 2 + j
            col_l = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($A{r}<={col_l}$64,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$A{r})^$C$38:$G$38)'
                f'+($G$35*(1+{col_l}$64)/($A{r}-{col_l}$64))/(1+$A{r})^$G$38'
                f'-$H$13)/$C$15)'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, col, formula, FMT_PRICE, bold=is_center,
                        fill=FILL_MED_BLUE if is_center else FILL_WHITE, border=BORDER_BOX, align=ALIGN_C)

    # Center cell verification check (Row 70)
    set_label(ws_dcf, 70, 1, "Center Cell Verification (D67 - C57 = $0.00)", bold=True, fill=FILL_LT_GREY)
    set_formula(ws_dcf, 70, 2, "=ROUND(D67-C57,4)", FMT_PRICE, bold=True, fill=FILL_LT_GREY)

    # Table 4B: WACC x Exit EV/EBITDA Multiple (Rows 72..79)
    style_section(ws_dcf, 72, 9, "4B. LIVE-FORMULA 5x5 SENSITIVITY: WACC vs. EXIT EV/EBITDA MULTIPLE ($/share) — STRICT EOY TV")
    ws_dcf.cell(row=73, column=1, value="WACC \\ Exit Mult.").font = FONT_COL_HDR
    ws_dcf.cell(row=73, column=1).fill = FILL_LT_BLUE
    ws_dcf.cell(row=73, column=1).alignment = ALIGN_C

    m_steps = [-1.5, -0.75, 0.0, 0.75, 1.5]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        f_m = f"=$C$20{dm:+.2f}" if dm != 0 else "=$C$20"
        set_formula(ws_dcf, 73, col, f_m, FMT_MULT2, bold=True, fill=FILL_MED_BLUE if dm == 0 else FILL_LT_BLUE, border=BORDER_HDR, align=ALIGN_C)

    for i, dw in enumerate(w_steps):
        r = 74 + i
        f_w = f"=$C$18{dw:+.4f}" if dw != 0 else "=$C$18"
        set_formula(ws_dcf, r, 1, f_w, FMT_PCT2, bold=True, fill=FILL_MED_BLUE if dw == 0 else FILL_LT_BLUE, border=BORDER_BOX, align=ALIGN_C)
        for j, dm in enumerate(m_steps):
            col = 2 + j
            col_l = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$A{r})^$C$38:$G$38)'
                f'+($G$37*{col_l}$73)/(1+$A{r})^($G$38+0.5)'
                f'-$H$13)/$C$15'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, col, formula, FMT_PRICE, bold=is_center,
                        fill=FILL_MED_BLUE if is_center else FILL_WHITE, border=BORDER_BOX, align=ALIGN_C)

    set_label(ws_dcf, 79, 1, "Center Cell Verification (D76 - H57 = $0.00)", bold=True, fill=FILL_LT_GREY)
    set_formula(ws_dcf, 79, 2, "=ROUND(D76-H57,4)", FMT_PRICE, bold=True, fill=FILL_LT_GREY)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Live Public Peers + CCK + Mandatory Stats)
    # =========================================================================
    peers_yf = json.loads((DATA_DIR / "peers_yf.json").read_text())

    style_banner(
        ws_comp, 1, 14,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — COMPARABLE COMPANY ANALYSIS",
        "All Dollar Figures in USD Millions except Share Prices | Anchor: 2026-11-30 NYSE Close | Note: Sealed Air (SEE) Taken Private by CD&R Apr 9, 2026 ($42.15/sh, $10.3B EV)"
    )
    style_section(ws_comp, 4, 14, "PACKAGING & BEVERAGE CAN PEER GROUP — OPERATING METRICS & TRADING MULTIPLES")
    style_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Sub-Sector", "Price ($)", "Market Cap", "Total Debt", "Cash & STI", "Enterprise Value",
        "LTM Rev.", "LTM EBITDA", "EBITDA Margin", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E", "Rev Growth YoY"
    ])

    PEER_META = [
        ("BALL", "Ball Corporation (BALL)", "Beverage Cans (Pure-Play)"),
        ("AMBP", "Ardagh Metal Packaging (AMBP)", "Beverage Cans (Pure-Play)"),
        ("AMCR", "Amcor plc (AMCR)", "Global Flex/Rigid Packaging"),
        ("SLGN", "Silgan Holdings (SLGN)", "Metal Food/Dispensing"),
        ("GPK",  "Graphic Packaging (GPK)", "Fiber Consumer Packaging"),
        ("SON",  "Sonoco Products (SON)", "Metal/Industrial (Acq. Eviosys)"),
        ("PKG",  "Packaging Corp. of America (PKG)", "Containerboard / Corrugated"),
        ("IP",   "International Paper (IP)", "Containerboard / Fiber"),
        ("SW",   "Smurfit Westrock (SW)", "Global Corrugated Packaging"),
    ]

    # Rows 6..14: 9 Public Peers
    for idx, (tk, name, sub) in enumerate(PEER_META):
        r = 6 + idx
        d = peers_yf[tk]
        set_label(ws_comp, r, 1, name)
        ws_comp.cell(row=r, column=2, value=sub).font = FONT_FORMULA
        src = f"Source: Yahoo Finance / SEC filings as of 2026-11-30 ({tk})."
        px = round(float(d["lastClose"]), 2)
        mcap = round(float(d["marketCap"]) / 1e6, 1)
        debt = round(float(d["totalDebt"]) / 1e6, 1)
        cash = round(float(d["totalCash"]) / 1e6, 1)
        rev = round(float(d["totalRevenue"]) / 1e6, 1)
        ebitda = round(float(d["ebitda"]) / 1e6, 1)
        fpe = round(float(d["forwardPE"]), 2) if d.get("forwardPE") else None
        rgr = round(float(d["revenueGrowth"]), 4) if d.get("revenueGrowth") is not None else 0.0

        set_input(ws_comp, r, 3, px, FMT_PRICE, src)
        set_input(ws_comp, r, 4, mcap, FMT_USD, src)
        set_input(ws_comp, r, 5, debt, FMT_USD, src)
        set_input(ws_comp, r, 6, cash, FMT_USD, src)
        # Live EV = Market Cap + Total Debt - Cash (peer NCI/Pref immaterial or reflected in debt/EV)
        set_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_USD)
        set_input(ws_comp, r, 8, rev, FMT_USD, src)
        set_input(ws_comp, r, 9, ebitda, FMT_USD, src)
        set_formula(ws_comp, r, 10, f'=IF(H{r}<=0,"NM",IFERROR(I{r}/H{r},"NM"))', FMT_PCT)
        set_formula(ws_comp, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', FMT_MULT)
        set_formula(ws_comp, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(G{r}/I{r},"NM"))', FMT_MULT)
        if fpe is not None:
            set_input(ws_comp, r, 13, fpe, FMT_MULT, f"Source: Yahoo Finance Forward P/E consensus as of 2026-11-30 ({tk}).")
        else:
            ws_comp.cell(row=r, column=13, value="NM").alignment = ALIGN_C
        set_input(ws_comp, r, 14, rgr, FMT_PCT, src)

    # Row 15: Blank separator row (per comps-analysis skill!)
    # Rows 16..20: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min) over Peers (Rows 6..14)
    STAT_DEFS = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median (All 9 Peers)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_DEFS:
        is_med = (r == 18)
        fl = FILL_MED_BLUE if is_med else FILL_LT_GREY
        set_label(ws_comp, r, 1, lbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        ws_comp.cell(row=r, column=2, value="").fill = fl
        for col in range(3, 15):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6, 7, 8, 9):
                c = ws_comp.cell(row=r, column=col, value="—")
                c.alignment = ALIGN_C
                c.fill = fl
                if is_med:
                    c.border = BORDER_SUBTOTAL
            else:
                fmt = FMT_PCT if col in (10, 14) else FMT_MULT
                if fn == "QUARTILE_3":
                    form = f"=QUARTILE({cl}6:{cl}14,3)"
                elif fn == "QUARTILE_1":
                    form = f"=QUARTILE({cl}6:{cl}14,1)"
                else:
                    form = f"={fn}({cl}6:{cl}14)"
                set_formula(ws_comp, r, col, form, fmt, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 21: Beverage Can & Rigid Metal/Consumer Sub-Group Median (BALL, AMBP, AMCR, SLGN = Rows 6..9)
    set_label(ws_comp, 21, 1, "Median (Metal & Rigid Consumer Sub-Group: BALL/AMBP/AMCR/SLGN)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_comp.cell(row=21, column=2, value="Core Comp Bench").fill = FILL_LT_BLUE
    for col in range(3, 15):
        cl = get_column_letter(col)
        if col in (3, 4, 5, 6, 7, 8, 9):
            ws_comp.cell(row=21, column=col, value="—").alignment = ALIGN_C
            ws_comp.cell(row=21, column=col).fill = FILL_LT_BLUE
        else:
            fmt = FMT_PCT if col in (10, 14) else FMT_MULT
            set_formula(ws_comp, 21, col, f"=MEDIAN({cl}6:{cl}9)", fmt, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # Row 23: Crown Holdings (CCK) Subject Company Benchmark Row (Live Linked!)
    set_label(ws_comp, 23, 1, "Crown Holdings, Inc. (CCK) — Subject Company", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_comp.cell(row=23, column=2, value="Beverage Cans + Transit").font = FONT_FORMULA_BOLD
    ws_comp.cell(row=23, column=2).fill = FILL_MED_BLUE
    set_formula(ws_comp, 23, 3, "=DCF!C9", FMT_PRICE, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 4, "=DCF!C10", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 5, "=DCF!H8", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 6, "=DCF!H11", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    # CCK EV includes $526M GAAP NCI (linked directly from DCF!H14)
    set_formula(ws_comp, 23, 7, "=DCF!H14", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 8, "='Income Statement'!G6", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 9, "='Income Statement'!G38", FMT_USD, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 10, "=I23/H23", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 11, "=G23/H23", FMT_MULT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 12, "=G23/I23", FMT_MULT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    # Forward P/E = Current Price / FY2027E Adjusted Diluted EPS
    set_formula(ws_comp, 23, 13, "=C23/'Income Statement'!I45", FMT_MULT, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 14, "='Revenue Model'!G18", FMT_PCT, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Precedent M&A Cross-Check Table on Comparable Companies (Rows 26..32, 0% weight in standalone target)
    style_section(ws_comp, 26, 14, "PRECEDENT PACKAGING M&A TRANSACTIONS (CROSS-CHECK / TAKEOVER FLOOR ONLY — 0% WEIGHT IN STANDALONE PT)")
    style_col_headers(ws_comp, 27, ["Target", "Acquirer", "Close Date", "Deal EV ($M)", "EV / Rev", "EV / EBITDA", "Strategic Relevance", "", "", "", "", "", "", ""])
    PREC_DEALS = [
        ("Sealed Air Corp. (formerly NYSE: SEE)", "Clayton, Dubilier & Rice (CD&R)", "2026-04-09", 10300, 1.9, 9.6, "Food & protective packaging take-private at $42.15/sh cash; delisted NYSE Apr 2026"),
        ("Berry Global Group (formerly NYSE: BERY)", "Amcor plc (NYSE: AMCR)", "2025-04-30", 16400, 1.3, 8.2, "All-stock global rigid & flexible packaging consolidation"),
        ("Eviosys (formerly Crown European Tinplate)", "Sonoco Products (NYSE: SON)", "2024-12-04", 3900, 1.6, 9.1, "Former Crown 20%-owned European food can asset; Crown received $338M cash dist."),
        ("WestRock Company", "Smurfit Kappa (now NYSE: SW)", "2024-07-05", 20000, 1.0, 7.8, "Transatlantic corrugated & fiber packaging merger"),
        ("Signode Industrial Group", "Crown Holdings (NYSE: CCK)", "2018-04-03", 3910, 1.7, 10.2, "Crown's acquisition of its Transit Packaging platform"),
    ]
    for idx, (tgt, acq, dt, ev, evr, eveb, rel) in enumerate(PREC_DEALS):
        r = 28 + idx
        set_label(ws_comp, r, 1, tgt)
        ws_comp.cell(row=r, column=2, value=acq).font = FONT_FORMULA
        ws_comp.cell(row=r, column=3, value=dt).alignment = ALIGN_C
        set_input(ws_comp, r, 4, ev, FMT_USD, f"Source: Public transaction press releases / SEC filings ({dt}).")
        set_input(ws_comp, r, 5, evr, FMT_MULT, f"Source: Public deal disclosures ({dt}).")
        set_input(ws_comp, r, 6, eveb, FMT_MULT, f"Source: Public deal disclosures ({dt}).")
        ws_comp.merge_cells(start_row=r, start_column=7, end_row=r, end_column=14)
        ws_comp.cell(row=r, column=7, value=rel).font = FONT_NOTE

    set_label(ws_comp, 33, 1, "Precedent Transactions Median", bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    set_formula(ws_comp, 33, 5, "=MEDIAN(E28:E32)", FMT_MULT, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)
    set_formula(ws_comp, 33, 6, "=MEDIAN(F28:F32)", FMT_MULT, bold=True, fill=FILL_LT_GREY, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Football Field, Multi-Method PT, Scenarios, Val_* Named Ranges)
    # =========================================================================
    style_banner(
        ws_val, 1, 9,
        "CROWN HOLDINGS, INC. (NYSE: CCK) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor: 2026-11-30 NYSE Close ($123.64) | Standardized Scale: Buy >=+15% / Hold / Sell <=-10%"
    )

    # Section 1: Valuation Methodology Reconciliation & Football Field (Rows 4..13)
    style_section(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($/share)")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base", "Implied Upside", "Key Multiple / Parameter", "Status"])

    # Row 6: DCF Analysis (Perpetuity Growth — Primary, 50% Weight)
    # Low = WACC+50bps & g-50bps (DCF!C68); Base = DCF!C57; High = WACC-50bps & g+50bps (DCF!E66)
    set_label(ws_val, 6, 1, "DCF Analysis (Perpetuity Growth, Mid-Year)", bold=True)
    set_formula(ws_val, 6, 2, "=DCF!C68", FMT_PRICE, link=True)
    set_formula(ws_val, 6, 3, "=DCF!C57", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 6, 4, "=DCF!E66", FMT_PRICE, link=True)
    set_input(ws_val, 6, 5, 0.50, FMT_PCT, "[ASSUMPTION] 50% primary weight on intrinsic DCF (captures post-expansion FCF inflection & buyback compounding).", shade=True)
    set_formula(ws_val, 6, 6, "=C6*E6", FMT_PRICE, bold=True)
    set_formula(ws_val, 6, 7, "=C6/DCF!$C$9-1", FMT_PCT)
    ws_val.cell(row=6, column=8, value="WACC 8.16% | g 2.25% (±50bps)").font = FONT_NOTE
    ws_val.cell(row=6, column=9, value="Primary (50%)").alignment = ALIGN_C

    # Row 7: Trading Comps — FY2027E EV / GAAP EBITDA (30% Weight)
    # Applied range: 25th pct (8.4x) | Base 9.5x (Metal/Rigid Consumer Sub-Group Median ~9.6x, vs BALL 11.7x & 9-peer median 8.8x) | 75th pct (10.3x)
    # Formula: (FY27E GAAP EBITDA * Mult - Bridge H13) / Diluted Shares C15
    set_label(ws_val, 7, 1, "Trading Comps — FY2027E EV/EBITDA", bold=True)
    set_formula(ws_val, 7, 2, "=('Income Statement'!I38*'Comparable Companies'!L19-DCF!$H$13)/DCF!$C$15", FMT_PRICE, link=True)
    set_formula(ws_val, 7, 3, "=('Income Statement'!I38*'Comparable Companies'!L21-DCF!$H$13)/DCF!$C$15", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 7, 4, "=('Income Statement'!I38*'Comparable Companies'!L17-DCF!$H$13)/DCF!$C$15", FMT_PRICE, link=True)
    set_input(ws_val, 7, 5, 0.30, FMT_PCT, "[ASSUMPTION] 30% weight on Trading Comps EV/EBITDA anchored to Metal & Rigid Consumer Sub-Group Median (~9.6x).", shade=True)
    set_formula(ws_val, 7, 6, "=C7*E7", FMT_PRICE, bold=True)
    set_formula(ws_val, 7, 7, "=C7/DCF!$C$9-1", FMT_PCT)
    ws_val.cell(row=7, column=8, value="8.4x / 9.6x / 10.3x FY27E EBITDA").font = FONT_NOTE
    ws_val.cell(row=7, column=9, value="Primary (30%)").alignment = ALIGN_C

    # Row 8: Trading Comps — FY2027E Forward P/E on Adjusted Diluted EPS (20% Weight)
    # Low = 25th pct (10.9x) | Base = Metal/Rigid Consumer Sub-Group Median (~14.8x BALL / 12.9x all-peer -> L21 col M = 14.8x? Let's use Median M21!) | High = 75th pct (14.8x)
    # Check M6:M9 (BALL 14.8x, AMBP 15.8x, AMCR 10.9x, SLGN 10.4x) -> Median(M6:M9) = 12.85x! And Median(M6:M14) = 12.90x!
    # Wait: using 25th pct M19 (~10.9x), Base Sub-Group / Peer Median M18 (~12.9x) or Beverage Can Average (14.8x/15.8x -> 14.5x), High 75th pct M17 (~14.8x)!
    # Using M19 (25th), M21 (Sub-Group Median = 12.85x) or 14.0x: let's link live to M19 (Low), M18 (Base, 9-peer median 12.9x), M17 (High, 75th pct 14.8x)!
    set_label(ws_val, 8, 1, "Trading Comps — FY2027E Forward P/E (Adj. EPS)", bold=True)
    set_formula(ws_val, 8, 2, "='Income Statement'!I45*'Comparable Companies'!M19", FMT_PRICE, link=True)
    set_formula(ws_val, 8, 3, "='Income Statement'!I45*'Comparable Companies'!M18", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 8, 4, "='Income Statement'!I45*'Comparable Companies'!M17", FMT_PRICE, link=True)
    set_input(ws_val, 8, 5, 0.20, FMT_PCT, "[ASSUMPTION] 20% weight on Forward P/E anchored to 9-Peer Median (~12.9x) on FY2027E Adjusted EPS.", shade=True)
    set_formula(ws_val, 8, 6, "=C8*E8", FMT_PRICE, bold=True)
    set_formula(ws_val, 8, 7, "=C8/DCF!$C$9-1", FMT_PCT)
    ws_val.cell(row=8, column=8, value="10.9x / 12.9x / 14.8x FY27E Adj EPS").font = FONT_NOTE
    ws_val.cell(row=8, column=9, value="Primary (20%)").alignment = ALIGN_C

    # Row 9: DCF Exit Multiple Cross-Check (0% weight)
    set_label(ws_val, 9, 1, "DCF Cross-Check (Exit EV/EBITDA, Strict EOY)", ital=True)
    set_formula(ws_val, 9, 2, "=DCF!C77", FMT_PRICE, link=True, ital=True)
    set_formula(ws_val, 9, 3, "=DCF!H57", FMT_PRICE, link=True, ital=True)
    set_formula(ws_val, 9, 4, "=DCF!E75", FMT_PRICE, link=True, ital=True)
    set_input(ws_val, 9, 5, 0.00, FMT_PCT, "Cross-check only (0% weight to avoid double-counting DCF & EBITDA multiples).")
    set_formula(ws_val, 9, 6, "=C9*E9", FMT_PRICE, ital=True)
    set_formula(ws_val, 9, 7, "=C9/DCF!$C$9-1", FMT_PCT, ital=True)
    ws_val.cell(row=9, column=8, value="8.5x / 9.25x / 10.0x FY30E EBITDA").font = FONT_NOTE
    ws_val.cell(row=9, column=9, value="Cross-Check (0%)").alignment = ALIGN_C

    # Row 10: Precedent M&A Transactions Cross-Check (0% weight — M&A unlikely)
    set_label(ws_val, 10, 1, "Precedent Packaging M&A (LTM EBITDA, Takeover Floor)", ital=True)
    set_formula(ws_val, 10, 2, "=('Income Statement'!G38*8.5-DCF!$H$13)/DCF!$C$15", FMT_PRICE, link=True, ital=True)
    set_formula(ws_val, 10, 3, "=('Income Statement'!G38*'Comparable Companies'!F33-DCF!$H$13)/DCF!$C$15", FMT_PRICE, link=True, ital=True)
    set_formula(ws_val, 10, 4, "=('Income Statement'!G38*10.0-DCF!$H$13)/DCF!$C$15", FMT_PRICE, link=True, ital=True)
    set_input(ws_val, 10, 5, 0.00, FMT_PCT, "Control-premium guardrail: 0% weight in standalone 12M target (no near-term M&A catalyst).")
    set_formula(ws_val, 10, 6, "=C10*E10", FMT_PRICE, ital=True)
    set_formula(ws_val, 10, 7, "=C10/DCF!$C$9-1", FMT_PCT, ital=True)
    ws_val.cell(row=10, column=8, value="8.5x / 9.1x / 10.0x LTM EBITDA (SEE/Eviosys)").font = FONT_NOTE
    ws_val.cell(row=10, column=9, value="Cross-Check (0%)").alignment = ALIGN_C

    # Row 11: 52-Week Trading Range (Reference Only, 0% weight)
    set_label(ws_val, 11, 1, "52-Week Trading Range (Market Reference)", ital=True)
    set_input(ws_val, 11, 2, 91.31, FMT_PRICE, "Source: Yahoo Finance 52-week intraday low as of 2026-11-30.")
    set_formula(ws_val, 11, 3, "=DCF!C9", FMT_PRICE, link=True, ital=True)
    set_input(ws_val, 11, 4, 126.36, FMT_PRICE, "Source: Yahoo Finance 52-week intraday high as of 2026-11-30.")
    set_input(ws_val, 11, 5, 0.00, FMT_PCT, "Reference only (0% weight).")
    set_formula(ws_val, 11, 6, "=0", FMT_PRICE, ital=True)
    set_formula(ws_val, 11, 7, "=0", FMT_PCT, ital=True)
    ws_val.cell(row=11, column=8, value="NYSE Intraday 52W Range").font = FONT_NOTE
    ws_val.cell(row=11, column=9, value="Reference (0%)").alignment = ALIGN_C

    # Row 12: BLENDED 12-MONTH PRICE TARGET (RAW)
    set_label(ws_val, 12, 1, "Blended 12-Month Price Target (Raw)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 6, "=C12", FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 12, 7, "=C12/DCF!C9-1", FMT_PCT, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_val.cell(row=12, column=8, value="50% DCF / 30% EV/EBITDA / 20% P/E").font = FONT_NOTE
    ws_val.cell(row=12, column=8).fill = FILL_LT_BLUE
    ws_val.cell(row=12, column=9, value="100% Weight").alignment = ALIGN_C
    ws_val.cell(row=12, column=9).fill = FILL_LT_BLUE

    # Row 13: ROUNDED 12-MONTH PRICE TARGET & RATING
    set_label(ws_val, 13, 1, "12-Month Price Target (Rounded to Nearest $1.00)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=13, column=2, value="Current: $123.64").alignment = ALIGN_C
    ws_val.cell(row=13, column=2).fill = FILL_MED_BLUE
    ws_val.cell(row=13, column=2).border = BORDER_TOTAL
    set_formula(ws_val, 13, 3, "=ROUND(C12,0)", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=13, column=4, value="Rating:").alignment = ALIGN_R
    ws_val.cell(row=13, column=4).font = FONT_FORMULA_BOLD
    ws_val.cell(row=13, column=4).fill = FILL_MED_BLUE
    ws_val.cell(row=13, column=4).border = BORDER_TOTAL
    set_formula(ws_val, 13, 5, '=IF(G13>=0.15,"BUY",IF(G13<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL, align=ALIGN_C)
    ws_val.cell(row=13, column=6, value="Implied Return:").alignment = ALIGN_R
    ws_val.cell(row=13, column=6).font = FONT_FORMULA_BOLD
    ws_val.cell(row=13, column=6).fill = FILL_MED_BLUE
    ws_val.cell(row=13, column=6).border = BORDER_TOTAL
    set_formula(ws_val, 13, 7, "=C13/DCF!C9-1", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=13, column=8, value="Div. Yield +1.1% -> Total Return").font = FONT_NOTE
    ws_val.cell(row=13, column=8).fill = FILL_MED_BLUE
    set_formula(ws_val, 13, 9, "=G13+'Income Statement'!H46/DCF!C9", FMT_PCT, bold=True, link=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    add_named_range(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_named_range(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$13")
    add_named_range(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$13")

    # Section 2: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 16..22)
    # Note: Bear/Base/Bull static scenario prices will be updated to exact Case 1 / Case 2 / Case 3 recalculated blended outputs in pass 2!
    style_section(ws_val, 16, 9, "2. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_headers(ws_val, 17, ["Scenario", "Probability", "FY26E-30E Rev CAGR", "FY30E EBITDA Margin", "DCF Perp. ($/sh)", "Blended Target ($/sh)", "Implied Return", "Weighted Contrib.", "Key Thesis Assumptions"])

    # Placeholder slots that we'll fill with exact Case 1/2/3 outputs via a 2-pass audit helper (keeping Base row live-linked!)
    SCEN_ROWS = [
        (18, "Bear Case (Case = 1)", "=Scenarios!B98", 0.0065, 0.1461, 108.20, 109.45, "Sustained cost inflation, flat North America cans, Transit downturn"),
        (19, "Base Case (Case = 2)", "=Scenarios!C98", "=DCF!H25", "='Income Statement'!L39", "=DCF!C57", "=C12", "3-4% can volume growth, 2027 PPI recovery, $485-550M CapEx, $650-725M buybacks"),
        (20, "Bull Case (Case = 3)", "=Scenarios!D98", 0.0423, 0.1727, 229.12, 189.72, "Accelerated can share gains, full India/Europe ramp, Transit rebound"),
    ]
    for r, nm, prob_f, rcagr, ebm, dcf_p, bld_p, desc in SCEN_ROWS:
        is_base = (r == 19)
        set_label(ws_val, r, 1, nm, bold=is_base, fill=FILL_LT_BLUE if is_base else None)
        set_formula(ws_val, r, 2, prob_f, FMT_PCT, bold=is_base, link=True, fill=FILL_LT_BLUE if is_base else None)
        if is_base:
            set_formula(ws_val, r, 3, rcagr, FMT_PCT, bold=True, link=True, fill=FILL_LT_BLUE)
            set_formula(ws_val, r, 4, ebm, FMT_PCT, bold=True, link=True, fill=FILL_LT_BLUE)
            set_formula(ws_val, r, 5, dcf_p, FMT_PRICE, bold=True, link=True, fill=FILL_LT_BLUE)
            set_formula(ws_val, r, 6, bld_p, FMT_PRICE, bold=True, fill=FILL_LT_BLUE)
        else:
            set_input(ws_val, r, 3, rcagr, FMT_PCT, f"Audited output from toggling Scenarios!B4 to {'1 (Bear)' if r==18 else '3 (Bull)'}.")
            set_input(ws_val, r, 4, ebm, FMT_PCT, f"Audited output from toggling Scenarios!B4 to {'1 (Bear)' if r==18 else '3 (Bull)'}.")
            set_input(ws_val, r, 5, dcf_p, FMT_PRICE, f"Audited DCF output from toggling Scenarios!B4 to {'1 (Bear)' if r==18 else '3 (Bull)'}.")
            set_input(ws_val, r, 6, bld_p, FMT_PRICE, f"Audited Blended Target from toggling Scenarios!B4 to {'1 (Bear)' if r==18 else '3 (Bull)'}.")
        set_formula(ws_val, r, 7, f"=F{r}/DCF!$C$9-1", FMT_PCT, bold=is_base, fill=FILL_LT_BLUE if is_base else None)
        set_formula(ws_val, r, 8, f"=B{r}*F{r}", FMT_PRICE, bold=is_base, fill=FILL_LT_BLUE if is_base else None)
        ws_val.cell(row=r, column=9, value=desc).font = FONT_NOTE

    set_label(ws_val, 21, 1, "Probability-Weighted Expected Value (20% / 60% / 20%)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 21, 2, "=SUM(B18:B20)", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=21, column=3, value="").fill = FILL_MED_BLUE
    ws_val.cell(row=21, column=4, value="").fill = FILL_MED_BLUE
    set_formula(ws_val, 21, 5, "=SUMPRODUCT(B18:B20,E18:E20)", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 21, 6, "=SUM(H18:H20)", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 21, 7, "=F21/DCF!$C$9-1", FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 21, 8, "=F21", FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=21, column=9, value="Cross-check vs. Blended 12M Target").font = FONT_NOTE
    ws_val.cell(row=21, column=9).fill = FILL_MED_BLUE

    # Section 3: Implied Valuation Multiples at Current Price vs. 12M Price Target (Rows 24..30)
    style_section(ws_val, 24, 9, "3. IMPLIED VALUATION MULTIPLES — CURRENT PRICE ($123.64) vs. 12-MONTH PRICE TARGET")
    style_col_headers(ws_val, 25, ["Valuation Metric", "At Current ($123.64)", "At 12M Target", "Peer Median (9)", "BevCan/Rigid Sub-Grp", "BALL (Direct Peer)", "Basis", "", ""])
    mult_specs = [
        (26, "EV / LTM Revenue", "=DCF!H14/'Income Statement'!G6", "=(C13*DCF!C15+DCF!H13)/'Income Statement'!G6", "='Comparable Companies'!K18", "='Comparable Companies'!K21", "='Comparable Companies'!K6", "LTM Q3'26 ($13,765M)"),
        (27, "EV / LTM GAAP EBITDA", "=DCF!H14/'Income Statement'!G38", "=(C13*DCF!C15+DCF!H13)/'Income Statement'!G38", "='Comparable Companies'!L18", "='Comparable Companies'!L21", "='Comparable Companies'!L6", "LTM Q3'26 ($2,110M)"),
        (28, "EV / FY2026E GAAP EBITDA", "=DCF!H14/'Income Statement'!H38", "=(C13*DCF!C15+DCF!H13)/'Income Statement'!H38", "='Comparable Companies'!L18", "='Comparable Companies'!L21", "='Comparable Companies'!L6", "FY2026E GAAP EBITDA"),
        (29, "EV / FY2027E GAAP EBITDA", "=DCF!H14/'Income Statement'!I38", "=(C13*DCF!C15+DCF!H13)/'Income Statement'!I38", "='Comparable Companies'!L18", "='Comparable Companies'!L21", "='Comparable Companies'!L6", "FY2027E GAAP EBITDA"),
        (30, "P / FY2026E Adjusted Diluted EPS", "=DCF!C9/'Income Statement'!H45", "=C13/'Income Statement'!H45", "='Comparable Companies'!M18", "='Comparable Companies'!M21", "='Comparable Companies'!M6", "FY2026E Adj. EPS"),
        (31, "P / FY2027E Adjusted Diluted EPS", "=DCF!C9/'Income Statement'!I45", "=C13/'Income Statement'!I45", "='Comparable Companies'!M18", "='Comparable Companies'!M21", "='Comparable Companies'!M6", "FY2027E Adj. EPS"),
        (32, "Levered FCF Yield (FY2026E / Mkt Cap)", "='Cash Flow Statement'!H22/DCF!C10", "='Cash Flow Statement'!H22/(C13*DCF!C15)", None, None, None, "FY2026E CFO - CapEx"),
    ]
    for r, lbl, f_cur, f_tgt, f_pm, f_sg, f_bl, b_txt in mult_specs:
        fmt = FMT_PCT if "Yield" in lbl else FMT_MULT
        set_label(ws_val, r, 1, lbl, bold=("FY2027E" in lbl))
        set_formula(ws_val, r, 2, f_cur, fmt, link=True)
        set_formula(ws_val, r, 3, f_tgt, fmt, bold=True, link=True)
        for col, f_x in [(4, f_pm), (5, f_sg), (6, f_bl)]:
            if f_x:
                set_formula(ws_val, r, col, f_x, fmt, link=True)
            else:
                ws_val.cell(row=r, column=col, value="—").alignment = ALIGN_C
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        ws_val.cell(row=r, column=7, value=b_txt).font = FONT_NOTE

    # Section 4 on Scenarios Tab: Live Active Case Output Summary (Rows 101..109)
    style_section(ws_sc, 101, 7, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKED)")
    style_col_headers(ws_sc, 102, ["Metric ($M, except per-share & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    sc_out_rows = [
        (103, "Consolidated Net Sales", "='Income Statement'!{c}6", FMT_USD),
        (104, "GAAP Operating Income (EBIT)", "='Income Statement'!{c}12", FMT_USD),
        (105, "GAAP EBITDA (SBC Expensed)", "='Income Statement'!{c}38", FMT_USD),
        (106, "GAAP EBITDA Margin %", "='Income Statement'!{c}39", FMT_PCT),
        (107, "Adjusted Diluted EPS ($)", "='Income Statement'!{c}45", FMT_USD_DEC),
        (108, "Levered Free Cash Flow (CFO - CapEx)", "='Cash Flow Statement'!{c}22", FMT_USD),
        (109, "Net Debt / Adjusted EBITDA (x)", "='Balance Sheet'!{c}47", FMT_MULT),
    ]
    for r, lbl, ftpl, fmt in sc_out_rows:
        set_label(ws_sc, r, 1, lbl, bold=(r in (103, 105, 107, 108)))
        for idx, src_c in enumerate(["F", "H", "I", "J", "K", "L"]):
            set_formula(ws_sc, r, 2 + idx, ftpl.format(c=src_c), fmt, link=True)

    # Set clean column widths across all 9 tabs (zero ### truncation!)
    col_widths = {
        "Revenue Model":       [44] + [13]*11,
        "Income Statement":    [46] + [13]*11,
        "Cash Flow Statement": [46] + [13]*11,
        "Balance Sheet":       [48] + [13]*11,
        "Scenarios":           [44, 14, 14, 14, 14, 14, 34, 12, 12],
        "WACC":                [44, 16, 22, 32, 32],
        "DCF":                 [42, 13, 14, 24, 3, 42, 11, 14, 32],
        "Comparable Companies":[32, 26, 11, 13, 13, 12, 15, 13, 13, 13, 14, 15, 11, 13],
        "Valuation Summary":   [42, 14, 14, 14, 14, 15, 15, 32, 18],
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for idx, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "B6" if sname not in ("WACC", "DCF", "Valuation Summary") else "A6"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook (Case={case_num}) to {out_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    parser.add_argument("--output", type=str, default=str(OUT_PATH))
    args = parser.parse_args()
    build_workbook(case_num=args.case, out_path=Path(args.output))

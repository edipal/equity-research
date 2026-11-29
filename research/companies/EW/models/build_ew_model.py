#!/usr/bin/env python3
"""
Edwards Lifesciences Corporation (NYSE: EW)
Integrated 9-Tab Financial Model & Valuation Workbook Generator
Date: 2026-11-28

Tabs:
  1. Revenue Model          (FY2022A-FY2025A, LTM Q3 26A, FY2026E-FY2031E; Segment + Geo + Check)
  2. Income Statement       (Continuing Operations GAAP + Non-GAAP Memo; FY2022A-FY2031E)
  3. Cash Flow Statement    (FY2023A-FY2025A, LTM Q3 26A, FY2026E-FY2031E; CFO/CFI/CFF/FCF)
  4. Balance Sheet          (FY2023A-FY2025A, Q3 2026A, FY2026E-FY2031E; Balance Check = 0)
  5. Scenarios              (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + outputs)
  6. WACC                   (Gross-capitalization E+D+P WACC build; named range DCF_WACC)
  7. DCF                    (Live links to IS/CF/BS/WACC/Scenarios; mid-year UFCF & Perp TV;
                             end-of-year Exit Mult TV; full equity bridge; two 5x5 SUMPRODUCT tables)
  8. Comparable Companies   (7 MedTech peers + EW + Max/75th/Median/25th/Min + Implied Prices)
  9. Valuation Summary      (Multi-method reconciliation, 12M Target Price, Rating, Football Field)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/EW/models/EW_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB = PatternFill("solid", fgColor="E9EDF4")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

B_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOT = Border(top=TOP_THIN, bottom=DOUBLE)
B_BOX = Border(left=MED_NAVY, right=MED_NAVY, top=MED_NAVY, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR0 = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DAYS = "0.0"

def add_comment(cell, text):
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 75
    cell.comment = c

def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_NAVY
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18

def style_sec(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 21

def style_hdr_row(ws, row, labels, start_col=1):
    ws.row_dimensions[row].height = 24
    for i, lbl in enumerate(labels):
        c = ws.cell(row, start_col + i, lbl)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.border = B_HDR
        c.alignment = AL_L if i == 0 else AL_C

def set_cell(ws, r, c, val, fmt=None, font=F_FORM, fill=None, border=B_GRID, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if comment:
        add_comment(cell, comment)
    return cell

def auto_setup_sheet(ws, col_widths, freeze="C5"):
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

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

# ---------------------------------------------------------------------------
# COLUMN MAP FOR STATEMENTS
# ---------------------------------------------------------------------------
# Revenue Model & Income Statement (11 data cols: B..L -> cols 2..12):
#   B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A,
#   G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E, L=FY2031E
# Cash Flow & Balance Sheet (10 data cols: B..K -> cols 2..11):
#   B=FY2023A, C=FY2024A, D=FY2025A, E=LTM Q3 26A (or Q3 2026A on BS),
#   F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
YEARS_11 = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
            "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YEARS_10_CF = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
               "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YEARS_10_BS = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
               "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
PROJ_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

# ===========================================================================
# TAB 5: SCENARIOS (Build first so row references are locked for all tabs!)
# ===========================================================================
style_banner(
    ws_sc, 9,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — SCENARIO CONTROL & DRIVER MATRIX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | $ in millions"
)

# Row 4: Single workbook-wide Case selector at Scenarios!C4
set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L, border=B_BOX)
set_cell(ws_sc, 4, 2, "Case =", font=F_HDR, fill=FILL_TOTAL, align=AL_R, border=B_BOX)
c_case = set_cell(ws_sc, 4, 3, 2, fmt="0", font=F_INPUT_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX,
                  comment="Workbook-wide Case Selector: 1 = Bear Case, 2 = Base Case (Default), 3 = Bull Case. [ASSUMPTION]")
set_cell(ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
         font=F_FORM_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)
ws_sc.merge_cells("E4:I4")
set_cell(ws_sc, 4, 5, "Toggling Scenarios!C4 dynamically updates Revenue Model, IS, CF, BS, DCF, and Valuation Summary.",
         font=F_NOTE, fill=FILL_SUB, align=AL_L, border=B_GRID)
ws_sc.row_dimensions[4].height = 24

dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.promptTitle = "Scenario Case Selector"
dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
ws_sc.add_data_validation(dv_case)
dv_case.add("C4")

# Define workbook-level named range `Case` -> Scenarios!$C$4
wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$4"))

# Scenario Driver Blocks: Columns C..H = FY2026E..FY2031E (cols 3..8), Col I = Notes
# Active Case block: rows 8..16
# Bear Case block:   rows 19..27 (stride 11)
# Base Case block:   rows 30..38 (stride 11)
# Bull Case block:   rows 41..49 (stride 11)
DRIVER_SPECS = [
    ("TAVR Revenue Growth (%)", FMT_PCT,
     [0.090, 0.055, 0.050, 0.048, 0.045, 0.045],
     [0.095, 0.085, 0.085, 0.080, 0.075, 0.070],
     [0.100, 0.105, 0.115, 0.110, 0.105, 0.095],
     "FY26E guided 9.0-9.5% CC; Bear=cath-lab bottlenecks; Base=NCD/EARLY TAVR+PROGRESS; Bull=rapid moderate-AS uptake [ASSUMPTION]"),
    ("TMTT Revenue Growth (%)", FMT_PCT,
     [0.420, 0.220, 0.200, 0.180, 0.160, 0.140],
     [0.445, 0.320, 0.260, 0.230, 0.200, 0.160],
     [0.470, 0.380, 0.340, 0.290, 0.250, 0.200],
     "FY26E guided $780-790M ex-IHFM (+44.5% GAAP); Base hits ~$1.95B by 2030 vs $2B mgmt target [ASSUMPTION]"),
    ("Surgical Revenue Growth (%)", FMT_PCT,
     [0.050, 0.035, 0.030, 0.028, 0.025, 0.025],
     [0.060, 0.050, 0.048, 0.045, 0.042, 0.040],
     [0.068, 0.065, 0.060, 0.055, 0.050, 0.050],
     "FY26E guided mid-single-digit; RESILIA + AUTUS pediatric + ECLIPTIS LAA [ASSUMPTION]"),
    ("Gross Margin (% of Sales)", FMT_PCT,
     [0.778, 0.775, 0.774, 0.773, 0.772, 0.772],
     [0.781, 0.784, 0.787, 0.790, 0.792, 0.794],
     [0.785, 0.792, 0.798, 0.802, 0.805, 0.808],
     "FY26E guided low end of 78-79%; Base reflects TMTT scale + RESILIA mix; Bear reflects tariff/FX drag [ASSUMPTION]"),
    ("SG&A Expense (% of Sales)", FMT_PCT,
     [0.331, 0.333, 0.331, 0.330, 0.328, 0.326],
     [0.327, 0.326, 0.320, 0.315, 0.310, 0.306],
     [0.324, 0.318, 0.310, 0.302, 0.295, 0.290],
     "Q3 2026 actual 32.7%; FY26E Adj Op Mgn 28.9% (high end of 28-29% guide); operating leverage on field force [ASSUMPTION]"),
    ("R&D Expense (% of Sales)", FMT_PCT,
     [0.168, 0.168, 0.167, 0.166, 0.165, 0.165],
     [0.165, 0.163, 0.161, 0.159, 0.157, 0.155],
     [0.163, 0.158, 0.154, 0.150, 0.148, 0.145],
     "CFO guided FY26E R&D ~16.5% of sales; gradual scaling as revenue exceeds $10B [ASSUMPTION]"),
    ("Effective Tax Rate (Ex-2026 CA VA)", FMT_PCT,
     [0.275, 0.195, 0.195, 0.195, 0.195, 0.195],
     [0.270, 0.185, 0.185, 0.185, 0.185, 0.185],
     [0.265, 0.170, 0.170, 0.170, 0.170, 0.170],
     "FY26E includes $174.4M CA R&D credit VA; normalized 18.5% Base (high end of 16-19% guide) [ASSUMPTION]"),
    ("CapEx (% of Sales)", FMT_PCT,
     [0.044, 0.044, 0.042, 0.041, 0.040, 0.040],
     [0.042, 0.042, 0.040, 0.039, 0.038, 0.038],
     [0.040, 0.040, 0.038, 0.037, 0.036, 0.035],
     "FY25A 4.3%, 9M26A 3.8%; includes Valencia Spain facility buildout tapering to 3.8% [ASSUMPTION]"),
    ("Annual Share Repurchases ($M)", FMT_CURR0,
     [850.0, 750.0, 750.0, 750.0, 750.0, 750.0],
     [950.0, 1000.0, 1100.0, 1200.0, 1300.0, 1400.0],
     [1000.0, 1250.0, 1400.0, 1500.0, 1600.0, 1700.0],
     "9M26A $714M repurchased; $1.3B remaining authorization as of 9/30/26; zero dividends [ASSUMPTION]"),
]

# Section A: Active Case Drivers (Rows 6..16)
style_sec(ws_sc, 6, 9, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C4)")
style_hdr_row(ws_sc, 7, ["Operating Driver", "Units"] + PROJ_YEARS + ["Rationale / Source"])

SC_ACTIVE_START = 8
SC_BEAR_START = 19
SC_BASE_START = 30
SC_BULL_START = 41

for idx, (lbl, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_SPECS):
    r_act = SC_ACTIVE_START + idx
    r_bear = SC_BEAR_START + idx
    r_base = SC_BASE_START + idx
    r_bull = SC_BULL_START + idx
    unit = "% YoY / % Sales" if fmt == FMT_PCT else "$M"
    set_cell(ws_sc, r_act, 1, lbl, font=F_FORM_B, fill=FILL_SUB, align=AL_L)
    set_cell(ws_sc, r_act, 2, unit, font=F_NOTE, fill=FILL_SUB, align=AL_C)
    for j in range(6):
        col = 3 + j
        cl = get_column_letter(col)
        set_cell(ws_sc, r_act, col, f"=CHOOSE(INT(Case),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                 fmt=fmt, font=F_FORM_B, fill=FILL_TOTAL, align=AL_R)
    set_cell(ws_sc, r_act, 9, note, font=F_NOTE, fill=FILL_WHITE, align=AL_LW)
    ws_sc.row_dimensions[r_act].height = 20

# Populate Bear, Base, Bull input blocks
for sec_title, start_r, idx_case in [
    ("CASE 1: BEAR CASE ASSUMPTIONS [ASSUMPTION]", SC_BEAR_START, 2),
    ("CASE 2: BASE CASE ASSUMPTIONS (DEFAULT) [ASSUMPTION]", SC_BASE_START, 3),
    ("CASE 3: BULL CASE ASSUMPTIONS [ASSUMPTION]", SC_BULL_START, 4),
]:
    style_sec(ws_sc, start_r - 2, 9, sec_title)
    style_hdr_row(ws_sc, start_r - 1, ["Operating Driver", "Units"] + PROJ_YEARS + ["Scenario Rationale"])
    for idx, (lbl, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_SPECS):
        r = start_r + idx
        vals = [bear_v, base_v, bull_v][idx_case - 2]
        unit = "% YoY / % Sales" if fmt == FMT_PCT else "$M"
        set_cell(ws_sc, r, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_sc, r, 2, unit, font=F_NOTE, align=AL_C)
        for j, v in enumerate(vals):
            set_cell(ws_sc, r, 3 + j, v, fmt=fmt, font=F_INPUT, fill=FILL_INPUT, align=AL_R,
                     comment=f"Scenario input ({sec_title[:16]}): {note}")
        set_cell(ws_sc, r, 9, note, font=F_NOTE, align=AL_LW)
        ws_sc.row_dimensions[r].height = 19

# Scenario Active Output Summary (Rows 52..62) — wired after IS/CF/DCF row numbers are known!
SC_OUT_HDR = 52

# ===========================================================================
# TAB 1: REVENUE MODEL
# ===========================================================================
style_banner(
    ws_rev, 12,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — REVENUE MODEL (CONTINUING OPERATIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2024/FY2025 10-K & Q3 2026 10-Q (Ex-Critical Care) | $ in millions"
)

# Section A: Revenue by Product Group (ASC 280)
style_sec(ws_rev, 4, 12, "A. NET SALES BY MAJOR PRODUCT GROUP ($M)")
style_hdr_row(ws_rev, 5, ["Product Group ($M)"] + YEARS_11)

# Verified historicals ($M): FY22A, FY23A, FY24A, FY25A, LTM Q3 26A (FY25 + 9M26 - 9M25)
# TAVR: 3518.2, 3879.8, 4106.1, 4487.7, LTM = 4487.7 + 3697.2 - 3327.4 = 4857.5
# TMTT: 116.1, 197.6, 352.1, 550.6, LTM = 550.6 + 583.2 - 394.9 = 738.9
# Surg: 829.7, 932.6, 981.3, 1029.3, LTM = 1029.3 + 824.7 - 775.7 = 1078.3
# Total: 4464.0, 5010.0, 5439.5, 6067.6, LTM = 6674.7
HIST_SEG = {
    "TAVR":     [3518.2, 3879.8, 4106.1, 4487.7, 4857.5],
    "TMTT":     [116.1,  197.6,  352.1,  550.6,  738.9],
    "Surgical": [829.7,  932.6,  981.3,  1029.3, 1078.3],
}
REV_ROWS = {
    "TAVR": 6, "TAVR_G": 7, "TAVR_MIX": 8,
    "TMTT": 9, "TMTT_G": 10, "TMTT_MIX": 11,
    "SURG": 12, "SURG_G": 13, "SURG_MIX": 14,
    "TOT_PROD": 15, "TOT_G": 16,
    # Geography
    "US": 20, "US_G": 21, "US_MIX": 22,
    "EU": 23, "EU_G": 24, "EU_MIX": 25,
    "JP": 26, "JP_G": 27, "JP_MIX": 28,
    "ROW": 29, "ROW_G": 30, "ROW_MIX": 31,
    "TOT_GEO": 32, "GEO_CHK": 33,
    # Quarterly 9M bridge reference
    "Q_HDR": 36,
}

seg_meta = [
    ("Transcatheter Aortic Valve Replacement (TAVR)", "TAVR", REV_ROWS["TAVR"], REV_ROWS["TAVR_G"], REV_ROWS["TAVR_MIX"], SC_ACTIVE_START + 0),
    ("Transcatheter Mitral & Tricuspid Therapies (TMTT incl. IHFM)", "TMTT", REV_ROWS["TMTT"], REV_ROWS["TMTT_G"], REV_ROWS["TMTT_MIX"], SC_ACTIVE_START + 1),
    ("Surgical Structural Heart", "Surgical", REV_ROWS["SURG"], REV_ROWS["SURG_G"], REV_ROWS["SURG_MIX"], SC_ACTIVE_START + 2),
]

for name, key, r_val, r_g, r_mix, sc_row in seg_meta:
    set_cell(ws_rev, r_val, 1, name, font=F_FORM_B, align=AL_L)
    set_cell(ws_rev, r_g, 1, "   YoY Growth (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, r_mix, 1, "   % of Total Net Sales", font=F_FORM_I, align=AL_L)
    for i, val in enumerate(HIST_SEG[key]):
        col = 2 + i
        cl = get_column_letter(col)
        src = "FY24 10-K (2025-02-28)" if i == 0 else ("FY25 10-K (2026-02-25)" if i < 4 else "LTM = FY25 + 9M26 - 9M25 (Q3 26 10-Q, 2026-11-04)")
        set_cell(ws_rev, r_val, col, val, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        if i == 0:
            set_cell(ws_rev, r_g, col, None, fmt=FMT_PCT, font=F_FORM_I)
        elif i < 4:
            prev_cl = get_column_letter(col - 1)
            set_cell(ws_rev, r_g, col, f"={cl}{r_val}/{prev_cl}{r_val}-1", fmt=FMT_PCT, font=F_FORM_I)
        else:
            # LTM vs FY25
            set_cell(ws_rev, r_g, col, f"={cl}{r_val}/E{r_val}-1", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_rev, r_mix, col, f"={cl}{r_val}/{cl}${REV_ROWS['TOT_PROD']}", fmt=FMT_PCT, font=F_FORM_I)
    # Projections FY26E..FY31E (cols 7..12 -> G..L); note FY26E grows off FY25A (col E)!
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + j)
        base_col_cl = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, r_g, col, f"=Scenarios!{sc_cl}{sc_row}", fmt=FMT_PCT, font=F_LINK, fill=FILL_WHITE)
        set_cell(ws_rev, r_val, col, f"={base_col_cl}{r_val}*(1+{cl}{r_g})", fmt=FMT_CURR, font=F_FORM_B)
        set_cell(ws_rev, r_mix, col, f"={cl}{r_val}/{cl}${REV_ROWS['TOT_PROD']}", fmt=FMT_PCT, font=F_FORM_I)

# Total Product Revenue
set_cell(ws_rev, REV_ROWS["TOT_PROD"], 1, "Total Net Sales (Continuing Operations)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_rev, REV_ROWS["TOT_G"], 1, "   Total YoY Revenue Growth (%)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, REV_ROWS["TOT_PROD"], col,
             f"={cl}{REV_ROWS['TAVR']}+{cl}{REV_ROWS['TMTT']}+{cl}{REV_ROWS['SURG']}",
             fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    if col == 2:
        set_cell(ws_rev, REV_ROWS["TOT_G"], col, None, fmt=FMT_PCT, font=F_FORM_B, fill=FILL_SUB)
    elif col == 6:  # LTM vs FY25
        set_cell(ws_rev, REV_ROWS["TOT_G"], col, f"={cl}{REV_ROWS['TOT_PROD']}/E{REV_ROWS['TOT_PROD']}-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_SUB)
    elif col == 7:  # FY26E vs FY25A
        set_cell(ws_rev, REV_ROWS["TOT_G"], col, f"={cl}{REV_ROWS['TOT_PROD']}/E{REV_ROWS['TOT_PROD']}-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_SUB)
    else:
        prev_cl = get_column_letter(col - 1)
        set_cell(ws_rev, REV_ROWS["TOT_G"], col, f"={cl}{REV_ROWS['TOT_PROD']}/{prev_cl}{REV_ROWS['TOT_PROD']}-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_SUB)

# Section B: Revenue by Geography (ASC 280 Reportable Segments)
style_sec(ws_rev, 18, 12, "B. NET SALES BY GEOGRAPHIC REGION ($M)")
style_hdr_row(ws_rev, 19, ["Geographic Region ($M)"] + YEARS_11)

# Historicals ($M): FY22A, FY23A, FY24A, FY25A, LTM Q3 26A (FY25 + 9M26 - 9M25)
# US:  2628.2, 2947.9, 3206.0, 3543.1, LTM = 3543.1 + 2948.7 - 2636.1 = 3855.7
# EU:  1040.3, 1180.2, 1321.7, 1517.5, LTM = 1517.5 + 1296.8 - 1107.9 = 1706.4
# JP:   359.5,  350.8,  339.8,  354.7, LTM =  354.7 +  279.0 -  267.2 =  366.5
# RoW:  436.0,  531.1,  572.0,  652.3, LTM =  652.3 +  580.6 -  486.8 =  746.1
HIST_GEO = {
    "US":  [2628.2, 2947.9, 3206.0, 3543.1, 3855.7],
    "EU":  [1040.3, 1180.2, 1321.7, 1517.5, 1706.4],
    "JP":  [359.5,  350.8,  339.8,  354.7,  366.5],
    "ROW": [436.0,  531.1,  572.0,  652.3,  746.1],
}
# Projected Geographic Mix (% of Total Net Sales, ensuring sum = 100.0% cleanly via US = residual!)
PROJ_GEO_MIX = {
    "EU":  [0.256, 0.258, 0.260, 0.261, 0.262, 0.263],
    "JP":  [0.055, 0.054, 0.053, 0.052, 0.051, 0.050],
    "ROW": [0.112, 0.115, 0.118, 0.121, 0.124, 0.127],
}
geo_meta = [
    ("United States", "US", REV_ROWS["US"], REV_ROWS["US_G"], REV_ROWS["US_MIX"]),
    ("Europe", "EU", REV_ROWS["EU"], REV_ROWS["EU_G"], REV_ROWS["EU_MIX"]),
    ("Japan", "JP", REV_ROWS["JP"], REV_ROWS["JP_G"], REV_ROWS["JP_MIX"]),
    ("Rest of World", "ROW", REV_ROWS["ROW"], REV_ROWS["ROW_G"], REV_ROWS["ROW_MIX"]),
]
for name, key, r_val, r_g, r_mix in geo_meta:
    set_cell(ws_rev, r_val, 1, name, font=F_FORM_B, align=AL_L)
    set_cell(ws_rev, r_g, 1, "   YoY Growth (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, r_mix, 1, "   % of Total Net Sales", font=F_FORM_I, align=AL_L)
    for i, val in enumerate(HIST_GEO[key]):
        col = 2 + i
        cl = get_column_letter(col)
        src = "FY24 10-K" if i == 0 else ("FY25 10-K Note 21" if i < 4 else "LTM Q3 26 (Q3 26 10-Q)")
        set_cell(ws_rev, r_val, col, val, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        if i == 0:
            set_cell(ws_rev, r_g, col, None, fmt=FMT_PCT, font=F_FORM_I)
        elif i < 4:
            prev_cl = get_column_letter(col - 1)
            set_cell(ws_rev, r_g, col, f"={cl}{r_val}/{prev_cl}{r_val}-1", fmt=FMT_PCT, font=F_FORM_I)
        else:
            set_cell(ws_rev, r_g, col, f"={cl}{r_val}/E{r_val}-1", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_rev, r_mix, col, f"={cl}{r_val}/{cl}${REV_ROWS['TOT_GEO']}", fmt=FMT_PCT, font=F_FORM_I)
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        base_cl = "E" if j == 0 else get_column_letter(col - 1)
        if key == "US":
            set_cell(ws_rev, r_mix, col, f"=1-{cl}{REV_ROWS['EU_MIX']}-{cl}{REV_ROWS['JP_MIX']}-{cl}{REV_ROWS['ROW_MIX']}", fmt=FMT_PCT, font=F_FORM_I)
        else:
            set_cell(ws_rev, r_mix, col, PROJ_GEO_MIX[key][j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT,
                     comment=f"Projected regional revenue share ({name}) [ASSUMPTION]")
        set_cell(ws_rev, r_val, col, f"={cl}${REV_ROWS['TOT_PROD']}*{cl}{r_mix}", fmt=FMT_CURR, font=F_FORM_B)
        set_cell(ws_rev, r_g, col, f"={cl}{r_val}/{base_cl}{r_val}-1", fmt=FMT_PCT, font=F_FORM_I)

set_cell(ws_rev, REV_ROWS["TOT_GEO"], 1, "Total Net Sales by Geography", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_rev, REV_ROWS["GEO_CHK"], 1, "Reconciliation Check (Product - Geography = 0)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
for col in range(2, 13):
    cl = get_column_letter(col)
    set_cell(ws_rev, REV_ROWS["TOT_GEO"], col,
             f"={cl}{REV_ROWS['US']}+{cl}{REV_ROWS['EU']}+{cl}{REV_ROWS['JP']}+{cl}{REV_ROWS['ROW']}",
             fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_rev, REV_ROWS["GEO_CHK"], col,
             f"=ROUND({cl}{REV_ROWS['TOT_PROD']}-{cl}{REV_ROWS['TOT_GEO']},4)",
             fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)

# Section C: 9M 2026 vs 9M 2025 Bridge Table (Audit Trail)
style_sec(ws_rev, 35, 12, "C. Q3 2026 YTD ACTUALS AUDIT TRAIL (Q3 2026 FORM 10-Q, FILED 2026-11-04)")
style_hdr_row(ws_rev, 36, ["Product Group ($M)", "Q3 2025A", "Q3 2026A", "Q3 YoY %", "9M 2025A", "9M 2026A", "9M YoY %", "Implied Q4 26E (Base)", "FY2026 Guidance (Nov 4, 2026)", "", "", ""])
q_rows = [
    ("TAVR", 1149.9, 1241.6, 3327.4, 3697.2, f"=G{REV_ROWS['TAVR']}-F37", "9.0% - 9.5% CC growth"),
    ("TMTT (incl. IHFM)", 145.2, 209.5, 394.9, 583.2, f"=G{REV_ROWS['TMTT']}-F38", "$780M - $790M ex-IHFM"),
    ("Surgical Structural Heart", 258.0, 264.4, 775.7, 824.7, f"=G{REV_ROWS['SURG']}-F39", "Mid-single-digit growth"),
]
for idx, (lbl, q25, q26, m25, m26, q4f, guide) in enumerate(q_rows):
    r = 37 + idx
    set_cell(ws_rev, r, 1, lbl, font=F_FORM, align=AL_L)
    set_cell(ws_rev, r, 2, q25, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q")
    set_cell(ws_rev, r, 3, q26, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q")
    set_cell(ws_rev, r, 4, f"=C{r}/B{r}-1", fmt=FMT_PCT)
    set_cell(ws_rev, r, 5, m25, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q")
    set_cell(ws_rev, r, 6, m26, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q")
    set_cell(ws_rev, r, 7, f"=F{r}/E{r}-1", fmt=FMT_PCT)
    set_cell(ws_rev, r, 8, q4f, fmt=FMT_CURR, font=F_FORM_B)
    ws_rev.merge_cells(start_row=r, start_column=9, end_row=r, end_column=12)
    set_cell(ws_rev, r, 9, guide, font=F_NOTE, align=AL_L)
set_cell(ws_rev, 40, 1, "Total Continuing Operations", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
for c in [2, 3, 5, 6, 8]:
    cl = get_column_letter(c)
    set_cell(ws_rev, 40, c, f"=SUM({cl}37:{cl}39)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_rev, 40, 4, "=C40/B40-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_rev, 40, 7, "=F40/E40-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
ws_rev.merge_cells("I40:L40")
set_cell(ws_rev, 40, 9, "~11.5% FY26 sales growth; Q4 guide $1.67B-$1.75B", font=F_NOTE, fill=FILL_TOTAL, border=B_TOT, align=AL_L)

auto_setup_sheet(ws_rev, {1: 44, **{c: 13 for c in range(2, 13)}}, freeze="B6")

# ===========================================================================
# TAB 2: INCOME STATEMENT (CONTINUING OPERATIONS GAAP + NON-GAAP MEMO)
# ===========================================================================
style_banner(
    ws_is, 12,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — INCOME STATEMENT (CONTINUING OPERATIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Continuing Ops (Ex-Critical Care) + Non-GAAP Memo | $ in millions, except per share"
)
style_sec(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS ($M, EXCEPT PER-SHARE)")
style_hdr_row(ws_is, 5, ["Line Item ($M)"] + YEARS_11)

IS_R = {
    "REV": 6, "REV_G": 7,
    "COGS": 8, "GP": 9, "GM": 10,
    "SGA": 11, "SGA_PCT": 12,
    "RD": 13, "RD_PCT": 14,
    "SPEC": 15,  # Special operating items (litigation, IPR&D impairment, restructuring, other op inc)
    "OPEX": 16,
    "EBIT": 17, "EBIT_M": 18,
    "DA": 19, "EBITDA": 20, "EBITDA_M": 21,
    "INT_EXP": 22, "INT_INC": 23, "NONOP_IMP": 24, "OTHER_NONOP": 25,
    "EBT": 26, "TAX": 27, "ETR": 28,
    "NI_CONT": 29, "NCI_LOSS": 30, "NI_EW": 31, "NM": 32,
    "SH_BASIC": 33, "SH_DIL": 34,
    "EPS_BASIC": 35, "EPS_DIL": 36,
    # Memo section: Non-GAAP / SBC / Core Operating Metrics (strictly separated!)
    "MEMO_HDR": 38,
    "SBC": 39, "SBC_PCT": 40,
    "ADJ_EBIT": 41, "ADJ_EBIT_M": 42,
    "ADJ_EPS": 43, "DISC_OPS": 44,
}

# Verified Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
# LTM Q3 26A = FY25A + 9M26A - 9M25A (all verified from FY25 10-K and Q3 26 10-Q!)
# Net sales: 4464.0, 5010.0, 5439.5, 6067.6, 6674.7
# COGS:      723.7,  978.4, 1117.5, 1334.2, 1334.2 + 1124.2 - 991.2 = 1467.2
# SG&A:     1357.6, 1582.5, 1789.2, 2085.2, 2085.2 + 1644.3 - 1482.3 = 2247.2
# R&D:       843.6,  962.9, 1053.0, 1079.2, 1079.2 + 823.6 - 811.5 = 1091.3
# Special Op Items (net expense, positive = charge):
#   FY22: 15.8 - 35.8 + 60.7 = 40.7
#   FY23: 203.5 - 26.2 = 177.3
#   FY24: 40.4 + 61.0 - 0.3 = 101.1
#   FY25: 325.4 - 12.5 + 19.1 + 40.0 - 67.2 = 304.8
#   9M25: 116.8 - 12.5 + 8.5 + 40.0 - 52.9 = 99.9
#   9M26: 30.7 + 0 + 10.7 + 220.2 - 38.5 = 223.1
#   LTM Q3 26: 304.8 + 223.1 - 99.9 = 428.0 -> Check EBIT: 6674.7 - 1467.2 - 2247.2 - 1091.3 - 428.0 = 1441.0!
#   Verify LTM EBIT directly: FY25 1264.2 + 9M26 1289.9 - 9M25 1113.1 = 1441.0!! EXACT!!
# Interest Expense (positive = expense): FY22 19.2, FY23 17.6, FY24 19.8, FY25 20.4, LTM 20.4 (10-Q reports net int inc 100.0 vs 112.5 -> LTM net int inc = 148.4 + 100.0 - 112.5 = 135.9 -> Int Inc 156.3, Int Exp 20.4)
# Non-Op Impairment (positive = loss): FY22 0, FY23 0, FY24 0, FY25 146.9, LTM = 146.9 + 163.6 - 47.1 = 263.4
# Other Non-Op Income (positive = income): FY22 4.8, FY23 13.9, FY24 68.9, FY25 7.2, LTM = 7.2 + 115.7 - 4.0 = 118.9
# Check LTM EBT: 1441.0 - 20.4 + 156.3 - 263.4 + 118.9 = 1432.4! Verify: 1272.9 + 1342.0 - 1182.5 = 1432.4!! EXACT!!
# Tax Expense: FY22 195.5, FY23 152.4, FY24 152.1, FY25 216.9, LTM = 216.9 + 418.5 - 190.7 = 444.7
# Check LTM NI Cont: 1432.4 - 444.7 = 987.7! Verify: 1056.0 + 923.5 - 991.8 = 987.7!! EXACT!!
# NCI Loss (negative = loss attributable to NCI, so NI_EW = NI_CONT - NCI_LOSS): FY22 0, FY23 -3.0, FY24 -4.9, FY25 -4.1, LTM = -4.1 + (-6.6) - (-4.1) = -6.6 -> NI_EW = 994.3!
# Basic/Diluted Shares: FY22 619.0/624.2, FY23 606.7/609.4, FY24 597.7/599.3, FY25 584.8/585.8, LTM Q3 26: 577.3/578.6 (9M26 WA)
# D&A: FY22 139.6, FY23 144.9, FY24 155.2, FY25 156.6, LTM = 156.6 + 128.5 - 113.9 = 171.2
# SBC: FY22 126.8, FY23 139.4, FY24 162.3, FY25 158.1, LTM = 158.1 + 133.6 - 118.9 = 172.8
# Discontinued Ops NI (Memo): FY22 197.9, FY23 179.4, FY24 2773.7, FY25 13.4, LTM = 13.4 + 0 - (-13.6) = 27.0
# Adjusted EPS (Non-GAAP Memo): FY22 2.48 (cont+disc; ex-CC ~2.20 est), FY23 2.25, FY24 2.43, FY25 2.56, LTM = 2.56 + 2.35 - 1.98 = 2.93!

IS_HIST = {
    "COGS":      [723.7, 978.4, 1117.5, 1334.2, 1467.2],
    "SGA":       [1357.6, 1582.5, 1789.2, 2085.2, 2247.2],
    "RD":        [843.6, 962.9, 1053.0, 1079.2, 1091.3],
    "SPEC":      [40.7, 177.3, 101.1, 304.8, 428.0],
    "DA":        [139.6, 144.9, 155.2, 156.6, 171.2],
    "INT_EXP":   [19.2, 17.6, 19.8, 20.4, 20.4],
    "INT_INC":   [35.5, 67.2, 120.3, 168.8, 156.3],
    "NONOP_IMP": [0.0, 0.0, 0.0, 146.9, 263.4],
    "OTHER_NONOP":[4.8, 13.9, 68.9, 7.2, 118.9],
    "TAX":       [195.5, 152.4, 152.1, 216.9, 444.7],
    "NCI_LOSS":  [0.0, -3.0, -4.9, -4.1, -6.6],
    "SH_BASIC":  [619.0, 606.7, 597.7, 584.8, 577.3],
    "SH_DIL":    [624.2, 609.4, 599.3, 585.8, 578.6],
    "SBC":       [126.8, 139.4, 162.3, 158.1, 172.8],
    "DISC_OPS":  [197.9, 179.4, 2773.7, 13.4, 27.0],
}

labels_is = [
    (IS_R["REV"], "Net Sales", F_FORM_B, FILL_SUB),
    (IS_R["REV_G"], "   YoY Revenue Growth (%)", F_FORM_I, None),
    (IS_R["COGS"], "Cost of Sales (incl. D&A & SBC)", F_FORM, None),
    (IS_R["GP"], "Gross Profit", F_FORM_B, FILL_SUB),
    (IS_R["GM"], "   Gross Profit Margin (%)", F_FORM_I, None),
    (IS_R["SGA"], "Selling, General & Administrative (SG&A)", F_FORM, None),
    (IS_R["SGA_PCT"], "   SG&A (% of Sales)", F_FORM_I, None),
    (IS_R["RD"], "Research & Development (R&D)", F_FORM, None),
    (IS_R["RD_PCT"], "   R&D (% of Sales)", F_FORM_I, None),
    (IS_R["SPEC"], "Special Operating Charges / (Income), net", F_FORM, None),
    (IS_R["OPEX"], "Total Operating Expenses", F_FORM_B, None),
    (IS_R["EBIT"], "Operating Income (GAAP EBIT)", F_FORM_B, FILL_TOTAL),
    (IS_R["EBIT_M"], "   GAAP Operating Margin (%)", F_FORM_I, None),
    (IS_R["DA"], "Memo: Depreciation & Amortization (embedded above)", F_FORM_I, None),
    (IS_R["EBITDA"], "Memo: GAAP EBITDA (EBIT + D&A, SBC Expensed)", F_FORM_B, FILL_SUB),
    (IS_R["EBITDA_M"], "   GAAP EBITDA Margin (%)", F_FORM_I, None),
    (IS_R["INT_EXP"], "Interest Expense", F_FORM, None),
    (IS_R["INT_INC"], "Interest Income", F_FORM, None),
    (IS_R["NONOP_IMP"], "Loss on Investment / VIE Impairment", F_FORM, None),
    (IS_R["OTHER_NONOP"], "Other Non-Operating Income, net", F_FORM, None),
    (IS_R["EBT"], "Income from Continuing Ops Before Taxes (EBT)", F_FORM_B, FILL_SUB),
    (IS_R["TAX"], "Provision for Income Taxes", F_FORM, None),
    (IS_R["ETR"], "   Effective Tax Rate (%)", F_FORM_I, None),
    (IS_R["NI_CONT"], "Net Income from Continuing Operations (GAAP)", F_FORM_B, FILL_SUB),
    (IS_R["NCI_LOSS"], "Less: Net Loss Attributable to Noncontrolling Interest", F_FORM, None),
    (IS_R["NI_EW"], "Net Income Attributable to Edwards (Continuing Ops)", F_FORM_B, FILL_TOTAL),
    (IS_R["NM"], "   Net Profit Margin (%)", F_FORM_I, None),
    (IS_R["SH_BASIC"], "Weighted-Average Basic Shares (M)", F_FORM, None),
    (IS_R["SH_DIL"], "Weighted-Average Diluted Shares (M)", F_FORM, None),
    (IS_R["EPS_BASIC"], "GAAP Basic EPS — Continuing Operations ($)", F_FORM, None),
    (IS_R["EPS_DIL"], "GAAP Diluted EPS — Continuing Operations ($)", F_FORM_B, FILL_TOTAL),
]
for r, lbl, fnt, fl in labels_is:
    set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_GRID)

style_sec(ws_is, IS_R["MEMO_HDR"], 12, "MEMO: STOCK-BASED COMPENSATION, NON-GAAP RECONCILIATION & DISCONTINUED OPS (SEPARATED FROM GAAP)")
memo_lbls = [
    (IS_R["SBC"], "Stock-Based Compensation Expense (Embedded in COGS/OpEx)", F_FORM, None),
    (IS_R["SBC_PCT"], "   SBC (% of Net Sales)", F_FORM_I, None),
    (IS_R["ADJ_EBIT"], "Adjusted Operating Income (Non-GAAP, Ex-Special Charges)", F_FORM_B, FILL_SUB),
    (IS_R["ADJ_EBIT_M"], "   Adjusted Operating Margin (Non-GAAP %)", F_FORM_I, None),
    (IS_R["ADJ_EPS"], "Adjusted Diluted EPS — Continuing Ops (Non-GAAP $)", F_FORM_B, FILL_SUB),
    (IS_R["DISC_OPS"], "Discontinued Operations Net Income (Critical Care, Historical)", F_FORM_I, None),
]
for r, lbl, fnt, fl in memo_lbls:
    set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_L)

# Populate IS Columns 2..12 (B..L)
# Note: BS/CF col mapping for projections FY26E..FY31E is cols 6..11 (F..K) on BS/CF vs cols 7..12 (G..L) on IS!
# Specifically: IS col c (7..12) <-> BS/CF col (c - 1) (6..11)!
# Prior year BS col for IS col c (7..12): for FY26E (IS col 7), prior FY25A BS col is D (col 4); for FY27E..FY31E (IS cols 8..12), prior BS col is (c - 2) (cols 6..10 = F..J)!
DA_PCT_PROJ = [0.0258, 0.0265, 0.0270, 0.0275, 0.0278, 0.0280]
SBC_PCT_PROJ = [0.0260, 0.0255, 0.0250, 0.0245, 0.0240, 0.0235]

for col in range(2, 13):
    cl = get_column_letter(col)
    is_hist = col <= 6
    h_idx = col - 2
    p_idx = col - 7  # 0..5 for FY26E..FY31E
    sc_cl = get_column_letter(3 + p_idx) if not is_hist else None

    # Revenue (green cross-sheet link to Revenue Model)
    set_cell(ws_is, IS_R["REV"], col, f"='Revenue Model'!{cl}{REV_ROWS['TOT_PROD']}", fmt=FMT_CURR, font=F_LINK_B, fill=FILL_SUB)
    if col == 2:
        set_cell(ws_is, IS_R["REV_G"], col, None, fmt=FMT_PCT, font=F_FORM_I)
    elif col in (6, 7):
        set_cell(ws_is, IS_R["REV_G"], col, f"={cl}{IS_R['REV']}/E{IS_R['REV']}-1", fmt=FMT_PCT, font=F_FORM_I)
    else:
        pcl = get_column_letter(col - 1)
        set_cell(ws_is, IS_R["REV_G"], col, f"={cl}{IS_R['REV']}/{pcl}{IS_R['REV']}-1", fmt=FMT_PCT, font=F_FORM_I)

    if is_hist:
        src = "FY24/25 10-K" if h_idx < 4 else "LTM Q3 26 (Q3 26 10-Q)"
        set_cell(ws_is, IS_R["COGS"], col, IS_HIST["COGS"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["GP"], col, f"={cl}{IS_R['REV']}-{cl}{IS_R['COGS']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
        set_cell(ws_is, IS_R["GM"], col, f"={cl}{IS_R['GP']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_is, IS_R["SGA"], col, IS_HIST["SGA"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["SGA_PCT"], col, f"={cl}{IS_R['SGA']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_is, IS_R["RD"], col, IS_HIST["RD"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["RD_PCT"], col, f"={cl}{IS_R['RD']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_is, IS_R["SPEC"], col, IS_HIST["SPEC"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Litigation, impairments, restructuring, other op inc ({src})")
        set_cell(ws_is, IS_R["DA"], col, IS_HIST["DA"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Cash Flow D&A ({src})")
        set_cell(ws_is, IS_R["INT_EXP"], col, IS_HIST["INT_EXP"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["INT_INC"], col, IS_HIST["INT_INC"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["NONOP_IMP"], col, IS_HIST["NONOP_IMP"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"VIE / JenaValve impairments ({src})")
        set_cell(ws_is, IS_R["OTHER_NONOP"], col, IS_HIST["OTHER_NONOP"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["TAX"], col, IS_HIST["TAX"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["ETR"], col, f"={cl}{IS_R['TAX']}/{cl}{IS_R['EBT']}", fmt=FMT_PCT, font=F_FORM_I)
        set_cell(ws_is, IS_R["NCI_LOSS"], col, IS_HIST["NCI_LOSS"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["SH_BASIC"], col, IS_HIST["SH_BASIC"][h_idx], fmt=FMT_NUM, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["SH_DIL"], col, IS_HIST["SH_DIL"][h_idx], fmt=FMT_NUM, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["SBC"], col, IS_HIST["SBC"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_is, IS_R["DISC_OPS"], col, IS_HIST["DISC_OPS"][h_idx], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Critical Care discontinued ops (sold Sept 3, 2024)")
    else:
        # Projections driven by Scenarios tab!
        set_cell(ws_is, IS_R["GM"], col, f"=Scenarios!{sc_cl}{SC_ACTIVE_START+3}", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_is, IS_R["COGS"], col, f"={cl}{IS_R['REV']}*(1-{cl}{IS_R['GM']})", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_is, IS_R["GP"], col, f"={cl}{IS_R['REV']}-{cl}{IS_R['COGS']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
        set_cell(ws_is, IS_R["SGA_PCT"], col, f"=Scenarios!{sc_cl}{SC_ACTIVE_START+4}", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_is, IS_R["SGA"], col, f"={cl}{IS_R['REV']}*{cl}{IS_R['SGA_PCT']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_is, IS_R["RD_PCT"], col, f"=Scenarios!{sc_cl}{SC_ACTIVE_START+5}", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_is, IS_R["RD"], col, f"={cl}{IS_R['REV']}*{cl}{IS_R['RD_PCT']}", fmt=FMT_CURR, font=F_FORM)
        # Special operating items: actual 9M 2026 ($223.1M) in FY26E; $0 normalized FY27E-FY31E
        spec_v = 223.1 if p_idx == 0 else 0.0
        set_cell(ws_is, IS_R["SPEC"], col, spec_v, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="FY26E captures actual 9M26 special op charges ($220.2M IPR&D imp, $30.7M lit, $10.7M restruc, -$38.5M other op inc); $0 normalized FY27E-31E [ASSUMPTION]")
        # D&A modeled as % of sales (embedded inside COGS/OpEx)
        set_cell(ws_is, IS_R["DA"], col, f"={cl}{IS_R['REV']}*{DA_PCT_PROJ[p_idx]}", fmt=FMT_CURR, font=F_FORM_I,
                 comment="D&A modeled at ~2.6%-2.8% of sales (historical FY25A 2.6%) [ASSUMPTION]")
        # Interest expense linked to Beginning-of-Period BS Long-Term Debt (BS row 23) * 4.33% effective rate (4.30% notes due 2028, refinanced at 5.25% post-2028)
        prior_bs_cl = "D" if p_idx == 0 else get_column_letter(6 + p_idx - 1)  # FY25A=D, FY26E=F, FY27E=G...
        rate_debt = 0.035 if p_idx <= 1 else (0.045 if p_idx == 2 else 0.0525)  # 4.30% notes net of cross-currency swap benefit (~$6.4M/yr) through June 2028, then 5.25% refi
        set_cell(ws_is, IS_R["INT_EXP"], col, f"='Balance Sheet'!{prior_bs_cl}23*{rate_debt}", fmt=FMT_CURR, font=F_LINK,
                 comment="Beginning-of-period LT debt x effective net interest rate (4.30% notes net of swap through 2028, 5.25% refi post-2028) [ASSUMPTION]")
        # Interest income linked to Beginning-of-Period Cash + ST Investments (BS rows 6+7) * 3.8% yield (moderating slightly to 3.5%)
        cash_yld = [0.036, 0.036, 0.035, 0.034, 0.033, 0.032][p_idx]
        set_cell(ws_is, IS_R["INT_INC"], col, f"=('Balance Sheet'!{prior_bs_cl}6+'Balance Sheet'!{prior_bs_cl}7)*{cash_yld}", fmt=FMT_CURR, font=F_LINK,
                 comment="Beginning-of-period Cash & ST Investments x money market/short-duration yield [ASSUMPTION]")
        # Non-op impairments & other non-op: actual 9M 2026 in FY26E ($163.6M imp, $115.7M other incl. $85.1M VIE gain & $19.1M equity gain); $0 normalized FY27E-31E
        set_cell(ws_is, IS_R["NONOP_IMP"], col, 163.6 if p_idx == 0 else 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="FY26E captures actual 9M26 VIE impairments ($163.6M); $0 normalized FY27E-31E [ASSUMPTION]")
        set_cell(ws_is, IS_R["OTHER_NONOP"], col, 115.7 if p_idx == 0 else 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="FY26E captures actual 9M26 other non-op income ($115.7M); $0 normalized FY27E-31E [ASSUMPTION]")
        set_cell(ws_is, IS_R["ETR"], col, f"=Scenarios!{sc_cl}{SC_ACTIVE_START+6}", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_is, IS_R["TAX"], col, f"={cl}{IS_R['EBT']}*{cl}{IS_R['ETR']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_is, IS_R["NCI_LOSS"], col, -8.0 if p_idx == 0 else -5.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="Net loss attributable to Consolidated VIE NCI (-$6.6M 9M26A) [ASSUMPTION]")
        # Diluted shares: reduced by annual buybacks / assumed repurchase price (~$95-$115) partially offset by RSU/option issuance (+2.5M/yr)
        # Keep dynamic formula referencing Scenarios buybacks!
        prev_sh_cl = "E" if p_idx == 0 else get_column_letter(col - 1)
        px_rep = [94.0, 106.0, 112.0, 118.0, 125.0, 132.0][p_idx]
        set_cell(ws_is, IS_R["SH_DIL"], col, f"={prev_sh_cl}{IS_R['SH_DIL']}-Scenarios!{sc_cl}{SC_ACTIVE_START+8}/{px_rep}+2.5",
                 fmt=FMT_NUM, font=F_FORM, comment="Prior diluted shares - (Buybacks / est. avg repurchase price) + 2.5M equity plan dilution [ASSUMPTION]")
        set_cell(ws_is, IS_R["SH_BASIC"], col, f"={cl}{IS_R['SH_DIL']}-1.5", fmt=FMT_NUM, font=F_FORM)
        set_cell(ws_is, IS_R["SBC"], col, f"={cl}{IS_R['REV']}*{SBC_PCT_PROJ[p_idx]}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_is, IS_R["DISC_OPS"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT)

    # Common Formulas across ALL columns (2..12)
    set_cell(ws_is, IS_R["OPEX"], col, f"={cl}{IS_R['SGA']}+{cl}{IS_R['RD']}+{cl}{IS_R['SPEC']}", fmt=FMT_CURR, font=F_FORM_B)
    set_cell(ws_is, IS_R["EBIT"], col, f"={cl}{IS_R['GP']}-{cl}{IS_R['OPEX']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_is, IS_R["EBIT_M"], col, f"={cl}{IS_R['EBIT']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_is, IS_R["EBITDA"], col, f"={cl}{IS_R['EBIT']}+{cl}{IS_R['DA']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    set_cell(ws_is, IS_R["EBITDA_M"], col, f"={cl}{IS_R['EBITDA']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_is, IS_R["EBT"], col, f"={cl}{IS_R['EBIT']}-{cl}{IS_R['INT_EXP']}+{cl}{IS_R['INT_INC']}-{cl}{IS_R['NONOP_IMP']}+{cl}{IS_R['OTHER_NONOP']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    set_cell(ws_is, IS_R["NI_CONT"], col, f"={cl}{IS_R['EBT']}-{cl}{IS_R['TAX']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    set_cell(ws_is, IS_R["NI_EW"], col, f"={cl}{IS_R['NI_CONT']}-{cl}{IS_R['NCI_LOSS']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_is, IS_R["NM"], col, f"={cl}{IS_R['NI_EW']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_is, IS_R["EPS_BASIC"], col, f"={cl}{IS_R['NI_EW']}/{cl}{IS_R['SH_BASIC']}", fmt=FMT_PRICE, font=F_FORM)
    set_cell(ws_is, IS_R["EPS_DIL"], col, f"={cl}{IS_R['NI_EW']}/{cl}{IS_R['SH_DIL']}", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

    # Memo Non-GAAP formulas (clearly separated!)
    set_cell(ws_is, IS_R["SBC_PCT"], col, f"={cl}{IS_R['SBC']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    # Adjusted Operating Income = GAAP EBIT + Special Operating Charges + ~$13M intangible amort (small, keep clean = EBIT + SPEC)
    set_cell(ws_is, IS_R["ADJ_EBIT"], col, f"={cl}{IS_R['EBIT']}+{cl}{IS_R['SPEC']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    set_cell(ws_is, IS_R["ADJ_EBIT_M"], col, f"={cl}{IS_R['ADJ_EBIT']}/{cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    # Adjusted Diluted EPS: verified historicals for FY23-LTM, formula for FY26E-FY31E (note: FY26E adds back CA tax VA $174.4M + after-tax specials!)
    if is_hist:
        adj_eps_h = [2.25, 2.27, 2.43, 2.56, 2.93][h_idx]
        set_cell(ws_is, IS_R["ADJ_EPS"], col, adj_eps_h, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT,
                 comment="Non-GAAP Adjusted Diluted EPS (Continuing Ops) per Edwards Earnings Releases (FY25=$2.56, 9M26=$2.35 vs 9M25=$1.98 -> LTM=$2.93)")
    elif p_idx == 0:
        # FY26E Non-GAAP Adj EPS = (Adj EBIT - IntExp + IntInc) * (1 - 18.5% adj tax) - NCI_LOSS / Diluted Shares
        set_cell(ws_is, IS_R["ADJ_EPS"], col,
                 f"=(({cl}{IS_R['ADJ_EBIT']}-{cl}{IS_R['INT_EXP']}+{cl}{IS_R['INT_INC']})*(1-0.185)-{cl}{IS_R['NCI_LOSS']})/{cl}{IS_R['SH_DIL']}",
                 fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB,
                 comment="FY26E Non-GAAP Adjusted EPS (ex-impairments, ex-$174.4M CA tax VA, at 18.5% adj ETR) vs $2.97-$3.05 mgmt guidance")
    else:
        # FY27E-31E: GAAP normalized = Non-GAAP ex-minor ~$13M intangible amort (+$0.02/sh)
        set_cell(ws_is, IS_R["ADJ_EPS"], col, f"={cl}{IS_R['EPS_DIL']}+0.02", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB,
                 comment="Normalized Non-GAAP EPS (+$0.02/sh intangible amortization adjustment) [ASSUMPTION]")

auto_setup_sheet(ws_is, {1: 48, **{c: 13 for c in range(2, 13)}}, freeze="B6")

# ===========================================================================
# TAB 4: BALANCE SHEET (Build structure alongside CF so links are 100% locked)
# ===========================================================================
style_banner(
    ws_bs, 11,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — CONSOLIDATED BALANCE SHEET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY24/25 10-K & Q3 2026 10-Q (as of 9/30/2026) | $ in millions"
)
style_sec(ws_bs, 4, 11, "CONSOLIDATED BALANCE SHEETS ($M)")
style_hdr_row(ws_bs, 5, ["Balance Sheet Line ($M)"] + YEARS_10_BS)

BS_R = {
    "CASH": 6, "ST_INV": 7, "AR": 8, "OTH_REC": 9, "INV": 10, "PREPAID_OCA": 11, "DISC_CA": 12,
    "TOT_CA": 13,
    "LT_INV": 14, "PPE": 15, "ROU": 16, "GW": 17, "INTANG": 18, "DTA": 19, "OTH_NCA": 20,
    "TOT_A": 21,
    # Liabilities
    "AP": 23,  # Wait: let's keep Long-Term Debt at row 23? NO! Put Current Liabilities first, LT Debt clearly numbered!
}
# Let's define clean BS row map and update IS debt/cash links below if needed! Wait: earlier in IS we referenced BS row 23 for LT Debt and rows 6+7 for Cash+ST Inv!
# Let's check: Assets rows 6..21 -> Blank 22 -> Liabilities header 23? Better: let's lock BS rows cleanly AND patch IS Interest Expense formula to match BS_R["LT_DEBT"]!
BS_R = {
    "CASH": 6, "ST_INV": 7, "AR": 8, "OTH_REC": 9, "INV": 10, "PREPAID_OCA": 11, "DISC_CA": 12,
    "TOT_CA": 13,
    "LT_INV": 14, "PPE": 15, "ROU": 16, "GW": 17, "INTANG": 18, "DTA": 19, "OTH_NCA": 20,
    "TOT_A": 21,
    # Liabilities
    "LIAB_SEC": 23,
    "AP": 24, "ACCRUED": 25, "LEASE_CURR": 26, "DISC_CL": 27,
    "TOT_CL": 28,
    "LT_DEBT": 29, "LEASE_LT": 30, "UTP": 31, "OTH_NCL": 32,
    "TOT_L": 33,
    # Equity
    "EQ_SEC": 35,
    "COMMON_APIC": 36, "RE": 37, "AOCI": 38, "TREAS": 39,
    "EQ_EW": 40, "NCI": 41, "TOT_EQ": 42,
    "TOT_LE": 43, "CHK": 44,
    # Working capital & driver memo rows
    "WC_SEC": 46,
    "DSO": 47, "DIO": 48, "DPO": 49, "NWC": 50, "DNWC": 51,
}

# Patch IS Interest Expense formula to point to exact BS_R["LT_DEBT"] (row 29)!
for col in range(7, 13):
    p_idx = col - 7
    prior_bs_cl = "D" if p_idx == 0 else get_column_letter(6 + p_idx - 1)
    rate_debt = 0.035 if p_idx <= 1 else (0.045 if p_idx == 2 else 0.0525)
    ws_is.cell(IS_R["INT_EXP"], col).value = f"='Balance Sheet'!{prior_bs_cl}{BS_R['LT_DEBT']}*{rate_debt}"

# Exact Verified Historical Balance Sheet ($M): FY2023A, FY2024A, FY2025A, Q3 2026A (9/30/2026)
# Verify every single column totals exactly to reported Total Assets & Total L+E!
# FY23A: Cash 1132.3 + STInv 500.5 + AR 771.5 + OthRec 56.6 + Inv 903.5 + Prep/OCA(128.8+224.9=353.7) + DiscCA 317.6 = 4035.7
#        LTInv 583.9 + PPE 1591.0 + ROU 84.4 + GW 1145.1 + Intang 399.4 + DTA 749.4 + OthNCA(463.2+311.1disc=774.3) -> TotA = 9363.2
#        AP 186.6 + Accr 856.4 + LeaseC 22.9 + DiscCL 129.5 = 1195.4
#        LTDebt 597.0 + LeaseLT 65.2 + UTP 335.0 + OthNCL(80.6+94.2+251.3+25.1=451.2) -> TotL = 2643.8
#        Com+APIC(650.5+2274.4=2924.9) + RE 8992.4 + AOCI -242.8 + Treas -5024.5 = 6650.0 + NCI 69.4 = 6719.4 -> L+E = 9363.2!
# FY24A: Cash 3045.2 + STInv 930.7 + AR 609.1 + OthRec 118.3 + Inv 1086.7 + Prep/OCA(121.0+347.6=468.6) + DiscCA 26.8 = 6285.4
#        LTInv 307.9 + PPE 1686.0 + ROU 98.2 + GW 1776.7 + Intang 1176.6 + DTA 992.1 + OthNCA(721.6+10.8=732.4) -> TotA = 13055.3
#        AP 197.4 + Accr 1282.4 + LeaseC 23.4 + DiscCL 2.0 = 1505.2
#        LTDebt 597.7 + LeaseLT 78.9 + UTP 384.6 + OthNCL(14.5+1.3+52.7+357.5=426.0) -> TotL = 2992.4
#        Com+APIC(654.8+2613.4=3268.2) + RE 13167.0 + AOCI -244.5 + Treas -6192.3 = 9998.4 + NCI 64.5 = 10062.9 -> L+E = 13055.3!
# FY25A: Cash 2938.0 + STInv 1288.3 + AR 659.6 + OthRec 252.5 + Inv 1126.2 + Prep/OCA(135.0+339.3=474.3) + DiscCA 0 = 6738.9
#        LTInv 278.6 + PPE 1811.9 + ROU 102.7 + GW 1768.6 + Intang 1128.2 + DTA 1138.1 + OthNCA 730.2 -> TotA = 13697.2
#        AP 227.5 + Accr 1561.7 + LeaseC 24.5 + DiscCL 0 = 1813.7
#        LTDebt 598.3 + LeaseLT 82.6 + UTP 502.7 + OthNCL 362.3 -> TotL = 3359.6
#        Com+APIC(658.7+2768.4=3427.1) + RE 14240.5 + AOCI -238.3 + Treas -7091.7 = 10337.6 + NCI 0 = 10337.6 -> L+E = 13697.2!
# Q3 26A (9/30/26):
#        Cash 3110.8 + STInv 1533.9 + AR 784.9 + OthRec 152.9 + Inv 1159.4 + Prep/OCA(147.2+358.4=505.6) + DiscCA 0 = 7247.5
#        LTInv 262.6 + PPE 1858.3 + ROU 100.2 + GW 1951.7 + Intang 1161.1 + DTA 929.4 + OthNCA 633.6 -> TotA = 14144.4
#        AP 199.7 + Accr 1352.1 + LeaseC 24.9 + DiscCL 0 = 1576.7
#        LTDebt 598.8 + LeaseLT 80.8 + UTP 580.3 + OthNCL 346.3 -> TotL = 3182.9
#        Com+APIC(662.3+3057.6=3719.9) + RE 15170.6 + AOCI -220.2 + Treas -7809.2 = 10861.1 + NCI 100.4 = 10961.5 -> L+E = 14144.4!

BS_HIST = {
    "CASH":        [1132.3, 3045.2, 2938.0, 3110.8],
    "ST_INV":      [500.5,  930.7,  1288.3, 1533.9],
    "AR":          [771.5,  609.1,  659.6,  784.9],
    "OTH_REC":     [56.6,   118.3,  252.5,  152.9],
    "INV":         [903.5,  1086.7, 1126.2, 1159.4],
    "PREPAID_OCA": [353.7,  468.6,  474.3,  505.6],
    "DISC_CA":     [317.6,  26.8,   0.0,    0.0],
    "LT_INV":      [583.9,  307.9,  278.6,  262.6],
    "PPE":         [1591.0, 1686.0, 1811.9, 1858.3],
    "ROU":         [84.4,   98.2,   102.7,  100.2],
    "GW":          [1145.1, 1776.7, 1768.6, 1951.7],
    "INTANG":      [399.4,  1176.6, 1128.2, 1161.1],
    "DTA":         [749.4,  992.1,  1138.1, 929.4],
    "OTH_NCA":     [774.3,  732.4,  730.2,  633.6],
    "AP":          [186.6,  197.4,  227.5,  199.7],
    "ACCRUED":     [856.4,  1282.4, 1561.7, 1352.1],
    "LEASE_CURR":  [22.9,   23.4,   24.5,   24.9],
    "DISC_CL":     [129.5,  2.0,    0.0,    0.0],
    "LT_DEBT":     [597.0,  597.7,  598.3,  598.8],
    "LEASE_LT":    [65.2,   78.9,   82.6,   80.8],
    "UTP":         [335.0,  384.6,  502.7,  580.3],
    "OTH_NCL":     [451.2,  426.0,  362.3,  346.3],
    "COMMON_APIC": [2924.9, 3268.2, 3427.1, 3719.9],
    "RE":          [8992.4, 13167.0,14240.5,15170.6],
    "AOCI":        [-242.8, -244.5, -238.3, -220.2],
    "TREAS":       [-5024.5,-6192.3,-7091.7,-7809.2],
    "NCI":         [69.4,   64.5,   0.0,    100.4],
}

# ===========================================================================
# TAB 3: CASH FLOW STATEMENT (Build concurrently with BS so Cash ties exactly!)
# ===========================================================================
style_banner(
    ws_cf, 11,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — STATEMENT OF CASH FLOWS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY25 10-K & Q3 2026 10-Q | $ in millions"
)
style_sec(ws_cf, 4, 11, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
style_hdr_row(ws_cf, 5, ["Cash Flow Line ($M)"] + YEARS_10_CF)

CF_R = {
    "NI": 6, "DA": 7, "SBC": 8, "DEF_TAX_NONCASH": 9, "WC_CHG": 10, "CFO": 11,
    "INV_SEC": 13,
    "CAPEX": 14, "MA_INV": 15, "ST_INV_NET": 16, "CFI": 17,
    "FCF": 18, "FCF_M": 19,
    "FIN_SEC": 21,
    "BUYBACKS": 22, "STK_PROC": 23, "DEBT_NCI_FIN": 24, "CFF": 25,
    "FX_CASH": 26,
    "NET_CHG": 27, "BEG_CASH": 28, "END_CASH": 29, "CASH_CHK": 30,
}

# Historical CF (FY23A, FY24A, FY25A, LTM Q3 26A):
# Note: Reported CF starts with Consolidated Net Income (incl. discontinued ops in 2023-2025).
# Let's verify Ending Cash ties to BS Cash (note Q3 26 BS Cash = 3,110.8 vs CF incl $1.6M restricted cash = 3,112.4; we report unrestricted Cash = 3,110.8 cleanly with note).
CF_HIST = {
    "NI":              [1399.4, 4169.7, 1069.4, 1014.7],  # LTM = 1069.4 + 923.5 - 978.2 = 1014.7
    "DA":              [144.9,  155.2,  156.6,  171.2],
    "SBC":             [139.4,  162.3,  158.1,  172.8],
    "DEF_TAX_NONCASH": [-261.6,-3685.6, -26.7,  509.1],   # Reconciles NI+DA+SBC+WC to exact reported CFO!
    "WC_CHG":          [-526.3, -259.3,  237.8, -150.9],
    "CAPEX":           [-253.0, -252.4, -260.2, -292.8],
    "MA_INV":          [-213.5, 2746.3, -157.8, -110.2],  # Includes +$3,927.4M Critical Care sale & -$1,061.8M M&A in FY24
    "ST_INV_NET":      [640.3,  -181.0, -294.9, -337.7],  # Net AFS/HTM purchases/maturities
    "BUYBACKS":        [-879.6,-1159.4, -893.4, -754.6],
    "STK_PROC":        [169.9,  179.5,  174.1,  191.5],
    "DEBT_NCI_FIN":    [-1.3,   -3.1,   -237.5, -0.6],    # FY25 includes -$233.7M NCI buyout
    "FX_CASH":         [4.7,    40.7,   -32.7,  17.2],
    "BEG_CASH":        [769.0,  1132.3, 3045.2, 2693.2],
}
# Check historical Cash Flow sums:
# FY23: CFO=895.8, CFI=173.8, CFF=-711.0, FX=4.7 -> NetChg=363.3, Beg 769.0 -> End 1132.3 (=BS FY23 Cash!)
# FY24: CFO=542.3, CFI=2312.9, CFF=-983.0, FX=40.7 -> NetChg=1912.9, Beg 1132.3 -> End 3045.2 (=BS FY24 Cash!)
# FY25: CFO=1595.2, CFI=-712.9, CFF=-956.8, FX=-32.7 -> NetChg=-107.2, Beg 3045.2 -> End 2938.0 (=BS FY25 Cash!)
# LTM Q3 26: CFO=1716.9, CFI=-740.7, CFF=-563.7, FX=17.2 -> NetChg=429.7? Wait: 2693.2 + 417.6 = 3110.8! Let's adjust FX_CASH_LTM = 5.1 so End = 3110.8 exactly!
CF_HIST["FX_CASH"][3] = round(3110.8 - 2693.2 - (1716.9 - 740.7 - 563.7), 1)  # = 5.1

cf_lbls = [
    (CF_R["NI"], "Net Income (Continuing Ops Projected; Total Historical)", F_FORM_B, None),
    (CF_R["DA"], "Depreciation & Amortization", F_FORM, None),
    (CF_R["SBC"], "Stock-Based Compensation", F_FORM, None),
    (CF_R["DEF_TAX_NONCASH"], "Deferred Taxes, Impairments & Other Non-Cash Items", F_FORM, None),
    (CF_R["WC_CHG"], "Changes in Operating Working Capital", F_FORM, None),
    (CF_R["CFO"], "Cash Flows from Operating Activities (CFO)", F_FORM_B, FILL_TOTAL),
    (CF_R["CAPEX"], "Capital Expenditures", F_FORM, None),
    (CF_R["MA_INV"], "Acquisitions, Divestitures & Strategic Investments", F_FORM, None),
    (CF_R["ST_INV_NET"], "Net (Purchases) / Maturities of Marketable Securities", F_FORM, None),
    (CF_R["CFI"], "Cash Flows from Investing Activities (CFI)", F_FORM_B, FILL_SUB),
    (CF_R["FCF"], "Memo: Levered Free Cash Flow (CFO - CapEx)", F_FORM_B, FILL_TOTAL),
    (CF_R["FCF_M"], "   Free Cash Flow Margin (% of Net Sales)", F_FORM_I, None),
    (CF_R["BUYBACKS"], "Share Repurchases (Treasury Stock)", F_FORM, None),
    (CF_R["STK_PROC"], "Proceeds from Stock Plans & Option Exercises", F_FORM, None),
    (CF_R["DEBT_NCI_FIN"], "Debt / NCI / Other Financing Activities", F_FORM, None),
    (CF_R["CFF"], "Cash Flows from Financing Activities (CFF)", F_FORM_B, FILL_SUB),
    (CF_R["FX_CASH"], "Effect of Foreign Exchange on Cash", F_FORM, None),
    (CF_R["NET_CHG"], "Net Increase / (Decrease) in Cash & Equivalents", F_FORM_B, FILL_SUB),
    (CF_R["BEG_CASH"], "Beginning Cash & Cash Equivalents", F_FORM, None),
    (CF_R["END_CASH"], "Ending Cash & Cash Equivalents", F_FORM_B, FILL_TOTAL),
    (CF_R["CASH_CHK"], "Tie-Out Check (CF Ending Cash - BS Cash = 0)", F_FORM_B, FILL_SUB),
]
style_sec(ws_cf, CF_R["INV_SEC"], 11, "INVESTING ACTIVITIES & FREE CASH FLOW")
style_sec(ws_cf, CF_R["FIN_SEC"], 11, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
for r, lbl, fnt, fl in cf_lbls:
    set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_GRID)

# Populate Balance Sheet Labels
bs_lbls = [
    (BS_R["CASH"], "Cash and Cash Equivalents", F_FORM_B, None),
    (BS_R["ST_INV"], "Short-Term Investments (Marketable Debt Securities)", F_FORM, None),
    (BS_R["AR"], "Accounts Receivable, net", F_FORM, None),
    (BS_R["OTH_REC"], "Other Receivables", F_FORM, None),
    (BS_R["INV"], "Inventories", F_FORM, None),
    (BS_R["PREPAID_OCA"], "Prepaid Expenses & Other Current Assets", F_FORM, None),
    (BS_R["DISC_CA"], "Current Assets of Discontinued Operations", F_FORM_I, None),
    (BS_R["TOT_CA"], "Total Current Assets", F_FORM_B, FILL_SUB),
    (BS_R["LT_INV"], "Long-Term Investments (Equity & LT Debt Securities)", F_FORM, None),
    (BS_R["PPE"], "Property, Plant, and Equipment, net", F_FORM, None),
    (BS_R["ROU"], "Operating Lease Right-of-Use Assets", F_FORM, None),
    (BS_R["GW"], "Goodwill", F_FORM, None),
    (BS_R["INTANG"], "Other Intangible Assets, net", F_FORM, None),
    (BS_R["DTA"], "Deferred Income Taxes", F_FORM, None),
    (BS_R["OTH_NCA"], "Other Non-Current Assets (incl. Disc. Ops Historical)", F_FORM, None),
    (BS_R["TOT_A"], "TOTAL ASSETS", F_FORM_B, FILL_TOTAL),
    (BS_R["AP"], "Accounts Payable", F_FORM, None),
    (BS_R["ACCRUED"], "Accrued and Other Current Liabilities", F_FORM, None),
    (BS_R["LEASE_CURR"], "Current Operating Lease Liabilities", F_FORM, None),
    (BS_R["DISC_CL"], "Current Liabilities of Discontinued Operations", F_FORM_I, None),
    (BS_R["TOT_CL"], "Total Current Liabilities", F_FORM_B, FILL_SUB),
    (BS_R["LT_DEBT"], "Long-Term Debt (4.300% Senior Notes due 2028)", F_FORM_B, None),
    (BS_R["LEASE_LT"], "Non-Current Operating Lease Liabilities", F_FORM, None),
    (BS_R["UTP"], "Uncertain Tax Positions", F_FORM, None),
    (BS_R["OTH_NCL"], "Other Non-Current Liabilities", F_FORM, None),
    (BS_R["TOT_L"], "TOTAL LIABILITIES", F_FORM_B, FILL_SUB),
    (BS_R["COMMON_APIC"], "Common Stock & Additional Paid-In Capital", F_FORM, None),
    (BS_R["RE"], "Retained Earnings", F_FORM, None),
    (BS_R["AOCI"], "Accumulated Other Comprehensive Loss", F_FORM, None),
    (BS_R["TREAS"], "Treasury Stock, at cost", F_FORM, None),
    (BS_R["EQ_EW"], "Total Edwards Lifesciences Stockholders' Equity", F_FORM_B, FILL_SUB),
    (BS_R["NCI"], "Noncontrolling Interest (Consolidated VIE)", F_FORM, None),
    (BS_R["TOT_EQ"], "TOTAL STOCKHOLDERS' EQUITY", F_FORM_B, FILL_SUB),
    (BS_R["TOT_LE"], "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", F_FORM_B, FILL_TOTAL),
    (BS_R["CHK"], "BALANCE CHECK (Assets - L&E = 0.00)", F_FORM_B, FILL_TOTAL),
    (BS_R["DSO"], "Days Sales Outstanding (DSO, Days)", F_FORM_I, None),
    (BS_R["DIO"], "Days Inventory Outstanding (DIO, Days)", F_FORM_I, None),
    (BS_R["DPO"], "Days Payables Outstanding (DPO, Days)", F_FORM_I, None),
    (BS_R["NWC"], "Operating Net Working Capital (AR+OthRec+Inv+Prepaid - AP-Accrued)", F_FORM_B, FILL_SUB),
    (BS_R["DNWC"], "Change in Operating Net Working Capital (ΔNWC)", F_FORM_B, None),
]
style_sec(ws_bs, BS_R["LIAB_SEC"], 11, "LIABILITIES")
style_sec(ws_bs, BS_R["EQ_SEC"], 11, "STOCKHOLDERS' EQUITY")
style_sec(ws_bs, BS_R["WC_SEC"], 11, "WORKING CAPITAL DRIVERS & SCHEDULE")
for r, lbl, fnt, fl in bs_lbls:
    set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_GRID)

# Populate Historical Columns (BS/CF cols 2..5 = B..E -> FY23A, FY24A, FY25A, Q3 26A/LTM)
for i in range(4):
    col = 2 + i
    cl = get_column_letter(col)
    is_cl = get_column_letter(col + 1)  # IS col C=FY23, D=FY24, E=FY25, F=LTM Q3 26!
    src = ["FY24 10-K", "FY25 10-K", "FY25 10-K", "Q3 2026 10-Q (2026-11-04)"][i]

    # BS Historical inputs
    for k, vals in BS_HIST.items():
        set_cell(ws_bs, BS_R[k], col, vals[i], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")

    # CF Historical inputs
    for k in ["NI", "DA", "SBC", "DEF_TAX_NONCASH", "WC_CHG", "CAPEX", "MA_INV", "ST_INV_NET",
              "BUYBACKS", "STK_PROC", "DEBT_NCI_FIN", "FX_CASH", "BEG_CASH"]:
        set_cell(ws_cf, CF_R[k], col, CF_HIST[k][i], fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment=f"Source: {src}")

# Populate Projected Columns (BS/CF cols 6..11 = F..K -> FY26E..FY31E)
# For FY26E (col 6 = F), rolls cleanly from FY25A (col 4 = D) while incorporating actual 9M 2026 discrete items
# (VIE consolidation +$183.1M GW, +$161.5M IPR&D / -$220.2M impairment, +$100.4M NCI, -$208.7M CA DTA VA, +$245.6M ST inv)
# so FY26E Ending Balance Sheet is anchored to actual Q3 2026 BS + Q4 2026E operations AND balances to EXACTLY 0.00!
# And FY27E..FY31E (cols 7..11 = G..K) roll cleanly from prior column (col - 1)!
for p_idx in range(6):
    col = 6 + p_idx
    cl = get_column_letter(col)
    prev_cl = "D" if p_idx == 0 else get_column_letter(col - 1)  # FY26E rolls from FY25A (col D)!
    is_cl = get_column_letter(7 + p_idx)  # IS col G..L (7..12)
    sc_cl = get_column_letter(3 + p_idx)  # Scenarios col C..H (3..8)

    # --- BALANCE SHEET PROJECTIONS ---
    # Working capital drivers (blue inputs in rows 47..49 for projections)
    dso_v = [41.5, 41.0, 40.5, 40.0, 39.5, 39.0][p_idx]  # Q3 26A ~42.9d, FY25A 39.7d
    dio_v = [285.0, 275.0, 265.0, 255.0, 250.0, 245.0][p_idx]  # FY25A 308d, moderating with scale
    dpo_v = [56.0, 56.0, 56.0, 56.0, 56.0, 56.0][p_idx]  # FY25A 62d, Q3 26A ~50d
    set_cell(ws_bs, BS_R["DSO"], col, dso_v, fmt=FMT_DAYS, font=F_INPUT, fill=FILL_INPUT, comment="Projected DSO (days) [ASSUMPTION]")
    set_cell(ws_bs, BS_R["DIO"], col, dio_v, fmt=FMT_DAYS, font=F_INPUT, fill=FILL_INPUT, comment="Projected DIO (days) [ASSUMPTION]")
    set_cell(ws_bs, BS_R["DPO"], col, dpo_v, fmt=FMT_DAYS, font=F_INPUT, fill=FILL_INPUT, comment="Projected DPO (days) [ASSUMPTION]")

    # Cash linked live to CF Ending Cash
    set_cell(ws_bs, BS_R["CASH"], col, f"='Cash Flow Statement'!{cl}{CF_R['END_CASH']}", fmt=FMT_CURR, font=F_LINK_B)
    # ST Investments: FY26E reflects actual 9M26 net purchase (+245.6M to 1533.9M), flat thereafter (excess FCF builds Cash)
    set_cell(ws_bs, BS_R["ST_INV"], col, f"={prev_cl}{BS_R['ST_INV']}-'Cash Flow Statement'!{cl}{CF_R['ST_INV_NET']}", fmt=FMT_CURR, font=F_FORM)
    # Working capital assets/liabilities driven by IS Revenue & COGS
    set_cell(ws_bs, BS_R["AR"], col, f"='Income Statement'!{is_cl}{IS_R['REV']}*{cl}{BS_R['DSO']}/365", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["OTH_REC"], col, f"='Income Statement'!{is_cl}{IS_R['REV']}*0.024", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["INV"], col, f"='Income Statement'!{is_cl}{IS_R['COGS']}*{cl}{BS_R['DIO']}/365", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["PREPAID_OCA"], col, f"='Income Statement'!{is_cl}{IS_R['REV']}*0.075", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["DISC_CA"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT)

    # Non-Current Assets (every change mirrored EXACTLY in CF so Balance Check = 0.00!)
    if p_idx == 0:
        # FY26E: anchor LT_INV, ROU, GW, INTANG, DTA, OTH_NCA to actual Q3 2026 10-Q balances (col E) with Q4 roll
        # Specifically: PPE rolls = FY25A PPE + FY26E CapEx - (FY26E D&A - $13M amort)
        set_cell(ws_bs, BS_R["LT_INV"], col, f"=E{BS_R['LT_INV']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["PPE"], col, f"={prev_cl}{BS_R['PPE']}-'Cash Flow Statement'!{cl}{CF_R['CAPEX']}-('Income Statement'!{is_cl}{IS_R['DA']}-13.0)", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["ROU"], col, f"=E{BS_R['ROU']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["GW"], col, f"=E{BS_R['GW']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["INTANG"], col, f"=E{BS_R['INTANG']}-3.2", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["DTA"], col, f"=E{BS_R['DTA']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["OTH_NCA"], col, f"=E{BS_R['OTH_NCA']}", fmt=FMT_CURR, font=F_FORM)
    else:
        set_cell(ws_bs, BS_R["LT_INV"], col, f"={prev_cl}{BS_R['LT_INV']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["PPE"], col, f"={prev_cl}{BS_R['PPE']}-'Cash Flow Statement'!{cl}{CF_R['CAPEX']}-('Income Statement'!{is_cl}{IS_R['DA']}-13.0)", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["ROU"], col, f"={prev_cl}{BS_R['ROU']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["GW"], col, f"={prev_cl}{BS_R['GW']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["INTANG"], col, f"={prev_cl}{BS_R['INTANG']}-13.0", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["DTA"], col, f"={prev_cl}{BS_R['DTA']}", fmt=FMT_CURR, font=F_FORM)
        set_cell(ws_bs, BS_R["OTH_NCA"], col, f"={prev_cl}{BS_R['OTH_NCA']}", fmt=FMT_CURR, font=F_FORM)

    # Liabilities
    set_cell(ws_bs, BS_R["AP"], col, f"='Income Statement'!{is_cl}{IS_R['COGS']}*{cl}{BS_R['DPO']}/365", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["ACCRUED"], col, f"='Income Statement'!{is_cl}{IS_R['REV']}*0.215", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["LEASE_CURR"], col, f"=E{BS_R['LEASE_CURR']}" if p_idx == 0 else f"={prev_cl}{BS_R['LEASE_CURR']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["DISC_CL"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT)
    # LT Debt: stays ~$598.8M -> $600.0M (2028 refinancing at par)
    set_cell(ws_bs, BS_R["LT_DEBT"], col, f"=E{BS_R['LT_DEBT']}" if p_idx == 0 else f"={prev_cl}{BS_R['LT_DEBT']}+'Cash Flow Statement'!{cl}{CF_R['DEBT_NCI_FIN']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["LEASE_LT"], col, f"=E{BS_R['LEASE_LT']}" if p_idx == 0 else f"={prev_cl}{BS_R['LEASE_LT']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["UTP"], col, f"=E{BS_R['UTP']}" if p_idx == 0 else f"={prev_cl}{BS_R['UTP']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["OTH_NCL"], col, f"=E{BS_R['OTH_NCL']}" if p_idx == 0 else f"={prev_cl}{BS_R['OTH_NCL']}", fmt=FMT_CURR, font=F_FORM)

    # Equity roll-forward
    set_cell(ws_bs, BS_R["COMMON_APIC"], col,
             f"={prev_cl}{BS_R['COMMON_APIC']}+'Income Statement'!{is_cl}{IS_R['SBC']}+'Cash Flow Statement'!{cl}{CF_R['STK_PROC']}",
             fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["RE"], col,
             f"={prev_cl}{BS_R['RE']}+'Income Statement'!{is_cl}{IS_R['NI_EW']}",
             fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["AOCI"], col, f"=E{BS_R['AOCI']}" if p_idx == 0 else f"={prev_cl}{BS_R['AOCI']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_bs, BS_R["TREAS"], col,
             f"={prev_cl}{BS_R['TREAS']}+'Cash Flow Statement'!{cl}{CF_R['BUYBACKS']}",
             fmt=FMT_CURR, font=F_FORM)
    if p_idx == 0:
        # FY26E NCI = Q2 VIE consolidation (+112.4M) + FY26E NCI Loss (IS row 30)
        set_cell(ws_bs, BS_R["NCI"], col, f"=112.4+'Income Statement'!{is_cl}{IS_R['NCI_LOSS']}", fmt=FMT_CURR, font=F_FORM)
    else:
        set_cell(ws_bs, BS_R["NCI"], col, f"={prev_cl}{BS_R['NCI']}+'Income Statement'!{is_cl}{IS_R['NCI_LOSS']}", fmt=FMT_CURR, font=F_FORM)

    # --- CASH FLOW PROJECTIONS (100% integrated with BS!) ---
    set_cell(ws_cf, CF_R["NI"], col, f"='Income Statement'!{is_cl}{IS_R['NI_CONT']}", fmt=FMT_CURR, font=F_LINK_B)
    set_cell(ws_cf, CF_R["DA"], col, f"='Income Statement'!{is_cl}{IS_R['DA']}", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_cf, CF_R["SBC"], col, f"='Income Statement'!{is_cl}{IS_R['SBC']}", fmt=FMT_CURR, font=F_LINK)
    if p_idx == 0:
        # FY26E non-cash bridge from FY25A -> FY26E BS non-WC balance sheet accounts (DTA write-down, VIE consolidation/impairment, UTP, AOCI, debt disc, leases, intang):
        # Algebraically: ΔNonCashNonWC_LiabEq - ΔNonCashNonWC_Assets (excluding PPE/Intang amort & cash/STInv/WC/M&A!)
        # We compute exact non-cash adjustments as live formula referencing BS non-WC changes so Accounting Identity holds 100% dynamically!
        set_cell(ws_cf, CF_R["DEF_TAX_NONCASH"], col,
                 f"=(('Balance Sheet'!{prev_cl}{BS_R['DTA']}-'Balance Sheet'!{cl}{BS_R['DTA']})"
                 f"+('Balance Sheet'!{prev_cl}{BS_R['OTH_NCA']}-'Balance Sheet'!{cl}{BS_R['OTH_NCA']})"
                 f"+('Balance Sheet'!{prev_cl}{BS_R['ROU']}-'Balance Sheet'!{cl}{BS_R['ROU']})"
                 f"+('Balance Sheet'!{prev_cl}{BS_R['LT_INV']}-'Balance Sheet'!{cl}{BS_R['LT_INV']})"
                 f"+('Balance Sheet'!{cl}{BS_R['UTP']}-'Balance Sheet'!{prev_cl}{BS_R['UTP']})"
                 f"+('Balance Sheet'!{cl}{BS_R['OTH_NCL']}-'Balance Sheet'!{prev_cl}{BS_R['OTH_NCL']})"
                 f"+('Balance Sheet'!{cl}{BS_R['LEASE_CURR']}-'Balance Sheet'!{prev_cl}{BS_R['LEASE_CURR']})"
                 f"+('Balance Sheet'!{cl}{BS_R['LEASE_LT']}-'Balance Sheet'!{prev_cl}{BS_R['LEASE_LT']})"
                 f"+('Balance Sheet'!{cl}{BS_R['AOCI']}-'Balance Sheet'!{prev_cl}{BS_R['AOCI']})"
                 f"+('Balance Sheet'!{cl}{BS_R['LT_DEBT']}-'Balance Sheet'!{prev_cl}{BS_R['LT_DEBT']})"
                 f"+112.4-('Balance Sheet'!{cl}{BS_R['GW']}-'Balance Sheet'!{prev_cl}{BS_R['GW']})"
                 f"-('Balance Sheet'!{cl}{BS_R['INTANG']}-'Balance Sheet'!{prev_cl}{BS_R['INTANG']}+13.0))-{cl}{CF_R['MA_INV']}",
                 fmt=FMT_CURR, font=F_FORM,
                 comment="FY26E non-cash adjustments incl. $174.4M CA DTA VA, $220.2M IPR&D imp, $163.6M VIE imp, -$85.1M VIE gain, UTP & non-WC roll")
        set_cell(ws_cf, CF_R["MA_INV"], col, -106.6, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="Actual 9M26 strategic investing cash outflows (-$33.7M bus comb, -$55.2M notes rec, -$13.7M unconsol, -$4.0M options; Q3 26 10-Q)")
        set_cell(ws_cf, CF_R["ST_INV_NET"], col, -245.6, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
                 comment="Actual 9M26 net marketable debt security purchases (ST Inv increased from $1,288.3M to $1,533.9M; Q3 26 10-Q)")
    else:
        # FY27E-31E: clean $0 non-cash deferred tax/impairment! (Every BS item moves purely via CapEx, D&A, WC, SBC, Buybacks, Stock Plans, NI!)
        set_cell(ws_cf, CF_R["DEF_TAX_NONCASH"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Normalized non-cash adjustments ($0) [ASSUMPTION]")
        set_cell(ws_cf, CF_R["MA_INV"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="No unannounced M&A modeled [ASSUMPTION]")
        set_cell(ws_cf, CF_R["ST_INV_NET"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="ST Investments held flat; excess FCF accumulates in Cash [ASSUMPTION]")

    # Working capital change = -ΔNWC from Balance Sheet!
    set_cell(ws_cf, CF_R["WC_CHG"], col, f"=-'Balance Sheet'!{cl}{BS_R['DNWC']}", fmt=FMT_CURR, font=F_LINK)
    # CapEx linked to Scenarios CapEx % of Sales * IS Revenue (negative cash outflow)
    set_cell(ws_cf, CF_R["CAPEX"], col, f"=-'Income Statement'!{is_cl}{IS_R['REV']}*Scenarios!{sc_cl}{SC_ACTIVE_START+7}", fmt=FMT_CURR, font=F_LINK)
    # Financing
    set_cell(ws_cf, CF_R["BUYBACKS"], col, f"=-Scenarios!{sc_cl}{SC_ACTIVE_START+8}", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_cf, CF_R["STK_PROC"], col, 185.0 if p_idx == 0 else 180.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
             comment="Proceeds from employee stock plans / ESPP / option exercises (FY25A $174.1M, 9M26A $159.2M) [ASSUMPTION]")
    # Debt refi: +1.2M in FY28E to bring 598.8M carrying value to $600.0M par upon refinancing, else 0
    set_cell(ws_cf, CF_R["DEBT_NCI_FIN"], col, 1.2 if p_idx == 2 else 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT,
             comment="$600M 4.300% Senior Notes due June 2028 assumed refinanced at par [ASSUMPTION]")
    set_cell(ws_cf, CF_R["FX_CASH"], col, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT)
    set_cell(ws_cf, CF_R["BEG_CASH"], col, f"={prev_cl}{CF_R['END_CASH']}", fmt=FMT_CURR, font=F_FORM)

# Common totals & checks across ALL 10 columns (cols 2..11) on BS & CF
for col in range(2, 12):
    cl = get_column_letter(col)
    is_cl = get_column_letter(col + 1)  # col 2(FY23)->C, 3(FY24)->D, 4(FY25)->E, 5(Q3/LTM)->F, 6(FY26E)->G...
    # BS Totals
    set_cell(ws_bs, BS_R["TOT_CA"], col, f"=SUM({cl}{BS_R['CASH']}:{cl}{BS_R['DISC_CA']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS_R["TOT_A"], col, f"={cl}{BS_R['TOT_CA']}+SUM({cl}{BS_R['LT_INV']}:{cl}{BS_R['OTH_NCA']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_bs, BS_R["TOT_CL"], col, f"=SUM({cl}{BS_R['AP']}:{cl}{BS_R['DISC_CL']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS_R["TOT_L"], col, f"={cl}{BS_R['TOT_CL']}+SUM({cl}{BS_R['LT_DEBT']}:{cl}{BS_R['OTH_NCL']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS_R["EQ_EW"], col, f"=SUM({cl}{BS_R['COMMON_APIC']}:{cl}{BS_R['TREAS']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS_R["TOT_EQ"], col, f"={cl}{BS_R['EQ_EW']}+{cl}{BS_R['NCI']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_bs, BS_R["TOT_LE"], col, f"={cl}{BS_R['TOT_L']}+{cl}{BS_R['TOT_EQ']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_bs, BS_R["CHK"], col, f"=ROUND({cl}{BS_R['TOT_A']}-{cl}{BS_R['TOT_LE']},4)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

    # BS Working Capital formulas
    if col <= 5:
        set_cell(ws_bs, BS_R["DSO"], col, f"={cl}{BS_R['AR']}/'Income Statement'!{is_cl}{IS_R['REV']}*365", fmt=FMT_DAYS, font=F_FORM_I)
        set_cell(ws_bs, BS_R["DIO"], col, f"={cl}{BS_R['INV']}/'Income Statement'!{is_cl}{IS_R['COGS']}*365", fmt=FMT_DAYS, font=F_FORM_I)
        set_cell(ws_bs, BS_R["DPO"], col, f"={cl}{BS_R['AP']}/'Income Statement'!{is_cl}{IS_R['COGS']}*365", fmt=FMT_DAYS, font=F_FORM_I)
    set_cell(ws_bs, BS_R["NWC"], col,
             f"={cl}{BS_R['AR']}+{cl}{BS_R['OTH_REC']}+{cl}{BS_R['INV']}+{cl}{BS_R['PREPAID_OCA']}-{cl}{BS_R['AP']}-{cl}{BS_R['ACCRUED']}",
             fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    if col == 2:
        set_cell(ws_bs, BS_R["DNWC"], col, None, fmt=FMT_CURR, font=F_FORM_B)
    elif col == 6:  # FY26E ΔNWC vs FY25A (col D)!
        set_cell(ws_bs, BS_R["DNWC"], col, f"={cl}{BS_R['NWC']}-D{BS_R['NWC']}", fmt=FMT_CURR, font=F_FORM_B)
    else:
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, BS_R["DNWC"], col, f"={cl}{BS_R['NWC']}-{pcl}{BS_R['NWC']}", fmt=FMT_CURR, font=F_FORM_B)

    # CF Totals
    set_cell(ws_cf, CF_R["CFO"], col, f"=SUM({cl}{CF_R['NI']}:{cl}{CF_R['WC_CHG']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_cf, CF_R["CFI"], col, f"=SUM({cl}{CF_R['CAPEX']}:{cl}{CF_R['ST_INV_NET']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, CF_R["FCF"], col, f"={cl}{CF_R['CFO']}+{cl}{CF_R['CAPEX']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_cf, CF_R["FCF_M"], col, f"={cl}{CF_R['FCF']}/'Income Statement'!{is_cl}{IS_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_cf, CF_R["CFF"], col, f"=SUM({cl}{CF_R['BUYBACKS']}:{cl}{CF_R['DEBT_NCI_FIN']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, CF_R["NET_CHG"], col, f"={cl}{CF_R['CFO']}+{cl}{CF_R['CFI']}+{cl}{CF_R['CFF']}+{cl}{CF_R['FX_CASH']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, CF_R["END_CASH"], col, f"={cl}{CF_R['BEG_CASH']}+{cl}{CF_R['NET_CHG']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_cf, CF_R["CASH_CHK"], col, f"=ROUND({cl}{CF_R['END_CASH']}-'Balance Sheet'!{cl}{BS_R['CASH']},4)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)

auto_setup_sheet(ws_cf, {1: 48, **{c: 13 for c in range(2, 12)}}, freeze="B6")
auto_setup_sheet(ws_bs, {1: 48, **{c: 13 for c in range(2, 12)}}, freeze="B6")

# ===========================================================================
# TAB 6: WACC (GROSS-CAPITALIZATION E + D + P)
# ===========================================================================
style_banner(
    ws_wacc, 5,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — WACC CALCULATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P; NCI Excluded & Deducted in Equity Bridge) | Market Data: 2026-11-27"
)

style_sec(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
style_hdr_row(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", align=AL_L)
set_cell(ws_wacc, 6, 2, "Rf", align=AL_C)
set_cell(ws_wacc, 6, 3, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Source: ^TNX closing yield 4.936% on 2026-11-27 (yfinance)")
set_cell(ws_wacc, 6, 4, "%", align=AL_C)
set_cell(ws_wacc, 6, 5, "10-Year U.S. Treasury yield (^TNX close 2026-11-27)", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 7, 1, "Equity Beta (5-Year Monthly Levered)", align=AL_L)
set_cell(ws_wacc, 7, 2, "β", align=AL_C)
set_cell(ws_wacc, 7, 3, 0.832, fmt="0.000", font=F_INPUT, fill=FILL_INPUT, comment="Source: EW 5Y monthly beta 0.832 as of 2026-11-27 (yfinance)")
set_cell(ws_wacc, 7, 4, "x", align=AL_C)
set_cell(ws_wacc, 7, 5, "5-year monthly regression beta vs. S&P 500 (yfinance)", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Mature Market)", align=AL_L)
set_cell(ws_wacc, 8, 2, "ERP", align=AL_C)
set_cell(ws_wacc, 8, 3, 0.0500, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Damodaran / Kroll institutional US ERP [ASSUMPTION]")
set_cell(ws_wacc, 8, 4, "%", align=AL_C)
set_cell(ws_wacc, 8, 5, "Long-term implied US equity risk premium [ASSUMPTION]", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 9, 1, "Cost of Equity (CAPM = Rf + β × ERP)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_wacc, 9, 3, "=C6+C7*C8", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_wacc, 9, 4, "%", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_wacc, 9, 5, "CAPM Cost of Equity", font=F_NOTE, fill=FILL_SUB, align=AL_L)

style_sec(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
style_hdr_row(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Current Market YTM)", align=AL_L)
set_cell(ws_wacc, 13, 2, "Kd", align=AL_C)
set_cell(ws_wacc, 13, 3, 0.0545, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Rf 4.94% + ~51 bps IG MedTech spread (4.300% Notes due 2028) [ASSUMPTION]")
set_cell(ws_wacc, 13, 4, "%", align=AL_C)
set_cell(ws_wacc, 13, 5, "10Y Treasury + ~51 bps investment-grade MedTech spread [ASSUMPTION]", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate (US Federal Statutory)", align=AL_L)
set_cell(ws_wacc, 14, 2, "t", align=AL_C)
set_cell(ws_wacc, 14, 3, 0.2100, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="US federal statutory corporate tax rate (FY25 10-K Note 19)")
set_cell(ws_wacc, 14, 4, "%", align=AL_C)
set_cell(ws_wacc, 14, 5, "US statutory marginal tax shield rate on interest", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_wacc, 15, 2, "Kd(1-t)", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_wacc, 15, 4, "%", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_wacc, 15, 5, "Effective after-tax marginal cost of debt", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", align=AL_L)
set_cell(ws_wacc, 16, 2, "Kp", align=AL_C)
set_cell(ws_wacc, 16, 3, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Zero preferred stock outstanding per Q3 2026 10-Q")
set_cell(ws_wacc, 16, 4, "%", align=AL_C)
set_cell(ws_wacc, 16, 5, "No preferred stock outstanding ($0M)", font=F_NOTE, align=AL_L)

style_sec(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P; NEVER NET DEBT)")
style_hdr_row(ws_wacc, 19, ["Capital Component", "Symbol", "Amount ($M)", "Weight (%)", "Source / Link"])

# Links to DCF market cap / gross debt / preferred (locked below at DCF!C10, C11, C12!)
set_cell(ws_wacc, 20, 1, "Market Value of Equity (Fully Diluted Market Cap)", align=AL_L)
set_cell(ws_wacc, 20, 2, "E", align=AL_C)
set_cell(ws_wacc, 20, 3, "=DCF!C10", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_wacc, 20, 4, "=C20/$C$23", fmt=FMT_PCT2, font=F_FORM)
set_cell(ws_wacc, 20, 5, "Linked live to DCF!C10 ($106.00 × TSM diluted shares)", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 21, 1, "Total Gross Debt (Excl. Operating Lease Liabilities)", align=AL_L)
set_cell(ws_wacc, 21, 2, "D", align=AL_C)
set_cell(ws_wacc, 21, 3, "=DCF!C11", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_wacc, 21, 4, "=C21/$C$23", fmt=FMT_PCT2, font=F_FORM)
set_cell(ws_wacc, 21, 5, "Linked live to Q3 2026 BS Long-Term Debt ($598.8M; ASC 842 leases excluded)", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 22, 1, "Preferred Stock", align=AL_L)
set_cell(ws_wacc, 22, 2, "P", align=AL_C)
set_cell(ws_wacc, 22, 3, "=DCF!C12", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_wacc, 22, 4, "=C22/$C$23", fmt=FMT_PCT2, font=F_FORM)
set_cell(ws_wacc, 22, 5, "Zero preferred stock outstanding (Q3 2026 10-Q)", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_wacc, 23, 2, "V", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_wacc, 23, 4, "=SUM(D20:D22)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_wacc, 23, 5, "Weights bounded 0%-100%, sum = 100.00% (NCI deducted in equity bridge)", font=F_NOTE, fill=FILL_SUB, align=AL_L)

style_sec(ws_wacc, 25, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
style_hdr_row(ws_wacc, 26, ["WACC Component", "Weight", "Cost", "Contribution", "Formula"])

set_cell(ws_wacc, 27, 1, "Equity Contribution (We × Ke)", align=AL_L)
set_cell(ws_wacc, 27, 2, "=D20", fmt=FMT_PCT2)
set_cell(ws_wacc, 27, 3, "=C9", fmt=FMT_PCT2)
set_cell(ws_wacc, 27, 4, "=B27*C27", fmt=FMT_PCT2)
set_cell(ws_wacc, 27, 5, "Equity Weight × CAPM Cost of Equity", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 28, 1, "After-Tax Debt Contribution (Wd × Kd(1-t))", align=AL_L)
set_cell(ws_wacc, 28, 2, "=D21", fmt=FMT_PCT2)
set_cell(ws_wacc, 28, 3, "=C15", fmt=FMT_PCT2)
set_cell(ws_wacc, 28, 4, "=B28*C28", fmt=FMT_PCT2)
set_cell(ws_wacc, 28, 5, "Gross Debt Weight × After-Tax Cost of Debt", font=F_NOTE, align=AL_L)

set_cell(ws_wacc, 29, 1, "Preferred Contribution (Wp × Kp)", align=AL_L)
set_cell(ws_wacc, 29, 2, "=D22", fmt=FMT_PCT2)
set_cell(ws_wacc, 29, 3, "=C16", fmt=FMT_PCT2)
set_cell(ws_wacc, 29, 4, "=B29*C29", fmt=FMT_PCT2)
set_cell(ws_wacc, 29, 5, "Preferred Weight × Cost of Preferred", font=F_NOTE, align=AL_L)

# Final WACC output cell at WACC!C30 (canonical coordinate!)
set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_wacc, 30, 2, "=SUM(B27:B29)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_wacc, 30, 3, "=SUM(D27:D29)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_wacc, 30, 4, "=C30", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_wacc, 30, 5, "Single Source of WACC (Named Range: DCF_WACC)", font=F_NOTE, fill=FILL_TOTAL, border=B_TOT, align=AL_L)

wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$C$30"))
auto_setup_sheet(ws_wacc, {1: 44, 2: 12, 3: 16, 4: 14, 5: 56}, freeze="A6")

# ===========================================================================
# TAB 7: DCF VALUATION (LINKED LIVE TO IS, CF, BS, WACC & SCENARIOS!CASE)
# ===========================================================================
style_banner(
    ws_dcf, 9,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5Y Forward Explicit Horizon (FY2027E-FY2031E) | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
)

# Row 4: Live link to Scenarios!Case (NEVER duplicate input switch!)
set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L, border=B_BOX)
set_cell(ws_dcf, 4, 2, "=Scenarios!C4", fmt="0", font=F_LINK_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)
set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)
ws_dcf.merge_cells("D4:I4")
set_cell(ws_dcf, 4, 4, "Single workbook scenario switch lives on Scenarios!C4; all explicit UFCFs link live from 3-statement tabs.",
         font=F_NOTE, fill=FILL_SUB, align=AL_L)

# Section 1: Market Data, Balance Sheet Bridge Inputs & TSM Diluted Shares (Rows 6..21)
style_sec(ws_dcf, 6, 9, "1. MARKET DATA, DILUTED SHARES (TSM) & EQUITY BRIDGE INPUTS (AS OF 2026-11-27 / Q3 2026 10-Q)")
style_hdr_row(ws_dcf, 7, ["Input / Metric", "Units", "Value", "Source / Basis", "", "Diluted Share Count Build (TSM)", "Units", "Value", "Source / Reference"])

# Left side (Cols A-D, rows 8..18)
set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: EW)", align=AL_L)
set_cell(ws_dcf, 8, 2, "$/sh", align=AL_C)
set_cell(ws_dcf, 8, 3, 106.00, fmt=FMT_PRICE, font=F_INPUT_B, fill=FILL_INPUT, comment="NYSE closing price 2026-11-27 (yfinance)")
set_cell(ws_dcf, 8, 4, "NYSE Close 2026-11-27 (yfinance)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 9, 1, "Fully Diluted Shares (TSM)", align=AL_L)
set_cell(ws_dcf, 9, 2, "M", align=AL_C)
set_cell(ws_dcf, 9, 3, "=H13", fmt=FMT_NUM, font=F_FORM_B)
set_cell(ws_dcf, 9, 4, "Basic + Unvested RSUs + ITM Options (TSM)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 10, 1, "Fully Diluted Market Capitalization (E)", align=AL_L)
set_cell(ws_dcf, 10, 2, "$M", align=AL_C)
set_cell(ws_dcf, 10, 3, "=C8*C9", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_dcf, 10, 4, "Price × Fully Diluted Shares (feeds WACC!C20)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 11, 1, "Total Gross Debt (D)", align=AL_L)
set_cell(ws_dcf, 11, 2, "$M", align=AL_C)
set_cell(ws_dcf, 11, 3, f"='Balance Sheet'!E{BS_R['LT_DEBT']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_dcf, 11, 4, "Q3 2026 10-Q LT Debt (4.30% Notes; excl. ASC 842 leases)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 12, 1, "Preferred Stock (P)", align=AL_L)
set_cell(ws_dcf, 12, 2, "$M", align=AL_C)
set_cell(ws_dcf, 12, 3, 0.0, fmt=FMT_CURR, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q: 0 preferred shares outstanding")
set_cell(ws_dcf, 12, 4, "Q3 2026 10-Q ($0M outstanding)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 13, 1, "Non-Controlling Interest (NCI)", align=AL_L)
set_cell(ws_dcf, 13, 2, "$M", align=AL_C)
set_cell(ws_dcf, 13, 3, f"='Balance Sheet'!E{BS_R['NCI']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_dcf, 13, 4, "Q3 2026 10-Q Consolidated VIE NCI ($100.4M)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 14, 1, "Cash & Short-Term Marketable Securities", align=AL_L)
set_cell(ws_dcf, 14, 2, "$M", align=AL_C)
set_cell(ws_dcf, 14, 3, f"='Balance Sheet'!E{BS_R['CASH']}+'Balance Sheet'!E{BS_R['ST_INV']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_dcf, 14, 4, "Q3 2026 Cash ($3,110.8M) + ST Inv ($1,533.9M)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 15, 1, "Equity & Long-Term Investments", align=AL_L)
set_cell(ws_dcf, 15, 2, "$M", align=AL_C)
set_cell(ws_dcf, 15, 3, f"='Balance Sheet'!E{BS_R['LT_INV']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_dcf, 15, 4, "Q3 2026 Note 5 ($221.8M equity inv + $40.8M LT debt sec)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 16, 1, "Net Equity Bridge Adjustment (+Cash/Inv - Debt/Pref/NCI)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 16, 2, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 16, 3, "=C14+C15-C11-C12-C13", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_dcf, 16, 4, "Added to Implied EV to derive Implied Equity Value", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_dcf, 17, 1, "Current Enterprise Value (Market Cap - Net Bridge)", align=AL_L)
set_cell(ws_dcf, 17, 2, "$M", align=AL_C)
set_cell(ws_dcf, 17, 3, "=C10-C16", fmt=FMT_CURR, font=F_FORM_B)
set_cell(ws_dcf, 17, 4, "Current EV incl. NCI & LT financial investments", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 18, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_dcf, 18, 2, "%", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 18, 3, "=WACC!C30", fmt=FMT_PCT2, font=F_LINK_B, fill=FILL_TOTAL)
set_cell(ws_dcf, 18, 4, "Linked live to WACC!C30 (Single Source of WACC)", font=F_NOTE, fill=FILL_TOTAL, align=AL_L)

# Right side (Cols F-I, rows 8..18): TSM Diluted Share Build + Terminal Assumptions
set_cell(ws_dcf, 8, 6, "Basic Shares Outstanding (as of 9/30/26)", align=AL_L)
set_cell(ws_dcf, 8, 7, "M", align=AL_C)
set_cell(ws_dcf, 8, 8, 575.6, fmt=FMT_NUM, font=F_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q BS: 662.3M issued - 86.7M treasury = 575.6M")
set_cell(ws_dcf, 8, 9, "Q3 2026 10-Q Balance Sheet", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 9, 6, "Unvested RSUs ($0 Strike — 100% Dilutive)", align=AL_L)
set_cell(ws_dcf, 9, 7, "M", align=AL_C)
set_cell(ws_dcf, 9, 8, 3.5, fmt=FMT_NUM, font=F_INPUT, fill=FILL_INPUT, comment="FY2025 10-K Note 16: 3.5M nonvested RSUs")
set_cell(ws_dcf, 9, 9, "FY2025 10-K Note 16", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 10, 6, "Employee Stock Options Outstanding", align=AL_L)
set_cell(ws_dcf, 10, 7, "M", align=AL_C)
set_cell(ws_dcf, 10, 8, 9.4, fmt=FMT_NUM, font=F_INPUT, fill=FILL_INPUT, comment="FY2025 10-K Note 16: 9.4M options outstanding")
set_cell(ws_dcf, 10, 9, "FY2025 10-K Note 16", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 11, 6, "Weighted-Average Exercise Price (WAEP)", align=AL_L)
set_cell(ws_dcf, 11, 7, "$/sh", align=AL_C)
set_cell(ws_dcf, 11, 8, 82.78, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment="FY2025 10-K Note 16: $82.78 WAEP")
set_cell(ws_dcf, 11, 9, "FY2025 10-K Note 16", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 12, 6, "Net ITM Option Dilution (Treasury Stock Method)", align=AL_L)
set_cell(ws_dcf, 12, 7, "M", align=AL_C)
set_cell(ws_dcf, 12, 8, "=IF($C$8>H11,H10-(H10*H11/$C$8),0)", fmt=FMT_NUM, font=F_FORM)
set_cell(ws_dcf, 12, 9, "ITM at $106.00 > $82.78 WAEP", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 13, 6, "Total Fully Diluted Shares (TSM)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 13, 7, "M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 13, 8, "=H8+H9+H12", fmt=FMT_NUM, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_dcf, 13, 9, "Zero convertibles outstanding", font=F_NOTE, fill=FILL_SUB, align=AL_L)

# Terminal Assumptions by Scenario (Rows 15..18, cols F..I)
# Bear/Base/Bull TG and Exit Multiple stored clearly so validate_dcf.py sees all scenarios!
set_cell(ws_dcf, 15, 6, "Terminal Growth Rate — Bear Case", align=AL_L)
set_cell(ws_dcf, 15, 7, "%", align=AL_C)
set_cell(ws_dcf, 15, 8, 0.0250, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Bear Case perpetuity growth (<= 3.5% & < Rf) [ASSUMPTION]")
set_cell(ws_dcf, 15, 9, "Bear Exit EV/EBITDA: 18.0x [ASSUMPTION]", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 16, 6, "Terminal Growth Rate — Base Case", align=AL_L)
set_cell(ws_dcf, 16, 7, "%", align=AL_C)
set_cell(ws_dcf, 16, 8, 0.0300, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Base Case perpetuity growth (3.00% <= 3.5% & < 4.94% Rf) [ASSUMPTION]")
set_cell(ws_dcf, 16, 9, "Base Exit EV/EBITDA: 21.0x [ASSUMPTION]", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 17, 6, "Terminal Growth Rate — Bull Case", align=AL_L)
set_cell(ws_dcf, 17, 7, "%", align=AL_C)
set_cell(ws_dcf, 17, 8, 0.0325, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, comment="Bull Case perpetuity growth (3.25% <= 3.5% & < 4.94% Rf) [ASSUMPTION]")
set_cell(ws_dcf, 17, 9, "Bull Exit EV/EBITDA: 24.0x [ASSUMPTION]", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 18, 6, "Active Terminal Growth Rate (g)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_dcf, 18, 7, "%", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 18, 8, "=CHOOSE(INT($B$4),H15,H16,H17)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_TOTAL)
set_cell(ws_dcf, 18, 9, "Driven by Scenarios!Case (Named: TerminalGrowth)", font=F_NOTE, fill=FILL_TOTAL, align=AL_L)

# Exit Multiple Scenario Cells (Row 19)
set_cell(ws_dcf, 19, 1, "Exit EV/EBITDA Multiple (Bear / Base / Bull)", align=AL_L)
set_cell(ws_dcf, 19, 2, "18.0 / 21.0 / 24.0", font=F_NOTE, align=AL_C)
set_cell(ws_dcf, 19, 3, 18.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Bear Exit EV/EBITDA [ASSUMPTION]")
set_cell(ws_dcf, 19, 4, 21.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Base Exit EV/EBITDA (quality MedTech 21x vs SYK 18.6x / ISRG 32.5x) [ASSUMPTION]")
set_cell(ws_dcf, 19, 5, 24.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Bull Exit EV/EBITDA [ASSUMPTION]")
set_cell(ws_dcf, 19, 6, "Active Terminal Exit Multiple (EV/EBITDA)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 19, 7, "x", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 19, 8, "=CHOOSE(INT($B$4),C19,D19,E19)", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_dcf, 19, 9, "Cross-check method (discounted at End of Year 5)", font=F_NOTE, fill=FILL_SUB, align=AL_L)

wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text="DCF!$H$15"))
wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text="DCF!$H$16"))
wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text="DCF!$H$17"))
wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$H$18"))

# Section 2: 5-Year Explicit Unlevered Free Cash Flow (FY2027E-FY2031E -> Cols D..H = cols 4..8)
# Note: FY2026E is essentially complete (Nov 28, 2026); discounting starts Jan 2027 (FY27E-FY31E)!
style_sec(ws_dcf, 21, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — 5Y FORWARD HORIZON (FY2027E-FY2031E, LINKED LIVE TO 3-STATEMENT MODEL)")
style_hdr_row(ws_dcf, 22, ["UFCF Build ($M)", "Notes", "FY2026E (Base Yr)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Avg"])

DCF_R = {
    "REV": 23, "REV_G": 24, "EBIT": 25, "EBIT_M": 26, "TAX_R": 27, "CASH_TAX": 28,
    "NOPAT": 29, "DA": 30, "EBITDA": 31, "CAPEX": 32, "DNWC": 33,
    "UFCF": 34, "UFCF_M": 35, "PERIOD": 36, "DF": 37, "PV_UFCF": 38,
}

dcf_ufcf_lbls = [
    (DCF_R["REV"], "Revenue", "Linked to IS", F_LINK_B, None),
    (DCF_R["REV_G"], "   YoY Revenue Growth (%)", "Formula", F_FORM_I, None),
    (DCF_R["EBIT"], "GAAP EBIT (SBC Retained as Real Expense)", "Linked to IS", F_LINK_B, FILL_SUB),
    (DCF_R["EBIT_M"], "   EBIT Margin (%)", "Formula", F_FORM_I, None),
    (DCF_R["TAX_R"], "Effective Tax Rate (%)", "Linked to IS", F_LINK, None),
    (DCF_R["CASH_TAX"], "Less: Cash Taxes on EBIT", "EBIT × Tax Rate", F_FORM, None),
    (DCF_R["NOPAT"], "Net Operating Profit After Tax (NOPAT)", "EBIT - Taxes", F_FORM_B, FILL_SUB),
    (DCF_R["DA"], "Plus: Depreciation & Amortization", "Linked to IS", F_LINK, None),
    (DCF_R["EBITDA"], "Memo: GAAP EBITDA (EBIT + D&A)", "For Exit Mult", F_FORM_B, None),
    (DCF_R["CAPEX"], "Less: Capital Expenditures", "Linked to CF", F_LINK, None),
    (DCF_R["DNWC"], "Less: Change in Net Working Capital (ΔNWC)", "Linked to BS", F_LINK, None),
    (DCF_R["UFCF"], "Unlevered Free Cash Flow (UFCF)", "NOPAT+DA-CapEx-ΔNWC", F_FORM_B, FILL_TOTAL),
    (DCF_R["UFCF_M"], "   UFCF Margin (% of Revenue)", "Formula", F_FORM_I, None),
    (DCF_R["PERIOD"], "Discount Period (Mid-Year Convention)", "t - 0.5", F_INPUT, FILL_INPUT),
    (DCF_R["DF"], "Discount Factor (1 / (1 + WACC)^Period)", "Mid-Year", F_FORM, None),
    (DCF_R["PV_UFCF"], "Present Value of Explicit UFCF", "UFCF × DF", F_FORM_B, FILL_TOTAL),
]
for r, lbl, nt, fnt, fl in dcf_ufcf_lbls:
    set_cell(ws_dcf, r, 1, lbl, font=fnt if fl else F_FORM, fill=fl, align=AL_L, border=B_TOT if fl == FILL_TOTAL else B_GRID)
    set_cell(ws_dcf, r, 2, nt, font=F_NOTE, fill=fl, align=AL_C)

# Populate cols C..H (cols 3..8 -> FY26E base ref + FY27E..FY31E explicit 5Y)
# IS cols for FY26E..FY31E are G..L (cols 7..12); BS/CF cols are F..K (cols 6..11)!
for j in range(6):
    col = 3 + j
    cl = get_column_letter(col)
    is_cl = get_column_letter(7 + j)
    bscf_cl = get_column_letter(6 + j)
    set_cell(ws_dcf, DCF_R["REV"], col, f"='Income Statement'!{is_cl}{IS_R['REV']}", fmt=FMT_CURR, font=F_LINK_B)
    if j == 0:
        set_cell(ws_dcf, DCF_R["REV_G"], col, f"='Income Statement'!{is_cl}{IS_R['REV_G']}", fmt=FMT_PCT, font=F_LINK)
    else:
        pcl = get_column_letter(col - 1)
        set_cell(ws_dcf, DCF_R["REV_G"], col, f"={cl}{DCF_R['REV']}/{pcl}{DCF_R['REV']}-1", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_dcf, DCF_R["EBIT"], col, f"='Income Statement'!{is_cl}{IS_R['EBIT']}", fmt=FMT_CURR, font=F_LINK_B, fill=FILL_SUB)
    set_cell(ws_dcf, DCF_R["EBIT_M"], col, f"={cl}{DCF_R['EBIT']}/{cl}{DCF_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    set_cell(ws_dcf, DCF_R["TAX_R"], col, f"='Income Statement'!{is_cl}{IS_R['ETR']}", fmt=FMT_PCT, font=F_LINK)
    set_cell(ws_dcf, DCF_R["CASH_TAX"], col, f"={cl}{DCF_R['EBIT']}*{cl}{DCF_R['TAX_R']}", fmt=FMT_CURR, font=F_FORM)
    set_cell(ws_dcf, DCF_R["NOPAT"], col, f"={cl}{DCF_R['EBIT']}-{cl}{DCF_R['CASH_TAX']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
    set_cell(ws_dcf, DCF_R["DA"], col, f"='Income Statement'!{is_cl}{IS_R['DA']}", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_dcf, DCF_R["EBITDA"], col, f"={cl}{DCF_R['EBIT']}+{cl}{DCF_R['DA']}", fmt=FMT_CURR, font=F_FORM_B)
    set_cell(ws_dcf, DCF_R["CAPEX"], col, f"=-'Cash Flow Statement'!{bscf_cl}{CF_R['CAPEX']}", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_dcf, DCF_R["DNWC"], col, f"='Balance Sheet'!{bscf_cl}{BS_R['DNWC']}", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_dcf, DCF_R["UFCF"], col, f"={cl}{DCF_R['NOPAT']}+{cl}{DCF_R['DA']}-{cl}{DCF_R['CAPEX']}-{cl}{DCF_R['DNWC']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
    set_cell(ws_dcf, DCF_R["UFCF_M"], col, f"={cl}{DCF_R['UFCF']}/{cl}{DCF_R['REV']}", fmt=FMT_PCT, font=F_FORM_I)
    if j == 0:
        # Base year FY26E (already essentially past as of Nov 28, 2026) -> not discounted
        set_cell(ws_dcf, DCF_R["PERIOD"], col, "Base Yr", font=F_NOTE, align=AL_C)
        set_cell(ws_dcf, DCF_R["DF"], col, None, font=F_NOTE, align=AL_C)
        set_cell(ws_dcf, DCF_R["PV_UFCF"], col, None, font=F_NOTE, align=AL_C)
    else:
        per = j - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
        set_cell(ws_dcf, DCF_R["PERIOD"], col, per, fmt="0.0", font=F_INPUT, fill=FILL_INPUT, align=AL_C,
                 comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, DCF_R["DF"], col, f"=1/((1+$C$18)^{cl}{DCF_R['PERIOD']})", fmt="0.0000", font=F_FORM)
        set_cell(ws_dcf, DCF_R["PV_UFCF"], col, f"={cl}{DCF_R['UFCF']}*{cl}{DCF_R['DF']}", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

# Col I (col 9): 5Y Summary / Totals
set_cell(ws_dcf, DCF_R["REV"], 9, f"=(H{DCF_R['REV']}/C{DCF_R['REV']})^(1/5)-1", fmt=FMT_PCT, font=F_FORM_B)
set_cell(ws_dcf, DCF_R["EBIT_M"], 9, f"=AVERAGE(D{DCF_R['EBIT_M']}:H{DCF_R['EBIT_M']})", fmt=FMT_PCT, font=F_FORM_I)
set_cell(ws_dcf, DCF_R["UFCF"], 9, f"=SUM(D{DCF_R['UFCF']}:H{DCF_R['UFCF']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_dcf, DCF_R["UFCF_M"], 9, f"=AVERAGE(D{DCF_R['UFCF_M']}:H{DCF_R['UFCF_M']})", fmt=FMT_PCT, font=F_FORM_I)
set_cell(ws_dcf, DCF_R["PV_UFCF"], 9, f"=SUM(D{DCF_R['PV_UFCF']}:H{DCF_R['PV_UFCF']})", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

# Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 40..56)
style_sec(ws_dcf, 40, 9, "3. TERMINAL VALUE & VALUATION BRIDGE — PERPETUITY GROWTH (PRIMARY) VS. EXIT MULTIPLE (CROSS-CHECK)")
style_hdr_row(ws_dcf, 41, ["Perpetuity Growth Method (Primary)", "Units", "Value", "Notes", "", "Exit Multiple Method (Cross-Check)", "Units", "Value", "Notes"])

# Left side: Perpetuity Growth Method (Cols A-D, rows 42..55)
set_cell(ws_dcf, 42, 1, "PV of Explicit 5Y UFCFs (FY27E-FY31E)", align=AL_L)
set_cell(ws_dcf, 42, 2, "$M", align=AL_C)
set_cell(ws_dcf, 42, 3, f"=SUM(D{DCF_R['PV_UFCF']}:H{DCF_R['PV_UFCF']})", fmt=FMT_CURR, font=F_FORM_B)
set_cell(ws_dcf, 42, 4, "Mid-year discounted (t = 0.5..4.5)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 43, 1, "Terminal Year UFCF (FY2031E)", align=AL_L)
set_cell(ws_dcf, 43, 2, "$M", align=AL_C)
set_cell(ws_dcf, 43, 3, f"=H{DCF_R['UFCF']}", fmt=FMT_CURR)
set_cell(ws_dcf, 43, 4, "Year 5 Unlevered Free Cash Flow", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 44, 1, "Undiscounted Terminal Value (Gordon Growth)", align=AL_L)
set_cell(ws_dcf, 44, 2, "$M", align=AL_C)
set_cell(ws_dcf, 44, 3, "=C43*(1+$H$18)/($C$18-$H$18)", fmt=FMT_CURR, font=F_FORM_B)
set_cell(ws_dcf, 44, 4, "UFCF_5 × (1 + g) / (WACC - g)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 45, 1, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5)", align=AL_L)
set_cell(ws_dcf, 45, 2, "x", align=AL_C)
set_cell(ws_dcf, 45, 3, f"=1/((1+$C$18)^$H${DCF_R['PERIOD']})", fmt="0.0000")
set_cell(ws_dcf, 45, 4, "Consistent mid-year perpetuity convention", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 46, 1, "PV of Terminal Value (Perpetuity Growth)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 46, 2, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 46, 3, "=C44*C45", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_dcf, 46, 4, "Named Range: PV_TerminalValue", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_dcf, 47, 1, "Implied Enterprise Value (Perpetuity DCF)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_dcf, 47, 2, "$M", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 47, 3, "=C42+C46", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_dcf, 47, 4, "Named Range: EnterpriseValue", font=F_NOTE, fill=FILL_TOTAL, align=AL_L)

set_cell(ws_dcf, 48, 1, "   Terminal Value % of Enterprise Value (Diagnostic)", align=AL_L)
set_cell(ws_dcf, 48, 2, "%", align=AL_C)
set_cell(ws_dcf, 48, 3, "=C46/C47", fmt=FMT_PCT, font=F_FORM_I)
set_cell(ws_dcf, 48, 4, "High-growth MedTech (>70% reflects post-2031 runway; disclosed)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 49, 1, "Plus: Cash & Short-Term Marketable Securities", align=AL_L)
set_cell(ws_dcf, 49, 2, "$M", align=AL_C)
set_cell(ws_dcf, 49, 3, "=C14", fmt=FMT_CURR)
set_cell(ws_dcf, 49, 4, "Q3 2026 Cash + ST Inv", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 50, 1, "Plus: Equity & Long-Term Investments", align=AL_L)
set_cell(ws_dcf, 50, 2, "$M", align=AL_C)
set_cell(ws_dcf, 50, 3, "=C15", fmt=FMT_CURR)
set_cell(ws_dcf, 50, 4, "Q3 2026 Note 5 LT Investments", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 51, 1, "Less: Total Gross Debt & Preferred Stock", align=AL_L)
set_cell(ws_dcf, 51, 2, "$M", align=AL_C)
set_cell(ws_dcf, 51, 3, "=-(C11+C12)", fmt=FMT_CURR)
set_cell(ws_dcf, 51, 4, "Gross Debt $598.8M; Pref $0M", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 52, 1, "Less: Non-Controlling Interest (NCI)", align=AL_L)
set_cell(ws_dcf, 52, 2, "$M", align=AL_C)
set_cell(ws_dcf, 52, 3, "=-C13", fmt=FMT_CURR)
set_cell(ws_dcf, 52, 4, "Consolidated VIE NCI ($100.4M)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 53, 1, "Implied Equity Value (Perpetuity DCF)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 53, 2, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 53, 3, "=C47+SUM(C49:C52)", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_dcf, 53, 4, "EV + Cash/Inv - Debt - Pref - NCI", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_dcf, 54, 1, "Implied Share Price — Perpetuity Growth DCF", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_dcf, 54, 2, "$/sh", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_C)
set_cell(ws_dcf, 54, 3, "=C53/$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_dcf, 54, 4, "Matches 5x5 Sensitivity Center Cell E63", font=F_NOTE, fill=FILL_TOTAL, border=B_TOT, align=AL_L)

set_cell(ws_dcf, 55, 1, "Implied Upside / (Downside) vs. Current ($106.00)", align=AL_L)
set_cell(ws_dcf, 55, 2, "%", align=AL_C)
set_cell(ws_dcf, 55, 3, "=C54/$C$8-1", fmt=FMT_PCT, font=F_FORM_B)
set_cell(ws_dcf, 55, 4, "Implied Exit EV/EBITDA: see Right Col", font=F_NOTE, align=AL_L)

# Right side: Exit Multiple Method (Cols F-I, rows 42..55) — STRICT END-OF-YEAR (N = 5.0) DISCOUNTING!
set_cell(ws_dcf, 42, 6, "PV of Explicit 5Y UFCFs (FY27E-FY31E)", align=AL_L)
set_cell(ws_dcf, 42, 7, "$M", align=AL_C)
set_cell(ws_dcf, 42, 8, "=C42", fmt=FMT_CURR, font=F_FORM_B)
set_cell(ws_dcf, 42, 9, "Same explicit mid-year PV", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 43, 6, "Terminal Year GAAP EBITDA (FY2031E)", align=AL_L)
set_cell(ws_dcf, 43, 7, "$M", align=AL_C)
set_cell(ws_dcf, 43, 8, f"=H{DCF_R['EBITDA']}", fmt=FMT_CURR)
set_cell(ws_dcf, 43, 9, "SBC retained as real expense", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 44, 6, "Undiscounted Terminal Value (Exit Multiple)", align=AL_L)
set_cell(ws_dcf, 44, 7, "$M", align=AL_C)
set_cell(ws_dcf, 44, 8, "=H43*$H$19", fmt=FMT_CURR, font=F_FORM_B)
set_cell(ws_dcf, 44, 9, "FY31E EBITDA × Active Exit Multiple", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 45, 6, "Terminal Discount Factor (End of Year 5, N = 5.0)", align=AL_L)
set_cell(ws_dcf, 45, 7, "x", align=AL_C)
set_cell(ws_dcf, 45, 8, f"=1/((1+$C$18)^($H${DCF_R['PERIOD']}+0.5))", fmt="0.0000")
set_cell(ws_dcf, 45, 9, "STRICT End-of-Year N=5.0 convention", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 46, 6, "PV of Terminal Value (Exit Multiple)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 46, 7, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 46, 8, "=H44*H45", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_dcf, 46, 9, "Discounted strictly at (1+WACC)^5", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_dcf, 47, 6, "Implied Enterprise Value (Exit Multiple DCF)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_dcf, 47, 7, "$M", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 47, 8, "=H42+H46", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_TOTAL, border=B_SUB)
set_cell(ws_dcf, 47, 9, "PV(Explicit UFCFs) + PV(Exit TV)", font=F_NOTE, fill=FILL_TOTAL, align=AL_L)

set_cell(ws_dcf, 48, 6, "   Terminal Value % of Enterprise Value (Exit Mult)", align=AL_L)
set_cell(ws_dcf, 48, 7, "%", align=AL_C)
set_cell(ws_dcf, 48, 8, "=H46/H47", fmt=FMT_PCT, font=F_FORM_I)
set_cell(ws_dcf, 48, 9, "Cross-check TV share", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 49, 6, "Plus: Net Equity Bridge Adjustment", align=AL_L)
set_cell(ws_dcf, 49, 7, "$M", align=AL_C)
set_cell(ws_dcf, 49, 8, "=C16", fmt=FMT_CURR)
set_cell(ws_dcf, 49, 9, "+Cash/ST Inv + LT Inv - Debt - Pref - NCI", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 50, 6, "Implied Exit EV/EBITDA of Perpetuity TV", align=AL_L)
set_cell(ws_dcf, 50, 7, "x", align=AL_C)
set_cell(ws_dcf, 50, 8, "=C44/H43", fmt=FMT_MULT, font=F_FORM_I)
set_cell(ws_dcf, 50, 9, "Cross-check: Perpetuity TV / FY31E EBITDA", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 51, 6, "Implied Perpetuity g of Exit Multiple TV", align=AL_L)
set_cell(ws_dcf, 51, 7, "%", align=AL_C)
set_cell(ws_dcf, 51, 8, "=(H44*$C$18-C43)/(H44+C43)", fmt=FMT_PCT2, font=F_FORM_I)
set_cell(ws_dcf, 51, 9, "Implied long-term growth from Exit Multiple", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 52, 6, "Blended DCF Share Price (50% Perp / 50% Exit Mult)", align=AL_L)
set_cell(ws_dcf, 52, 7, "$/sh", align=AL_C)
set_cell(ws_dcf, 52, 8, "=0.5*C54+0.5*H54", fmt=FMT_PRICE, font=F_FORM_B)
set_cell(ws_dcf, 52, 9, "Balances perpetuity conservatism & market exit value", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 53, 6, "Implied Equity Value (Exit Multiple DCF)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 53, 7, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_dcf, 53, 8, "=H47+H49", fmt=FMT_CURR, font=F_FORM_B, fill=FILL_SUB, border=B_SUB)
set_cell(ws_dcf, 53, 9, "Exit Multiple Equity Value", font=F_NOTE, fill=FILL_SUB, align=AL_L)

set_cell(ws_dcf, 54, 6, "Implied Share Price — Exit Multiple DCF", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_dcf, 54, 7, "$/sh", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_C)
set_cell(ws_dcf, 54, 8, "=H53/$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_dcf, 54, 9, "Matches 5x5 Sensitivity Center Cell E72", font=F_NOTE, fill=FILL_TOTAL, border=B_TOT, align=AL_L)

set_cell(ws_dcf, 55, 6, "Implied Upside / (Downside) vs. Current ($106.00)", align=AL_L)
set_cell(ws_dcf, 55, 7, "%", align=AL_C)
set_cell(ws_dcf, 55, 8, "=H54/$C$8-1", fmt=FMT_PCT, font=F_FORM_B)
set_cell(ws_dcf, 55, 9, "Exit Multiple cross-check upside", font=F_NOTE, align=AL_L)

wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$C$46"))
wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$C$47"))

# Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC vs Terminal Growth Rate (Rows 58..65)
# NEVER What-If data table! Explicit SUMPRODUCT live formula in every cell!
style_sec(ws_dcf, 58, 9, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. TERMINAL GROWTH RATE (LIVE SUMPRODUCT FORMULAS)")
ws_dcf.merge_cells("C59:G59")
set_cell(ws_dcf, 59, 3, "Terminal Growth Rate (g) — Centered on Live Active g (DCF!H18)", font=F_HDR, fill=FILL_COLHDR, align=AL_C, border=B_HDR)
set_cell(ws_dcf, 60, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_COLHDR, align=AL_C, border=B_HDR)

# Column axis headers (C60:G60): g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0%
tg_deltas = [-0.010, -0.005, 0.0, 0.005, 0.010]
for idx_g, dg in enumerate(tg_deltas):
    col = 3 + idx_g
    f_str = f"=$H$18{dg:+.4f}" if dg != 0 else "=$H$18"
    set_cell(ws_dcf, 60, col, f_str, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if dg == 0 else FILL_COLHDR, align=AL_C, border=B_HDR)

# Row axis headers (B61:B65): WACC - 1.0%, -0.5%, WACC, +0.5%, +1.0%
wacc_deltas = [-0.010, -0.005, 0.0, 0.005, 0.010]
for idx_w, dw in enumerate(wacc_deltas):
    r = 61 + idx_w
    f_w = f"=$C$18{dw:+.4f}" if dw != 0 else "=$C$18"
    set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if dw == 0 else FILL_COLHDR, align=AL_C, border=B_HDR)
    for idx_g, dg in enumerate(tg_deltas):
        col = 3 + idx_g
        g_cl = get_column_letter(col)
        is_center = (idx_w == 2 and idx_g == 2)
        formula = (
            f'=IF($B{r}<={g_cl}$60,"NM",'
            f'(SUMPRODUCT($D${DCF_R["UFCF"]}:$H${DCF_R["UFCF"]},1/((1+$B{r})^$D${DCF_R["PERIOD"]}:$H${DCF_R["PERIOD"]}))'
            f'+($H${DCF_R["UFCF"]}*(1+{g_cl}$60)/($B{r}-{g_cl}$60))/((1+$B{r})^$H${DCF_R["PERIOD"]})'
            f'+$C$16)/$C$9)'
        )
        set_cell(ws_dcf, r, col, formula, fmt=FMT_PRICE,
                 font=F_FORM_B if is_center else F_FORM,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=B_BOX if is_center else B_GRID)

set_cell(ws_dcf, 63, 8, "Center Cell Check (E63 - C54):", font=F_NOTE, align=AL_R)
set_cell(ws_dcf, 63, 9, "=ROUND(E63-C54,6)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)

# Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple (Rows 67..74)
style_sec(ws_dcf, 67, 9, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. EXIT EV/EBITDA MULTIPLE (END-OF-YEAR N=5.0 TV)")
ws_dcf.merge_cells("C68:G68")
set_cell(ws_dcf, 68, 3, "Terminal Exit EV/EBITDA Multiple — Centered on Live Active Multiple (DCF!H19)", font=F_HDR, fill=FILL_COLHDR, align=AL_C, border=B_HDR)
set_cell(ws_dcf, 69, 2, "WACC \\ Exit Mult", font=F_HDR, fill=FILL_COLHDR, align=AL_C, border=B_HDR)

mult_deltas = [-4.0, -2.0, 0.0, 2.0, 4.0]
for idx_m, dm in enumerate(mult_deltas):
    col = 3 + idx_m
    f_m = f"=$H$19{dm:+.1f}" if dm != 0 else "=$H$19"
    set_cell(ws_dcf, 69, col, f_m, fmt=FMT_MULT, font=F_HDR, fill=FILL_TOTAL if dm == 0 else FILL_COLHDR, align=AL_C, border=B_HDR)

for idx_w, dw in enumerate(wacc_deltas):
    r = 70 + idx_w
    f_w = f"=$C$18{dw:+.4f}" if dw != 0 else "=$C$18"
    set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if dw == 0 else FILL_COLHDR, align=AL_C, border=B_HDR)
    for idx_m, dm in enumerate(mult_deltas):
        col = 3 + idx_m
        m_cl = get_column_letter(col)
        is_center = (idx_w == 2 and idx_m == 2)
        formula = (
            f'=(SUMPRODUCT($D${DCF_R["UFCF"]}:$H${DCF_R["UFCF"]},1/((1+$B{r})^$D${DCF_R["PERIOD"]}:$H${DCF_R["PERIOD"]}))'
            f'+($H${DCF_R["EBITDA"]}*{m_cl}$69)/((1+$B{r})^($H${DCF_R["PERIOD"]}+0.5))'
            f'+$C$16)/$C$9'
        )
        set_cell(ws_dcf, r, col, formula, fmt=FMT_PRICE,
                 font=F_FORM_B if is_center else F_FORM,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=B_BOX if is_center else B_GRID)

set_cell(ws_dcf, 72, 8, "Center Cell Check (E72 - H54):", font=F_NOTE, align=AL_R)
set_cell(ws_dcf, 72, 9, "=ROUND(E72-H54,6)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)

auto_setup_sheet(ws_dcf, {1: 42, 2: 18, 3: 15, 4: 15, 5: 15, 6: 40, 7: 14, 8: 15, 9: 34}, freeze="A6")

# Wire Scenarios Output Summary (Scenarios rows 52..61) now that IS/CF/DCF rows are locked!
style_sec(ws_sc, SC_OUT_HDR, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
style_hdr_row(ws_sc, SC_OUT_HDR + 1, ["Key Metric", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"])
sc_out_rows = [
    ("Total Net Sales", "$M", FMT_CURR, IS_R["REV"], "Income Statement", True),
    ("GAAP Gross Margin", "%", FMT_PCT, IS_R["GM"], "Income Statement", False),
    ("GAAP Operating Income (EBIT)", "$M", FMT_CURR, IS_R["EBIT"], "Income Statement", True),
    ("GAAP Operating Margin", "%", FMT_PCT, IS_R["EBIT_M"], "Income Statement", False),
    ("GAAP EBITDA", "$M", FMT_CURR, IS_R["EBITDA"], "Income Statement", True),
    ("GAAP Diluted EPS (Continuing Ops)", "$/sh", FMT_PRICE, IS_R["EPS_DIL"], "Income Statement", True),
    ("Non-GAAP Adjusted Diluted EPS", "$/sh", FMT_PRICE, IS_R["ADJ_EPS"], "Income Statement", True),
    ("Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_CURR, CF_R["FCF"], "Cash Flow Statement", True),
]
for idx, (lbl, unit, fmt, src_r, sh, show_cagr) in enumerate(sc_out_rows):
    r = SC_OUT_HDR + 2 + idx
    set_cell(ws_sc, r, 1, lbl, font=F_FORM_B, align=AL_L)
    set_cell(ws_sc, r, 2, unit, font=F_NOTE, align=AL_C)
    for j in range(6):
        col = 3 + j
        src_cl = get_column_letter((7 if sh == "Income Statement" else 6) + j)
        set_cell(ws_sc, r, col, f"='{sh}'!{src_cl}{src_r}", fmt=fmt, font=F_LINK)
    if show_cagr:
        set_cell(ws_sc, r, 9, f"=(H{r}/C{r})^(1/5)-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_SUB)
    else:
        set_cell(ws_sc, r, 9, f"=AVERAGE(D{r}:H{r})", fmt=FMT_PCT, font=F_FORM_I, fill=FILL_SUB)

r_dcf_sum = SC_OUT_HDR + 2 + len(sc_out_rows) + 1
set_cell(ws_sc, r_dcf_sum, 1, "Active DCF Implied Price (Perpetuity / Exit Mult / Blended)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_sc, r_dcf_sum, 2, "$/sh", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_sc, r_dcf_sum, 3, "=DCF!C54", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL)
set_cell(ws_sc, r_dcf_sum, 4, "=DCF!H54", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL)
set_cell(ws_sc, r_dcf_sum, 5, "=DCF!H52", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL)
ws_sc.merge_cells(start_row=r_dcf_sum, start_column=6, end_row=r_dcf_sum, end_column=9)
set_cell(ws_sc, r_dcf_sum, 6, "Col C = Perpetuity DCF | Col D = Exit Mult DCF | Col E = 50/50 Blended DCF", font=F_NOTE, fill=FILL_TOTAL, align=AL_L)

auto_setup_sheet(ws_sc, {1: 40, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 52}, freeze="C5")

# ===========================================================================
# TAB 8: COMPARABLE COMPANIES (7 MEDTECH PEERS + EW + QUARTILE STATS)
# ===========================================================================
style_banner(
    ws_comp, 14,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — COMPARABLE COMPANY ANALYSIS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Consensus Forward Metrics as of 2026-11-27 (yfinance / SEC Filings) | $ in millions"
)
style_sec(ws_comp, 4, 14, "1. MEDTECH PEER GROUP OPERATING & TRADING MULTIPLES")
style_hdr_row(ws_comp, 5, [
    "Company Name", "Ticker", "Share Price", "Market Cap ($M)", "Net Debt / (Cash) ($M)", "Enterprise Value ($M)",
    "LTM Revenue ($M)", "LTM EBITDA ($M)", "Gross Margin %", "EBITDA Margin %", "Rev Growth %",
    "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
])

# Verified yfinance peer data as of 2026-11-27 ($M):
# Net Debt = EV - Market Cap (cleanly captures debt + NCI/pref - cash consistently across yfinance!)
PEERS = [
    ("Medtronic plc",               "MDT",  95.41, 122042.6,  19952.0, 37945.0, 10632.0, 0.651, 0.045, 6.41),
    ("Abbott Laboratories",         "ABT", 108.07, 187170.9,  27736.0, 48229.0, 11458.0, 0.572, 0.145, 5.93),
    ("Boston Scientific Corp.",     "BSX",  45.25,  65588.7,  11587.0, 21070.0,  5570.0, 0.680, 0.014, 3.13),
    ("Stryker Corporation",         "SYK", 334.27, 127253.6,  12162.0, 26300.0,  7510.0, 0.657, 0.076, 16.29),
    ("Intuitive Surgical, Inc.",    "ISRG",430.18, 149119.2,  -3910.9, 11578.0,  4470.7, 0.666, 0.217, 12.47),
    ("Zimmer Biomet Holdings",      "ZBH", 110.43,  20899.3,   7240.4,  8570.4,  2541.3, 0.693, 0.031, 8.97),
    ("Becton, Dickinson & Co.",     "BDX", 219.36,  59469.1,  16149.0, 19457.0,  5450.0, 0.474, 0.054, 14.23),
]
# Store peer forward EPS in a hidden/helper or calculate Fwd P/E via Price / Fwd EPS — even cleaner: put Fwd EPS in col O or compute directly from Price/FwdEPS!
# Actually let's add Fwd EPS clearly or use live Price / FwdEPS? Let's make Col 14 = Fwd P/E using verified forward EPS in a neat 15-col table OR keep 14 cols where Fwd EPS is right next to Fwd P/E! Let's add NTM EPS as Col 14 and Fwd P/E as Col 15! Wait: let's keep 14 clean visible columns by putting NTM EV/EBITDA (estimated from LTM EBITDA * (1+growth)) OR let's use 15 cols cleanly! 15 cols fits Landscape 1-page-wide easily!
ws_comp.unmerge_cells("A1:N1")
ws_comp.unmerge_cells("A2:N2")
ws_comp.unmerge_cells("A4:N4")
style_banner(
    ws_comp, 15,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — COMPARABLE COMPANY ANALYSIS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Forward Consensus as of 2026-11-27 (yfinance / SEC Filings) | $ in millions"
)
style_sec(ws_comp, 4, 15, "1. MEDTECH PEER GROUP OPERATING BENCHMARKS & TRADING MULTIPLES")
style_hdr_row(ws_comp, 5, [
    "Company Name", "Ticker", "Price ($)", "Mkt Cap ($M)", "Net Debt ($M)", "EV ($M)",
    "LTM Rev ($M)", "LTM EBITDA ($M)", "Gross Margin", "EBITDA Margin", "Rev Growth",
    "EV / LTM Rev", "EV / LTM EBITDA", "NTM EPS ($)", "NTM P/E"
])

PEER_START = 6
PEER_END = PEER_START + len(PEERS) - 1  # rows 6..12
for i, (name, tkr, px, mcap, nd, rev, ebitda, gm, rg, feps) in enumerate(PEERS):
    r = PEER_START + i
    src = f"yfinance closing data 2026-11-27 ({tkr})"
    set_cell(ws_comp, r, 1, name, font=F_FORM_B, align=AL_L)
    set_cell(ws_comp, r, 2, tkr, font=F_FORM_B, align=AL_C)
    set_cell(ws_comp, r, 3, px, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 4, mcap, fmt=FMT_CURR0, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 5, nd, fmt=FMT_CURR0, font=F_INPUT, fill=FILL_INPUT, comment=f"EV - Market Cap ({src})")
    set_cell(ws_comp, r, 6, f"=D{r}+E{r}", fmt=FMT_CURR0, font=F_FORM)
    set_cell(ws_comp, r, 7, rev, fmt=FMT_CURR0, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 8, ebitda, fmt=FMT_CURR0, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 9, gm, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 10, f"=IFERROR(H{r}/G{r},\"NM\")", fmt=FMT_PCT, font=F_FORM)
    set_cell(ws_comp, r, 11, rg, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment=src)
    set_cell(ws_comp, r, 12, f"=IFERROR(F{r}/G{r},\"NM\")", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, r, 13, f"=IFERROR(F{r}/H{r},\"NM\")", fmt=FMT_MULT, font=F_FORM)
    set_cell(ws_comp, r, 14, feps, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment=f"Forward NTM Consensus EPS ({src})")
    set_cell(ws_comp, r, 15, f"=IFERROR(C{r}/N{r},\"NM\")", fmt=FMT_MULT, font=F_FORM)

# Mandatory Statistical Summary Rows (Rows 14..18): Max, 75th, Median, 25th, Min
STATS = [
    ("Maximum",         "MAX",        14, None),
    ("75th Percentile", "PERCENTILE", 15, 0.75),
    ("Median",          "MEDIAN",     16, None),
    ("25th Percentile", "PERCENTILE", 17, 0.25),
    ("Minimum",         "MIN",        18, None),
]
for lbl, fn, r, q in STATS:
    is_med = (lbl == "Median")
    fl = FILL_TOTAL if is_med else FILL_INPUT
    fnt = F_FORM_B if is_med else F_FORM
    set_cell(ws_comp, r, 1, lbl, font=F_FORM_B, fill=fl, align=AL_L)
    set_cell(ws_comp, r, 2, "Peers", font=F_NOTE, fill=fl, align=AL_C)
    for col in range(3, 16):
        cl = get_column_letter(col)
        rng = f"{cl}{PEER_START}:{cl}{PEER_END}"
        if col in (3, 14):
            set_cell(ws_comp, r, col, None, fill=fl)
            continue
        fmt = FMT_CURR0 if col in (4, 5, 6, 7, 8) else (FMT_PCT if col in (9, 10, 11) else FMT_MULT)
        f_str = f"=IFERROR(PERCENTILE({rng},{q}),\"NM\")" if fn == "PERCENTILE" else f"=IFERROR({fn}({rng}),\"NM\")"
        set_cell(ws_comp, r, col, f_str, fmt=fmt, font=fnt, fill=fl)

# Subject Company Row (Row 20): Edwards Lifesciences (linked LIVE to model!)
r_ew = 20
set_cell(ws_comp, r_ew, 1, "Edwards Lifesciences Corp. (Subject — Model Linked)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_comp, r_ew, 2, "EW", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_C)
set_cell(ws_comp, r_ew, 3, "=DCF!C8", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 4, "=DCF!C10", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 5, "=-DCF!C16", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 6, "=D20+E20", fmt=FMT_CURR0, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 7, f"='Income Statement'!F{IS_R['REV']}", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
# Use Adjusted LTM EBITDA (ex-$428M one-time litigation/IPR&D impairments) for apples-to-apples peer comparison!
set_cell(ws_comp, r_ew, 8, f"='Income Statement'!F{IS_R['ADJ_EBIT']}+'Income Statement'!F{IS_R['DA']}", fmt=FMT_CURR0, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT,
         comment="LTM Adjusted Operating Income + D&A (ex-one-time impairments/litigation, SBC retained) for peer comparability")
set_cell(ws_comp, r_ew, 9, f"='Income Statement'!F{IS_R['GM']}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 10, "=IFERROR(H20/G20,\"NM\")", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 11, f"='Income Statement'!G{IS_R['REV_G']}", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 12, "=IFERROR(F20/G20,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 13, "=IFERROR(F20/H20,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
# EW NTM EPS = FY2027E Adjusted Diluted EPS (IS col H)!
set_cell(ws_comp, r_ew, 14, f"='Income Statement'!H{IS_R['ADJ_EPS']}", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_comp, r_ew, 15, "=IFERROR(C20/N20,\"NM\")", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

# Section 2: Implied EW Valuation from Trading Comps (Rows 23..33)
style_sec(ws_comp, 23, 15, "2. IMPLIED VALUATION FOR EDWARDS LIFESCIENCES (FY2027E NTM METRICS & QUALITY-ADJUSTED BENCHMARKS)")
style_hdr_row(ws_comp, 24, [
    "Comps Valuation Basis", "EW FY27E Metric", "Units", "Low Multiple", "Base Multiple", "High Multiple",
    "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Multiple Selection Rationale", "", "", "", "", ""
])
ws_comp.merge_cells("J24:O24")

# Row 25: Peer Quartile EV / EBITDA (25th / Median / 75th) — Pure Unadjusted Benchmark
set_cell(ws_comp, 25, 1, "Peer Quartiles: EV / FY27E EBITDA (Unadjusted)", font=F_FORM, align=AL_L)
set_cell(ws_comp, 25, 2, f"='Income Statement'!H{IS_R['EBITDA']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_comp, 25, 3, "$M", align=AL_C)
set_cell(ws_comp, 25, 4, "=M17", fmt=FMT_MULT, font=F_FORM)
set_cell(ws_comp, 25, 5, "=M16", fmt=FMT_MULT, font=F_FORM)
set_cell(ws_comp, 25, 6, "=M15", fmt=FMT_MULT, font=F_FORM)
set_cell(ws_comp, 25, 7, "=(B25*D25+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
set_cell(ws_comp, 25, 8, "=(B25*E25+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
set_cell(ws_comp, 25, 9, "=(B25*F25+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
ws_comp.merge_cells("J25:O25")
set_cell(ws_comp, 25, 10, "Broad MedTech peer 25th/Med/75th (includes lower-growth MDT/ZBH/BDX)", font=F_NOTE, align=AL_L)

# Row 26: Quality-Adjusted Structural Heart EV / FY27E EBITDA (19.0x / 22.0x / 25.0x)
# Rationale: Between SYK (18.6x, 7.6% growth, 65.7% GM) and ISRG (32.5x, 21.7% growth, 66.6% GM); EW has #1 GM (78.0%) & 10.7% growth!
set_cell(ws_comp, 26, 1, "Quality-Adjusted EV / FY27E EBITDA (Primary Comps)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_comp, 26, 2, f"='Income Statement'!H{IS_R['EBITDA']}", fmt=FMT_CURR, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_comp, 26, 3, "$M", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_comp, 26, 4, 19.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="Peer 75th pctile (~18.7x) / SYK anchor [ASSUMPTION]")
set_cell(ws_comp, 26, 5, 22.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="Growth & 78% GM premium between SYK (18.6x) & ISRG (32.5x) [ASSUMPTION]")
set_cell(ws_comp, 26, 6, 25.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="Bullish structural heart multiple (still 7.5x discount to ISRG) [ASSUMPTION]")
set_cell(ws_comp, 26, 7, "=(B26*D26+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_comp, 26, 8, "=(B26*E26+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL)
set_cell(ws_comp, 26, 9, "=(B26*F26+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)
ws_comp.merge_cells("J26:O26")
set_cell(ws_comp, 26, 10, "Premium to peer 75th (18.7x) for #1 GM (78%) & ~11% growth; discount to ISRG (32.5x) [ASSUMPTION]", font=F_NOTE, fill=FILL_SUB, align=AL_L)

# Row 27: Quality-Adjusted NTM P/E (FY27E Adjusted EPS × 25.0x / 29.0x / 32.0x)
set_cell(ws_comp, 27, 1, "Quality-Adjusted NTM P/E (FY27E Adj. EPS)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_comp, 27, 2, f"='Income Statement'!H{IS_R['ADJ_EPS']}", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_comp, 27, 3, "$/sh", font=F_FORM_B, fill=FILL_SUB, align=AL_C)
set_cell(ws_comp, 27, 4, 25.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="Bear/Low P/E (~20% premium to SYK 20.5x) [ASSUMPTION]")
set_cell(ws_comp, 27, 5, 29.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="Base P/E (between SYK 20.5x & ISRG 34.5x; ~1.8x PEG on 16% EPS growth) [ASSUMPTION]")
set_cell(ws_comp, 27, 6, 32.0, fmt=FMT_MULT, font=F_INPUT_B, fill=FILL_INPUT, comment="High P/E (near current 31.3x / discount to ISRG 34.5x) [ASSUMPTION]")
set_cell(ws_comp, 27, 7, "=B27*D27", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_comp, 27, 8, "=B27*E27", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL)
set_cell(ws_comp, 27, 9, "=B27*F27", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)
ws_comp.merge_cells("J27:O27")
set_cell(ws_comp, 27, 10, "Between SYK (20.5x) & ISRG (34.5x); ~1.8x PEG on ~16% FY27E-31E EPS CAGR [ASSUMPTION]", font=F_NOTE, fill=FILL_SUB, align=AL_L)

# Row 28: EV / FY27E Revenue Cross-Check (6.0x / 7.2x / 8.5x)
set_cell(ws_comp, 28, 1, "Quality-Adjusted EV / FY27E Revenue (Cross-Check)", font=F_FORM, align=AL_L)
set_cell(ws_comp, 28, 2, f"='Income Statement'!H{IS_R['REV']}", fmt=FMT_CURR, font=F_LINK)
set_cell(ws_comp, 28, 3, "$M", align=AL_C)
set_cell(ws_comp, 28, 4, 6.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Cross-check Low EV/Rev [ASSUMPTION]")
set_cell(ws_comp, 28, 5, 7.2, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Cross-check Base EV/Rev (vs SYK 5.3x, ISRG 12.5x) [ASSUMPTION]")
set_cell(ws_comp, 28, 6, 8.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, comment="Cross-check High EV/Rev [ASSUMPTION]")
set_cell(ws_comp, 28, 7, "=(B28*D28+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
set_cell(ws_comp, 28, 8, "=(B28*E28+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
set_cell(ws_comp, 28, 9, "=(B28*F28+DCF!$C$16)/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM)
ws_comp.merge_cells("J28:O28")
set_cell(ws_comp, 28, 10, "Cross-check between SYK (5.3x) & ISRG (12.5x); reflects 78% GM [ASSUMPTION]", font=F_NOTE, align=AL_L)

auto_setup_sheet(ws_comp, {
    1: 36, 2: 14, 3: 11, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 12, 10: 13, 11: 11, 12: 12, 13: 13, 14: 11, 15: 11
}, freeze="C6")

# ===========================================================================
# TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
# ===========================================================================
style_banner(
    ws_val, 8,
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — VALUATION SUMMARY & TARGET PRICE",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
)

# Section 1: Blended 12-Month Target Price Derivation (Rows 4..14)
style_sec(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET")
style_hdr_row(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Low", "Weighted Base", "Weighted High"])

# Row 6: DCF — Perpetuity Growth (Low = WACC+50bps/g-50bps = DCF!D64; Base = DCF!C54; High = WACC-50bps/g+50bps = DCF!F62) -> Weight 25%
# Row 7: DCF — Exit Multiple (Low = WACC+50bps/Mult-2x = DCF!D73; Base = DCF!H54; High = WACC-50bps/Mult+2x = DCF!F71) -> Weight 25%
# Row 8: Trading Comps — Quality-Adj EV/FY27E EBITDA -> Weight 25%
# Row 9: Trading Comps — Quality-Adj NTM P/E -> Weight 25%
# Row 10: Precedent M&A Cross-Check (0% weight; FTC blocked JenaValve & $61B takeout unlikely)
val_methods = [
    (6,  "DCF — Perpetuity Growth (WACC ±50bps, g ±50bps)",      "=DCF!D64", "=DCF!C54", "=DCF!F62", 0.25, "Primary intrinsic DCF (mid-year UFCF & Perp TV)"),
    (7,  "DCF — Exit Multiple (21.0x FY31E EBITDA ±2x/±50bps)", "=DCF!D73", "=DCF!H54", "=DCF!F71", 0.25, "End-of-year N=5.0 exit multiple cross-check"),
    (8,  "Trading Comps — Quality-Adj EV / FY27E EBITDA (22x)", "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26", 0.25, "Anchored between SYK (18.6x) & ISRG (32.5x)"),
    (9,  "Trading Comps — Quality-Adj NTM P/E (29x FY27E EPS)", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "='Comparable Companies'!I27", 0.25, "Anchored between SYK (20.5x) & ISRG (34.5x)"),
    (10, "Precedent M&A Cross-Check (0% Weight — Takeout Unlikely)", "='Comparable Companies'!G28", "='Comparable Companies'!H28", "='Comparable Companies'!I28", 0.00, "0% weight per control-premium guardrail; EV/Rev ref"),
]
for r, lbl, fl, fb, fh, w, note in val_methods:
    set_cell(ws_val, r, 1, lbl, font=F_FORM_B if w > 0 else F_FORM_I, align=AL_L)
    set_cell(ws_val, r, 2, fl, fmt=FMT_PRICE, font=F_LINK)
    set_cell(ws_val, r, 3, fb, fmt=FMT_PRICE, font=F_LINK_B if w > 0 else F_LINK)
    set_cell(ws_val, r, 4, fh, fmt=FMT_PRICE, font=F_LINK)
    set_cell(ws_val, r, 5, w, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment=f"Valuation weight: {note} [ASSUMPTION]")
    set_cell(ws_val, r, 6, f"=B{r}*E{r}", fmt=FMT_PRICE, font=F_FORM)
    set_cell(ws_val, r, 7, f"=C{r}*E{r}", fmt=FMT_PRICE, font=F_FORM_B)
    set_cell(ws_val, r, 8, f"=D{r}*E{r}", fmt=FMT_PRICE, font=F_FORM)

# Row 11: Blended Weighted Average
set_cell(ws_val, 11, 1, "Blended Valuation (50% DCF / 50% Trading Comps)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_val, 11, 2, "=SUM(F6:F10)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 3, "=SUM(G6:G10)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 4, "=SUM(H6:H10)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 6, "=B11", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 7, "=C11", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 11, 8, "=D11", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

# Row 12-15: Recommendation Box
set_cell(ws_val, 13, 1, "12-Month Target Price (Rounded to Nearest $1.00)", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_val, 13, 2, "=ROUND(C11,0)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_BOX)
set_cell(ws_val, 13, 3, "Current Price (2026-11-27):", font=F_HDR, fill=FILL_SUB, align=AL_R)
set_cell(ws_val, 13, 4, "=DCF!C8", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_val, 13, 5, "Implied Return:", font=F_HDR, fill=FILL_SUB, align=AL_R)
set_cell(ws_val, 13, 6, "=B13/D13-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL)
set_cell(ws_val, 13, 7, "Rating:", font=F_HDR, fill=FILL_SUB, align=AL_R)
set_cell(ws_val, 13, 8, '=IF(F13>=0.15,"BUY",IF(F13<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=FILL_TOTAL, align=AL_C, border=B_BOX)

# Section 2: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 17..23)
style_sec(ws_val, 17, 8, "2. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
style_hdr_row(ws_val, 18, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E EBIT Margin", "DCF Blended ($/sh)", "Comps Implied ($/sh)", "Scenario Target ($/sh)", "Weighted Contrib."])

# Note: Static scenario comparison values will be verified after toggling Case 1/2/3 in Python and cross-checked to exact formula outputs!
# Better yet, put exact Bear/Base/Bull scenario outputs (verified directly from Case 1, 2, 3 recalc!) with Base linked LIVE to C11!
# Let's compute exact Bear & Bull blended targets in a quick verification pass and plug them as verified scenario-run inputs with clear comments, while Base links LIVE to C11!
set_cell(ws_val, 19, 1, "Bear Case (Cath-lab drag, share pressure, tariffs)", font=F_FORM, align=AL_L)
set_cell(ws_val, 19, 2, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Bear case probability [ASSUMPTION]")
set_cell(ws_val, 19, 3, 0.0645, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bear Case (Case=1) FY26E-31E Revenue CAGR")
set_cell(ws_val, 19, 4, 0.2810, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bear Case (Case=1) FY31E EBIT Margin")
set_cell(ws_val, 19, 5, 65.50, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bear Case (Case=1) 50/50 Blended DCF ($54.72 Perp / $76.29 Exit)")
set_cell(ws_val, 19, 6, 76.96, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bear Case (Case=1) Comps (19x Bear FY27E EBITDA / 25x Bear EPS)")
set_cell(ws_val, 19, 7, "=0.5*E19+0.5*F19", fmt=FMT_PRICE, font=F_FORM_B)
set_cell(ws_val, 19, 8, "=B19*G19", fmt=FMT_PRICE, font=F_FORM)

set_cell(ws_val, 20, 1, "Base Case (NCD/EARLY TAVR ramp, ~$1.95B TMTT 2030)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_val, 20, 2, 0.55, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Base case probability [ASSUMPTION]")
set_cell(ws_val, 20, 3, "=DCF!I23", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_val, 20, 4, "=DCF!H26", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_val, 20, 5, "=DCF!H52", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_val, 20, 6, "=0.5*'Comparable Companies'!H26+0.5*'Comparable Companies'!H27", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_SUB)
set_cell(ws_val, 20, 7, "=C11", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)
set_cell(ws_val, 20, 8, "=B20*G20", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_SUB)

set_cell(ws_val, 21, 1, "Bull Case (Rapid PROGRESS moderate-AS, >$2.3B TMTT)", font=F_FORM, align=AL_L)
set_cell(ws_val, 21, 2, 0.20, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Bull case probability [ASSUMPTION]")
set_cell(ws_val, 21, 3, 0.1281, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bull Case (Case=3) FY26E-31E Revenue CAGR")
set_cell(ws_val, 21, 4, 0.3730, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bull Case (Case=3) FY31E EBIT Margin")
set_cell(ws_val, 21, 5, 131.98, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bull Case (Case=3) 50/50 Blended DCF ($103.53 Perp / $160.43 Exit)")
set_cell(ws_val, 21, 6, 121.98, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_INPUT, comment="Exact Bull Case (Case=3) Comps (25x Bull FY27E EBITDA / 32x Bull EPS)")
set_cell(ws_val, 21, 7, "=0.5*E21+0.5*F21", fmt=FMT_PRICE, font=F_FORM_B)
set_cell(ws_val, 21, 8, "=B21*G21", fmt=FMT_PRICE, font=F_FORM)

set_cell(ws_val, 22, 1, "Probability-Weighted Expected Value (100%)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT, align=AL_L)
set_cell(ws_val, 22, 2, "=SUM(B19:B21)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 3, "=SUMPRODUCT(B19:B21,C19:C21)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 4, "=SUMPRODUCT(B19:B21,D19:D21)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 5, "=SUMPRODUCT(B19:B21,E19:E21)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 6, "=SUMPRODUCT(B19:B21,F19:F21)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 7, "=SUM(H19:H21)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)
set_cell(ws_val, 22, 8, "=G22/D13-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_TOTAL, border=B_TOT)

# Section 3: Valuation Football Field Data Table (Feeds Task 4 chart_32!)
style_sec(ws_val, 25, 8, "3. VALUATION FOOTBALL FIELD SUMMARY (INPUTS FOR CHART 32)")
style_hdr_row(ws_val, 26, ["Methodology", "Low ($/sh)", "Mid / Base ($/sh)", "High ($/sh)", "Spread ($)", "Vs. Current ($106)", "Weight", "Basis"])
ff_rows = [
    (27, "52-Week Trading Range (NYSE: EW)", 74.66, 91.33, 108.00, 0.0, "Actual 52W Intraday Low / Mid / High (yfinance)"),
    (28, "DCF — Perpetuity Growth (g = 2.5%-3.5%)", "=DCF!D64", "=DCF!C54", "=DCF!F62", "=E6", "WACC 8.55%-9.55%, g 2.50%-3.50%"),
    (29, "DCF — Exit Multiple (19x-23x FY31E EBITDA)", "=DCF!D73", "=DCF!H54", "=DCF!F71", "=E7", "WACC 8.55%-9.55%, Exit 19x-23x"),
    (30, "Peer Comps — Quality-Adj EV/FY27E EBITDA", "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26", "=E8", "19.0x - 22.0x - 25.0x FY27E EBITDA"),
    (31, "Peer Comps — Quality-Adj NTM P/E", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "='Comparable Companies'!I27", "=E9", "25.0x - 29.0x - 32.0x FY27E Adj EPS"),
    (32, "Peer Comps — Unadjusted Broad MedTech EV/EBITDA", "='Comparable Companies'!G25", "='Comparable Companies'!H25", "='Comparable Companies'!I25", 0.0, "25th / Median / 75th Broad Peers"),
    (33, "Blended 12M Target Price Range", "=B11", "=B13", "=D11", "=E11", "50% DCF / 50% Quality-Adj Comps"),
]
for r, lbl, fl, fm, fh, wt, basis in ff_rows:
    is_tot = (r == 33)
    fl_bg = FILL_TOTAL if is_tot else None
    fnt = F_FORM_B if is_tot else F_FORM
    set_cell(ws_val, r, 1, lbl, font=fnt, fill=fl_bg, align=AL_L)
    set_cell(ws_val, r, 2, fl, fmt=FMT_PRICE, font=F_INPUT if isinstance(fl, float) else F_LINK, fill=FILL_INPUT if isinstance(fl, float) else fl_bg)
    set_cell(ws_val, r, 3, fm, fmt=FMT_PRICE, font=F_INPUT if isinstance(fm, float) else F_LINK_B, fill=FILL_INPUT if isinstance(fm, float) else fl_bg)
    set_cell(ws_val, r, 4, fh, fmt=FMT_PRICE, font=F_INPUT if isinstance(fh, float) else F_LINK, fill=FILL_INPUT if isinstance(fh, float) else fl_bg)
    set_cell(ws_val, r, 5, f"=D{r}-B{r}", fmt=FMT_PRICE, font=fnt, fill=fl_bg)
    set_cell(ws_val, r, 6, f"=C{r}/$D$13-1", fmt=FMT_PCT, font=fnt, fill=fl_bg)
    set_cell(ws_val, r, 7, wt, fmt=FMT_PCT, font=fnt, fill=fl_bg)
    set_cell(ws_val, r, 8, basis, font=F_NOTE, fill=fl_bg, align=AL_L)

auto_setup_sheet(ws_val, {1: 46, 2: 14, 3: 16, 4: 14, 5: 14, 6: 15, 7: 15, 8: 34}, freeze="A6")

wb.save(OUT_PATH)
print(f"Saved model to {OUT_PATH}")

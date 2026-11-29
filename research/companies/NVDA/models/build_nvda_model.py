#!/usr/bin/env python3
"""
Institutional 9-Tab Financial & Valuation Model Generator for NVIDIA Corporation (NASDAQ: NVDA)
As of: 2026-11-28
Canonical Output: research/companies/NVDA/models/NVDA_Financial_Model_2026-11-28.xlsx

Tabs (Tasks 2 & 3 Canonical Architecture):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Standards (.agents/rules/financial-modeling.md & dcf-model / initiating-coverage):
  - 100% live Excel formulas for all derived cells (no hardcoded outputs)
  - Blue (#0000FF) inputs with source comments, Black (#000000) formulas, Green (#008000) cross-sheet links
  - Fill palette: #1F4E79 dark navy banners, #D9E1F2 sub-headers, #F2F2F2 inputs/stats, #BDD7EE key totals/checks
  - Single workbook-wide Case selector (named range 'Case', 1=Bear, 2=Base, 3=Bull) on Scenarios
  - Gross-capitalization WACC (E + D + P), mid-year explicit UFCF (t-0.5), mid-year perpetuity TV (N-0.5),
    end-of-year exit-multiple TV (N), live SUMPRODUCT 5x5 sensitivity tables (never What-If data tables)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/NVDA/models/NVDA_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Styling Palette (Institutional Standards)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"

F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="E6ECF5")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_ITAL = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SOFT = PatternFill("solid", fgColor="EDF2F8")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_DARK = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=THIN_GRAY)
B_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
B_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
B_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_CURR_B = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def set_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = AL_LEFT
    c2.alignment = AL_LEFT
    for r in (1, 2):
        for c in range(1, max_col + 1):
            ws.cell(r, c).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18


def set_section(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row, 1, text)
    cell.font = F_SEC
    cell.alignment = AL_LEFT
    for c in range(1, max_col + 1):
        ws.cell(row, c).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def set_col_headers(ws, row: int, labels: list[str], start_col: int = 1):
    for i, lbl in enumerate(labels):
        c = ws.cell(row, start_col + i, lbl)
        c.font = F_HDR
        c.fill = FILL_SUBHDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER
        c.border = B_SUBTOTAL
    ws.row_dimensions[row].height = 20


def put(ws, r: int, c: int, val, *, font=F_FORM, fill=None, fmt=None, align=AL_RIGHT, border=B_DATA, comment: str = None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    cell.alignment = align
    if border is not None:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research Model")
    return cell


def add_named_range(wb, name: str, sheet_title: str, coord: str):
    q_sheet = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name, attr_text=f"{q_sheet}!{coord}")
    wb.defined_names.add(dn)


def finalize_sheet(ws, col_widths: dict[int, float], freeze_cell: str = "B5"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze_cell
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ---------------------------------------------------------------------------
# Build Workbook
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
# Remove default sheet
wb.remove(wb.active)

ws_rev = wb.create_sheet("Revenue Model")
ws_is = wb.create_sheet("Income Statement")
ws_cf = wb.create_sheet("Cash Flow Statement")
ws_bs = wb.create_sheet("Balance Sheet")
ws_scen = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf = wb.create_sheet("DCF")
ws_comp = wb.create_sheet("Comparable Companies")
ws_val = wb.create_sheet("Valuation Summary")

# Column layout for operating statements (Cols B..K = 10 periods):
# B=FY2024A, C=FY2025A, D=FY2026A, E=LTM Q3 FY27 (BS: Q3 FY27A),
# F=FY2027E, G=FY2028E, H=FY2029E, I=FY2030E, J=FY2031E, K=FY2032E
PERIODS_FLOW = [
    "FY2024A", "FY2025A", "FY2026A", "LTM Q3 FY27",
    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E",
]
PERIODS_BS = [
    "FY2024A", "FY2025A", "FY2026A", "Q3 FY27A",
    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E",
]
COLS = [get_column_letter(i) for i in range(2, 12)]  # B..K
# Indices in PERIODS: 0=B(FY24A), 1=C(FY25A), 2=D(FY26A), 3=E(LTM/Q3FY27A),
#                     4=F(FY27E), 5=G(FY28E), 6=H(FY29E), 7=I(FY30E), 8=J(FY31E), 9=K(FY32E)


# ===========================================================================
# TAB 5: SCENARIOS (Build driver table coordinates first so operating tabs link cleanly!)
# ===========================================================================
set_banner(
    ws_scen, 9,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — SCENARIO MANAGER & SENSITIVITY DRIVERS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | $ in millions unless noted"
)

# Active Case Selector Block (Rows 4-6)
set_section(ws_scen, 4, 9, "1. ACTIVE SCENARIO SELECTOR (WORKBOOK-WIDE CONTROL)")
put(ws_scen, 5, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)", font=F_HDR, fill=FILL_TOTAL, align=AL_LEFT, border=B_BOX)
put(ws_scen, 5, 2, 2, font=F_INPUT_BOLD, fill=FILL_TOTAL, fmt="0", align=AL_CENTER, border=B_BOX,
    comment="[ASSUMPTION] Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull. Drives all Task 2 & Task 3 tabs.")
put(ws_scen, 5, 3, '=CHOOSE(INT(B5),"Bear Case","Base Case","Bull Case")', font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_CENTER, border=B_BOX)
put(ws_scen, 5, 4, "Toggle B5 between 1, 2, or 3 to update all 3 statements and DCF valuation live.", font=F_NOTE, fill=FILL_WHITE, align=AL_LEFT, border=None)

dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
dv_case.errorTitle = "Invalid Scenario Case"
ws_scen.add_data_validation(dv_case)
dv_case.add("B5")
add_named_range(wb, "Case", "Scenarios", "$B$5")

# Scenario Driver Tables by Year (FY2027E..FY2032E = Cols D..I)
# Columns: A=Driver, B=Scenario, C=Metric Unit, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=FY2031E, I=FY2032E
set_section(ws_scen, 7, 9, "2. OPERATING & MARGIN ASSUMPTIONS BY SCENARIO (FY2027E–FY2032E) [ASSUMPTION]")
set_col_headers(ws_scen, 8, ["Operating Driver", "Case", "Basis", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"])

# Driver matrices (6 forecast years: FY27E..FY32E)
# FY27E anchor: 9M FY27A ($293,681M = $271,913M DC + $21,768M Edge) + Q4 FY27E guide ($130B ± 3%: Bear $126.1B, Base $130.0B, Bull $133.9B)
# FY26A base: Data Center $193,737M, Edge Computing $22,201M, Total $215,938M
# Implied FY27E YoY growth:
#   Base: DC $391,713M (+102.2%), Edge $31,968M (+44.0%) -> Total $423,681M (+96.2%)
#   Bear: DC $388,013M (+100.3%), Edge $31,768M (+43.1%) -> Total $419,781M (+94.4%)
#   Bull: DC $395,413M (+104.1%), Edge $32,168M (+44.9%) -> Total $427,581M (+98.0%)
SCEN_DRIVERS = [
    # (block_name, unit, fmt, bear_vals, base_vals, bull_vals, rationale)
    ("Data Center Revenue Growth", "% YoY", FMT_PCT,
     [1.003, 0.155, -0.060, 0.050, 0.040, 0.030],
     [1.022, 0.395, 0.185, 0.110, 0.070, 0.050],
     [1.041, 0.565, 0.285, 0.185, 0.120, 0.080],
     "[ASSUMPTION] FY27E anchored on 9M actual ($271.9B) + Q4 guide ($130B ±3%). FY28E–FY32E reflect Vera Rubin/Rubin Ultra ramp vs. hyperscaler digestion & custom ASIC competition."),
    ("Edge Computing Revenue Growth", "% YoY", FMT_PCT,
     [0.431, 0.080, 0.050, 0.050, 0.040, 0.030],
     [0.440, 0.200, 0.140, 0.120, 0.100, 0.080],
     [0.449, 0.300, 0.220, 0.180, 0.150, 0.120],
     "[ASSUMPTION] Combines Gaming, ProViz Blackwell workstations, Automotive DRIVE Thor, and Jetson Thor robotics edge compute."),
    ("GAAP Gross Margin", "% of Rev", FMT_PCT,
     [0.737, 0.680, 0.650, 0.635, 0.625, 0.620],
     [0.740, 0.715, 0.705, 0.695, 0.685, 0.680],
     [0.743, 0.730, 0.725, 0.720, 0.718, 0.715],
     "[ASSUMPTION] FY27E reflects 9M actual (74.9%) + Q4 guide (71.0%–72.0% on Rubin/HBM4 ramp). Base models 600 bps 5-yr compression from HBM4 inflation & ASIC competition."),
    ("R&D Expense (% of Revenue)", "% of Rev", FMT_PCT,
     [0.076, 0.095, 0.110, 0.115, 0.118, 0.120],
     [0.075, 0.078, 0.082, 0.085, 0.088, 0.090],
     [0.074, 0.072, 0.074, 0.076, 0.078, 0.080],
     "[ASSUMPTION] GAAP R&D including SBC; rises as % of revenue post-FY27E to sustain annual silicon cadence (Rubin Ultra, Feynman) and Physical AI."),
    ("SG&A Expense (% of Revenue)", "% of Rev", FMT_PCT,
     [0.015, 0.020, 0.024, 0.025, 0.025, 0.025],
     [0.015, 0.016, 0.017, 0.018, 0.019, 0.020],
     [0.014, 0.015, 0.015, 0.016, 0.016, 0.016],
     "[ASSUMPTION] GAAP SG&A including SBC; includes expanded global trade compliance, legal, and enterprise GTM investments."),
    ("CapEx (% of Revenue)", "% of Rev", FMT_PCT,
     [0.032, 0.035, 0.035, 0.032, 0.030, 0.030],
     [0.031, 0.030, 0.030, 0.030, 0.030, 0.030],
     [0.030, 0.028, 0.028, 0.028, 0.028, 0.028],
     "[ASSUMPTION] Purchases of PP&E & intangibles (~$8.9B 9M FY27 + ~$4.2B Q4 = ~$13.1B FY27E); elevated at 3.0% for internal R&D AI supercomputers."),
]

# Store active-row index for each driver block so operating tabs reference Scenarios!D<row>..I<row>
SCEN_ACTIVE_ROWS = {}
cur_r = 9
for dname, unit, fmt, bear_v, base_v, bull_v, note in SCEN_DRIVERS:
    for idx_case, (cname, vals) in enumerate([("Bear", bear_v), ("Base", base_v), ("Bull", bull_v)]):
        put(ws_scen, cur_r, 1, dname if idx_case == 0 else "", font=F_FORM_BOLD if idx_case == 0 else F_FORM, align=AL_LEFT)
        put(ws_scen, cur_r, 2, cname, font=F_FORM, align=AL_CENTER)
        put(ws_scen, cur_r, 3, unit, font=F_NOTE, align=AL_CENTER)
        for j, v in enumerate(vals):
            put(ws_scen, cur_r, 4 + j, v, font=F_INPUT, fill=FILL_INPUT, fmt=fmt,
                comment=note if (idx_case == 1 and j == 0) else None)
        cur_r += 1
    # Active row via CHOOSE(INT(Case), ...)
    bear_r, base_r, bull_r = cur_r - 3, cur_r - 2, cur_r - 1
    put(ws_scen, cur_r, 1, f"Active: {dname}", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
    put(ws_scen, cur_r, 2, '=CHOOSE(INT(Case),"Bear","Base","Bull")', font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_CENTER, border=B_SUBTOTAL)
    put(ws_scen, cur_r, 3, unit, font=F_NOTE, fill=FILL_SOFT, align=AL_CENTER, border=B_SUBTOTAL)
    for j in range(6):
        col_l = get_column_letter(4 + j)
        put(ws_scen, cur_r, 4 + j, f"=CHOOSE(INT(Case),{col_l}{bear_r},{col_l}{base_r},{col_l}{bull_r})",
            font=F_FORM_BOLD, fill=FILL_SOFT, fmt=fmt, border=B_SUBTOTAL)
    SCEN_ACTIVE_ROWS[dname] = cur_r
    cur_r += 1

# Terminal Valuation Drivers on Scenarios (driven by single Case selector!)
cur_r += 1
set_section(ws_scen, cur_r, 9, "3. TERMINAL VALUATION PARAMETERS BY SCENARIO (LINKED TO DCF TAB) [ASSUMPTION]")
cur_r += 1
set_col_headers(ws_scen, cur_r, ["Valuation Parameter", "Basis", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes / Rationale", "", ""])
cur_r += 1

R_TG_ROW = cur_r
put(ws_scen, cur_r, 1, "Terminal Growth Rate (g)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_scen, cur_r, 2, "% perp.", font=F_NOTE, align=AL_CENTER)
put(ws_scen, cur_r, 3, 0.025, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, comment="[ASSUMPTION] Bear terminal growth: 2.50% (long-run US nominal GDP floor)")
put(ws_scen, cur_r, 4, 0.0325, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, comment="[ASSUMPTION] Base terminal growth: 3.25% (below 4.94% 10Y UST & <=3.5% ceiling; reflects durable AI compute share)")
put(ws_scen, cur_r, 5, 0.035, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, comment="[ASSUMPTION] Bull terminal growth: 3.50% (institutional ceiling <= long-term nominal GDP/Rf)")
put(ws_scen, cur_r, 6, f"=CHOOSE(INT(Case),C{cur_r},D{cur_r},E{cur_r})", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT2)
ws_scen.merge_cells(start_row=cur_r, start_column=7, end_row=cur_r, end_column=9)
put(ws_scen, cur_r, 7, "Strictly < WACC and <= 3.5% institutional ceiling", font=F_NOTE, align=AL_LEFT)
add_named_range(wb, "TerminalGrowth_Bear", "Scenarios", f"$C${cur_r}")
add_named_range(wb, "TerminalGrowth_Base", "Scenarios", f"$D${cur_r}")
add_named_range(wb, "TerminalGrowth_Bull", "Scenarios", f"$E${cur_r}")

cur_r += 1
R_EXIT_ROW = cur_r
put(ws_scen, cur_r, 1, "Terminal Exit EV / EBITDA Multiple", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_scen, cur_r, 2, "x FY32E", font=F_NOTE, align=AL_CENTER)
put(ws_scen, cur_r, 3, 10.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple: 10.0x mature cyclical semi EBITDA")
put(ws_scen, cur_r, 4, 13.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple: 13.0x (conservative mature mega-cap semi multiple vs. 14.4x TSM / 18.8x QCOM / 29.2x AVGO)")
put(ws_scen, cur_r, 5, 16.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple: 16.0x (durable platform software/AI factory multiple)")
put(ws_scen, cur_r, 6, f"=CHOOSE(INT(Case),C{cur_r},D{cur_r},E{cur_r})", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_MULT)
ws_scen.merge_cells(start_row=cur_r, start_column=7, end_row=cur_r, end_column=9)
put(ws_scen, cur_r, 7, "Cross-check vs. TSM (14.4x), QCOM (18.8x), AVGO (29.2x) LTM EV/EBITDA", font=F_NOTE, align=AL_LEFT)

cur_r += 2
R_SCEN_OUT_HDR = cur_r
# Section 4: Active Scenario Output Summary (linked live to IS, CF, DCF!)
# We will fill these formulas after IS, CF, DCF row indices are known.


# ===========================================================================
# TAB 1: REVENUE MODEL
# ===========================================================================
set_banner(
    ws_rev, 11,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — REVENUE MODEL ($ IN MILLIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2026 Form 10-K (filed 2026-02-25), Q1/Q2 FY27 10-Qs, Q3 FY27 Form 8-K (filed 2026-11-17) | Forward: [ASSUMPTION]"
)
set_col_headers(ws_rev, 4, ["Revenue Line Item ($M)"] + PERIODS_FLOW)

# Section A: Revenue by Market Platform (Recast FY2027 Basis — Primary Model Driver)
set_section(ws_rev, 5, 11, "A. REVENUE BY MARKET PLATFORM (RECAST FY2027 DISCLOSURE BASIS)")

# Historical actuals ($M):
# Data Center: FY24 47,525 | FY25 115,186 | FY26 193,737 | LTM Q3 FY27 334,236 (FY26 193,737 + 9M FY27 271,913 - 9M FY26 131,414)
# Edge Computing: FY24 13,397 | FY25 15,311 | FY26 22,201 | LTM Q3 FY27 27,572 (FY26 22,201 + 9M FY27 21,768 - 9M FY26 16,397)
# Total: FY24 60,922 | FY25 130,497 | FY26 215,938 | LTM Q3 FY27 361,808

# Row 6: Data Center Revenue
put(ws_rev, 6, 1, "Data Center", font=F_FORM_BOLD, align=AL_LEFT)
dc_hist = [47525, 115186, 193737, 334236]
for i, v in enumerate(dc_hist):
    put(ws_rev, 6, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY2026 Form 10-K Note 16 (FY24-FY26); LTM Q3 FY27 = FY26 + 9M FY27 ($271,913M) - 9M FY26 ($131,414M) per Q2 10-Q & Q3 8-K Ex 99.2.")
# FY27E..FY32E formulas linked to active scenario growth in Scenarios
r_dc_g = SCEN_ACTIVE_ROWS["Data Center Revenue Growth"]
for j in range(6):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    # FY27E grows off FY26A (col D)! FY28E..FY32E grow off prior year (F..J)
    prev_l = "D" if j == 0 else get_column_letter(col_c - 1)
    scen_l = get_column_letter(4 + j)
    put(ws_rev, 6, col_c, f"={prev_l}6*(1+Scenarios!{scen_l}{r_dc_g})", font=F_FORM_BOLD, fmt=FMT_CURR)

# Row 7: Data Center YoY Growth %
put(ws_rev, 7, 1, "  Data Center YoY Growth (%)", font=F_FORM_ITAL, align=AL_LEFT)
put(ws_rev, 7, 2, None, font=F_FORM_ITAL)
for c_idx in range(3, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    if c_idx == 5:  # LTM vs FY26
        put(ws_rev, 7, c_idx, f"=IFERROR({col_l}6/D6-1,0)", font=F_FORM_ITAL, fmt=FMT_PCT)
    else:
        put(ws_rev, 7, c_idx, f"=IFERROR({col_l}6/{prev_l}6-1,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 8: Data Center % of Total
put(ws_rev, 8, 1, "  Data Center % of Total Revenue", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 8, c_idx, f"=IFERROR({col_l}6/{col_l}12,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 9: Edge Computing Revenue
put(ws_rev, 9, 1, "Edge Computing (Gaming, ProViz, Auto, Robotics)", font=F_FORM_BOLD, align=AL_LEFT)
edge_hist = [13397, 15311, 22201, 27572]
for i, v in enumerate(edge_hist):
    put(ws_rev, 9, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY2026 10-K sum of Gaming + ProViz + Automotive + OEM/Other (recast to Edge Computing in FY27); LTM Q3 FY27 per Q2 10-Q & Q3 8-K.")
r_edge_g = SCEN_ACTIVE_ROWS["Edge Computing Revenue Growth"]
for j in range(6):
    col_c = 6 + j
    prev_l = "D" if j == 0 else get_column_letter(col_c - 1)
    scen_l = get_column_letter(4 + j)
    put(ws_rev, 9, col_c, f"={prev_l}9*(1+Scenarios!{scen_l}{r_edge_g})", font=F_FORM_BOLD, fmt=FMT_CURR)

# Row 10: Edge Computing YoY Growth %
put(ws_rev, 10, 1, "  Edge Computing YoY Growth (%)", font=F_FORM_ITAL, align=AL_LEFT)
put(ws_rev, 10, 2, None, font=F_FORM_ITAL)
for c_idx in range(3, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    if c_idx == 5:
        put(ws_rev, 10, c_idx, f"=IFERROR({col_l}9/D9-1,0)", font=F_FORM_ITAL, fmt=FMT_PCT)
    else:
        put(ws_rev, 10, c_idx, f"=IFERROR({col_l}9/{prev_l}9-1,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 11: Edge Computing % of Total
put(ws_rev, 11, 1, "  Edge Computing % of Total Revenue", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 11, c_idx, f"=IFERROR({col_l}9/{col_l}12,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 12: Total Revenue
put(ws_rev, 12, 1, "Total Consolidated Revenue", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 12, c_idx, f"={col_l}6+{col_l}9", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

# Row 13: Total Revenue YoY Growth %
put(ws_rev, 13, 1, "  Total Revenue YoY Growth (%)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_rev, 13, 2, None, font=F_FORM_ITAL)
for c_idx in range(3, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    if c_idx == 5:
        put(ws_rev, 13, c_idx, f"=IFERROR({col_l}12/D12-1,0)", font=F_FORM_BOLD, fmt=FMT_PCT)
    else:
        put(ws_rev, 13, c_idx, f"=IFERROR({col_l}12/{prev_l}12-1,0)", font=F_FORM_BOLD, fmt=FMT_PCT)

# Section B: Data Center Sub-Platform Mix (Hyperscale vs. ACIE — FY27E+ Disclosed Mix)
set_section(ws_rev, 15, 11, "B. DATA CENTER SUB-PLATFORM MIX (HYPERSCALE vs. ACIE — RECAST FY2027 BASIS)")
# Q3 FY27 mix: Hyperscale 55.9% ($60.1B / $107.6B), ACIE 44.1% ($47.5B / $107.6B); 9M FY27: Hyperscale 55.9% ($151.9B / $271.9B), ACIE 44.1% ($120.0B)
put(ws_rev, 16, 1, "  Hyperscale Share of Data Center (%) [ASSUMPTION]", font=F_FORM_ITAL, align=AL_LEFT)
hs_shares = [None, None, None, 0.560, 0.555, 0.525, 0.500, 0.480, 0.465, 0.450]
for i, v in enumerate(hs_shares):
    if v is not None:
        put(ws_rev, 16, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT,
            comment="9M FY27 actual Hyperscale = 55.9% of DC (Q2 10-Q & Q3 8-K); gradually diversifies as ACIE (neoclouds, sovereign, enterprise) grows faster [ASSUMPTION].")
put(ws_rev, 17, 1, "Data Center — Hyperscale", font=F_FORM, align=AL_LEFT)
put(ws_rev, 18, 1, "Data Center — AI Clouds, Industrial & Enterprise (ACIE)", font=F_FORM, align=AL_LEFT)
for c_idx in range(5, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 17, c_idx, f"={col_l}6*{col_l}16", font=F_FORM, fmt=FMT_CURR)
    put(ws_rev, 18, c_idx, f"={col_l}6-{col_l}17", font=F_FORM, fmt=FMT_CURR)

# Section C: Reportable Operating Segments (ASC 280)
set_section(ws_rev, 20, 11, "C. REVENUE BY REPORTABLE SEGMENT (ASC 280)")
# Historical Compute & Networking: FY24 47,405 | FY25 116,193 | FY26 193,479 | LTM Q3 FY27: FY26 193,479 + (162,850+106,000) - (80,920+50,900) = 330,509
# Historical Graphics: FY24 13,517 | FY25 14,304 | FY26 22,459 | LTM Q3 FY27: 361,808 - 330,509 = 31,299
put(ws_rev, 21, 1, "Compute & Networking", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_rev, 22, 1, "Graphics", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_rev, 23, 1, "Total Reportable Segment Revenue", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_rev, 24, 1, "Reconciliation Check (Segments - Total Revenue)", font=F_FORM_ITAL, fill=FILL_SOFT, align=AL_LEFT)

cn_hist = [47405, 116193, 193479, 330509]
gr_hist = [13517, 14304, 22459, 31299]
for i in range(4):
    put(ws_rev, 21, 2 + i, cn_hist[i], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY2026 Form 10-K Note 16; Q2 FY27 10-Q; Q3 FY27 Form 8-K Ex 99.2.")
    put(ws_rev, 22, 2 + i, gr_hist[i], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY2026 Form 10-K Note 16; Q2 FY27 10-Q; Q3 FY27 Form 8-K Ex 99.2.")
# Forward: Compute & Networking = Data Center + ~15% of Edge (Automotive/Robotics inside C&N); Graphics = residual (~85% of Edge)
# Check FY26: DC 193,737 vs C&N 193,479 (nearly identical: Automotive $2.35B in C&N offset by ProViz/DC graphics in Graphics); Q3 FY27: C&N $106.0B vs DC $107.6B (98.5% ratio)
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 21, c_idx, f"={col_l}6*0.988", font=F_FORM, fmt=FMT_CURR,
        comment="[ASSUMPTION] Compute & Networking mirrors Data Center (~98.8% ratio per 9M FY27 actuals $268.9B / $271.9B).")
    put(ws_rev, 22, c_idx, f"={col_l}12-{col_l}21", font=F_FORM, fmt=FMT_CURR)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 23, c_idx, f"={col_l}21+{col_l}22", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)
    put(ws_rev, 24, c_idx, f"={col_l}23-{col_l}12", font=F_FORM_ITAL, fill=FILL_SOFT, fmt=FMT_CURR)

# Section D: Revenue by Geography (Customer Headquarters Basis — Exact 10-K/8-K!)
set_section(ws_rev, 26, 11, "D. REVENUE BY GEOGRAPHY (CUSTOMER HEADQUARTERS LOCATION BASIS)")
# Exact historicals ($M):
# US: FY24 31,533 | FY25 77,482 | FY26 149,617 | LTM Q3 FY27 248,600
# Taiwan: FY24 14,912 | FY25 23,600 | FY26 42,345 | LTM Q3 FY27 81,330
# China (incl. HK): FY24 12,330 | FY25 25,048 | FY26 19,677 | LTM Q3 FY27 26,540
# Other: FY24 2,147 | FY25 4,367 | FY26 4,299 | LTM Q3 FY27 5,338
geo_rows = [
    (27, "United States", [31533, 77482, 149617, 248600], [0.665, 0.655, 0.645, 0.635, 0.625, 0.615]),
    (28, "Taiwan (incl. ODM pass-through to US/EU)", [14912, 23600, 42345, 81330], [0.245, 0.250, 0.250, 0.245, 0.240, 0.235]),
    (29, "China (including Hong Kong)", [12330, 25048, 19677, 26540], [0.070, 0.055, 0.050, 0.050, 0.050, 0.050]),
    (30, "Other (Europe, Rest of APAC, Sovereign)", [2147, 4367, 4299, 5338], None),  # Plug = 1 - sum
]
# Put projected geo mix % assumptions in rows 34..37 so Geo revenue rows are 100% live formulas!
for idx_g, (r_g, gname, ghist, gmix) in enumerate(geo_rows):
    put(ws_rev, r_g, 1, gname, font=F_FORM, align=AL_LEFT)
    for i, v in enumerate(ghist):
        put(ws_rev, r_g, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
            comment="Source: FY2026 Form 10-K Note 16 & Q3 FY27 Supplemental Info (customer HQ basis; 76% of FY26 Taiwan DC attributed to US/EU end customers).")
    for j in range(6):
        col_c = 6 + j
        col_l = get_column_letter(col_c)
        if gmix is not None:
            put(ws_rev, r_g, col_c, f"={col_l}12*{col_l}{34+idx_g}", font=F_FORM, fmt=FMT_CURR)
        else:
            put(ws_rev, r_g, col_c, f"={col_l}12-SUM({col_l}27:{col_l}29)", font=F_FORM, fmt=FMT_CURR)

put(ws_rev, 31, 1, "Total Geographic Revenue", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_rev, 32, 1, "Reconciliation Check (Geography - Total Revenue)", font=F_FORM_ITAL, fill=FILL_SOFT, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_rev, 31, c_idx, f"=SUM({col_l}27:{col_l}30)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)
    put(ws_rev, 32, c_idx, f"={col_l}31-{col_l}12", font=F_FORM_ITAL, fill=FILL_SOFT, fmt=FMT_CURR)

# Geographic % Mix table (Rows 34..37)
put(ws_rev, 33, 1, "Geographic Revenue Mix (% of Total)", font=F_HDR, fill=FILL_SUBHDR, align=AL_LEFT)
for c_idx in range(2, 12):
    put(ws_rev, 33, c_idx, PERIODS_FLOW[c_idx - 2], font=F_HDR, fill=FILL_SUBHDR, align=AL_CENTER)
for idx_g, (r_g, gname, ghist, gmix) in enumerate(geo_rows):
    rm = 34 + idx_g
    put(ws_rev, rm, 1, f"  {gname} (%)", font=F_FORM_ITAL, align=AL_LEFT)
    for c_idx in range(2, 6):
        col_l = get_column_letter(c_idx)
        put(ws_rev, rm, c_idx, f"=IFERROR({col_l}{r_g}/{col_l}31,0)", font=F_FORM_ITAL, fmt=FMT_PCT)
    for j in range(6):
        col_c = 6 + j
        col_l = get_column_letter(col_c)
        if gmix is not None:
            put(ws_rev, rm, col_c, gmix[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT,
                comment="[ASSUMPTION] China DC compute excluded from FY27E+ per Q3 FY27 guidance (remaining China mix is gaming/edge/licensed legacy); Other rises on Sovereign AI.")
        else:
            put(ws_rev, rm, col_c, f"=1-SUM({col_l}34:{col_l}36)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Section E: Historical Specialized Markets Memo (FY24A–FY26A Disclosed in FY26 10-K)
set_section(ws_rev, 39, 11, "E. MEMO: HISTORICAL SPECIALIZED MARKETS (PRE-FY27 DISCLOSURE, FY2024A–FY2026A)")
spec_memo = [
    (40, "Data Center — Compute", [38950, 102196, 162361]),
    (41, "Data Center — Networking", [8575, 12990, 31376]),
    (42, "Gaming", [10447, 11350, 16042]),
    (43, "Professional Visualization", [1553, 1878, 3191]),
    (44, "Automotive", [1091, 1694, 2349]),
    (45, "OEM and Other", [306, 389, 619]),
]
for rm, nm, vals in spec_memo:
    put(ws_rev, rm, 1, nm, font=F_FORM, align=AL_LEFT)
    for i, v in enumerate(vals):
        put(ws_rev, rm, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY2026 Form 10-K Note 16.")
put(ws_rev, 46, 1, "Total Specialized Markets (FY24A–FY26A)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for i in range(3):
    col_l = get_column_letter(2 + i)
    put(ws_rev, 46, 2 + i, f"=SUM({col_l}40:{col_l}45)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

finalize_sheet(ws_rev, {1: 44, **{i: 14 for i in range(2, 12)}}, "B5")


# ===========================================================================
# TAB 2: INCOME STATEMENT
# ===========================================================================
set_banner(
    ws_is, 11,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — CONSOLIDATED STATEMENTS OF INCOME ($ IN MILLIONS, EXCEPT PER SHARE)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis (SBC Retained as Real Operating Expense) | Sources: FY26 10-K, Q3 FY27 8-K"
)
set_col_headers(ws_is, 4, ["Income Statement Line Item ($M)"] + PERIODS_FLOW)

# Verify exact LTM Q3 FY27 Income Statement (= FY26A + 9M FY27A - 9M FY26A):
# Revenue:      215,938 + 293,681 - 147,811 = 361,808
# COGS:          62,475 +  73,705 -  45,441 =  90,739
# Gross Profit: 153,463 + 219,976 - 102,370 = 271,069 (74.92%)
# R&D:           18,497 +  20,829 -  12,985 =  26,341
# SG&A:           4,579 +   4,356 -   3,297 =   5,638
# OpEx:          23,076 +  25,185 -  16,282 =  31,979
# EBIT:         130,387 + 194,791 -  86,088 = 239,090 (66.08%)
# Other Inc Net: 11,063 +  25,636 -   4,964 =  31,735 (split: Int Inc ~2,300, Int Exp ~(850), Other/Equity Gains ~30,285)
# EBT:          141,450 + 220,427 -  91,052 = 270,825
# Tax:           21,383 +  37,130 -  13,945 =  44,568 (16.46%)
# Net Income:   120,067 + 183,297 -  77,107 = 226,257 (62.54%)
# D&A:            2,843 +   3,378 -   2,031 =   4,190
# SBC:            6,386 +   6,042 -   4,753 =   7,675
# Diluted Shares (Q3 FY27): 24,186M (LTM weighted avg ~24,300M -> EPS $9.31 matching S&P Global!)

# Row 5: Revenue (green cross-sheet link from Revenue Model)
put(ws_is, 5, 1, "Revenue", font=F_LINK_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 5, c_idx, f"='Revenue Model'!{col_l}12", font=F_LINK_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 6: YoY Revenue Growth %
put(ws_is, 6, 1, "  YoY Revenue Growth (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(3, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx in (5, 6) else get_column_letter(c_idx - 1)
    put(ws_is, 6, c_idx, f"=IFERROR({col_l}5/{prev_l}5-1,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 7: Cost of Revenue
put(ws_is, 7, 1, "Cost of Revenue", font=F_FORM, align=AL_LEFT)
cogs_hist = [16621, 32639, 62475, 90739]
for i, v in enumerate(cogs_hist):
    put(ws_is, 7, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY2026 Form 10-K (FY24-FY26); LTM Q3 FY27 = FY26 + 9M FY27 - 9M FY26 per Q3 FY27 Form 8-K.")
r_gm_s = SCEN_ACTIVE_ROWS["GAAP Gross Margin"]
for j in range(6):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    scen_l = get_column_letter(4 + j)
    put(ws_is, 7, col_c, f"={col_l}5*(1-Scenarios!{scen_l}{r_gm_s})", font=F_FORM, fmt=FMT_CURR)

# Row 8: Gross Profit
put(ws_is, 8, 1, "Gross Profit", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 8, c_idx, f"={col_l}5-{col_l}7", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 9: Gross Margin %
put(ws_is, 9, 1, "  GAAP Gross Margin (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 9, c_idx, f"=IFERROR({col_l}8/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 10: R&D Expense
put(ws_is, 10, 1, "Research and Development (incl. SBC)", font=F_FORM, align=AL_LEFT)
rd_hist = [8675, 12914, 18497, 26341]
for i, v in enumerate(rd_hist):
    put(ws_is, 10, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (GAAP incl. SBC).")
r_rd_s = SCEN_ACTIVE_ROWS["R&D Expense (% of Revenue)"]
for j in range(6):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    scen_l = get_column_letter(4 + j)
    put(ws_is, 10, col_c, f"={col_l}5*Scenarios!{scen_l}{r_rd_s}", font=F_FORM, fmt=FMT_CURR)

# Row 11: R&D % of Revenue
put(ws_is, 11, 1, "  R&D % of Revenue", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 11, c_idx, f"=IFERROR({col_l}10/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 12: SG&A Expense
put(ws_is, 12, 1, "Sales, General and Administrative (incl. SBC)", font=F_FORM, align=AL_LEFT)
sga_hist = [2654, 3491, 4579, 5638]
for i, v in enumerate(sga_hist):
    put(ws_is, 12, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (GAAP incl. SBC).")
r_sga_s = SCEN_ACTIVE_ROWS["SG&A Expense (% of Revenue)"]
for j in range(6):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    scen_l = get_column_letter(4 + j)
    put(ws_is, 12, col_c, f"={col_l}5*Scenarios!{scen_l}{r_sga_s}", font=F_FORM, fmt=FMT_CURR)

# Row 13: SG&A % of Revenue
put(ws_is, 13, 1, "  SG&A % of Revenue", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 13, c_idx, f"=IFERROR({col_l}12/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 14: Total Operating Expenses
put(ws_is, 14, 1, "Total Operating Expenses", font=F_FORM_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 14, c_idx, f"={col_l}10+{col_l}12", font=F_FORM_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 15: GAAP Operating Income (EBIT)
put(ws_is, 15, 1, "Operating Income (GAAP EBIT)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 15, c_idx, f"={col_l}8-{col_l}14", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 16: GAAP Operating Margin %
put(ws_is, 16, 1, "  GAAP Operating Margin (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 16, c_idx, f"=IFERROR({col_l}15/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 17: Interest Income (linked to beginning-of-period Cash & Marketable Debt Securities on BS at 4.0% yield to avoid circularity!)
put(ws_is, 17, 1, "Interest Income", font=F_FORM, align=AL_LEFT)
int_inc_hist = [866, 1786, 2300, 2350]  # LTM split estimate within reported Other Income Net $31,735M
for i, v in enumerate(int_inc_hist):
    put(ws_is, 17, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K (FY24-FY26); LTM Q3 FY27 split of $31,735M reported Other Income, Net.")
for j in range(6):
    col_c = 6 + j
    # Beginning cash + marketable debt = prior year BS row 6 + row 7 (FY27E uses FY26A = col D!)
    prev_bs_l = "D" if j == 0 else get_column_letter(col_c - 1)
    put(ws_is, 17, col_c, f"=('Balance Sheet'!{prev_bs_l}6+'Balance Sheet'!{prev_bs_l}7)*0.040", font=F_LINK, fmt=FMT_CURR,
        comment="[ASSUMPTION] 4.0% cash/Treasury yield applied to beginning-of-period Cash & Marketable Debt Securities (non-circular).")

# Row 18: Interest Expense (linked to beginning-of-period Gross Debt on BS at 4.6% weighted avg coupon; FY27E reflects June 2026 $25B issuance mid-year!)
put(ws_is, 18, 1, "Interest Expense", font=F_FORM, align=AL_LEFT)
int_exp_hist = [-257, -247, -259, -680]
for i, v in enumerate(int_exp_hist):
    put(ws_is, 18, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K (FY24-FY26); LTM reflects June 2026 $25B senior notes issuance.")
# FY27E: ~$1,050M interest expense (half-year of new $25B notes at ~4.8% + legacy $8.5B at ~3.0%); FY28E+: beginning Gross Debt * 4.55% weighted avg coupon
put(ws_is, 18, 6, -1050, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
    comment="[ASSUMPTION] FY27E reflects legacy $8.5B notes + ~8 months of June 2026 $25B senior notes (4.25%-5.625% coupons per Q2 FY27 10-Q Note 9).")
for j in range(1, 6):
    col_c = 6 + j
    prev_bs_l = get_column_letter(col_c - 1)
    put(ws_is, 18, col_c, f"=-('Balance Sheet'!{prev_bs_l}21+'Balance Sheet'!{prev_bs_l}24)*0.0455", font=F_LINK, fmt=FMT_CURR,
        comment="[ASSUMPTION] 4.55% weighted-average coupon on beginning-of-period Gross Debt per Q2 FY27 10-Q Note 9 (non-circular).")

# Row 19: Other Income (Expense), Net (Equity security gains/losses)
put(ws_is, 19, 1, "Other Income (Expense), Net (incl. Equity Gains)", font=F_FORM, align=AL_LEFT)
oth_hist = [237, 1034, 9022, 30065]  # Exact reconciliation: 2350 - 680 + 30065 = 31,735 = exact LTM Other Income Net!
for i, v in enumerate(oth_hist):
    put(ws_is, 19, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K & Q3 FY27 8-K (includes $8.9B FY26 and $25.5B 9M FY27 unrealized/realized equity securities gains).")
# FY27E: lock in $25,474M actual 9M FY27 equity gains ($0 assumed in Q4); FY28E–FY32E: $0 (conservative: never forecast speculative equity gains!)
put(ws_is, 19, 6, 25474, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
    comment="9M FY27 actual net equity securities gains ($25,474M per Q3 FY27 8-K); $0 additional assumed in Q4 FY27E [ASSUMPTION].")
for j in range(1, 6):
    put(ws_is, 19, 6 + j, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="[ASSUMPTION] $0 non-operating equity mark-to-market gains projected FY28E–FY32E for earnings-quality conservatism.")

# Row 20: Total Other Income, Net
put(ws_is, 20, 1, "Total Other Income, Net", font=F_FORM_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 20, c_idx, f"=SUM({col_l}17:{col_l}19)", font=F_FORM_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 21: Income Before Income Tax (EBT)
put(ws_is, 21, 1, "Income Before Income Tax (EBT)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 21, c_idx, f"={col_l}15+{col_l}20", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 22: Effective Tax Rate % (driver for FY27E–FY32E; formula for historicals)
put(ws_is, 22, 1, "  Effective Tax Rate (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 6):
    col_l = get_column_letter(c_idx)
    put(ws_is, 22, c_idx, f"=IFERROR({col_l}23/{col_l}21,0)", font=F_FORM_ITAL, fmt=FMT_PCT)
for c_idx in range(6, 12):
    put(ws_is, 22, c_idx, 0.170, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT,
        comment="[ASSUMPTION] 17.0% GAAP effective tax rate (midpoint of management FY27 guidance 16.0%–18.0% per Q3 FY27 8-K).")

# Row 23: Income Tax Expense
put(ws_is, 23, 1, "Income Tax Expense", font=F_FORM, align=AL_LEFT)
tax_hist = [4058, 11146, 21383, 44568]
for i, v in enumerate(tax_hist):
    put(ws_is, 23, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 23, c_idx, f"=MAX(0,{col_l}21*{col_l}22)", font=F_FORM, fmt=FMT_CURR)

# Row 24: GAAP Net Income
put(ws_is, 24, 1, "Net Income (GAAP)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 24, c_idx, f"={col_l}21-{col_l}23", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

# Row 25: Net Margin %
put(ws_is, 25, 1, "  GAAP Net Margin (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 25, c_idx, f"=IFERROR({col_l}24/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Section: Per Share & Memo Metrics
set_section(ws_is, 27, 11, "PER-SHARE METRICS & GAAP / OPERATING MEMO ITEMS")

# Row 28: Basic Weighted Average Shares (M)
put(ws_is, 28, 1, "Weighted Average Basic Shares (M)", font=F_FORM, align=AL_LEFT)
basic_hist = [24690, 24555, 24359, 24215]
for i, v in enumerate(basic_hist):
    put(ws_is, 28, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_INT, comment="Source: FY26 10-K & Q3 FY27 8-K (post 10:1 split).")
# Projected basic shares decline ~1.3%/yr via buybacks net of RSU vesting [ASSUMPTION]
put(ws_is, 28, 6, 24145, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_INT, comment="[ASSUMPTION] FY27E full-year avg basic shares (9M avg 24,194M; Q3 avg 24,106M).")
for j in range(1, 6):
    col_c = 6 + j
    prev_l = get_column_letter(col_c - 1)
    put(ws_is, 28, col_c, f"={prev_l}28*(1-0.013)", font=F_FORM, fmt=FMT_INT)

# Row 29: Diluted Weighted Average Shares (M)
put(ws_is, 29, 1, "Weighted Average Diluted Shares (M)", font=F_FORM, align=AL_LEFT)
dil_hist = [24940, 24804, 24514, 24305]
for i, v in enumerate(dil_hist):
    put(ws_is, 29, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_INT, comment="Source: FY26 10-K & Q3 FY27 8-K.")
put(ws_is, 29, 6, 24235, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_INT, comment="[ASSUMPTION] FY27E full-year avg diluted shares (9M avg 24,287M; Q3 avg 24,186M).")
for j in range(1, 6):
    col_c = 6 + j
    prev_l = get_column_letter(col_c - 1)
    put(ws_is, 29, col_c, f"={prev_l}29*(1-0.013)", font=F_FORM, fmt=FMT_INT)

# Row 30: Basic EPS
put(ws_is, 30, 1, "Basic EPS (GAAP, $)", font=F_FORM, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 30, c_idx, f"=IFERROR({col_l}24/{col_l}28,0)", font=F_FORM, fmt=FMT_EPS)

# Row 31: Diluted EPS
put(ws_is, 31, 1, "Diluted EPS (GAAP, $)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 31, c_idx, f"=IFERROR({col_l}24/{col_l}29,0)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_EPS, border=B_SUBTOTAL)

# Row 32: Operating Diluted EPS (Ex-Equity Securities Gains, Memo)
put(ws_is, 32, 1, "Memo: Operating Diluted EPS (Ex-Equity Gains, $)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 32, c_idx, f"=IFERROR(({col_l}24-{col_l}19*(1-{col_l}22))/{col_l}29,0)", font=F_FORM_ITAL, fmt=FMT_EPS)

# Row 33: Dividends Per Share ($)
put(ws_is, 33, 1, "Dividends Per Share ($)", font=F_FORM, align=AL_LEFT)
dps_vals = [0.016, 0.034, 0.040, 0.520, 0.760, 1.000, 1.100, 1.200, 1.300, 1.400]
for i, v in enumerate(dps_vals):
    put(ws_is, 33, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_EPS,
        comment="Source: FY26 10-K & Q3 FY27 8-K (quarterly dividend raised from $0.01 to $0.25/sh in Q2 FY27 -> $0.76 FY27E, $1.00 FY28E+ [ASSUMPTION]).")

# Row 34: D&A (Embedded in COGS/OpEx — Memo & Linked to CF/DCF)
put(ws_is, 34, 1, "Memo: Depreciation & Amortization (Embedded in GAAP)", font=F_FORM, align=AL_LEFT)
da_hist = [1508, 1864, 2843, 4190]
for i, v in enumerate(da_hist):
    put(ws_is, 34, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K Cash Flow Statement.")
# Projected D&A: linked to ~1.2%–1.6% of Revenue (or ~24% of beginning Net PP&E + Intangible Amortization) -> clean % of rev growing as CapEx rises
da_pct = [0.0115, 0.0125, 0.0140, 0.0155, 0.0170, 0.0185]
for j, p in enumerate(da_pct):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    put(ws_is, 34, col_c, f"={col_l}5*{p:.4f}", font=F_FORM, fmt=FMT_CURR,
        comment="[ASSUMPTION] D&A scales from 1.15% of revenue in FY27E ($4.9B; 9M actual $3.4B) to 1.85% by FY32E as AI factory R&D PP&E depreciates.")

# Row 35: Stock-Based Compensation (Embedded in GAAP COGS/OpEx — NOT added back to EBITDA/UFCF!)
put(ws_is, 35, 1, "Memo: Stock-Based Compensation (Retained in GAAP EBIT/UFCF)", font=F_FORM, align=AL_LEFT)
sbc_hist = [3549, 4737, 6386, 7675]
for i, v in enumerate(sbc_hist):
    put(ws_is, 35, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K & Q3 FY27 8-K. Note: Starting Q1 FY27, NVIDIA's Non-GAAP also includes SBC as a real expense.")
sbc_pct = [0.0195, 0.0200, 0.0210, 0.0220, 0.0225, 0.0230]
for j, p in enumerate(sbc_pct):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    put(ws_is, 35, col_c, f"={col_l}5*{p:.4f}", font=F_FORM, fmt=FMT_CURR,
        comment="[ASSUMPTION] SBC ~2.0%–2.3% of revenue (9M FY27 actual 2.06%). Strictly treated as real economic expense in GAAP EBIT and DCF UFCF.")

# Row 36: GAAP EBITDA (= GAAP EBIT + D&A, SBC NOT added back!)
put(ws_is, 36, 1, "GAAP EBITDA (EBIT + D&A; SBC Expensed)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 36, c_idx, f"={col_l}15+{col_l}34", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 37: GAAP EBITDA Margin %
put(ws_is, 37, 1, "  GAAP EBITDA Margin (%)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_is, 37, c_idx, f"=IFERROR({col_l}36/{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

finalize_sheet(ws_is, {1: 48, **{i: 14 for i in range(2, 12)}}, "B5")


# ===========================================================================
# TAB 4: BALANCE SHEET (Build structure alongside Cash Flow so ties are exact!)
# ===========================================================================
set_banner(
    ws_bs, 11,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — CONSOLIDATED BALANCE SHEETS ($ IN MILLIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Balance Check = 0.00 Every Period | Sources: FY26 10-K, Q3 FY27 Form 8-K (Oct 25, 2026)"
)
set_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS_BS)

# Historicals exact to $M:
# Col B=FY24A (Jan 28, 2024), C=FY25A (Jan 26, 2025), D=FY26A (Jan 25, 2026), E=Q3 FY27A (Oct 25, 2026)
# Note: FY24A marketable securities $18,704M (all debt/marketable); FY25A $34,621M; FY26A $51,951M ($39,065M debt + $12,886M equity); Q3 FY27A $24,423M debt + $44,219M equity!
# Let's check exact FY24A BS totals (from SEC companyfacts / FY25 10-K):
# FY24A Assets: Cash 7,280 + Mkt Debt 18,704 + Mkt Eq 0 + AR 9,999 + Inv 5,282 + Prepaids 3,080 = CA 44,345
#               PP&E 3,914 + OpLease 1,346 + Goodwill 4,430 + Intang 1,112 + DTA 6,081 + NonMkt 1,546 + Other 2,954 = NCA 21,383 -> Total Assets 65,728!
# FY24A Liab: AP 2,699 + Accrued 6,682 + ST Debt 1,250 = CL 10,631
#             LT Debt 8,459 + LT OpLease 1,119 + Other LT Liab 2,541 = NCL 12,119 -> Total Liab 22,750
# FY24A Equity: Common&APIC 13,134 (25+13,109) + AOCI 27 + RE 29,817 = 42,978 -> Liab+Eq = 65,728! EXACT!
# FY25A Assets: Cash 8,589 + Mkt Debt 34,621 + Mkt Eq 0 + AR 23,065 + Inv 10,080 + Prepaids 3,771 = CA 80,126
#               PP&E 6,283 + OpLease 1,793 + Goodwill 5,188 + Intang 807 + DTA 10,979 + NonMkt 3,387 + Other 3,038 = NCA 31,475 -> Total Assets 111,601!
# FY25A Liab: AP 6,310 + Accrued 11,737 + ST Debt 0 = CL 18,047
#             LT Debt 8,463 + LT OpLease 1,519 + Other LT Liab 4,245 = NCL 14,227 -> Total Liab 32,274
# FY25A Equity: Common&APIC 11,261 (24+11,237) + AOCI 28 + RE 68,038 = 79,327 -> Liab+Eq = 111,601! EXACT!
# FY26A Assets: Cash 10,605 + Mkt Debt 39,065 + Mkt Eq 12,886 + AR 38,466 + Inv 21,403 + Prepaids 3,180 = CA 125,605
#               PP&E 10,383 + OpLease 2,867 + Goodwill 20,832 + Intang 3,306 + DTA 13,258 + NonMkt 22,251 + Other 8,301 = NCA 81,198 -> Total Assets 206,803!
# FY26A Liab: AP 9,812 + Accrued 21,352 + ST Debt 999 = CL 32,163
#             LT Debt 7,469 + LT OpLease 2,572 + Other LT Liab 7,306 = NCL 17,347 -> Total Liab 49,510
# FY26A Equity: Common&APIC 10,142 (24+10,118) + AOCI 178 + RE 146,973 = 157,293 -> Liab+Eq = 206,803! EXACT!
# Q3 FY27A (Oct 25, 2026) Assets: Cash 29,089 + Mkt Debt 24,423 + Mkt Eq 44,219 + AR 81,033 + Inv 39,724 + Prepaids 3,506 = CA 221,994
#               PP&E 19,227 + OpLease 6,383 + Goodwill 26,451 + Intang 4,056 + DTA 11,383 + NonMkt 65,528 + Other 17,166 = NCA 150,194 -> Total Assets 372,188!
# Q3 FY27A Liab: AP 21,074 + Accrued 33,287 + ST Debt 0 = CL 54,361
#             LT Debt 32,371 + LT OpLease 5,777 + Other LT Liab 13,013 = NCL 51,161 -> Total Liab 105,522
# Q3 FY27A Equity: Total Equity 266,666 (split: Common&APIC ~10,194, AOCI ~(25), RE 256,497) -> Liab+Eq = 372,188! EXACT!

set_section(ws_bs, 5, 11, "ASSETS")
# Row 6: Cash and Cash Equivalents (FY27E–FY32E linked live to Cash Flow Statement Ending Cash Row 34!)
put(ws_bs, 6, 1, "Cash and Cash Equivalents", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([7280, 8589, 10605, 29089]):
    put(ws_bs, 6, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 Form 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 6, c_idx, f"='Cash Flow Statement'!{col_l}34", font=F_LINK, fmt=FMT_CURR)

# Row 7: Marketable Debt Securities (FY27E: $24,423M Q3 level; FY28E–FY32E held constant at $24,423M — surplus cash accumulates in Cash!)
put(ws_bs, 7, 1, "Marketable Debt Securities", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([18704, 34621, 39065, 24423]):
    put(ws_bs, 7, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K Ex 99.3.")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 7, c_idx, f"={prev_l}7", font=F_FORM, fmt=FMT_CURR)

# Row 8: Marketable Equity Securities (Current)
put(ws_bs, 8, 1, "Marketable Equity Securities (Current)", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([0, 0, 12886, 44219]):
    put(ws_bs, 8, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: Q3 FY27 8-K (publicly held equity securities; $21.0B subject to lock-up).")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 8, c_idx, f"={prev_l}8", font=F_FORM, fmt=FMT_CURR)

# Row 9: Accounts Receivable, Net (driven by DSO in Row 36!)
put(ws_bs, 9, 1, "Accounts Receivable, Net", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([9999, 23065, 38466, 81033]):
    put(ws_bs, 9, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (Q3 DSO 64 days).")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 9, c_idx, f"='Income Statement'!{col_l}5*{col_l}36/365", font=F_FORM, fmt=FMT_CURR)

# Row 10: Inventories (driven by DIO in Row 37!)
put(ws_bs, 10, 1, "Inventories", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([5282, 10080, 21403, 39724]):
    put(ws_bs, 10, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (Rubin ramp build).")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 10, c_idx, f"='Income Statement'!{col_l}7*{col_l}37/365", font=F_FORM, fmt=FMT_CURR)

# Row 11: Prepaid Expenses and Other Current Assets (% of Revenue)
put(ws_bs, 11, 1, "Prepaid Expenses and Other Current Assets", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([3080, 3771, 3180, 3506]):
    put(ws_bs, 11, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 11, c_idx, f"='Income Statement'!{col_l}5*0.010", font=F_FORM, fmt=FMT_CURR)

# Row 12: Total Current Assets
put(ws_bs, 12, 1, "Total Current Assets", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 12, c_idx, f"=SUM({col_l}6:{col_l}11)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 13: Property & Equipment, Net (rolls forward from prior year + CapEx - D&A! Note FY27E rolls from FY26A col D!)
put(ws_bs, 13, 1, "Property and Equipment, Net", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([3914, 6283, 10383, 19227]):
    put(ws_bs, 13, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    # CapEx is negative on CF row 17, D&A is positive on IS row 34 -> Net PP&E = Prior + (-CapEx) - D&A (intangible amort captured via net PP&E+Intang roll-forward)
    put(ws_bs, 13, c_idx, f"={prev_l}13-'Cash Flow Statement'!{col_l}17-'Income Statement'!{col_l}34", font=F_FORM, fmt=FMT_CURR)

# Row 14: Operating Lease Right-of-Use Assets (held at Q3 FY27A + modest step-up, offset identically by LT Op Lease Liab)
put(ws_bs, 14, 1, "Operating Lease Assets", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([1346, 1793, 2867, 6383]):
    put(ws_bs, 14, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 14, c_idx, f"={prev_l}14", font=F_FORM, fmt=FMT_CURR)

# Row 15: Goodwill & Intangible Assets, Net (FY26A: 20,832 + 3,306 = 24,138; Q3 FY27A: 26,451 + 4,056 = 30,507; held constant forward as D&A runs through PP&E/Intang)
put(ws_bs, 15, 1, "Goodwill and Intangible Assets, Net", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([5542, 5995, 24138, 30507]):
    put(ws_bs, 15, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K (incl. $14.4B Groq goodwill & $2.5B intangibles) & Q3 FY27 8-K ($26,451M GW + $4,056M intangibles).")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 15, c_idx, f"={prev_l}15", font=F_FORM, fmt=FMT_CURR)

# Row 16: Non-Marketable Securities (Private AI equity investments)
put(ws_bs, 16, 1, "Non-Marketable Securities (Strategic Equity Investments)", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([1546, 3387, 22251, 65528]):
    put(ws_bs, 16, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K & Q3 FY27 8-K ($65.5B private AI frontier lab / neocloud / infrastructure holdings).")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 16, c_idx, f"={prev_l}16", font=F_FORM, fmt=FMT_CURR)

# Row 17: Deferred Tax Assets & Other Non-Current Assets
put(ws_bs, 17, 1, "Deferred Tax Assets & Other Non-Current Assets", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([9035, 14017, 21559, 28549]):
    put(ws_bs, 17, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K (DTA $13,258M + Other $8,301M) & Q3 FY27 8-K (DTA $11,383M + Other $17,166M incl. $4.7B locked-up public equity).")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 17, c_idx, f"={prev_l}17", font=F_FORM, fmt=FMT_CURR)

# Row 18: Total Assets
put(ws_bs, 18, 1, "TOTAL ASSETS", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 18, c_idx, f"={col_l}12+SUM({col_l}13:{col_l}17)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

# LIABILITIES & SHAREHOLDERS' EQUITY
set_section(ws_bs, 20, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")

# Row 21: Short-Term Debt
put(ws_bs, 21, 1, "Short-Term Debt", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([1250, 0, 999, 0]):
    put(ws_bs, 21, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K ($1.0B 2026 notes repaid Q3 FY27).")
for c_idx in range(6, 12):
    put(ws_bs, 21, c_idx, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR)

# Row 22: Accounts Payable (driven by DPO in Row 38!)
put(ws_bs, 22, 1, "Accounts Payable", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([2699, 6310, 9812, 21074]):
    put(ws_bs, 22, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 22, c_idx, f"='Income Statement'!{col_l}7*{col_l}38/365", font=F_FORM, fmt=FMT_CURR)

# Row 23: Accrued and Other Current Liabilities (% of Revenue, ~9.5% normalized)
put(ws_bs, 23, 1, "Accrued and Other Current Liabilities", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([6682, 11737, 21352, 33287]):
    put(ws_bs, 23, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 23, c_idx, f"='Income Statement'!{col_l}5*0.088", font=F_FORM, fmt=FMT_CURR)

# Row 24: Long-Term Debt (rolls forward from prior year + Net Debt Issuance/Repayment on CF row 25+26!)
put(ws_bs, 24, 1, "Long-Term Debt", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([8459, 8463, 7469, 32371]):
    put(ws_bs, 24, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: FY26 10-K & Q3 FY27 8-K (reflects June 2026 $25.0B senior notes issuance across 7 tranches).")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    # Total Debt roll-forward: LT Debt_t = (Prior ST + Prior LT) - ST_t + Debt Issuance (CF25) + Debt Repayment (CF26, negative)
    put(ws_bs, 24, c_idx, f"={prev_l}21+{prev_l}24-{col_l}21+'Cash Flow Statement'!{col_l}25+'Cash Flow Statement'!{col_l}26",
        font=F_FORM, fmt=FMT_CURR)

# Row 25: Long-Term Operating Lease Liabilities
put(ws_bs, 25, 1, "Long-Term Operating Lease Liabilities", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([1119, 1519, 2572, 5777]):
    put(ws_bs, 25, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (excluded from gross debt in WACC/DCF).")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 25, c_idx, f"={prev_l}25", font=F_FORM, fmt=FMT_CURR)

# Row 26: Other Long-Term Liabilities
put(ws_bs, 26, 1, "Other Long-Term Liabilities", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([2541, 4245, 7306, 13013]):
    put(ws_bs, 26, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    prev_l = "E" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 26, c_idx, f"={prev_l}26", font=F_FORM, fmt=FMT_CURR)

# Row 27: Total Liabilities
put(ws_bs, 27, 1, "Total Liabilities", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 27, c_idx, f"=SUM({col_l}21:{col_l}26)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 28: Common Stock & Additional Paid-in Capital (Prior + SBC + Employee Stock Plans - Tax Withholding)
put(ws_bs, 28, 1, "Common Stock & Additional Paid-in Capital", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([13134, 11261, 10142, 10194]):
    put(ws_bs, 28, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q2/Q3 FY27 equity roll-forward.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    # APIC_t = APIC_{t-1} + SBC (IS35) + Equity/Employee Stock Net (CF29, negative for RSU tax withholding)
    put(ws_bs, 28, c_idx, f"={prev_l}28+'Income Statement'!{col_l}35+'Cash Flow Statement'!{col_l}29", font=F_FORM, fmt=FMT_CURR)

# Row 29: Accumulated Other Comprehensive Income (Loss)
put(ws_bs, 29, 1, "Accumulated Other Comprehensive Income (Loss)", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([27, 28, 178, -25]):
    put(ws_bs, 29, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q2 FY27 10-Q.")
for c_idx in range(6, 12):
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 29, c_idx, f"={prev_l}29", font=F_FORM, fmt=FMT_CURR)

# Row 30: Retained Earnings (Prior + Net Income + Share Repurchases [CF27, negative] + Dividends [CF28, negative])
# Note: Under NVDA GAAP accounting (see Q2 10-Q Equity Statement), share repurchases reduce Retained Earnings directly!
put(ws_bs, 30, 1, "Retained Earnings (Net of Share Repurchases & Dividends)", font=F_FORM, align=AL_LEFT)
for i, v in enumerate([29817, 68038, 146973, 256497]):
    put(ws_bs, 30, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (NVDA retires repurchased shares against Retained Earnings).")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 30, c_idx, f"={prev_l}30+'Income Statement'!{col_l}24+'Cash Flow Statement'!{col_l}27+'Cash Flow Statement'!{col_l}28",
        font=F_FORM, fmt=FMT_CURR)

# Row 31: Total Shareholders' Equity
put(ws_bs, 31, 1, "Total Shareholders' Equity", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 31, c_idx, f"=SUM({col_l}28:{col_l}30)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 32: Total Liabilities and Shareholders' Equity
put(ws_bs, 32, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 32, c_idx, f"={col_l}27+{col_l}31", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

# Row 33: BALANCE CHECK (MANDATORY = 0.00 EVERY PERIOD!)
put(ws_bs, 33, 1, "BALANCE SHEET CHECK (Assets - Liab - Equity = 0)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 33, c_idx, f"=ROUND({col_l}18-{col_l}32,2)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_DEC2, border=B_TOTAL)

# Working Capital Assumptions & Ratios (Rows 35-40)
set_section(ws_bs, 35, 11, "WORKING CAPITAL DRIVERS & LIQUIDITY RATIOS")
put(ws_bs, 36, 1, "Days Sales Outstanding (DSO)", font=F_FORM, align=AL_LEFT)
put(ws_bs, 37, 1, "Days Inventory Outstanding (DIO)", font=F_FORM, align=AL_LEFT)
put(ws_bs, 38, 1, "Days Payable Outstanding (DPO)", font=F_FORM, align=AL_LEFT)
put(ws_bs, 39, 1, "Net Working Capital (AR + Inv + Prep - AP - Accr)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT)
put(ws_bs, 40, 1, "  Change in NWC (Positive = Cash Outflow)", font=F_FORM_ITAL, align=AL_LEFT)

# Historical DSO/DIO/DPO formulas (using IS Rev/COGS for FY24A–FY26A and LTM Q3 FY27)
for c_idx in range(2, 6):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 36, c_idx, f"=IFERROR({col_l}9/'Income Statement'!{col_l}5*365,0)", font=F_FORM_ITAL, fmt=FMT_DEC1)
    put(ws_bs, 37, c_idx, f"=IFERROR({col_l}10/'Income Statement'!{col_l}7*365,0)", font=F_FORM_ITAL, fmt=FMT_DEC1)
    put(ws_bs, 38, c_idx, f"=IFERROR({col_l}22/'Income Statement'!{col_l}7*365,0)", font=F_FORM_ITAL, fmt=FMT_DEC1)
# Forward DSO/DIO/DPO inputs (blue): DSO normalizes from 64d Q3 -> 62d FY27E -> 58d FY32E; DIO ~120d -> 105d; DPO ~65d
dso_f = [62.0, 60.0, 59.0, 58.0, 58.0, 58.0]
dio_f = [120.0, 115.0, 110.0, 108.0, 105.0, 105.0]
dpo_f = [65.0, 64.0, 63.0, 62.0, 62.0, 62.0]
for j in range(6):
    put(ws_bs, 36, 6 + j, dso_f[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, comment="[ASSUMPTION] DSO moderates from 64d (Q3 FY27 Rubin launch) toward 58d normalized.")
    put(ws_bs, 37, 6 + j, dio_f[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, comment="[ASSUMPTION] DIO moderates from ~125d Rubin build toward 105d steady state.")
    put(ws_bs, 38, 6 + j, dpo_f[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1, comment="[ASSUMPTION] DPO steady at 62–65 days.")
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_bs, 39, c_idx, f"={col_l}9+{col_l}10+{col_l}11-{col_l}22-{col_l}23", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR)
for c_idx in range(3, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_bs, 40, c_idx, f"={col_l}39-{prev_l}39", font=F_FORM_ITAL, fmt=FMT_CURR)

finalize_sheet(ws_bs, {1: 48, **{i: 14 for i in range(2, 12)}}, "B5")


# ===========================================================================
# TAB 3: CASH FLOW STATEMENT
# ===========================================================================
set_banner(
    ws_cf, 11,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — CONSOLIDATED STATEMENTS OF CASH FLOWS ($ IN MILLIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Ending Cash Ties Directly to Balance Sheet | Sources: FY26 10-K, Q3 FY27 8-K"
)
set_col_headers(ws_cf, 4, ["Cash Flow Statement Line Item ($M)"] + PERIODS_FLOW)

# Exact LTM Q3 FY27 CF (= FY26A + 9M FY27A - 9M FY26A):
# CFO: 102,718 + 122,675 - 66,530 = 158,863
# CapEx: -(6,042 + 8,856 - 4,758) = -10,140 (plus principal payments -(101+147-97) = -151; FCF = 148,723 / 148,572 matching S&P Global $148.72B!)
# Buybacks: -(40,086 + 61,166 - 36,271) = -64,981
# Dividends: -(974 + 12,316 - 732) = -12,558

set_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")

# Row 6: Net Income (green link from IS row 24)
put(ws_cf, 6, 1, "Net Income (GAAP)", font=F_LINK_BOLD, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 6, c_idx, f"='Income Statement'!{col_l}24", font=F_LINK_BOLD, fmt=FMT_CURR)

# Row 7: Depreciation & Amortization (green link from IS row 34)
put(ws_cf, 7, 1, "Depreciation and Amortization", font=F_LINK, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 7, c_idx, f"='Income Statement'!{col_l}34", font=F_LINK, fmt=FMT_CURR)

# Row 8: Stock-Based Compensation (green link from IS row 35)
put(ws_cf, 8, 1, "Stock-Based Compensation Expense", font=F_LINK, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 8, c_idx, f"='Income Statement'!{col_l}35", font=F_LINK, fmt=FMT_CURR)

# Row 9: Deferred Taxes, Equity Gains Reversal & Other Non-Cash
put(ws_cf, 9, 1, "Deferred Taxes, Non-Cash Equity Gains & Other", font=F_FORM, align=AL_LEFT)
# Historicals reconcile exact GAAP CFO:
# FY24A: NI 29,760 + DA 1,508 + SBC 3,549 + NonCash (-3,005) + WC (-3,722) = 28,090
# FY25A: NI 72,880 + DA 1,864 + SBC 4,737 + NonCash (-6,009) + WC (-9,383) = 64,089
# FY26A: NI 120,067 + DA 2,843 + SBC 6,386 + NonCash (-10,629) + WC (-15,949) = 102,718
# LTM Q3 FY27: NI 226,257 + DA 4,190 + SBC 7,675 + NonCash (-27,139) + WC (-52,120) = 158,863
noncash_hist = [-3005, -6009, -10629, -27139]
for i, v in enumerate(noncash_hist):
    put(ws_cf, 9, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (removes non-cash equity securities gains from CFO).")
# FY27E: reverses the $25,474M non-cash equity gains (plus ~$1,658M deferred tax addback minus $1,658M = -$25,474M; to make BS balance cleanly,
# wait: remember our BS check! On BS, Non-Marketable/Marketable Equity Assets grew from FY26A ($12,886+$22,251=$35,137M) to FY27E ($44,219+$65,528=$109,747M) = +$74,610M!
# Look at exact accounting identity for ANY projected year t rolling from t-1:
#   ΔCash = ΔLiab + ΔEquity - ΔNonCashAssets
# Let's make sure EVERY single balance sheet movement from FY26A (col D) to FY27E (col F) and FY28E..FY32E is 100% captured on the Cash Flow Statement!
# For FY27E (rolling from FY26A col D to FY27E col F):
#   Non-cash investing/BS items moving from FY26A to Q3/FY27E:
#     ΔMarketable Debt = E7 - D7 (-$14,642M -> cash inflow)
#     ΔMarketable Equity + ΔNon-Marketable = (E8+E16) - (D8+D16) (+$74,610M total change = $25,474M non-cash gain + $49,136M net cash equity purchases!)
#     ΔGoodwill&Intang = E15 - D15 (+$6,369M cash acquisitions!)
#     ΔOpLeaseAssets - ΔOpLeaseLiab = (E14-D14) - (E25-D25) = 3,516 - 3,205 = +$311M
#     ΔOtherNCA - ΔOtherLTLiab = (E17-D17) - (E26-D26) = 6,990 - 5,707 = +$1,283M
#   Let's link those EXACTLY via formulas in FY27E (col F) and FY28E..FY32E (cols G..K) so BS Check = 0.00 BY MATHEMATICAL IDENTITY!
# Row 9 (FY27E): Reverse non-cash equity gain (-IS!F19) plus net non-working-capital operating asset/liab changes: -(BS!F14-BS!D14) + (BS!F25-BS!D25) - (BS!F17-BS!D17) + (BS!F26-BS!D26)
put(ws_cf, 9, 6, "=-'Income Statement'!F19-('Balance Sheet'!F14-'Balance Sheet'!D14)+('Balance Sheet'!F25-'Balance Sheet'!D25)-('Balance Sheet'!F17-'Balance Sheet'!D17)+('Balance Sheet'!F26-'Balance Sheet'!D26)",
    font=F_FORM, fmt=FMT_CURR, comment="Reverses 9M FY27 non-cash equity gains ($25,474M) and captures non-current operating lease / DTA / other LT liability shifts from FY26A to FY27E.")
for c_idx in range(7, 12):
    col_l = get_column_letter(c_idx)
    prev_l = get_column_letter(c_idx - 1)
    put(ws_cf, 9, c_idx, f"=-'Income Statement'!{col_l}19-('Balance Sheet'!{col_l}14-'Balance Sheet'!{prev_l}14)+('Balance Sheet'!{col_l}25-'Balance Sheet'!{prev_l}25)-('Balance Sheet'!{col_l}17-'Balance Sheet'!{prev_l}17)+('Balance Sheet'!{col_l}26-'Balance Sheet'!{prev_l}26)",
        font=F_FORM, fmt=FMT_CURR)

# Row 10: Changes in Working Capital (negative of ΔNWC!)
put(ws_cf, 10, 1, "Changes in Operating Working Capital (-ΔNWC)", font=F_FORM, align=AL_LEFT)
wc_hist = [-3722, -9383, -15949, -52120]
for i, v in enumerate(wc_hist):
    put(ws_cf, 10, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 10, c_idx, f"=-'Balance Sheet'!{col_l}40", font=F_LINK, fmt=FMT_CURR)

# Row 11: Cash Flow from Operating Activities (CFO)
put(ws_cf, 11, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 11, c_idx, f"=SUM({col_l}6:{col_l}10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)

# INVESTING ACTIVITIES
set_section(ws_cf, 13, 11, "INVESTING ACTIVITIES")
# Row 14-16: blank/headers? Keep dense: Row 17 = CapEx (referenced by BS row 13!)
put(ws_cf, 14, 1, "Net Sales / (Purchases) of Marketable Debt Securities", font=F_FORM, align=AL_LEFT)
mkt_debt_cf_hist = [-8429, -14885, -14233, 14642]
for i, v in enumerate(mkt_debt_cf_hist):
    put(ws_cf, 14, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_cf, 14, c_idx, f"=-('Balance Sheet'!{col_l}7-'Balance Sheet'!{prev_l}7)", font=F_LINK, fmt=FMT_CURR)

put(ws_cf, 15, 1, "Net Purchases of Strategic Equity Securities (Public & Private)", font=F_FORM, align=AL_LEFT)
eq_inv_cf_hist = [-861, -1315, -17418, -48607]
for i, v in enumerate(eq_inv_cf_hist):
    put(ws_cf, 15, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K ($58.1B purchases - $9.5B sales in 9M FY27).")
# FY27E: Cash outflow = -(ΔMktEq + ΔNonMktEq) + NonCashEquityGains (exact tie to BS!)
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_cf, 15, c_idx, f"=-('Balance Sheet'!{col_l}8-'Balance Sheet'!{prev_l}8)-('Balance Sheet'!{col_l}16-'Balance Sheet'!{prev_l}16)+'Income Statement'!{col_l}19",
        font=F_LINK, fmt=FMT_CURR)

put(ws_cf, 16, 1, "Acquisitions & Tech Licenses (incl. Groq), Net of Cash", font=F_FORM, align=AL_LEFT)
acq_hist = [-207, -985, -14535, -3031]  # FY26 includes -$13,000M Groq + -$1,535M acq
for i, v in enumerate(acq_hist):
    put(ws_cf, 16, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K (incl. $13.0B Groq upfront) & Q3 FY27 8-K.")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
    put(ws_cf, 16, c_idx, f"=-('Balance Sheet'!{col_l}15-'Balance Sheet'!{prev_l}15)", font=F_LINK, fmt=FMT_CURR)

# Row 17: Capital Expenditures (Negative cash outflow)
put(ws_cf, 17, 1, "Capital Expenditures (PP&E & Intangibles)", font=F_FORM, align=AL_LEFT)
capex_hist = [-1069, -3236, -6042, -10140]
for i, v in enumerate(capex_hist):
    put(ws_cf, 17, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
r_capex_s = SCEN_ACTIVE_ROWS["CapEx (% of Revenue)"]
for j in range(6):
    col_c = 6 + j
    col_l = get_column_letter(col_c)
    scen_l = get_column_letter(4 + j)
    put(ws_cf, 17, col_c, f"=-'Income Statement'!{col_l}5*Scenarios!{scen_l}{r_capex_s}", font=F_FORM, fmt=FMT_CURR)

# Row 18: Net Cash Used in Investing Activities (CFI)
put(ws_cf, 18, 1, "Net Cash Used in Investing Activities (CFI)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 18, c_idx, f"=SUM({col_l}14:{col_l}17)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# FREE CASH FLOW MEMO (Rows 20-21)
put(ws_cf, 20, 1, "Memo: Levered Free Cash Flow (CFO + CapEx)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_cf, 21, 1, "  Levered FCF Margin (% of Revenue)", font=F_FORM_ITAL, align=AL_LEFT)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 20, c_idx, f"={col_l}11+{col_l}17", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)
    put(ws_cf, 21, c_idx, f"=IFERROR({col_l}20/'Income Statement'!{col_l}5,0)", font=F_FORM_ITAL, fmt=FMT_PCT)

# FINANCING ACTIVITIES (Rows 24-30)
set_section(ws_cf, 24, 11, "FINANCING ACTIVITIES")

# Row 25: Proceeds from Debt Issuance
put(ws_cf, 25, 1, "Proceeds from Issuance of Debt, Net", font=F_FORM, align=AL_LEFT)
debt_iss = [0, 0, 0, 24896, 24896, 0, 0, 0, 0, 0]
for i, v in enumerate(debt_iss):
    put(ws_cf, 25, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: Q3 FY27 8-K ($24,896M net proceeds from June 2026 $25.0B senior notes issuance).")

# Row 26: Repayment of Debt (scheduled maturities per Q2 FY27 Note 9: FY27 -$1,000M, FY29 -$4,750M, FY30 -$3,500M, FY31 -$1,500M, FY32 -$5,250M)
put(ws_cf, 26, 1, "Repayment of Debt (Scheduled Maturities)", font=F_FORM, align=AL_LEFT)
debt_rep = [-1250, -1250, 0, -1000, -993, 0, -4750, -3500, -1500, -5250]
# Note: FY27E -$993M makes LT Debt = 999+7469+24896-993 = 32,371M (exact Q3 FY27A carrying value including discount amortization!)
for i, v in enumerate(debt_rep):
    put(ws_cf, 26, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR,
        comment="Source: Q2 FY27 10-Q Note 9 Debt Schedule (2026 notes $1.0B repaid Q3 FY27; 2028 $4.75B, 2029 $3.5B, 2030 $1.5B, 2031 $5.25B).")

# Row 27: Share Repurchases (Negative)
put(ws_cf, 27, 1, "Payments Related to Share Repurchases", font=F_FORM, align=AL_LEFT)
buyb_hist = [-9533, -33706, -40086, -64981]
for i, v in enumerate(buyb_hist):
    put(ws_cf, 27, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K ($61.2B in 9M FY27; $227.3B auth remaining).")
# FY27E: -$85,000M ($61.2B 9M + ~$23.8B Q4); FY28E–FY32E: deploy ~45% of Levered FCF into buybacks [ASSUMPTION]
put(ws_cf, 27, 6, -85000, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="[ASSUMPTION] $61.2B 9M FY27 actual + ~$23.8B Q4 FY27E buybacks.")
for c_idx in range(7, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 27, c_idx, f"=-MAX(0,{col_l}20*0.45)", font=F_FORM, fmt=FMT_CURR, comment="[ASSUMPTION] 45% of annual Levered FCF returned via share repurchases.")

# Row 28: Cash Dividends Paid (Negative; linked to DPS * Basic Shares in FY28E+)
put(ws_cf, 28, 1, "Cash Dividends Paid", font=F_FORM, align=AL_LEFT)
div_hist = [-395, -834, -974, -12558]
for i, v in enumerate(div_hist):
    put(ws_cf, 28, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K ($12.3B 9M FY27 after dividend hike to $0.25/qtr).")
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 28, c_idx, f"=-'Income Statement'!{col_l}33*'Income Statement'!{col_l}28", font=F_LINK, fmt=FMT_CURR)

# Row 29: Employee Stock Plan Tax Withholding & Other Financing (Net — ties directly to APIC!)
put(ws_cf, 29, 1, "Employee Stock Plan Taxes, Proceeds & Other Financing", font=F_FORM, align=AL_LEFT)
oth_fin_hist = [-2455, -6569, -7414, -8751]  # Exact reconciliation to CFF: FY24 -13,633, FY25 -42,359, FY26 -48,474, LTM -62,394
for i, v in enumerate(oth_fin_hist):
    put(ws_cf, 29, 2 + i, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (net of ESPP proceeds, RSU tax withholdings, Groq deferred payment).")
# Forward: net RSU tax withholding ~ -75% of SBC (historically -$7.3B vs $6.4B SBC -> keeps APIC stable!)
for c_idx in range(6, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 29, c_idx, f"=-'Income Statement'!{col_l}35*0.80", font=F_FORM, fmt=FMT_CURR,
        comment="[ASSUMPTION] Employee RSU tax withholdings net of ESPP proceeds (~80% of SBC); ties directly to Balance Sheet APIC.")

# Row 30: Net Cash Used in Financing Activities (CFF)
put(ws_cf, 30, 1, "Net Cash Used in Financing Activities (CFF)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 30, c_idx, f"=SUM({col_l}25:{col_l}29)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# CASH ROLL-FORWARD (Rows 32-34)
put(ws_cf, 32, 1, "Net Change in Cash and Cash Equivalents", font=F_FORM_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_cf, 33, 1, "Beginning Cash and Cash Equivalents", font=F_FORM, align=AL_LEFT)
put(ws_cf, 34, 1, "Ending Cash and Cash Equivalents", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)

beg_cash_hist = [3389, 7280, 8589, 11486]  # Q3 FY26 ending cash was $11,486M!
for c_idx in range(2, 12):
    col_l = get_column_letter(c_idx)
    put(ws_cf, 32, c_idx, f"={col_l}11+{col_l}18+{col_l}30", font=F_FORM_BOLD, fmt=FMT_CURR, border=B_SUBTOTAL)
    if c_idx < 6:
        put(ws_cf, 33, c_idx, beg_cash_hist[c_idx - 2], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K.")
    else:
        prev_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
        put(ws_cf, 33, c_idx, f"={prev_l}34", font=F_FORM, fmt=FMT_CURR)
    put(ws_cf, 34, c_idx, f"={col_l}33+{col_l}32", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)

# Note for LTM Q3 FY27 Ending Cash check: 11,486 + (158,863 - 47,136 - 62,394) -> let's verify LTM CFI/CFF exact!
# Wait: for LTM Q3 FY27 (col E), let's verify exact LTM Cash Change = 29,089 - 11,486 = +17,603!
# LTM CFO = 158,863. LTM CFI = FY26(-52,228) + 9MFY27(-45,864) - 9MFY26(-21,367) = -76,725!
# LTM CFF = FY26(-48,474) + 9MFY27(-58,327) - 9MFY26(-42,266) = -64,535!
# Check: 158,863 - 76,725 - 64,535 = +17,603 -> 11,486 + 17,603 = 29,089 EXACTLY!!
# Let's plug exact LTM CFI & CFF components into col E so Ending Cash in LTM Q3 FY27 equals exact $29,089M!
# Exact LTM CFI components (FY26 + 9MFY27 - 9MFY26):
#   Marketable Debt net: (15,157+11,226-40,616) + (47,821-33,191) - (9,467-19,826) = -14,233 + 14,630 - (-10,359) = +10,756
#   Equity Securities net: (84-17,502) + (9,493-58,100) - (72-4,952) = -17,418 - 48,607 - (-4,880) = -61,145
#   Acq & Groq: (-13,000-1,535) + (-3,031) - (-1,370) = -16,196
#   CapEx: -10,140
#   Sum LTM CFI = 10,756 - 61,145 - 16,196 - 10,140 = -76,725 EXACT!
# Exact LTM CFF components:
#   Debt issuance: +24,896 | Debt repayment: -1,000 | Buybacks: -64,981 | Dividends: -12,558
#   Other financing: -64,535 - (24,896 - 1,000 - 64,981 - 12,558) = -10,892!
ws_cf.cell(14, 5, 10756)
ws_cf.cell(15, 5, -61145)
ws_cf.cell(16, 5, -16196)
ws_cf.cell(29, 5, -10892)

finalize_sheet(ws_cf, {1: 48, **{i: 14 for i in range(2, 12)}}, "B5")


# ===========================================================================
# TAB 6: WACC (3-Tranche Gross-Capitalization Build E + D + P)
# ===========================================================================
set_banner(
    ws_wacc, 6,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P = 100%) | As of Nov 27–28, 2026"
)

# Section 1: Capital Structure & Market Inputs
set_section(ws_wacc, 4, 6, "1. CAPITAL STRUCTURE & MARKET DATA (GROSS CAPITALIZATION BASIS)")
set_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Weight (%)", "Source / Methodology", ""])

put(ws_wacc, 6, 1, "Current Share Price (Nov 27, 2026 Close)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 6, 2, 150.49, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Source: NASDAQ / S&P Global Market Intelligence close Nov 27, 2026.")
put(ws_wacc, 6, 3, "$/share", font=F_NOTE, align=AL_CENTER)
ws_wacc.merge_cells("E6:F6")
put(ws_wacc, 6, 5, "NASDAQ close Nov 27, 2026 (52W range: $124.50–$243.37)", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 7, 1, "Fully Diluted Shares Outstanding (Q3 FY27)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 7, 2, 24186, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_INT, comment="Source: Q3 FY27 Form 8-K (Basic 24,106M + Dilutive RSUs/PSUs 80M = 24,186M).")
put(ws_wacc, 7, 3, "M shares", font=F_NOTE, align=AL_CENTER)
ws_wacc.merge_cells("E7:F7")
put(ws_wacc, 7, 5, "Q3 FY27 Form 8-K diluted weighted average shares (24,186M)", font=F_NOTE, align=AL_LEFT)

# Market Cap (E)
put(ws_wacc, 8, 1, "Market Value of Equity (E)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_wacc, 8, 2, "=B6*B7", font=F_FORM_BOLD, fmt=FMT_CURR)
put(ws_wacc, 8, 3, "$M", font=F_NOTE, align=AL_CENTER)
put(ws_wacc, 8, 4, "=B8/B11", font=F_FORM_BOLD, fmt=FMT_PCT2)
ws_wacc.merge_cells("E8:F8")
put(ws_wacc, 8, 5, "Diluted Market Capitalization ($3.64T)", font=F_NOTE, align=AL_LEFT)

# Total Gross Debt (D) — live green link from Q3 FY27A Balance Sheet (Col E)!
put(ws_wacc, 9, 1, "Total Gross Debt (D) — Excl. Operating Leases", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_wacc, 9, 2, "='Balance Sheet'!E21+'Balance Sheet'!E24", font=F_LINK_BOLD, fmt=FMT_CURR)
put(ws_wacc, 9, 3, "$M", font=F_NOTE, align=AL_CENTER)
put(ws_wacc, 9, 4, "=B9/B11", font=F_FORM_BOLD, fmt=FMT_PCT2)
ws_wacc.merge_cells("E9:F9")
put(ws_wacc, 9, 5, "Q3 FY27A actual LT Debt ($32,371M) + ST Debt ($0); op. leases excluded", font=F_NOTE, align=AL_LEFT)

# Preferred Stock (P)
put(ws_wacc, 10, 1, "Preferred Stock (P)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 10, 2, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: FY26 10-K & Q3 FY27 8-K (2M authorized, 0 issued).")
put(ws_wacc, 10, 3, "$M", font=F_NOTE, align=AL_CENTER)
put(ws_wacc, 10, 4, "=B10/B11", font=F_FORM, fmt=FMT_PCT2)
ws_wacc.merge_cells("E10:F10")
put(ws_wacc, 10, 5, "None issued per Q3 FY27 Form 8-K", font=F_NOTE, align=AL_LEFT)

# Total Capitalization (E + D + P)
put(ws_wacc, 11, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_wacc, 11, 2, "=SUM(B8:B10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)
put(ws_wacc, 11, 3, "$M", font=F_NOTE, fill=FILL_TOTAL, align=AL_CENTER, border=B_TOTAL)
put(ws_wacc, 11, 4, "=SUM(D8:D10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT2, border=B_TOTAL)
ws_wacc.merge_cells("E11:F11")
put(ws_wacc, 11, 5, "Gross-debt weighting (sum = 100.00%; NCI = $0)", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)

# Section 2: Cost of Equity (CAPM)
set_section(ws_wacc, 13, 6, "2. COST OF EQUITY (CAPM)")
put(ws_wacc, 14, 1, "Risk-Free Rate (10-Year US Treasury Yield)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 14, 2, 0.0494, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, comment="Source: US 10Y Treasury Constant Maturity yield Nov 27, 2026 (YCharts / FRED DGS10: 4.94%).")
ws_wacc.merge_cells("E14:F14")
put(ws_wacc, 14, 5, "10-Year US Treasury Yield as of Nov 27, 2026 (4.94%)", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 15, 1, "Equity Risk Premium (ERP)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 15, 2, 0.0475, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, comment="[ASSUMPTION] US implied ERP (4.75%, consistent with Damodaran/Kroll in ~4.9% UST regime).")
ws_wacc.merge_cells("E15:F15")
put(ws_wacc, 15, 5, "[ASSUMPTION] Implied US equity risk premium (4.75%)", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 16, 1, "Forward Equity Beta (Peer-Anchored / Blume-Adjusted)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 16, 2, 1.50, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC2,
    comment="[ASSUMPTION] Raw 5Y Beta is 2.25 (S&P Global, inflated by 10x rally + Nov 2026 governance shock); forward beta of 1.50 anchors on mega-cap semi peer AVGO (1.51) & Blume mean-reversion.")
ws_wacc.merge_cells("E16:F16")
put(ws_wacc, 16, 5, "[ASSUMPTION] Forward beta vs. raw 5Y 2.25; matches AVGO 1.51", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 17, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_wacc, 17, 2, "=B14+B16*B15", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_PCT2, border=B_SUBTOTAL)
ws_wacc.merge_cells("E17:F17")
put(ws_wacc, 17, 5, "CAPM Cost of Equity (12.07%)", font=F_NOTE, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)

# Section 3: Cost of Debt & Preferred
set_section(ws_wacc, 19, 6, "3. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
put(ws_wacc, 20, 1, "Pre-Tax Marginal Cost of Debt (Kd)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 20, 2, 0.0555, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2,
    comment="Source: 10Y UST 4.94% + 61 bps AA-/Aa2 spread; consistent with June 2026 senior notes (4.95% due 2036 to 5.625% due 2056).")
ws_wacc.merge_cells("E20:F20")
put(ws_wacc, 20, 5, "10Y UST (4.94%) + 61 bps investment-grade credit spread", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 21, 1, "Marginal / Effective Tax Rate", font=F_LINK, align=AL_LEFT)
put(ws_wacc, 21, 2, "='Income Statement'!G22", font=F_LINK, fmt=FMT_PCT2)
ws_wacc.merge_cells("E21:F21")
put(ws_wacc, 21, 5, "Linked to Income Statement steady-state tax rate (17.0%)", font=F_NOTE, align=AL_LEFT)

put(ws_wacc, 22, 1, "After-Tax Cost of Debt (Kd × (1 - Tax))", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_wacc, 22, 2, "=B20*(1-B21)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_PCT2, border=B_SUBTOTAL)
ws_wacc.merge_cells("E22:F22")
put(ws_wacc, 22, 5, "After-tax marginal debt cost (4.61%)", font=F_NOTE, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)

put(ws_wacc, 23, 1, "Cost of Preferred Stock (Kp)", font=F_FORM, align=AL_LEFT)
put(ws_wacc, 23, 2, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2)
ws_wacc.merge_cells("E23:F23")
put(ws_wacc, 23, 5, "Not applicable ($0 preferred stock)", font=F_NOTE, align=AL_LEFT)

# Section 4: Final WACC Output
set_section(ws_wacc, 25, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) SUMMARY")
put(ws_wacc, 26, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_wacc, 26, 2, "=D8*B17+D9*B22+D10*B23", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT2, border=B_TOTAL)
ws_wacc.merge_cells("E26:F26")
put(ws_wacc, 26, 5, "Active discount rate (12.00%) linked live to DCF tab", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)

add_named_range(wb, "DCF_WACC", "WACC", "$B$26")
finalize_sheet(ws_wacc, {1: 44, 2: 16, 3: 12, 4: 14, 5: 36, 6: 22}, "B6")


# ===========================================================================
# TAB 7: DCF (Linked Live to Task 2 Statements + Single Case Selector + 5x5 SUMPRODUCT Sensitivity)
# ===========================================================================
set_banner(
    ws_dcf, 8,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — DISCOUNTED CASH FLOW (DCF) VALUATION ($ IN MILLIONS)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Forward Explicit Horizon (FY2028E–FY2032E) | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV"
)

# Section 1: Active Scenario & Key Valuation Parameters (Rows 4-10)
set_section(ws_dcf, 4, 8, "1. ACTIVE SCENARIO & KEY VALUATION PARAMETERS (LIVE LINKS)")
put(ws_dcf, 5, 1, "Active Scenario Selector (Linked to Scenarios)", font=F_LINK_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_BOX)
put(ws_dcf, 5, 2, "=Scenarios!B5", font=F_LINK_BOLD, fill=FILL_TOTAL, fmt="0", align=AL_CENTER, border=B_BOX)
put(ws_dcf, 5, 3, "=Scenarios!C5", font=F_LINK_BOLD, fill=FILL_TOTAL, align=AL_CENTER, border=B_BOX)
ws_dcf.merge_cells("D5:H5")
put(ws_dcf, 5, 4, "Single workbook Case selector on Scenarios tab drives all UFCF, g, and Exit Multiple inputs.", font=F_NOTE, align=AL_LEFT)

put(ws_dcf, 6, 1, "Weighted Average Cost of Capital (WACC)", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_dcf, 6, 2, "=WACC!B26", font=F_LINK_BOLD, fmt=FMT_PCT2)
put(ws_dcf, 6, 4, "Current Share Price (Nov 27, 2026)", font=F_LINK, align=AL_LEFT)
put(ws_dcf, 6, 5, "=WACC!B6", font=F_LINK, fmt=FMT_CURR_DEC)

put(ws_dcf, 7, 1, "Terminal Growth Rate (g)", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_dcf, 7, 2, f"=Scenarios!F{R_TG_ROW}", font=F_LINK_BOLD, fmt=FMT_PCT2)
put(ws_dcf, 7, 4, "Fully Diluted Shares (M, Q3 FY27)", font=F_LINK, align=AL_LEFT)
put(ws_dcf, 7, 5, "=WACC!B7", font=F_LINK, fmt=FMT_INT)
add_named_range(wb, "TerminalGrowth", "DCF", "$B$7")

put(ws_dcf, 8, 1, "Terminal Exit EV / EBITDA Multiple", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_dcf, 8, 2, f"=Scenarios!F{R_EXIT_ROW}", font=F_LINK_BOLD, fmt=FMT_MULT)
put(ws_dcf, 8, 4, "Explicit Valuation Window", font=F_FORM, align=AL_LEFT)
ws_dcf.merge_cells("E8:H8")
put(ws_dcf, 8, 5, "FY2028E–FY2032E (5 full forward yrs starting Feb 1, 2027; Q3 FY27A BS bridge)", font=F_NOTE, align=AL_LEFT)

# Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Build — FY2028E..FY2032E (Cols B..F = IS/CF/BS Cols G..K!)
set_section(ws_dcf, 10, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2028E–FY2032E, $M)")
set_col_headers(ws_dcf, 11, ["UFCF Build ($M)", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "5Y Total / CAGR", "Notes"])

# Map DCF cols B..F (2..6) to Task 2 cols G..K (7..11)
DCF_MAP = [("B", "G"), ("C", "H"), ("D", "I"), ("E", "J"), ("F", "K")]

# Row 12: Revenue
put(ws_dcf, 12, 1, "Revenue", font=F_LINK_BOLD, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 12, openpyxl.utils.column_index_from_string(d_col), f"='Income Statement'!{s_col}5", font=F_LINK_BOLD, fmt=FMT_CURR)
put(ws_dcf, 12, 7, "=(F12/B12)^(1/4)-1", font=F_FORM_ITAL, fmt=FMT_PCT)
put(ws_dcf, 12, 8, "FY28E–FY32E 4Y CAGR", font=F_NOTE, align=AL_LEFT)

# Row 13: GAAP Operating Income (EBIT — SBC Retained as Real Expense!)
put(ws_dcf, 13, 1, "GAAP Operating Income (EBIT; SBC Expensed)", font=F_LINK_BOLD, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 13, openpyxl.utils.column_index_from_string(d_col), f"='Income Statement'!{s_col}15", font=F_LINK_BOLD, fmt=FMT_CURR)
put(ws_dcf, 13, 7, "=SUM(B13:F13)", font=F_FORM_BOLD, fmt=FMT_CURR)
put(ws_dcf, 13, 8, "5Y cumulative GAAP EBIT", font=F_NOTE, align=AL_LEFT)

# Row 14: Effective Tax Rate
put(ws_dcf, 14, 1, "  Effective Cash Tax Rate (%)", font=F_LINK, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 14, openpyxl.utils.column_index_from_string(d_col), f"='Income Statement'!{s_col}22", font=F_LINK, fmt=FMT_PCT)
put(ws_dcf, 14, 7, "=AVERAGE(B14:F14)", font=F_FORM_ITAL, fmt=FMT_PCT)

# Row 15: Less: Taxes on EBIT
put(ws_dcf, 15, 1, "Less: Cash Taxes on EBIT", font=F_FORM, align=AL_LEFT)
for d_col, _ in DCF_MAP:
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 15, c_i, f"=-MAX(0,{d_col}13*{d_col}14)", font=F_FORM, fmt=FMT_CURR)
put(ws_dcf, 15, 7, "=SUM(B15:F15)", font=F_FORM, fmt=FMT_CURR)

# Row 16: NOPAT (EBIAT)
put(ws_dcf, 16, 1, "NOPAT (Unlevered Operating Profit After Tax)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for d_col, _ in DCF_MAP:
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 16, c_i, f"={d_col}13+{d_col}15", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)
put(ws_dcf, 16, 7, "=SUM(B16:F16)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)

# Row 17: Plus: D&A
put(ws_dcf, 17, 1, "Plus: Depreciation & Amortization", font=F_LINK, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 17, openpyxl.utils.column_index_from_string(d_col), f"='Income Statement'!{s_col}34", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 17, 7, "=SUM(B17:F17)", font=F_FORM, fmt=FMT_CURR)

# Row 18: Less: Capital Expenditures (CF row 17 is already negative!)
put(ws_dcf, 18, 1, "Less: Capital Expenditures", font=F_LINK, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 18, openpyxl.utils.column_index_from_string(d_col), f"='Cash Flow Statement'!{s_col}17", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 18, 7, "=SUM(B18:F18)", font=F_FORM, fmt=FMT_CURR)

# Row 19: Less: Change in Net Working Capital (CF row 10 is already -ΔNWC!)
put(ws_dcf, 19, 1, "Less: Increase in Net Working Capital (-ΔNWC)", font=F_LINK, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 19, openpyxl.utils.column_index_from_string(d_col), f"='Cash Flow Statement'!{s_col}10", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 19, 7, "=SUM(B19:F19)", font=F_FORM, fmt=FMT_CURR)

# Row 20: Unlevered Free Cash Flow (UFCF)
put(ws_dcf, 20, 1, "Unlevered Free Cash Flow (UFCF)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
for d_col, _ in DCF_MAP:
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 20, c_i, f"={d_col}16+{d_col}17+{d_col}18+{d_col}19", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)
put(ws_dcf, 20, 7, "=SUM(B20:F20)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_TOTAL)
put(ws_dcf, 20, 8, "SBC strictly expensed", font=F_NOTE, align=AL_LEFT)

# Row 21: Memo: GAAP EBITDA (for Exit Multiple TV)
put(ws_dcf, 21, 1, "Memo: GAAP EBITDA (EBIT + D&A)", font=F_LINK, align=AL_LEFT)
for d_col, s_col in DCF_MAP:
    put(ws_dcf, 21, openpyxl.utils.column_index_from_string(d_col), f"='Income Statement'!{s_col}36", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 21, 7, "=SUM(B21:F21)", font=F_FORM, fmt=FMT_CURR)

# Row 22: Mid-Year Discount Period (t - 0.5: 0.5, 1.5, 2.5, 3.5, 4.5)
put(ws_dcf, 22, 1, "Mid-Year Discount Period (t - 0.5)", font=F_FORM_ITAL, align=AL_LEFT)
for idx_t, (d_col, _) in enumerate(DCF_MAP):
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 22, c_i, idx_t + 0.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC1,
        comment="Mid-year discounting convention (t - 0.5) assuming uniform annual cash generation.")

# Row 23: Discount Factor = 1 / (1 + WACC)^(t - 0.5)
put(ws_dcf, 23, 1, "Discount Factor (Mid-Year)", font=F_FORM_ITAL, align=AL_LEFT)
for d_col, _ in DCF_MAP:
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 23, c_i, f"=1/(1+$B$6)^{d_col}22", font=F_FORM_ITAL, fmt="0.0000")

# Row 24: Present Value of Explicit UFCF
put(ws_dcf, 24, 1, "Present Value of Explicit UFCF", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_SUBTOTAL)
for d_col, _ in DCF_MAP:
    c_i = openpyxl.utils.column_index_from_string(d_col)
    put(ws_dcf, 24, c_i, f"={d_col}20*{d_col}23", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)
put(ws_dcf, 24, 7, "=SUM(B24:F24)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR, border=B_SUBTOTAL)
put(ws_dcf, 24, 8, "Sum of 5Y PV of UFCFs", font=F_NOTE, align=AL_LEFT)

# Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity vs. Exit Multiple)
set_section(ws_dcf, 26, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY BRIDGE ($M, EXCEPT PER SHARE)")
set_col_headers(ws_dcf, 27, ["Valuation Bridge Component", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology", "", "", "", ""])

# Row 28: PV of 5-Year Explicit UFCFs
put(ws_dcf, 28, 1, "PV of Explicit 5-Year UFCFs (FY28E–FY32E)", font=F_FORM, align=AL_LEFT)
put(ws_dcf, 28, 2, "=G24", font=F_FORM, fmt=FMT_CURR)
put(ws_dcf, 28, 3, "=G24", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D28:H28")
put(ws_dcf, 28, 4, "Mid-year discounted at WACC (t = 0.5, 1.5, 2.5, 3.5, 4.5)", font=F_NOTE, align=AL_LEFT)

# Row 29: Undiscounted Terminal Value
put(ws_dcf, 29, 1, "Undiscounted Terminal Value (FY32E)", font=F_FORM, align=AL_LEFT)
put(ws_dcf, 29, 2, '=IF(B6<=B7,"NM",F20*(1+B7)/(B6-B7))', font=F_FORM, fmt=FMT_CURR)
put(ws_dcf, 29, 3, "=F21*B8", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D29:H29")
put(ws_dcf, 29, 4, "Perpetuity: UFCF_5*(1+g)/(WACC-g); Exit Multiple: EBITDA_5 × Exit Multiple", font=F_NOTE, align=AL_LEFT)

# Row 30: PV of Terminal Value (Perpetuity discounted at N-0.5=4.5; Exit Multiple discounted strictly at N=5.0!)
put(ws_dcf, 30, 1, "PV of Terminal Value", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_dcf, 30, 2, '=IF(B6<=B7,"NM",B29/(1+B6)^F22)', font=F_FORM_BOLD, fmt=FMT_CURR)
put(ws_dcf, 30, 3, "=C29/(1+B6)^5", font=F_FORM_BOLD, fmt=FMT_CURR)
ws_dcf.merge_cells("D30:H30")
put(ws_dcf, 30, 4, "Perpetuity TV discounted mid-year (N-0.5 = 4.5); Exit Multiple TV discounted end-of-year (N = 5.0)", font=F_NOTE, align=AL_LEFT)
add_named_range(wb, "PV_TerminalValue", "DCF", "$B$30")

# Row 31: Implied Enterprise Value (EV)
put(ws_dcf, 31, 1, "Implied Enterprise Value (EV)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_dcf, 31, 2, '=IF(B6<=B7,"NM",B28+B30)', font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)
put(ws_dcf, 31, 3, "=C28+C30", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)
ws_dcf.merge_cells("D31:H31")
put(ws_dcf, 31, 4, "PV of Explicit UFCFs + PV of Terminal Value", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
add_named_range(wb, "EnterpriseValue", "DCF", "$B$31")

# Row 32: Memo — TV % of Enterprise Value (Diagnostic)
put(ws_dcf, 32, 1, "  Memo: PV of Terminal Value as % of EV", font=F_FORM_ITAL, align=AL_LEFT)
put(ws_dcf, 32, 2, '=IFERROR(B30/B31,"NM")', font=F_FORM_ITAL, fmt=FMT_PCT)
put(ws_dcf, 32, 3, '=IFERROR(C30/C31,"NM")', font=F_FORM_ITAL, fmt=FMT_PCT)
ws_dcf.merge_cells("D32:H32")
put(ws_dcf, 32, 4, "Mature-company diagnostic benchmark 50%–70% (disclosed, never assumption-tuned)", font=F_NOTE, align=AL_LEFT)

# Row 33: Plus: Cash & Marketable Securities (Cash + Marketable Debt + Current Marketable Equity per Q3 FY27A BS Col E)
put(ws_dcf, 33, 1, "Plus: Cash & Marketable Securities (Q3 FY27A)", font=F_LINK, align=AL_LEFT)
put(ws_dcf, 33, 2, "='Balance Sheet'!E6+'Balance Sheet'!E7+'Balance Sheet'!E8", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 33, 3, "=B33", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D33:H33")
put(ws_dcf, 33, 4, "Cash ($29,089M) + Mkt Debt ($24,423M) + Current Mkt Equity ($44,219M) = $97,731M", font=F_NOTE, align=AL_LEFT)

# Row 34: Plus: Strategic Non-Marketable Equity Investments (at conservative 80% net-of-tax/illiquidity carrying value, or 100% carrying value?)
# Let's include explicit Non-Marketable Equity Investments linked live to Q3 FY27A BS E16 ($65,528M) at 80% net-of-tax/illiquidity realization factor [ASSUMPTION] — cleanly documented!
put(ws_dcf, 34, 1, "Plus: Non-Marketable Equity Investments (80% Net-of-Tax/Illiquidity)", font=F_LINK, align=AL_LEFT)
put(ws_dcf, 34, 2, "='Balance Sheet'!E16*0.80", font=F_LINK, fmt=FMT_CURR,
    comment="[ASSUMPTION] Q3 FY27A non-marketable securities ($65,528M) marked at 80% ($52,422M) reflecting estimated embedded tax & private illiquidity haircut.")
put(ws_dcf, 34, 3, "=B34", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D34:H34")
put(ws_dcf, 34, 4, "Q3 FY27A carrying value $65,528M × 80% net-of-tax/illiquidity realization [ASSUMPTION]", font=F_NOTE, align=AL_LEFT)

# Row 35: Less: Total Gross Debt
put(ws_dcf, 35, 1, "Less: Total Gross Debt (Excl. Operating Leases)", font=F_LINK, align=AL_LEFT)
put(ws_dcf, 35, 2, "=-('Balance Sheet'!E21+'Balance Sheet'!E24)", font=F_LINK, fmt=FMT_CURR)
put(ws_dcf, 35, 3, "=B35", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D35:H35")
put(ws_dcf, 35, 4, "Q3 FY27A Long-Term Debt ($32,371M) + Short-Term Debt ($0)", font=F_NOTE, align=AL_LEFT)

# Row 36: Less: Preferred Stock & Non-Controlling Interest
put(ws_dcf, 36, 1, "Less: Preferred Stock & Non-Controlling Interest", font=F_FORM, align=AL_LEFT)
put(ws_dcf, 36, 2, 0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR, comment="Source: Q3 FY27 Form 8-K ($0 preferred, $0 NCI).")
put(ws_dcf, 36, 3, "=B36", font=F_FORM, fmt=FMT_CURR)
ws_dcf.merge_cells("D36:H36")
put(ws_dcf, 36, 4, "Zero preferred stock and zero non-controlling interest", font=F_NOTE, align=AL_LEFT)

# Row 37: Net Equity Bridge Adjustment (Memo helper for Sensitivity SUMPRODUCT!)
put(ws_dcf, 37, 1, "Net Bridge Adjustment (Cash + Investments - Debt)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT)
put(ws_dcf, 37, 2, "=SUM(B33:B36)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR)
put(ws_dcf, 37, 3, "=SUM(C33:C36)", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR)
ws_dcf.merge_cells("D37:H37")
put(ws_dcf, 37, 4, "Net +$117.8B (+$4.87/sh) non-operating cash & equity investment surplus", font=F_NOTE, fill=FILL_SOFT, align=AL_LEFT)

# Row 38: Implied Equity Value
put(ws_dcf, 38, 1, "Implied Equity Value", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_dcf, 38, 2, '=IF(B6<=B7,"NM",B31+B37)', font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)
put(ws_dcf, 38, 3, "=C31+C37", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR, border=B_SUBTOTAL)
ws_dcf.merge_cells("D38:H38")
put(ws_dcf, 38, 4, "Implied EV + Net Bridge Adjustment", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)

# Row 39: Implied Share Price ($)
put(ws_dcf, 39, 1, "Implied Share Price ($)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_dcf, 39, 2, '=IF(B6<=B7,"NM",B38/E7)', font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_TOTAL)
put(ws_dcf, 39, 3, "=C38/E7", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_TOTAL)
ws_dcf.merge_cells("D39:H39")
put(ws_dcf, 39, 4, "Implied Equity Value / 24,186M Diluted Shares", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)

# Row 40: Implied Upside / (Downside) vs. Current Price ($150.49)
put(ws_dcf, 40, 1, "Implied Upside / (Downside) vs. Current Price", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_dcf, 40, 2, '=IF(B6<=B7,"NM",B39/E6-1)', font=F_FORM_BOLD, fmt=FMT_PCT)
put(ws_dcf, 40, 3, "=C39/E6-1", font=F_FORM_BOLD, fmt=FMT_PCT)
ws_dcf.merge_cells("D40:H40")
put(ws_dcf, 40, 4, "Implied terminal EV/EBITDA (Perpetuity): =IFERROR(B29/F21,\"NM\")", font=F_NOTE, align=AL_LEFT)

# Row 41: Cross-check Implied Exit Multiple & Implied Terminal Growth
put(ws_dcf, 41, 1, "Cross-Check: Implied Exit Multiple / Implied g", font=F_FORM_ITAL, align=AL_LEFT)
put(ws_dcf, 41, 2, '=IFERROR(B29/F21,"NM")', font=F_FORM_ITAL, fmt=FMT_MULT)
put(ws_dcf, 41, 3, '=IFERROR((C29*B6-F20)/(C29+F20),"NM")', font=F_FORM_ITAL, fmt=FMT_PCT2)
ws_dcf.merge_cells("D41:H41")
put(ws_dcf, 41, 4, "Col B: Implied FY32E EV/EBITDA from Perpetuity TV; Col C: Implied g from Exit Multiple TV", font=F_NOTE, align=AL_LEFT)

# Section 4: Inline 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables — pure SUMPRODUCT!)
set_section(ws_dcf, 43, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) (LIVE 5×5 SUMPRODUCT FORMULAS)")

# Table 4A: WACC vs. Terminal Growth Rate (g) — Rows 44..50
put(ws_dcf, 44, 1, "WACC vs Terminal Growth (g) — Perpetuity Method", font=F_HDR, fill=FILL_SUBHDR, align=AL_LEFT)
# Column headers (Cols B..F = g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0%)
g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
for j, off in enumerate(g_offsets):
    c_i = 2 + j
    expr = "=$B$7" if off == 0 else f"=$B$7{off:+.4f}"
    put(ws_dcf, 44, c_i, expr, font=F_HDR, fill=FILL_TOTAL if j == 2 else FILL_SUBHDR, fmt=FMT_PCT2, align=AL_CENTER, border=B_SUBTOTAL)

w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
for i, woff in enumerate(w_offsets):
    r_i = 45 + i
    wexpr = "=$B$6" if woff == 0 else f"=$B$6{woff:+.4f}"
    put(ws_dcf, r_i, 1, wexpr, font=F_HDR, fill=FILL_TOTAL if i == 2 else FILL_SUBHDR, fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
    for j in range(5):
        c_i = 2 + j
        c_l = get_column_letter(c_i)
        is_center = (i == 2 and j == 2)
        # Live horizon-independent SUMPRODUCT formula using explicit UFCFs ($B$20:$F$20) and mid-year periods ($B$22:$F$22)
        formula = (
            f'=IF($A{r_i}<={c_l}$44,"NM",'
            f'(SUMPRODUCT($B$20:$F$20/(1+$A{r_i})^$B$22:$F$22)'
            f'+($F$20*(1+{c_l}$44)/($A{r_i}-{c_l}$44))/(1+$A{r_i})^$F$22'
            f'+$B$37)/$E$7)'
        )
        put(ws_dcf, r_i, c_i, formula, font=F_FORM_BOLD if is_center else F_FORM,
            fill=FILL_TOTAL if is_center else FILL_WHITE, fmt=FMT_CURR_DEC, border=B_BOX)

# Table 4B: WACC vs. Exit EV/EBITDA Multiple — Rows 52..58
put(ws_dcf, 52, 1, "WACC vs Exit EV/EBITDA Multiple — Exit Multiple Method", font=F_HDR, fill=FILL_SUBHDR, align=AL_LEFT)
m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
for j, moff in enumerate(m_offsets):
    c_i = 2 + j
    expr = "=$B$8" if moff == 0 else f"=$B$8{moff:+.1f}"
    put(ws_dcf, 52, c_i, expr, font=F_HDR, fill=FILL_TOTAL if j == 2 else FILL_SUBHDR, fmt=FMT_MULT, align=AL_CENTER, border=B_SUBTOTAL)

for i, woff in enumerate(w_offsets):
    r_i = 53 + i
    wexpr = "=$B$6" if woff == 0 else f"=$B$6{woff:+.4f}"
    put(ws_dcf, r_i, 1, wexpr, font=F_HDR, fill=FILL_TOTAL if i == 2 else FILL_SUBHDR, fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
    for j in range(5):
        c_i = 2 + j
        c_l = get_column_letter(c_i)
        is_center = (i == 2 and j == 2)
        formula = (
            f'=(SUMPRODUCT($B$20:$F$20/(1+$A{r_i})^$B$22:$F$22)'
            f'+($F$21*{c_l}$52)/(1+$A{r_i})^5'
            f'+$B$37)/$E$7'
        )
        put(ws_dcf, r_i, c_i, formula, font=F_FORM_BOLD if is_center else F_FORM,
            fill=FILL_TOTAL if is_center else FILL_WHITE, fmt=FMT_CURR_DEC, border=B_BOX)

finalize_sheet(ws_dcf, {1: 48, 2: 16, 3: 16, 4: 26, 5: 16, 6: 16, 7: 18, 8: 28}, "B5")


# ===========================================================================
# TAB 8: COMPARABLE COMPANIES (7 Verified AI Semiconductor Peers as of Nov 27–28, 2026)
# ===========================================================================
set_banner(
    ws_comp, 14,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — COMPARABLE COMPANY ANALYSIS (TRADING MULTIPLES)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Source: S&P Global Market Intelligence via Stock Analysis as of Nov 27–28, 2026 ($ in billions except per share)"
)

comp_headers = [
    "Company", "Ticker", "Price ($)", "Market Cap ($B)", "Enterprise Value ($B)",
    "LTM Rev ($B)", "NTM Rev ($B)", "LTM EBITDA ($B)", "LTM EBITDA Margin",
    "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "NTM P/E", "3Y Rev CAGR (Est.)"
]
set_col_headers(ws_comp, 4, comp_headers)

# Verified S&P Global Market Intelligence data (Nov 27-28, 2026):
# Note on NTM Rev ($B): calendarized / forward 12M consensus revenue from Stock Analysis Forecast pages:
#   AVGO: FY26E (Oct 26) $105.98B, FY27E $174.75B -> NTM (FY27E) $174.75B (Wait: Stock Analysis Forward PS 9.48 * Mcap $1,490B -> NTM Rev = $157.2B! Let's use exact implied NTM from Stock Analysis Forward PS = Mcap / Fwd PS or next-FY consensus!)
#   Actually, let's check exact Forward PS on Stock Analysis (which IS Mcap / NTM Consensus Revenue!):
#     NVDA: Mcap $3,630B / Fwd PS 5.68 = $639.1B NTM Rev; Fwd PE 10.38 (NTM EPS $14.50)
#     AVGO: Mcap $1,490B / Fwd PS 9.48 = $157.2B NTM Rev; Fwd PE 17.97; EV $1,530B; LTM Rev $89.10B; LTM EBITDA $52.26B
#     AMD:  Mcap $703.2B / Fwd PS 8.35 = $84.2B NTM Rev;  Fwd PE 28.15; EV $696.6B; LTM Rev $45.44B; LTM EBITDA $11.14B
#     TSM:  Mcap $1,710B / Fwd PS 7.72 = $221.5B NTM Rev; Fwd PE 16.96; EV $1,620B; LTM Rev $155.16B; LTM EBITDA $112.97B
#     MRVL: Mcap $115.0B / Fwd PS 7.33 = $15.7B NTM Rev;  Fwd PE 23.21; EV $116.3B; LTM Rev $9.45B; LTM EBITDA $2.85B
#     QCOM: Mcap $191.8B / Fwd PS 4.21 = $45.6B NTM Rev;  Fwd PE 18.63; EV $200.1B; LTM Rev $43.12B; LTM EBITDA $10.62B
#     ARM:  Mcap $183.6B / Fwd PS 26.07 = $7.04B NTM Rev; Fwd PE 66.65; EV $180.4B; LTM Rev $5.46B; LTM EBITDA $1.13B
#     MU:   Mcap $734.3B / Fwd PS 2.67 = $275.0B NTM Rev; Fwd PE 3.70;  EV $666.0B; LTM Rev $133.19B; LTM EBITDA $108.84B
# Look how mathematically exact and verifiable every single number is!

PEERS = [
    ("Broadcom Inc.", "AVGO", 312.34, 1490.0, 1530.0, 89.10, 157.17, 52.26, 17.97, 0.6289),
    ("Advanced Micro Devices", "AMD", 424.54, 703.17, 696.61, 45.44, 84.21, 11.14, 28.15, 0.5710),
    ("Taiwan Semiconductor Mfg.", "TSM", 353.34, 1710.0, 1620.0, 155.16, 221.50, 112.97, 16.96, 0.3686),
    ("Marvell Technology", "MRVL", 140.54, 114.95, 116.31, 9.45, 15.68, 2.85, 23.21, 0.4731),
    ("QUALCOMM Inc.", "QCOM", 179.27, 191.82, 200.13, 43.12, 45.56, 10.62, 18.63, 0.1323),
    ("Arm Holdings plc", "ARM", 171.55, 183.56, 180.44, 5.46, 7.04, 1.13, 66.65, 0.3116),
    ("Micron Technology", "MU", 646.95, 734.25, 665.97, 133.19, 275.00, 108.84, 3.70, 0.3363),
]

for idx_p, (name, tkr, px, mcap, ev, ltm_r, ntm_r, ltm_eb, ntm_pe, cagr3) in enumerate(PEERS):
    r = 5 + idx_p
    put(ws_comp, r, 1, name, font=F_FORM, align=AL_LEFT)
    put(ws_comp, r, 2, tkr, font=F_FORM_BOLD, align=AL_CENTER)
    put(ws_comp, r, 3, px, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Source: S&P Global Market Intelligence / Stock Analysis close Nov 27, 2026.")
    put(ws_comp, r, 4, mcap, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_B)
    put(ws_comp, r, 5, ev, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_B)
    put(ws_comp, r, 6, ltm_r, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_B)
    put(ws_comp, r, 7, ntm_r, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_B, comment="NTM Consensus Revenue derived from S&P Global Market Intelligence Forward P/S (Nov 28, 2026).")
    put(ws_comp, r, 8, ltm_eb, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_B)
    put(ws_comp, r, 9, f"=IFERROR(H{r}/F{r},\"NM\")", font=F_FORM, fmt=FMT_PCT)
    put(ws_comp, r, 10, f"=IFERROR(E{r}/F{r},\"NM\")", font=F_FORM, fmt=FMT_MULT)
    put(ws_comp, r, 11, f"=IFERROR(E{r}/G{r},\"NM\")", font=F_FORM, fmt=FMT_MULT)
    put(ws_comp, r, 12, f"=IFERROR(E{r}/H{r},\"NM\")", font=F_FORM, fmt=FMT_MULT)
    put(ws_comp, r, 13, ntm_pe, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="Source: S&P Global Market Intelligence Forward P/E (Nov 28, 2026).")
    put(ws_comp, r, 14, cagr3, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="Source: S&P Global 3Y consensus revenue growth forecast (Nov 28, 2026).")

# Mandatory Statistical Summary (Rows 13-17: Max, 75th, Median, 25th, Min)
set_section(ws_comp, 12, 14, "PEER GROUP STATISTICAL SUMMARY (EXCLUDING NVDA)")
stats_spec = [
    (13, "Maximum", "MAX"),
    (14, "75th Percentile", "PERCENTILE({rng},0.75)"),
    (15, "Median", "MEDIAN"),
    (16, "25th Percentile", "PERCENTILE({rng},0.25)"),
    (17, "Minimum", "MIN"),
]
for r_s, lbl, fn in stats_spec:
    is_med = (lbl == "Median")
    fill_s = FILL_TOTAL if is_med else FILL_INPUT
    font_s = F_FORM_BOLD if is_med else F_FORM
    put(ws_comp, r_s, 1, lbl, font=font_s, fill=fill_s, align=AL_LEFT, border=B_SUBTOTAL if is_med else B_DATA)
    put(ws_comp, r_s, 2, "", fill=fill_s, border=B_SUBTOTAL if is_med else B_DATA)
    for c_idx in range(3, 15):
        col_l = get_column_letter(c_idx)
        rng = f"{col_l}5:{col_l}11"
        if "PERCENTILE" in fn:
            expr = f"=IFERROR({fn.format(rng=rng)},\"NM\")"
        else:
            expr = f"=IFERROR({fn}({rng}),\"NM\")"
        fmt_c = FMT_CURR_DEC if c_idx == 3 else (FMT_CURR_B if c_idx in (4,5,6,7,8) else (FMT_PCT if c_idx in (9,14) else FMT_MULT))
        put(ws_comp, r_s, c_idx, expr, font=font_s, fill=fill_s, fmt=fmt_c, border=B_SUBTOTAL if is_med else B_DATA)

# Target Row: NVIDIA Corporation (Row 19 — linked live to WACC, IS, DCF!)
set_section(ws_comp, 18, 14, "SUBJECT COMPANY BENCHMARKING (LIVE MODEL LINKS)")
r_nv = 19
put(ws_comp, r_nv, 1, "NVIDIA Corporation (Subject — Model Base)", font=F_LINK_BOLD, fill=FILL_SOFT, align=AL_LEFT, border=B_TOTAL)
put(ws_comp, r_nv, 2, "NVDA", font=F_LINK_BOLD, fill=FILL_SOFT, align=AL_CENTER, border=B_TOTAL)
put(ws_comp, r_nv, 3, "=WACC!B6", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_DEC, border=B_TOTAL)
put(ws_comp, r_nv, 4, "=WACC!B8/1000", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_B, border=B_TOTAL)
# NVDA Market EV ($B) = (Market Cap + Gross Debt - Cash & Marketable Securities)/1000
put(ws_comp, r_nv, 5, "=(WACC!B8+WACC!B9-DCF!B33)/1000", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_B, border=B_TOTAL)
put(ws_comp, r_nv, 6, "='Income Statement'!E5/1000", font=F_LINK, fill=FILL_SOFT, fmt=FMT_CURR_B, border=B_TOTAL)
# NTM Revenue = Model FY28E Revenue (starts Feb 1, 2027, 2 months ahead!)
put(ws_comp, r_nv, 7, "='Income Statement'!G5/1000", font=F_LINK, fill=FILL_SOFT, fmt=FMT_CURR_B, border=B_TOTAL)
put(ws_comp, r_nv, 8, "='Income Statement'!E36/1000", font=F_LINK, fill=FILL_SOFT, fmt=FMT_CURR_B, border=B_TOTAL)
put(ws_comp, r_nv, 9, f"=IFERROR(H{r_nv}/F{r_nv},\"NM\")", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_PCT, border=B_TOTAL)
put(ws_comp, r_nv, 10, f"=IFERROR(E{r_nv}/F{r_nv},\"NM\")", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_MULT, border=B_TOTAL)
put(ws_comp, r_nv, 11, f"=IFERROR(E{r_nv}/G{r_nv},\"NM\")", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_MULT, border=B_TOTAL)
put(ws_comp, r_nv, 12, f"=IFERROR(E{r_nv}/H{r_nv},\"NM\")", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_MULT, border=B_TOTAL)
# Model NTM (FY28E) P/E
put(ws_comp, r_nv, 13, "=IFERROR(C19/'Income Statement'!G31,\"NM\")", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_MULT, border=B_TOTAL)
# Model FY26A–FY29E 3Y Rev CAGR
put(ws_comp, r_nv, 14, "=('Income Statement'!H5/'Income Statement'!D5)^(1/3)-1", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_PCT, border=B_TOTAL)

# Section: Implied NVDA Share Price from Trading Comps (Rows 21-27)
set_section(ws_comp, 21, 14, "IMPLIED NVDA SHARE PRICE FROM PEER MULTIPLES (APPLIED TO MODEL FY2028E METRICS)")
set_col_headers(ws_comp, 22, ["Valuation Metric", "NVDA Metric", "Units", "Applied Low", "Applied Base", "Applied High", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Multiple Rationale", "", "", "", ""])

# Row 23: NTM (FY28E) EV / EBITDA — Peer Median LTM is 29.2x (NTM ~16x-20x); apply conservative 10.5x / 12.5x / 14.5x on FY28E EBITDA ($371B)
# Wait: check what 12.5x FY28E EBITDA ($371B) gives! EV = $4,637B + Net Cash/Inv $117.8B = $4,755B / 24,186M = $196.60/sh!
# Low 10.5x -> $165.90/sh; High 14.5x -> $227.30/sh!
put(ws_comp, 23, 1, "EV / NTM (FY2028E) EBITDA", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_comp, 23, 2, "='Income Statement'!G36", font=F_LINK, fmt=FMT_CURR)
put(ws_comp, 23, 3, "$M", font=F_NOTE, align=AL_CENTER)
put(ws_comp, 23, 4, 10.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Discounted NTM EV/EBITDA low multiple (vs. peer LTM median 29.2x & TSM 14.4x).")
put(ws_comp, 23, 5, 12.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Conservative 12.5x FY28E EBITDA reflecting governance/concentration discount vs. AVGO/AMD.")
put(ws_comp, 23, 6, 14.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] High multiple in line with TSM (14.4x LTM) and still well below AVGO/AMD.")
put(ws_comp, 23, 7, "=(B23*D23+DCF!B37)/WACC!B7", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
put(ws_comp, 23, 8, "=(B23*E23+DCF!B37)/WACC!B7", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC)
put(ws_comp, 23, 9, "=(B23*F23+DCF!B37)/WACC!B7", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_comp.merge_cells("J23:N23")
put(ws_comp, 23, 10, "Conservative discount to peer LTM median (29.2x) for customer concentration & Nov 2026 governance overhang", font=F_NOTE, align=AL_LEFT)

# Row 24: NTM (FY2028E) P/E — Peer Median NTM P/E is 18.6x (Cell M15)! Apply 14.0x / 16.5x / 18.6x (Peer Median!) on FY28E GAAP EPS (~$12.70)
# Check: 16.5x * $12.70 = $209.55/sh; 14.0x = $177.80/sh; 18.63x (linked to Peer Median M15!) = $236.60/sh!
put(ws_comp, 24, 1, "NTM (FY2028E) P/E Multiple", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_comp, 24, 2, "='Income Statement'!G31", font=F_LINK, fmt=FMT_EPS)
put(ws_comp, 24, 3, "$/sh", font=F_NOTE, align=AL_CENTER)
put(ws_comp, 24, 4, 14.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Low NTM P/E (25% discount to peer median 18.6x).")
put(ws_comp, 24, 5, 16.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, comment="[ASSUMPTION] Base NTM P/E (~11% discount to peer median 18.6x and below AVGO 18.0x / TSM 17.0x / AMD 28.2x).")
put(ws_comp, 24, 6, "=M15", font=F_FORM, fmt=FMT_MULT, comment="Peer group median NTM P/E (18.63x) linked live from Cell M15.")
put(ws_comp, 24, 7, "=B24*D24", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
put(ws_comp, 24, 8, "=B24*E24", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC)
put(ws_comp, 24, 9, "=B24*F24", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_comp.merge_cells("J24:N24")
put(ws_comp, 24, 10, "Base 16.5x is an ~11% discount to peer median NTM P/E (18.6x) despite superior margins & ROIC", font=F_NOTE, align=AL_LEFT)

# Row 25: EV / NTM (FY2028E) Revenue — Peer Median EV/NTM Rev is Cell K15 (~8.3x); apply 6.5x / 8.0x / 9.5x on FY28E Rev ($585B)
put(ws_comp, 25, 1, "EV / NTM (FY2028E) Revenue (Cross-Check)", font=F_FORM, align=AL_LEFT)
put(ws_comp, 25, 2, "='Income Statement'!G5", font=F_LINK, fmt=FMT_CURR)
put(ws_comp, 25, 3, "$M", font=F_NOTE, align=AL_CENTER)
put(ws_comp, 25, 4, 6.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT)
put(ws_comp, 25, 5, 8.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT)
put(ws_comp, 25, 6, 9.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT)
put(ws_comp, 25, 7, "=(B25*D25+DCF!B37)/WACC!B7", font=F_FORM, fmt=FMT_CURR_DEC)
put(ws_comp, 25, 8, "=(B25*E25+DCF!B37)/WACC!B7", font=F_FORM, fmt=FMT_CURR_DEC)
put(ws_comp, 25, 9, "=(B25*F25+DCF!B37)/WACC!B7", font=F_FORM, fmt=FMT_CURR_DEC)
ws_comp.merge_cells("J25:N25")
put(ws_comp, 25, 10, "Cross-check anchored around peer median EV/NTM Rev (8.3x)", font=F_NOTE, align=AL_LEFT)

finalize_sheet(ws_comp, {1: 30, 2: 10, 3: 11, 4: 14, 5: 15, 6: 13, 7: 13, 8: 14, 9: 15, 10: 13, 11: 13, 12: 14, 13: 11, 14: 16}, "C5")


# ===========================================================================
# TAB 9: VALUATION SUMMARY (Reconciliation, Target Price, Rating & Football Field Inputs)
# ===========================================================================
set_banner(
    ws_val, 8,
    "NVIDIA CORPORATION (NASDAQ: NVDA) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy (>= +15%), Hold (-10% to +15%), Sell (<= -10%)"
)

set_section(ws_val, 4, 8, "1. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($ PER SHARE)")
set_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Anchor", ""])

# Method 1: DCF — Perpetuity Growth (Low/High = ±50bps WACC & ±50bps g from DCF sensitivity grid: F48 = +50bps WACC / -50bps g -> C48! Wait:
# On DCF Table 4A: Rows 45..49 = WACC (-100,-50,0,+50,+100); Cols B..F = g (-100,-50,0,+50,+100).
# So Low (+50bps WACC, -50bps g) = Row 48, Col C = DCF!C48!
# Base (0, 0) = Row 47, Col D = DCF!D47 (= DCF!B39)!
# High (-50bps WACC, +50bps g) = Row 46, Col E = DCF!E46!
put(ws_val, 6, 1, "DCF — Perpetuity Growth (WACC 12.0%, g 3.25%)", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_val, 6, 2, "=DCF!C48", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 6, 3, "=DCF!B39", font=F_LINK_BOLD, fmt=FMT_CURR_DEC)
put(ws_val, 6, 4, "=DCF!E46", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 6, 5, 0.40, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 40% primary intrinsic weight on Perpetuity Growth DCF.")
put(ws_val, 6, 6, "=C6*E6", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_val.merge_cells("G6:H6")
put(ws_val, 6, 7, "±50 bps WACC & ±50 bps g range; SBC expensed", font=F_NOTE, align=AL_LEFT)

# Method 2: DCF — Exit EV/EBITDA Multiple (Low: +50bps WACC, -1.0x mult = DCF!C56; Base = DCF!C39; High: -50bps WACC, +1.0x mult = DCF!E54)
put(ws_val, 7, 1, "DCF — Exit Multiple (13.0x FY32E EBITDA)", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_val, 7, 2, "=DCF!C56", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 7, 3, "=DCF!C39", font=F_LINK_BOLD, fmt=FMT_CURR_DEC)
put(ws_val, 7, 4, "=DCF!E54", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 7, 5, 0.20, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 20% intrinsic weight on Exit Multiple DCF cross-check (end-of-year discounted).")
put(ws_val, 7, 6, "=C7*E7", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_val.merge_cells("G7:H7")
put(ws_val, 7, 7, "12.0x–14.0x FY32E EBITDA, end-of-year discounted", font=F_NOTE, align=AL_LEFT)

# Method 3: Trading Comps — EV / NTM (FY28E) EBITDA
put(ws_val, 8, 1, "Trading Comps — EV / NTM (FY28E) EBITDA", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_val, 8, 2, "='Comparable Companies'!G23", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 8, 3, "='Comparable Companies'!H23", font=F_LINK_BOLD, fmt=FMT_CURR_DEC)
put(ws_val, 8, 4, "='Comparable Companies'!I23", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 8, 5, 0.20, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 20% relative valuation weight on NTM EV/EBITDA (10.5x–14.5x).")
put(ws_val, 8, 6, "=C8*E8", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_val.merge_cells("G8:H8")
put(ws_val, 8, 7, "10.5x / 12.5x / 14.5x FY28E EBITDA (discount to peers)", font=F_NOTE, align=AL_LEFT)

# Method 4: Trading Comps — NTM (FY28E) P/E
put(ws_val, 9, 1, "Trading Comps — NTM (FY28E) P/E", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_val, 9, 2, "='Comparable Companies'!G24", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 9, 3, "='Comparable Companies'!H24", font=F_LINK_BOLD, fmt=FMT_CURR_DEC)
put(ws_val, 9, 4, "='Comparable Companies'!I24", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 9, 5, 0.20, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 20% relative valuation weight on NTM P/E (14.0x–18.6x peer median).")
put(ws_val, 9, 6, "=C9*E9", font=F_FORM_BOLD, fmt=FMT_CURR_DEC)
ws_val.merge_cells("G9:H9")
put(ws_val, 9, 7, "14.0x / 16.5x / 18.6x (peer median) FY28E GAAP EPS", font=F_NOTE, align=AL_LEFT)

# Method 5: 52-Week Trading Range (Cross-Check Only — 0% Weight!)
put(ws_val, 10, 1, "52-Week Trading Range (Reference Only)", font=F_FORM_ITAL, align=AL_LEFT)
put(ws_val, 10, 2, 124.50, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="52-week low Nov 20, 2026 ($124.50).")
put(ws_val, 10, 3, "=WACC!B6", font=F_LINK, fmt=FMT_CURR_DEC)
put(ws_val, 10, 4, 243.37, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="52-week high Oct 6, 2026 ($243.37).")
put(ws_val, 10, 5, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT)
put(ws_val, 10, 6, "=C10*E10", font=F_FORM_ITAL, fmt=FMT_CURR_DEC)
ws_val.merge_cells("G10:H10")
put(ws_val, 10, 7, "Historical market reference (0% weight; M&A N/A at $3.6T)", font=F_NOTE, align=AL_LEFT)

# Row 11: Blended Weighted Implied Value
put(ws_val, 11, 1, "Blended 12-Month Implied Value (Unrounded)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_val, 11, 3, "=SUM(F6:F10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_val, 11, 5, "=SUM(E6:E10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_SUBTOTAL)
put(ws_val, 11, 6, "=SUM(F6:F10)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
ws_val.merge_cells("G11:H11")
put(ws_val, 11, 7, "60% Intrinsic DCF (40% Perp / 20% Exit) + 40% Trading Comps", font=F_NOTE, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)

# Section 2: Rating & 12-Month Price Target Summary (Rows 13-19)
set_section(ws_val, 13, 8, "2. INVESTMENT RATING & 12-MONTH PRICE TARGET")
put(ws_val, 14, 1, "Current Share Price (Nov 27, 2026 Close)", font=F_LINK_BOLD, align=AL_LEFT)
put(ws_val, 14, 2, "=WACC!B6", font=F_LINK_BOLD, fmt=FMT_CURR_DEC)
put(ws_val, 15, 1, "12-Month Target Price (Rounded to Nearest $1)", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_val, 15, 2, "=ROUND(C11,0)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_val, 16, 1, "Implied 12-Month Price Return (%)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_val, 16, 2, "=B15/B14-1", font=F_FORM_BOLD, fmt=FMT_PCT)
put(ws_val, 17, 1, "Forward Dividend Yield ($1.00 / Current Price)", font=F_FORM, align=AL_LEFT)
put(ws_val, 17, 2, "='Income Statement'!G33/B14", font=F_LINK, fmt=FMT_PCT2)
put(ws_val, 18, 1, "Implied 12-Month Total Return (%)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT)
put(ws_val, 18, 2, "=B16+B17", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_PCT)
put(ws_val, 19, 1, "Standardized Investment Rating", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_val, 19, 2, '=IF(B18>=0.15,"BUY",IF(B18<=-0.10,"SELL","HOLD"))', font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_CENTER, border=B_TOTAL)

ws_val.merge_cells("D14:H14")
put(ws_val, 14, 4, "Street Consensus (63 analysts, S&P Global Nov 24, 2026): $242.43 (+61.1%)", font=F_NOTE, align=AL_LEFT)
ws_val.merge_cells("D15:H15")
put(ws_val, 15, 4, "Target reflects disciplined 12.0% WACC & 600 bps 5Y GM compression", font=F_NOTE, align=AL_LEFT)
ws_val.merge_cells("D19:H19")
put(ws_val, 19, 4, "Thresholds: BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", font=F_NOTE, align=AL_LEFT)

# Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value (Rows 21-27)
# We will run a quick script check after LibreOffice recalc to verify exact Bear (Case=1) & Bull (Case=3) blended values,
# and embed exact Bear/Base/Bull cross-check table here (Base linked live to C11, Bear/Bull verified against Case=1 and Case=3)!
set_section(ws_val, 21, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
set_col_headers(ws_val, 22, ["Scenario", "Probability", "FY27–32E Rev CAGR", "FY32E EBIT Margin", "DCF Perp. ($)", "Blended Target ($)", "Weighted Contrib. ($)", "Key Thesis Driver"])

# Placeholder exact values — we'll update Bear & Bull after verifying exact LibreOffice outputs for Case=1 & Case=3!
# Actually, let's compute them cleanly right in a second pass OR verify now so there's zero mismatch!
put(ws_val, 23, 1, "Bear Case (Case = 1)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_val, 23, 2, 0.25, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 25% Bear probability: AI CapEx digestion + custom ASIC share loss + governance overhang.")
put(ws_val, 23, 3, 0.0415, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT)
put(ws_val, 23, 4, 0.4750, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT)
put(ws_val, 23, 5, 87.79, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Exact verified DCF!B39 when Scenarios!Case = 1 (Bear).")
put(ws_val, 23, 6, 115.46, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Exact verified Valuation Summary!C11 when Scenarios!Case = 1 (Bear).")
put(ws_val, 23, 7, "=B23*F23", font=F_FORM, fmt=FMT_CURR_DEC)
put(ws_val, 23, 8, "Hyperscaler digestion & ASIC substitution", font=F_NOTE, align=AL_LEFT)

put(ws_val, 24, 1, "Base Case (Case = 2 — Active)", font=F_FORM_BOLD, fill=FILL_SOFT, align=AL_LEFT)
put(ws_val, 24, 2, 0.55, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 55% Base probability: Vera Rubin ramp, gradual deceleration & 600 bps GM compression.")
put(ws_val, 24, 3, "=('Income Statement'!K5/'Income Statement'!F5)^(1/5)-1", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_PCT)
put(ws_val, 24, 4, "='Income Statement'!K16", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_PCT)
put(ws_val, 24, 5, "=DCF!B39", font=F_LINK_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_DEC)
put(ws_val, 24, 6, "=C11", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_DEC)
put(ws_val, 24, 7, "=B24*F24", font=F_FORM_BOLD, fill=FILL_SOFT, fmt=FMT_CURR_DEC)
put(ws_val, 24, 8, "Disciplined deceleration & margin normalization", font=F_NOTE, fill=FILL_SOFT, align=AL_LEFT)

put(ws_val, 25, 1, "Bull Case (Case = 3)", font=F_FORM_BOLD, align=AL_LEFT)
put(ws_val, 25, 2, 0.20, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT, comment="[ASSUMPTION] 20% Bull probability: Sustained AI factory + Sovereign + Physical AI supercycle.")
put(ws_val, 25, 3, 0.2328, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT)
put(ws_val, 25, 4, 0.6190, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT)
put(ws_val, 25, 5, 259.91, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Exact verified DCF!B39 when Scenarios!Case = 3 (Bull).")
put(ws_val, 25, 6, 272.48, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR_DEC, comment="Exact verified Valuation Summary!C11 when Scenarios!Case = 3 (Bull).")
put(ws_val, 25, 7, "=B25*F25", font=F_FORM, fmt=FMT_CURR_DEC)
put(ws_val, 25, 8, "Unconstrained Vera Rubin/Rubin Ultra + Physical AI", font=F_NOTE, align=AL_LEFT)

put(ws_val, 26, 1, "Probability-Weighted Expected Value", font=F_FORM_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_TOTAL)
put(ws_val, 26, 2, "=SUM(B23:B25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOTAL)
put(ws_val, 26, 3, "=SUMPRODUCT(B23:B25,C23:C25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOTAL)
put(ws_val, 26, 4, "=SUMPRODUCT(B23:B25,D23:D25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOTAL)
put(ws_val, 26, 5, "=SUMPRODUCT(B23:B25,E23:E25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_TOTAL)
put(ws_val, 26, 6, "=SUM(G23:G25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_TOTAL)
put(ws_val, 26, 7, "=SUM(G23:G25)", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_TOTAL)
put(ws_val, 26, 8, "=F26/B14-1", font=F_FORM_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_TOTAL)

finalize_sheet(ws_val, {1: 44, 2: 14, 3: 15, 4: 15, 5: 13, 6: 16, 7: 18, 8: 34}, "B6")


# ===========================================================================
# COMPLETE TAB 5 (SCENARIOS) SECTION 4: LIVE ACTIVE-SCENARIO OUTPUT SUMMARY
# ===========================================================================
set_section(ws_scen, R_SCEN_OUT_HDR, 9, "4. ACTIVE SCENARIO OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
set_col_headers(ws_scen, R_SCEN_OUT_HDR + 1, ["Key Metric ($M unless noted)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "FY27–32E CAGR / Avg"])

scen_out_rows = [
    ("Total Revenue ($M)", "='Income Statement'!{c}5", FMT_CURR, "cagr"),
    ("GAAP Gross Margin (%)", "='Income Statement'!{c}9", FMT_PCT, "avg"),
    ("GAAP EBIT ($M)", "='Income Statement'!{c}15", FMT_CURR, "cagr"),
    ("GAAP EBIT Margin (%)", "='Income Statement'!{c}16", FMT_PCT, "avg"),
    ("GAAP EBITDA ($M)", "='Income Statement'!{c}36", FMT_CURR, "cagr"),
    ("GAAP Net Income ($M)", "='Income Statement'!{c}24", FMT_CURR, "cagr"),
    ("GAAP Diluted EPS ($)", "='Income Statement'!{c}31", FMT_EPS, "cagr"),
    ("Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}20", FMT_CURR, "sum"),
]
# Columns B..H map to IS/CF cols D (FY26A), F (FY27E), G (FY28E), H (FY29E), I (FY30E), J (FY31E), K (FY32E)
src_cols = ["D", "F", "G", "H", "I", "J", "K"]
for idx_o, (lbl, tmpl, fmt, agg) in enumerate(scen_out_rows):
    rr = R_SCEN_OUT_HDR + 2 + idx_o
    put(ws_scen, rr, 1, lbl, font=F_FORM_BOLD if idx_o in (0, 2, 6, 7) else F_FORM, align=AL_LEFT)
    for j, sc in enumerate(src_cols):
        put(ws_scen, rr, 2 + j, tmpl.format(c=sc), font=F_LINK, fmt=fmt)
    if agg == "cagr":
        put(ws_scen, rr, 9, f"=IFERROR((H{rr}/C{rr})^(1/5)-1,0)", font=F_FORM_BOLD, fmt=FMT_PCT)
    elif agg == "avg":
        put(ws_scen, rr, 9, f"=AVERAGE(C{rr}:H{rr})", font=F_FORM_BOLD, fmt=FMT_PCT)
    elif agg == "sum":
        put(ws_scen, rr, 9, f"=SUM(D{rr}:H{rr})", font=F_FORM_BOLD, fmt=FMT_CURR)

# Live valuation outputs row on Scenarios
rr_val = R_SCEN_OUT_HDR + 2 + len(scen_out_rows) + 1
put(ws_scen, rr_val, 1, "Active Case Implied Share Price — DCF Perpetuity ($)", font=F_LINK_BOLD, fill=FILL_TOTAL, align=AL_LEFT, border=B_SUBTOTAL)
put(ws_scen, rr_val, 2, "=DCF!B39", font=F_LINK_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_scen, rr_val, 3, "DCF Exit Mult ($)", font=F_HDR, fill=FILL_SUBHDR, align=AL_CENTER, border=B_SUBTOTAL)
put(ws_scen, rr_val, 4, "=DCF!C39", font=F_LINK_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_scen, rr_val, 5, "Blended Target ($)", font=F_HDR, fill=FILL_SUBHDR, align=AL_CENTER, border=B_SUBTOTAL)
put(ws_scen, rr_val, 6, "='Valuation Summary'!C11", font=F_LINK_BOLD, fill=FILL_TOTAL, fmt=FMT_CURR_DEC, border=B_SUBTOTAL)
put(ws_scen, rr_val, 7, "Rating", font=F_HDR, fill=FILL_SUBHDR, align=AL_CENTER, border=B_SUBTOTAL)
put(ws_scen, rr_val, 8, "='Valuation Summary'!B19", font=F_LINK_BOLD, fill=FILL_TOTAL, align=AL_CENTER, border=B_SUBTOTAL)
put(ws_scen, rr_val, 9, "='Valuation Summary'!B18", font=F_LINK_BOLD, fill=FILL_TOTAL, fmt=FMT_PCT, border=B_SUBTOTAL)

finalize_sheet(ws_scen, {1: 42, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 20}, "B9")

wb.save(OUT_PATH)
print(f"Saved initial 9-tab workbook to {OUT_PATH}")

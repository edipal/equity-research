#!/usr/bin/env python3
"""
AstraZeneca PLC (NYSE / LSE / STO: AZN) — Integrated 9-Tab Financial Model & Valuation
Reporting Standard: IFRS | Currency: USD ($M, except per-share data) | FYE: December 31
As of Date: 2026-11-28 (Market Data: 2026-11-27 Close)

Tabs:
  1. Revenue Model         (Therapy Area & Geographic build + Reconciliation Check)
  2. Income Statement      (Full IFRS P&L + Reported EBITDA + Core Non-IFRS Reconciliation)
  3. Cash Flow Statement   (CFO, CFI [PP&E + Intangible CapEx], CFF, Traditional & Economic FCF)
  4. Balance Sheet         (Full IFRS BS + Balance Check = 0.00 every period)
  5. Scenarios             (Single workbook Case selector [1=Bear, 2=Base, 3=Bull] + Bear/Base/Bull)
  6. WACC                  (3-tranche gross-capitalization E+D+P WACC build)
  7. DCF                   (Live-linked 5Y mid-year UFCF, mid-year perpetuity TV, EoY exit TV,
                            complete equity bridge, diluted shares, two 5x5 live SUMPRODUCT grids)
  8. Comparable Companies  (8 global large-cap pharma peers USD-normalized + Max/75th/Med/25th/Min)
  9. Valuation Summary     (Blended 12M Target Price, Buy/Hold/Sell, Scenario EV, Football Field)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/AZN/models/AZN_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
ZEBRA_FILL = PatternFill("solid", fgColor="F9FAFC")

FONT_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="1F4E79")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="595959")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
BORDER_BOX = Border(left=MED_NAVY, right=MED_NAVY, top=MED_NAVY, bottom=MED_NAVY)

FMT_CURR_M = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_SHARES = "#,##0.0"
FMT_DEC2 = "0.00"

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def set_banner(ws, row, title, max_col=11):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = FONT_BANNER
    c.fill = NAVY_FILL
    c.alignment = ALIGN_LEFT
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 22


def set_sheet_header(ws, title, subtitle, max_col=11):
    ws.views.sheetView[0].showGridLines = True
    ws.cell(row=1, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)").font = Font(
        name=FONT_FAMILY, size=9, bold=True, color="C00000"
    )
    ws.cell(row=2, column=2, value=title).font = FONT_TITLE
    ws.cell(row=3, column=2, value=subtitle).font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 16
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 16


def style_col_headers(ws, row, headers, start_col=2):
    ws.row_dimensions[row].height = 24
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + i, value=h)
        cell.font = FONT_COLHDR
        cell.fill = SUBHDR_FILL
        cell.alignment = ALIGN_LEFT if i == 0 else ALIGN_CENTER
        cell.border = BORDER_SUBTOTAL


def put_input(ws, row, col, val, num_fmt=FMT_CURR_M, comment_text=None, bold=False, align=ALIGN_RIGHT):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.fill = INPUT_FILL
    cell.number_format = num_fmt
    cell.alignment = align
    if comment_text:
        cell.comment = Comment(comment_text, "EquityResearchHarness")
    return cell


def put_formula(ws, row, col, formula, num_fmt=FMT_CURR_M, bold=False, is_link=False, fill=None, border=None, align=ALIGN_RIGHT):
    cell = ws.cell(row=row, column=col, value=formula)
    if is_link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.number_format = num_fmt
    cell.alignment = align
    return cell


def put_label(ws, row, text, bold=False, italic=False, indent=0, fill=None, border=None):
    cell = ws.cell(row=row, column=2, value=("  " * indent) + text)
    if italic:
        cell.font = FONT_FORMULA_ITAL
    elif bold:
        cell.font = FONT_FORMULA_BOLD
    else:
        cell.font = FONT_FORMULA
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = ALIGN_LEFT
    return cell


def set_widths(ws, widths):
    ws.column_dimensions["A"].width = 3
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w


# ---------------------------------------------------------------------------
# Create Workbook & Sheets (Canonical 9-Tab Order)
# ---------------------------------------------------------------------------
wb = openpyxl.Workbook()
ws_rev = wb.active
ws_rev.title = "Revenue Model"
ws_is = wb.create_sheet("Income Statement")
ws_cf = wb.create_sheet("Cash Flow Statement")
ws_bs = wb.create_sheet("Balance Sheet")
ws_sc = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf = wb.create_sheet("DCF")
ws_comps = wb.create_sheet("Comparable Companies")
ws_val = wb.create_sheet("Valuation Summary")

# Shared Column Mapping across Operating Statements (Cols C..K):
# C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26 (or Q3 2026A on BS), G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
PERIOD_HEADERS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
BS_HEADERS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
PROJ_COLS = [7, 8, 9, 10, 11]  # G..K


# ===========================================================================
# TAB 5: SCENARIOS (Build driver structure first so row refs are locked!)
# ===========================================================================
set_sheet_header(
    ws_sc,
    "AstraZeneca PLC (AZN) — Scenario Control & Bear / Base / Bull Operating Drivers",
    "Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving Revenue Model, 3-Statement Projections, and DCF Valuation | [ASSUMPTION]",
    max_col=9,
)

# Row 4: Single Case Selector
put_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
c_case = put_input(ws_sc, 4, 3, 2, FMT_INT, "Active Scenario Selector: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]. Drives entire workbook.", bold=True, align=ALIGN_CENTER)
c_case.fill = HIGHLIGHT_FILL
c_case.border = BORDER_BOX
c_case_lbl = put_formula(ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=ALIGN_CENTER)
ws_sc.merge_cells("E4:I4")
ws_sc["E4"] = "Toggle C4 (1, 2, or 3) to update all operating statements, FCF, and DCF outputs simultaneously."
ws_sc["E4"].font = FONT_NOTE
ws_sc.row_dimensions[4].height = 22

dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
dv_case.errorTitle = "Invalid Scenario Case"
ws_sc.add_data_validation(dv_case)
dv_case.add(ws_sc["C4"])

# Define workbook-level named range 'Case' -> Scenarios!$C$4
wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$4"))

# Scenario Assumption Blocks (12-row uniform stride: Bear rows 7-18, Base rows 20-31, Bull rows 33-44; Active Case rows 47-58)
# Actually let's use exact uniform 14-row stride so each block has: Header + 12 driver rows + 1 blank
# Wait: let's list the 12 exact drivers per scenario across FY2026E..FY2030E (Cols C..G):
# Offset 1: Oncology YoY Growth %
# Offset 2: CVRM YoY Growth %
# Offset 3: R&I YoY Growth %
# Offset 4: Infectious Disease YoY Growth %
# Offset 5: Rare Disease YoY Growth %
# Offset 6: Other Medicines YoY Growth %
# Offset 7: IFRS Gross Margin %
# Offset 8: IFRS R&D % of Revenue
# Offset 9: IFRS SG&A % of Revenue
# Offset 10: PP&E CapEx % of Revenue
# Offset 11: Intangible Additions CapEx % of Revenue
# Offset 12: Effective Cash Tax Rate %

SCENARIO_DRIVERS = {
    "Bear": {
        "banner": "CASE 1: BEAR CASE ASSUMPTIONS — Pipeline Attrition, Deeper LOE/IRA & China Pressure [ASSUMPTION]",
        "rows": [
            ("Oncology YoY Growth (%)",          [0.125, 0.070, 0.060, 0.055, 0.045]),
            ("CVRM YoY Growth (%)",              [-0.155, -0.115, -0.035, 0.000, 0.015]),
            ("Respiratory & Immunology YoY (%)", [0.090, 0.060, 0.050, 0.045, 0.040]),
            ("Infectious Disease YoY (%)",       [-0.110, -0.030, 0.000, 0.000, 0.000]),
            ("Rare Disease YoY Growth (%)",      [0.090, 0.055, 0.045, 0.040, 0.035]),
            ("Other Medicines YoY Growth (%)",   [-0.080, -0.080, -0.070, -0.070, -0.060]),
            ("IFRS Gross Margin (%)",            [0.818, 0.816, 0.816, 0.817, 0.818]),
            ("IFRS R&D Expense (% of Rev)",      [0.246, 0.246, 0.245, 0.244, 0.242]),
            ("IFRS SG&A Expense (% of Rev)",     [0.326, 0.324, 0.321, 0.318, 0.315]),
            ("PP&E CapEx (% of Rev)",            [0.054, 0.054, 0.052, 0.050, 0.048]),
            ("Intangible Additions (% of Rev)",  [0.050, 0.046, 0.044, 0.042, 0.040]),
            ("Effective Tax Rate (%)",           [0.195, 0.205, 0.210, 0.210, 0.210]),
        ],
    },
    "Base": {
        "banner": "CASE 2: BASE CASE ASSUMPTIONS — Balanced Path to ~$80B Ambition 2030 & Mid-30s Core Margin [ASSUMPTION]",
        "rows": [
            ("Oncology YoY Growth (%)",          [0.155, 0.100, 0.090, 0.080, 0.070]),
            ("CVRM YoY Growth (%)",              [-0.130, -0.080, 0.010, 0.035, 0.045]),
            ("Respiratory & Immunology YoY (%)", [0.110, 0.085, 0.075, 0.065, 0.055]),
            ("Infectious Disease YoY (%)",       [-0.100, 0.010, 0.020, 0.020, 0.020]),
            ("Rare Disease YoY Growth (%)",      [0.110, 0.085, 0.075, 0.065, 0.055]),
            ("Other Medicines YoY Growth (%)",   [-0.070, -0.060, -0.050, -0.050, -0.050]),
            ("IFRS Gross Margin (%)",            [0.822, 0.824, 0.826, 0.829, 0.832]),
            ("IFRS R&D Expense (% of Rev)",      [0.242, 0.240, 0.238, 0.235, 0.232]),
            ("IFRS SG&A Expense (% of Rev)",     [0.322, 0.314, 0.306, 0.298, 0.290]),
            ("PP&E CapEx (% of Rev)",            [0.052, 0.052, 0.050, 0.048, 0.045]),
            ("Intangible Additions (% of Rev)",  [0.048, 0.044, 0.040, 0.038, 0.035]),
            ("Effective Tax Rate (%)",           [0.190, 0.195, 0.200, 0.200, 0.200]),
        ],
    },
    "Bull": {
        "banner": "CASE 3: BULL CASE ASSUMPTIONS — >$86B FY2030E Outperformance (Baxfendy, Sone-Ve, ADCs, Obesity) [ASSUMPTION]",
        "rows": [
            ("Oncology YoY Growth (%)",          [0.175, 0.125, 0.110, 0.095, 0.085]),
            ("CVRM YoY Growth (%)",              [-0.105, -0.040, 0.045, 0.075, 0.085]),
            ("Respiratory & Immunology YoY (%)", [0.125, 0.100, 0.090, 0.080, 0.070]),
            ("Infectious Disease YoY (%)",       [-0.060, 0.040, 0.040, 0.035, 0.030]),
            ("Rare Disease YoY Growth (%)",      [0.125, 0.100, 0.090, 0.080, 0.070]),
            ("Other Medicines YoY Growth (%)",   [-0.050, -0.040, -0.040, -0.035, -0.035]),
            ("IFRS Gross Margin (%)",            [0.826, 0.829, 0.833, 0.837, 0.840]),
            ("IFRS R&D Expense (% of Rev)",      [0.238, 0.235, 0.232, 0.228, 0.225]),
            ("IFRS SG&A Expense (% of Rev)",     [0.317, 0.305, 0.294, 0.284, 0.275]),
            ("PP&E CapEx (% of Rev)",            [0.050, 0.050, 0.048, 0.046, 0.043]),
            ("Intangible Additions (% of Rev)",  [0.045, 0.042, 0.038, 0.036, 0.033]),
            ("Effective Tax Rate (%)",           [0.185, 0.190, 0.195, 0.195, 0.195]),
        ],
    },
}

# Write Bear (start row 6), Base (start row 21), Bull (start row 36) -> stride = 15 rows
SC_STRIDE = 15
SC_STARTS = {"Bear": 6, "Base": 21, "Bull": 36}
for case_name in ["Bear", "Base", "Bull"]:
    r0 = SC_STARTS[case_name]
    set_banner(ws_sc, r0, SCENARIO_DRIVERS[case_name]["banner"], max_col=9)
    style_col_headers(ws_sc, r0 + 1, ["Driver Assumption", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Terminal", "Basis / Notes"], start_col=2)
    for idx, (lbl, vals) in enumerate(SCENARIO_DRIVERS[case_name]["rows"]):
        rr = r0 + 2 + idx
        put_label(ws_sc, rr, lbl)
        for j, v in enumerate(vals):
            put_input(ws_sc, rr, 3 + j, v, FMT_PCT, f"{case_name} Case {lbl} [ASSUMPTION]")
        put_formula(ws_sc, rr, 8, f"=AVERAGE(C{rr}:G{rr})", FMT_PCT)
        ws_sc.cell(row=rr, column=9, value="[ASSUMPTION]").font = FONT_NOTE

# Active Case Consolidation Block (Rows 51..64) via CHOOSE(INT(Case), Bear, Base, Bull)
ACT_START = 51
set_banner(ws_sc, ACT_START, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR C4)", max_col=9)
style_col_headers(ws_sc, ACT_START + 1, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg", "Active Scenario"], start_col=2)

# Map driver name -> Active row index on Scenarios tab
SC_ACT_ROW = {}
for idx, (lbl, _) in enumerate(SCENARIO_DRIVERS["Base"]["rows"]):
    rr = ACT_START + 2 + idx
    SC_ACT_ROW[idx] = rr
    r_bear = SC_STARTS["Bear"] + 2 + idx
    r_base = SC_STARTS["Base"] + 2 + idx
    r_bull = SC_STARTS["Bull"] + 2 + idx
    put_label(ws_sc, rr, lbl, bold=(idx in (6, 7, 8)))
    for j in range(5):
        cl = get_column_letter(3 + j)
        put_formula(ws_sc, rr, 3 + j, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})", FMT_PCT, bold=(idx in (6, 7, 8)))
    put_formula(ws_sc, rr, 8, f"=AVERAGE(C{rr}:G{rr})", FMT_PCT)
    put_formula(ws_sc, rr, 9, "=$D$4", "@", align=ALIGN_CENTER)

# Terminal Valuation Parameters by Scenario (Rows 66..71) — referenced by DCF tab!
TERM_START = 66
set_banner(ws_sc, TERM_START, "TERMINAL VALUATION & SCENARIO PARAMETERS (REFERENCED BY DCF TAB)", max_col=9)
style_col_headers(ws_sc, TERM_START + 1, ["Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case", "Notes / Rationale", "", ""], start_col=2)

# Row 68: Terminal Growth Rate (g)
put_label(ws_sc, 68, "Terminal Growth Rate (g)", bold=True)
put_input(ws_sc, 68, 3, 0.0200, FMT_PCT2, "Bear perpetuity growth rate [ASSUMPTION] (<= long-term nominal GDP)")
put_input(ws_sc, 68, 4, 0.0250, FMT_PCT2, "Base perpetuity growth rate [ASSUMPTION] (<= long-term nominal GDP; 2.50% institutional pharma benchmark)")
put_input(ws_sc, 68, 5, 0.0300, FMT_PCT2, "Bull perpetuity growth rate [ASSUMPTION] (bounded <= 3.5% and < WACC)")
put_formula(ws_sc, 68, 6, "=CHOOSE(INT($C$4),C68,D68,E68)", FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL)
ws_sc.merge_cells("G68:I68")
ws_sc["G68"] = "Strictly < WACC and <= 3.5% long-term nominal GDP cap [ASSUMPTION]"
ws_sc["G68"].font = FONT_NOTE

# Row 69: Exit EV/EBITDA Multiple (x)
put_label(ws_sc, 69, "Terminal Exit EV/EBITDA Multiple (x)", bold=True)
put_input(ws_sc, 69, 3, 12.0, FMT_MULT, "Bear exit multiple [ASSUMPTION] (discount to peer median 14.1x)")
put_input(ws_sc, 69, 4, 14.0, FMT_MULT, "Base exit multiple [ASSUMPTION] (aligned with large-cap pharma peer median 14.1x)")
put_input(ws_sc, 69, 5, 16.0, FMT_MULT, "Bull exit multiple [ASSUMPTION] (growth-leader premium toward RHHBY/ABBV)")
put_formula(ws_sc, 69, 6, "=CHOOSE(INT($C$4),C69,D69,E69)", FMT_MULT, bold=True, fill=HIGHLIGHT_FILL)
ws_sc.merge_cells("G69:I69")
ws_sc["G69"] = "Cross-checked against 8-peer large-cap pharma median (14.1x LTM EV/EBITDA)"
ws_sc["G69"].font = FONT_NOTE

# Row 70: Scenario Probability Weights (used in Valuation Summary)
put_label(ws_sc, 70, "Scenario Probability Weight (%)", bold=True)
put_input(ws_sc, 70, 3, 0.25, FMT_PCT, "Bear scenario probability [ASSUMPTION]")
put_input(ws_sc, 70, 4, 0.55, FMT_PCT, "Base scenario probability [ASSUMPTION]")
put_input(ws_sc, 70, 5, 0.20, FMT_PCT, "Bull scenario probability [ASSUMPTION]")
put_formula(ws_sc, 70, 6, "=SUM(C70:E70)", FMT_PCT, bold=True)
ws_sc.merge_cells("G70:I70")
ws_sc["G70"] = "Probability check = 100.0% [ASSUMPTION]"
ws_sc["G70"].font = FONT_NOTE

# Named ranges for TerminalGrowth scenario inputs (for validate_dcf.py)
wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$68"))
wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$D$68"))
wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$E$68"))

# Active Output Summary Table (Rows 73..83 — populated via live green links after IS/CF/DCF built!)


# ===========================================================================
# TAB 1: REVENUE MODEL
# ===========================================================================
set_sheet_header(
    ws_rev,
    "AstraZeneca PLC (AZN) — Revenue Model (Therapy Area & Geography)",
    "Audited IFRS FY2023A–FY2025A (FY2025 Form 20-F), LTM Q3 2026 (Q3 2026 Form 6-K), and Live-Formula FY2026E–FY2030E Projections ($M)",
    max_col=11,
)
style_col_headers(ws_rev, 5, PERIOD_HEADERS, start_col=2)

# Section A: Revenue by Therapy Area (Rows 6..23)
set_banner(ws_rev, 6, "A. TOTAL REVENUE BY THERAPY AREA ($M, INCL. PRODUCT SALES, ALLIANCE & COLLABORATION REVENUE)", max_col=11)

# Historical Therapy Area data [FY23A, FY24A, FY25A, LTM Q3 26]
# Note: 9M 25 BioPharma reported subtotal was $17,129 vs sum $17,128 ($1M rounding); allocate -$1M to Other Medicines LTM ($951M) so sum = exact $62,384M!
TA_HIST = [
    ("Oncology",                      [18447, 22353, 25619, 28917], 0, "FY2025 20-F p.12 & Q3 2026 6-K Table 5"),
    ("Cardiovascular, Renal & Metab.",[10628, 12517, 12861, 11780], 1, "FY2025 20-F p.16 & Q3 2026 6-K Table 5"),
    ("Respiratory & Immunology",      [ 6404,  7876,  8866,  9641], 2, "FY2025 20-F p.16 & Q3 2026 6-K Table 5"),
    ("Infectious Disease / V&I",      [ 1357,  1462,  1268,  1177], 3, "FY2025 20-F p.16 & Q3 2026 6-K Table 5"),
    ("Rare Disease (Alexion)",        [ 7764,  8768,  9126,  9918], 4, "FY2025 20-F p.22 & Q3 2026 6-K Table 5"),
    ("Other Medicines",               [ 1211,  1097,   999,   951], 5, "FY2025 20-F Note 2 & Q3 2026 6-K (reconciled $1M rounding)"),
]

TA_ROWS = {}
cur_r = 7
for name, hist_vals, sc_idx, src in TA_HIST:
    TA_ROWS[name] = cur_r
    put_label(ws_rev, cur_r, name, bold=False)
    for j, v in enumerate(hist_vals):
        put_input(ws_rev, cur_r, 3 + j, v, FMT_CURR_M, f"Source: {src}")
    # Projections FY26E..FY30E (Cols G..K) grow from FY25A (Col E) then prior year using Scenarios active driver!
    sc_r = SC_ACT_ROW[sc_idx]
    for j, col_idx in enumerate(PROJ_COLS):
        prev_col = "E" if j == 0 else get_column_letter(col_idx - 1)
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios
        put_formula(ws_rev, cur_r, col_idx, f"={prev_col}{cur_r}*(1+Scenarios!{sc_col}{sc_r})", FMT_CURR_M)
    cur_r += 1

# BioPharmaceuticals Subtotal Memo (Row 13)
ROW_REV_BIOPHARMA = cur_r
put_label(ws_rev, ROW_REV_BIOPHARMA, "Memo: BioPharmaceuticals Subtotal (CVRM + R&I + ID)", italic=True)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, ROW_REV_BIOPHARMA, c, f"=SUM({cl}8:{cl}10)", FMT_CURR_M, fill=ZEBRA_FILL)
cur_r += 1

# Total Revenue (Row 14)
ROW_REV_TOTAL = cur_r
put_label(ws_rev, ROW_REV_TOTAL, "Total Revenue ($M)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, ROW_REV_TOTAL, c, f"=SUM({cl}7:{cl}12)", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
cur_r += 1

# Total Revenue YoY Growth % (Row 15)
ROW_REV_YOY = cur_r
put_label(ws_rev, ROW_REV_YOY, "Total Revenue YoY Growth (%)", italic=True)
ws_rev.cell(row=ROW_REV_YOY, column=3, value="—").alignment = ALIGN_CENTER
for c in range(4, 12):
    cl = get_column_letter(c)
    prev = "E" if c == 7 else get_column_letter(c - 1)
    if c == 6:  # LTM vs FY25A
        put_formula(ws_rev, ROW_REV_YOY, c, f"={cl}{ROW_REV_TOTAL}/E{ROW_REV_TOTAL}-1", FMT_PCT)
    else:
        put_formula(ws_rev, ROW_REV_YOY, c, f"={cl}{ROW_REV_TOTAL}/{prev}{ROW_REV_TOTAL}-1", FMT_PCT)
cur_r += 2

# Therapy Area % Mix (Rows 17..23)
set_banner(ws_rev, cur_r, "B. THERAPY AREA REVENUE MIX (% OF TOTAL REVENUE) & YoY GROWTH", max_col=11)
cur_r += 1
for name, _, _, _ in TA_HIST:
    src_r = TA_ROWS[name]
    put_label(ws_rev, cur_r, f"{name} (% of Total)")
    for c in range(3, 12):
        cl = get_column_letter(c)
        put_formula(ws_rev, cur_r, c, f"={cl}{src_r}/{cl}${ROW_REV_TOTAL}", FMT_PCT)
    cur_r += 1
cur_r += 1

# Section C: Revenue by Geography (Rows 25..35)
set_banner(ws_rev, cur_r, "C. TOTAL REVENUE BY GEOGRAPHY ($M) & RECONCILIATION CHECK", max_col=11)
cur_r += 1
GEO_START = cur_r
# Historical Geographic data [FY23A, FY24A, FY25A, LTM Q3 26]
# Projected Geographic mix: US ~42.5%->45.5%, EM ex-China ~15.2%->16.2%, China ~11.0%->9.8%, Europe ~22.6%->20.8%, Est RoW = balancing plug (100% - others) so Geo Total == Product Total IDENTICALLY!
GEO_HIST = [
    ("United States",               [19077, 23235, 25450, 26722], [0.425, 0.432, 0.440, 0.448, 0.455]),
    ("Emerging Markets ex-China",   [ 6153,  7262,  8649,  9356], [0.152, 0.155, 0.158, 0.160, 0.162]),
    ("China",                       [ 5872,  6413,  6654,  6805], [0.110, 0.106, 0.103, 0.100, 0.098]),
    ("Europe",                      [ 9611, 12188, 12739, 14107], [0.226, 0.222, 0.217, 0.212, 0.208]),
    ("Established Rest of World",   [ 5098,  4975,  5247,  5394], None),  # residual = 1 - sum(others)
]

# Place Geo % mix driver block first (Rows 33..38) or inline — let's put Geo $ rows at 26..30, Geo Total at 31, Check at 32, and Geo % Share drivers at 34..38!
GEO_MIX_START = GEO_START + 9  # rows 35..39
for idx, (gname, hvals, mix_proj) in enumerate(GEO_HIST):
    rr = GEO_START + idx
    mr = GEO_MIX_START + idx
    put_label(ws_rev, rr, gname)
    for j, v in enumerate(hvals):
        put_input(ws_rev, rr, 3 + j, v, FMT_CURR_M, "Source: FY2025 Form 20-F pp.31-33 & Q3 2026 Form 6-K Table 6")
    for j, col_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(col_idx)
        put_formula(ws_rev, rr, col_idx, f"={cl}${ROW_REV_TOTAL}*{cl}{mr}", FMT_CURR_M)

ROW_GEO_EM_SUB = GEO_START + 5
put_label(ws_rev, ROW_GEO_EM_SUB, "Memo: Emerging Markets Subtotal (China + ex-China)", italic=True)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, ROW_GEO_EM_SUB, c, f"={cl}{GEO_START+1}+{cl}{GEO_START+2}", FMT_CURR_M, fill=ZEBRA_FILL)

ROW_GEO_TOTAL = GEO_START + 6
put_label(ws_rev, ROW_GEO_TOTAL, "Total Revenue by Geography ($M)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, ROW_GEO_TOTAL, c, f"=SUM({cl}{GEO_START}:{cl}{GEO_START+4})", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

ROW_GEO_CHECK = GEO_START + 7
put_label(ws_rev, ROW_GEO_CHECK, "Reconciliation Check (Therapy Area - Geography = 0)", bold=True)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, ROW_GEO_CHECK, c, f"={cl}{ROW_REV_TOTAL}-{cl}{ROW_GEO_TOTAL}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL)

# Geo Mix % Drivers (Rows 35..39)
put_label(ws_rev, GEO_MIX_START - 1, "Geographic Revenue Share Drivers (% of Total Revenue) [ASSUMPTION for FY26E-FY30E]", bold=True)
for idx, (gname, _, mix_proj) in enumerate(GEO_HIST):
    mr = GEO_MIX_START + idx
    rr = GEO_START + idx
    put_label(ws_rev, mr, f"{gname} (% Share)", indent=1)
    for c in range(3, 7):  # Historical actual % shares
        cl = get_column_letter(c)
        put_formula(ws_rev, mr, c, f"={cl}{rr}/{cl}${ROW_GEO_TOTAL}", FMT_PCT)
    for j, col_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(col_idx)
        if mix_proj is not None:
            put_input(ws_rev, mr, col_idx, mix_proj[j], FMT_PCT, f"Projected {gname} share of Total Revenue [ASSUMPTION]")
        else:
            put_formula(ws_rev, mr, col_idx, f"=1-SUM({cl}{GEO_MIX_START}:{cl}{GEO_MIX_START+3})", FMT_PCT)

# Section D: Revenue Composition (Product Sales vs Alliance vs Collaboration)
COMP_START = GEO_MIX_START + 6
set_banner(ws_rev, COMP_START, "D. REVENUE TYPE DISAGGREGATION (PRODUCT SALES / ALLIANCE / COLLABORATION, $M)", max_col=11)
# Alliance Revenue: FY23 1428, FY24 2212, FY25 3067, LTM Q3 26 = 3067+2806-2108 = 3765; grows strongly on Enhertu/Tezspire/Datroway
# Collaboration Revenue: FY23 594, FY24 923, FY25 99, LTM Q3 26 = 99+113-93 = 119; conservative $150M/yr run-rate
r_ps = COMP_START + 1
r_al = COMP_START + 2
r_co = COMP_START + 3
r_tot_d = COMP_START + 4
put_label(ws_rev, r_ps, "Product Sales (Direct Net Sales)")
put_label(ws_rev, r_al, "Alliance Revenue (Enhertu, Tezspire, Beyfortus, Datroway)")
put_label(ws_rev, r_co, "Collaboration Revenue (Milestones)")
put_label(ws_rev, r_tot_d, "Total Revenue Check", bold=True, border=BORDER_TOTAL)

for j, (ps, al, co) in enumerate([(43789, 1428, 594), (50938, 2212, 923), (55573, 3067, 99), (58500, 3765, 119)]):
    put_input(ws_rev, r_ps, 3 + j, ps, FMT_CURR_M, "Source: FY2025 Form 20-F Note 2 & Q3 2026 Form 6-K")
    put_input(ws_rev, r_al, 3 + j, al, FMT_CURR_M, "Source: FY2025 Form 20-F Note 2 & Q3 2026 Form 6-K")
    put_input(ws_rev, r_co, 3 + j, co, FMT_CURR_M, "Source: FY2025 Form 20-F Note 2 & Q3 2026 Form 6-K")

# Projected Alliance Revenue % of Total (growing from 6.3% to 9.5% on Enhertu/Datroway/Tezspire) + $150M Collab; Product Sales = Total - Alliance - Collab
al_pcts = [0.063, 0.072, 0.080, 0.088, 0.095]
for j, col_idx in enumerate(PROJ_COLS):
    cl = get_column_letter(col_idx)
    put_formula(ws_rev, r_al, col_idx, f"={cl}${ROW_REV_TOTAL}*{al_pcts[j]:.4f}", FMT_CURR_M)
    put_input(ws_rev, r_co, col_idx, 150, FMT_CURR_M, "Conservative milestone run-rate [ASSUMPTION]")
    put_formula(ws_rev, r_ps, col_idx, f"={cl}${ROW_REV_TOTAL}-{cl}{r_al}-{cl}{r_co}", FMT_CURR_M)

for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_rev, r_tot_d, c, f"=SUM({cl}{r_ps}:{cl}{r_co})", FMT_CURR_M, bold=True, border=BORDER_TOTAL)

set_widths(ws_rev, {"B": 44, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12})


# ===========================================================================
# TAB 2: INCOME STATEMENT (IFRS REPORTED + CORE NON-IFRS RECONCILIATION)
# ===========================================================================
set_sheet_header(
    ws_is,
    "AstraZeneca PLC (AZN) — Consolidated Income Statement (IFRS Reported & Core Non-IFRS)",
    "Historical Audited FY2023A–FY2025A (FY2025 Form 20-F), LTM Q3 2026 (Q3 2026 Form 6-K), and Live-Formula FY2026E–FY2030E ($M)",
    max_col=11,
)
style_col_headers(ws_is, 5, PERIOD_HEADERS, start_col=2)
set_banner(ws_is, 6, "A. REPORTED IFRS INCOME STATEMENT ($M, EXCEPT PER-SHARE DATA)", max_col=11)

# Lock exact Income Statement Row Constants:
IS_REV        = 7
IS_REV_YOY    = 8
IS_COGS       = 9
IS_GP         = 10
IS_GM         = 11
IS_DIST       = 12
IS_RD         = 13
IS_RD_PCT     = 14
IS_SGA        = 15
IS_SGA_PCT    = 16
IS_OTHER_OP   = 17
IS_EBIT       = 18
IS_EBIT_M     = 19
IS_FIN_INC    = 20
IS_FIN_EXP    = 21
IS_JV         = 22
IS_EBT        = 23
IS_TAX        = 24
IS_ETR        = 25
IS_NI         = 26
IS_NCI        = 27
IS_NI_PARENT  = 28
IS_NI_M       = 29
IS_SH_BASIC   = 30
IS_SH_DIL     = 31
IS_EPS_BASIC  = 32
IS_EPS_DIL    = 33

# Memo: D&A, SBC & Reported EBITDA (Rows 35..43)
IS_DA_BANNER  = 35
IS_DEPR_PPE   = 36
IS_DEPR_ROU   = 37
IS_AMORT_INT  = 38
IS_DA_TOT     = 39
IS_EBITDA     = 40
IS_EBITDA_M   = 41
IS_SBC        = 42
IS_DIV_DECL   = 43

# Core (Non-IFRS) Reconciliation (Rows 45..52)
IS_CORE_BAN   = 45
IS_CORE_ADJ_A = 46  # Intangible Amort & Impairments excluded from Core
IS_CORE_ADJ_R = 47  # Restructuring & Other excluded from Core
IS_CORE_EBIT  = 48
IS_CORE_EBITM = 49
IS_CORE_NI    = 50
IS_CORE_EPS   = 51
IS_CORE_YOY   = 52

# Populate Labels
labels_is = [
    (IS_REV,       "Total Revenue", True, False, 0, None, None),
    (IS_REV_YOY,   "Revenue YoY Growth (%)", False, True, 1, None, None),
    (IS_COGS,      "Cost of Sales", False, False, 0, None, None),
    (IS_GP,        "Gross Profit (IFRS)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (IS_GM,        "Gross Margin (%)", False, True, 1, None, None),
    (IS_DIST,      "Distribution Expense", False, False, 0, None, None),
    (IS_RD,        "Research & Development (R&D) Expense", False, False, 0, None, None),
    (IS_RD_PCT,    "R&D % of Revenue", False, True, 1, None, None),
    (IS_SGA,       "Selling, General & Administrative (SG&A) Expense", False, False, 0, None, None),
    (IS_SGA_PCT,   "SG&A % of Revenue", False, True, 1, None, None),
    (IS_OTHER_OP,  "Other Operating Income / (Expense)", False, False, 0, None, None),
    (IS_EBIT,      "Reported Operating Profit (IFRS EBIT)", True, False, 0, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
    (IS_EBIT_M,    "Reported Operating Margin (%)", False, True, 1, None, None),
    (IS_FIN_INC,   "Finance Income", False, False, 0, None, None),
    (IS_FIN_EXP,   "Finance Expense", False, False, 0, None, None),
    (IS_JV,        "Share of Profit / (Loss) in JVs & Associates", False, False, 0, None, None),
    (IS_EBT,       "Profit Before Tax (EBT)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (IS_TAX,       "Income Tax Expense", False, False, 0, None, None),
    (IS_ETR,       "Effective Tax Rate (%)", False, True, 1, None, None),
    (IS_NI,        "Profit for the Period (Consolidated Net Income)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (IS_NCI,       "Less: Non-Controlling Interests", False, False, 1, None, None),
    (IS_NI_PARENT, "Net Income Attributable to Parent Shareholders", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (IS_NI_M,      "Net Profit Margin (%)", False, True, 1, None, None),
    (IS_SH_BASIC,  "Weighted Average Basic Ordinary Shares (M)", False, False, 0, None, None),
    (IS_SH_DIL,    "Weighted Average Diluted Ordinary Shares (M)", False, False, 0, None, None),
    (IS_EPS_BASIC, "Reported Basic EPS ($ / Ordinary Share)", False, False, 0, None, None),
    (IS_EPS_DIL,   "Reported Diluted EPS ($ / Ordinary Share)", True, False, 0, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
]
for r, txt, b, it, ind, fl, bd in labels_is:
    put_label(ws_is, r, txt, bold=b, italic=it, indent=ind, fill=fl, border=bd)

# Historical IS Inputs (Cols C=FY23A, D=FY24A, E=FY25A, F=LTM Q3 26)
# Note: Expenses entered as negative numbers in IFRS presentation so EBIT = GP + Dist + RD + SGA + OtherOp
hist_is = {
    IS_COGS:     [-8268, -10207, -10633, -11265],
    IS_DIST:     [ -539,   -555,   -579,   -590],
    IS_RD:       [-10935, -13583, -14232, -15301],
    IS_SGA:      [-19216, -19977, -19933, -21171],
    IS_OTHER_OP: [ 1340,    252,    381,    718],
    IS_FIN_INC:  [  344,    458,    360,    352],
    IS_FIN_EXP:  [-1626,  -1742,  -1694,  -1786],
    IS_JV:       [  -12,    -28,     -7,    -41],
    IS_TAX:      [ -938,  -1650,  -2169,  -2266],
    IS_NCI:      [   -6,     -6,     -8,     -4],
    IS_SH_BASIC: [1549.0, 1550.0, 1550.0, 1550.0],
    IS_SH_DIL:   [1562.0, 1563.0, 1562.0, 1561.0],
}

# Link Revenue from Revenue Model (Green links across ALL cols C..K)
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_REV, c, f"='Revenue Model'!{cl}{ROW_REV_TOTAL}", FMT_CURR_M, bold=True, is_link=True)
    if c == 3:
        ws_is.cell(row=IS_REV_YOY, column=c, value="—").alignment = ALIGN_CENTER
    elif c == 6:
        put_formula(ws_is, IS_REV_YOY, c, f"={cl}{IS_REV}/E{IS_REV}-1", FMT_PCT)
    elif c == 7:
        put_formula(ws_is, IS_REV_YOY, c, f"={cl}{IS_REV}/E{IS_REV}-1", FMT_PCT)
    else:
        prev = get_column_letter(c - 1)
        put_formula(ws_is, IS_REV_YOY, c, f"={cl}{IS_REV}/{prev}{IS_REV}-1", FMT_PCT)

# Fill historical IS inputs (Cols C..F)
for r, vals in hist_is.items():
    fmt = FMT_SHARES if r in (IS_SH_BASIC, IS_SH_DIL) else FMT_CURR_M
    for j, v in enumerate(vals):
        put_input(ws_is, r, 3 + j, v, fmt, "Source: FY2025 Form 20-F (filed 2026-02-24) & Q3 2026 Form 6-K (filed 2026-10-30)")

# Projections FY26E..FY30E (Cols G..K) driven live by Scenarios Active Case + Balance Sheet beginning debt/cash!
# (Balance Sheet row references: BS_CASH=7, BS_ST_DEBT=19, BS_LT_DEBT=24 -> let's lock BS row numbers right here!)
BS_CASH_ROW    = 7
BS_ST_DEBT_ROW = 19
BS_LT_DEBT_ROW = 25

for j, c in enumerate(PROJ_COLS):
    cl = get_column_letter(c)
    sc_col = get_column_letter(3 + j)  # C..G on Scenarios
    prev_bs_col = "E" if j == 0 else get_column_letter(c - 1)  # FY25A for FY26E, then prior FY

    # COGS = -Rev * (1 - Gross Margin driver)
    put_formula(ws_is, IS_COGS, c, f"=-{cl}{IS_REV}*(1-Scenarios!{sc_col}{SC_ACT_ROW[6]})", FMT_CURR_M)
    # Distribution = -1.0% of Revenue (consistent with 1.0% historical FY23-FY25)
    put_formula(ws_is, IS_DIST, c, f"=-{cl}{IS_REV}*0.010", FMT_CURR_M)
    # R&D = -Rev * Active R&D %
    put_formula(ws_is, IS_RD, c, f"=-{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_ROW[7]}", FMT_CURR_M)
    # SG&A = -Rev * Active SG&A %
    put_formula(ws_is, IS_SGA, c, f"=-{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_ROW[8]}", FMT_CURR_M)
    # Other Operating Income: $400M/yr conservative partner milestones/royalties [ASSUMPTION]
    put_input(ws_is, IS_OTHER_OP, c, 400, FMT_CURR_M, "Conservative recurring partner milestones & other operating income [ASSUMPTION]")
    # Finance Income: 3.5% on beginning Cash (no circularity!)
    put_formula(ws_is, IS_FIN_INC, c, f"='Balance Sheet'!{prev_bs_col}{BS_CASH_ROW}*0.035", FMT_CURR_M, is_link=True)
    # Finance Expense: 4.8% blended coupon on beginning Gross Borrowings + $85M lease/contingent unwind (no circularity!)
    put_formula(ws_is, IS_FIN_EXP, c, f"=-('Balance Sheet'!{prev_bs_col}{BS_ST_DEBT_ROW}+'Balance Sheet'!{prev_bs_col}{BS_LT_DEBT_ROW})*0.048-120", FMT_CURR_M, is_link=True)
    # JVs & Associates
    put_input(ws_is, IS_JV, c, -20, FMT_CURR_M, "Minor JV/associate losses [ASSUMPTION]")
    # Tax = -MAX(0, EBT) * Active Tax Rate
    put_formula(ws_is, IS_TAX, c, f"=-MAX(0,{cl}{IS_EBT})*Scenarios!{sc_col}{SC_ACT_ROW[11]}", FMT_CURR_M)
    # NCI
    put_input(ws_is, IS_NCI, c, -10, FMT_CURR_M, "Minority interest share [ASSUMPTION]")
    # Shares (EBT purchases offset SBC dilution -> flat share count ~1,551.1M basic / 1,561.1M diluted)
    put_input(ws_is, IS_SH_BASIC, c, 1551.1, FMT_SHARES, "Flat basic share count; EBT share purchases offset SBC grants [ASSUMPTION]")
    put_input(ws_is, IS_SH_DIL, c, 1561.1, FMT_SHARES, "Flat diluted share count (1,551.1M basic + 10.0M dilutive PSP/RSU awards) [ASSUMPTION]")

# Live Subtotal & Margin Formulas across ALL columns C..K
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_GP, c, f"={cl}{IS_REV}+{cl}{IS_COGS}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_GM, c, f"={cl}{IS_GP}/{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_is, IS_RD_PCT, c, f"=-{cl}{IS_RD}/{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_is, IS_SGA_PCT, c, f"=-{cl}{IS_SGA}/{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_is, IS_EBIT, c, f"={cl}{IS_GP}+{cl}{IS_DIST}+{cl}{IS_RD}+{cl}{IS_SGA}+{cl}{IS_OTHER_OP}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_EBIT_M, c, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_is, IS_EBT, c, f"={cl}{IS_EBIT}+{cl}{IS_FIN_INC}+{cl}{IS_FIN_EXP}+{cl}{IS_JV}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_ETR, c, f"=-{cl}{IS_TAX}/{cl}{IS_EBT}", FMT_PCT)
    put_formula(ws_is, IS_NI, c, f"={cl}{IS_EBT}+{cl}{IS_TAX}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_NI_PARENT, c, f"={cl}{IS_NI}+{cl}{IS_NCI}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_is, IS_NI_M, c, f"={cl}{IS_NI_PARENT}/{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_is, IS_EPS_BASIC, c, f"={cl}{IS_NI_PARENT}/{cl}{IS_SH_BASIC}", FMT_PRICE)
    put_formula(ws_is, IS_EPS_DIL, c, f"={cl}{IS_NI_PARENT}/{cl}{IS_SH_DIL}", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)

# Section B: D&A Breakdown, Reported EBITDA & SBC Memo (Embedded in IFRS COGS/R&D/SG&A)
set_banner(ws_is, IS_DA_BANNER, "B. DEPRECIATION, AMORTIZATION, EBITDA & STOCK-BASED COMPENSATION MEMO ($M)", max_col=11)
put_label(ws_is, IS_DEPR_PPE, "Depreciation & Impairment of PP&E (Embedded in COGS/OpEx)")
put_label(ws_is, IS_DEPR_ROU, "Depreciation of Right-of-Use Lease Assets (IFRS 16)")
put_label(ws_is, IS_AMORT_INT, "Amortization & Impairment of Intangible Assets (Alexion & Pipeline)")
put_label(ws_is, IS_DA_TOT, "Total D&A & Impairment (ties to Cash Flow Statement)", bold=True, border=BORDER_SUBTOTAL)
put_label(ws_is, IS_EBITDA, "Reported EBITDA (IFRS EBIT + Total D&A & Impairment)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_label(ws_is, IS_EBITDA_M, "Reported EBITDA Margin (%)", italic=True, indent=1)
put_label(ws_is, IS_SBC, "Stock-Based Compensation Expense (Retained as Real Expense in EBIT)")
put_label(ws_is, IS_DIV_DECL, "Dividends Paid to Parent Shareholders ($M)")

# Historical D&A, SBC, Dividends (Cols C..F: FY23A, FY24A, FY25A, LTM Q3 26)
# FY25 Note 3: PP&E Depr+Imp = 879+13=892; ROU Depr = 404; Intang Amort+Imp = 4207+230=4437 -> Sum = 5733!
# FY24 Note 3: PP&E Depr+Imp = 799+42=841; ROU Depr+Imp = 343+7=350; Intang Amort+Imp = 3923+1574=5497 -> Sum = 6688!
# FY23 Note 3: PP&E Depr+Imp = 733+8=741; ROU Depr+Imp = 275+14=289; Intang Amort+Imp = 3926+434=4360 -> Sum = 5390 (CF reports 5387 -> Intang 4357)!
# LTM Q3 26 CF total = 6411 -> PP&E ~980, ROU ~440, Intang ~4991!
for j, (ppe_d, rou_d, int_a, sbc_v, div_v) in enumerate([
    (741, 289, 4357, 579, 4481),
    (841, 350, 5497, 660, 4629),
    (892, 404, 4437, 719, 4971),
    (980, 440, 4991, 760, 4958),
]):
    put_input(ws_is, IS_DEPR_PPE, 3 + j, ppe_d, FMT_CURR_M, "Source: FY2025 Form 20-F Note 3 / Q3 2026 6-K")
    put_input(ws_is, IS_DEPR_ROU, 3 + j, rou_d, FMT_CURR_M, "Source: FY2025 Form 20-F Note 3 / Q3 2026 6-K")
    put_input(ws_is, IS_AMORT_INT, 3 + j, int_a, FMT_CURR_M, "Source: FY2025 Form 20-F Note 3 / Q3 2026 6-K")
    put_input(ws_is, IS_SBC, 3 + j, sbc_v, FMT_CURR_M, "Source: FY2025 Form 20-F Note 29 (retained as real economic expense)")
    put_input(ws_is, IS_DIV_DECL, 3 + j, div_v, FMT_CURR_M, "Source: Consolidated Statement of Cash Flows")

# Projected D&A, SBC, Dividends (FY26E..FY30E)
# PP&E Depr ~1.8%->2.2% of Rev as $50B US capex comes online; ROU Depr ~0.7% of Rev; Intang Amort ~7.3%->5.9% of Rev (gradual Alexion roll-off)
ppe_d_pcts = [0.017, 0.019, 0.020, 0.021, 0.022]
rou_d_pcts = [0.007, 0.007, 0.007, 0.007, 0.007]
int_a_pcts = [0.074, 0.069, 0.065, 0.062, 0.059]
sbc_pcts   = [0.012, 0.012, 0.012, 0.012, 0.012]
div_projs  = [5120, 5325, 5540, 5760, 5990]  # ~4% annual progressive dividend growth

for j, c in enumerate(PROJ_COLS):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_DEPR_PPE, c, f"={cl}{IS_REV}*{ppe_d_pcts[j]:.4f}", FMT_CURR_M)
    put_formula(ws_is, IS_DEPR_ROU, c, f"={cl}{IS_REV}*{rou_d_pcts[j]:.4f}", FMT_CURR_M)
    put_formula(ws_is, IS_AMORT_INT, c, f"={cl}{IS_REV}*{int_a_pcts[j]:.4f}", FMT_CURR_M)
    put_formula(ws_is, IS_SBC, c, f"={cl}{IS_REV}*{sbc_pcts[j]:.4f}", FMT_CURR_M)
    put_input(ws_is, IS_DIV_DECL, c, div_projs[j], FMT_CURR_M, "Progressive ~4% annual dividend growth [ASSUMPTION]")

for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_DA_TOT, c, f"=SUM({cl}{IS_DEPR_PPE}:{cl}{IS_AMORT_INT})", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_EBITDA, c, f"={cl}{IS_EBIT}+{cl}{IS_DA_TOT}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_is, IS_EBITDA_M, c, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT)

# Section C: Explicit IFRS Reported to Core (Non-IFRS) Reconciliation (Rows 45..52)
set_banner(ws_is, IS_CORE_BAN, "C. EXPLICIT IFRS REPORTED TO CORE (NON-IFRS) RECONCILIATION ($M)", max_col=11)
put_label(ws_is, IS_CORE_ADJ_A, "Add-Back: Intangible Asset Amortization & Impairments (Non-IT)")
put_label(ws_is, IS_CORE_ADJ_R, "Add-Back: Restructuring, Legal & Acquisition-Related Other Items")
put_label(ws_is, IS_CORE_EBIT,  "Core Operating Profit (Non-IFRS)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_label(ws_is, IS_CORE_EBITM, "Core Operating Margin (%)", italic=True, indent=1)
put_label(ws_is, IS_CORE_NI,    "Core Net Income Attributable to Parent (Non-IFRS)", bold=True, border=BORDER_SUBTOTAL)
put_label(ws_is, IS_CORE_EPS,   "Core Diluted EPS ($ / Ordinary Share, Non-IFRS)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_label(ws_is, IS_CORE_YOY,   "Core Diluted EPS YoY Growth (%)", italic=True, indent=1)

# Historical Core adjustments (FY23A, FY24A, FY25A, LTM Q3 26)
# FY25 Reported OP 13,743 + Intang 4,327 + Restr/Other 408 = 18,478 Core OP! (Ex15.1 p.56)
# FY24 Reported OP 10,003 + Intang 5,408 + Restr/Other 1,517 = 16,928 Core OP! (Ex15.1 p.56)
# FY23 Reported OP 8,193 + Intang 4,260 + Restr/Other 2,125 = 14,578 Core OP!
# LTM Q3 26 Reported OP 14,775 + Intang 4,880 + Restr/Other 833 = 20,488 Core OP!
for j, (adj_a, adj_r) in enumerate([(4260, 2125), (5408, 1517), (4327, 408), (4880, 833)]):
    put_input(ws_is, IS_CORE_ADJ_A, 3 + j, adj_a, FMT_CURR_M, "Source: FY2025 Form 20-F p.56 & Q3 2026 Form 6-K Table 10")
    put_input(ws_is, IS_CORE_ADJ_R, 3 + j, adj_r, FMT_CURR_M, "Source: FY2025 Form 20-F p.56 & Q3 2026 Form 6-K Table 10")

for j, c in enumerate(PROJ_COLS):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_CORE_ADJ_A, c, f"={cl}{IS_AMORT_INT}*0.97", FMT_CURR_M)  # ~97% of intang amort is non-IT acquired intangibles
    put_input(ws_is, IS_CORE_ADJ_R, c, [700, 600, 500, 450, 400][j], FMT_CURR_M, "Declining restructuring/acquisition charges [ASSUMPTION]")

for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_is, IS_CORE_EBIT, c, f"={cl}{IS_EBIT}+{cl}{IS_CORE_ADJ_A}+{cl}{IS_CORE_ADJ_R}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_CORE_EBITM, c, f"={cl}{IS_CORE_EBIT}/{cl}{IS_REV}", FMT_PCT)
    # Core Net Income = Reported Parent NI + (Core OP - Reported OP) * (1 - Effective Tax Rate) + ~150M non-core finance unwind
    put_formula(ws_is, IS_CORE_NI, c, f"={cl}{IS_NI_PARENT}+({cl}{IS_CORE_ADJ_A}+{cl}{IS_CORE_ADJ_R})*(1-{cl}{IS_ETR})+120", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
    put_formula(ws_is, IS_CORE_EPS, c, f"={cl}{IS_CORE_NI}/{cl}{IS_SH_DIL}", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    if c == 3:
        ws_is.cell(row=IS_CORE_YOY, column=c, value="—").alignment = ALIGN_CENTER
    elif c in (6, 7):
        put_formula(ws_is, IS_CORE_YOY, c, f"={cl}{IS_CORE_EPS}/E{IS_CORE_EPS}-1", FMT_PCT)
    else:
        prev = get_column_letter(c - 1)
        put_formula(ws_is, IS_CORE_YOY, c, f"={cl}{IS_CORE_EPS}/{prev}{IS_CORE_EPS}-1", FMT_PCT)

set_widths(ws_is, {"B": 48, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12})


# ===========================================================================
# TAB 4: BALANCE SHEET (Lock exact rows before wiring CF Statement!)
# ===========================================================================
set_sheet_header(
    ws_bs,
    "AstraZeneca PLC (AZN) — Consolidated Balance Sheet (IFRS)",
    "Audited FY2023A–FY2025A (FY2025 Form 20-F), Q3 2026A (30 Sep 2026 Form 6-K), and Integrated Live-Formula FY2026E–FY2030E ($M)",
    max_col=11,
)
style_col_headers(ws_bs, 5, BS_HEADERS, start_col=2)
set_banner(ws_bs, 6, "A. ASSETS ($M)", max_col=11)

# Exact Balance Sheet Row Constants
BS_CASH        = 7
BS_AR          = 8
BS_INV         = 9
BS_OTHER_CA    = 10
BS_TOT_CA      = 11
BS_PPE         = 12
BS_ROU         = 13
BS_GOODWILL    = 14
BS_INTANG      = 15
BS_OTHER_NCA   = 16  # incl. Non-Current Equity Investments ($2,676M Q3 26), Associates/JVs ($268M), DTA, Derivatives, Tax Rec
BS_TOT_NCA     = 17
BS_TOT_ASSETS  = 18

BS_ST_DEBT     = 19  # Current Interest-Bearing Loans & Borrowings
BS_ST_LEASE    = 20  # Current Lease Liabilities
BS_AP          = 21  # Trade & Other Current Payables
BS_OTHER_CL    = 22  # Current Provisions, Tax Payable, Derivatives
BS_TOT_CL      = 23
BS_LT_DEBT     = 25  # Non-Current Interest-Bearing Loans & Borrowings (row 24 banner)
BS_LT_LEASE    = 26  # Non-Current Lease Liabilities
BS_DTL         = 27  # Deferred Tax Liabilities
BS_OTHER_NCL   = 28  # Retirement Obligations, NC Provisions, Other NC Payables, Tax Payable
BS_TOT_NCL     = 29
BS_TOT_LIAB    = 30

BS_EQ_BANNER   = 31
BS_SH_CAP      = 32  # Share Capital + Share Premium + Capital/Merger/Other Reserves
BS_RET_EARN    = 33  # Retained Earnings
BS_EQ_PARENT   = 34  # Equity Attributable to Owners of Parent
BS_NCI         = 35  # Non-Controlling Interests
BS_TOT_EQ      = 36
BS_TOT_LE      = 37
BS_CHECK       = 38  # MANDATORY BALANCE CHECK = 0.00 EVERY PERIOD!

# Memo / Working Capital & Valuation Bridge Items (Rows 40..48)
BS_MEMO_BAN    = 40
BS_DSO         = 41
BS_DIO         = 42
BS_DPO         = 43
BS_GROSS_DEBT  = 44  # ST + LT Debt + ST + LT Leases
BS_NET_DEBT    = 45
BS_EQ_INV_MEMO = 46  # Non-Current Equity Investments + Associates/JVs (for DCF Equity Bridge!)
BS_ST_INV_MEMO = 47  # Current Other Investments (Short-Term Marketable Securities for DCF Bridge!)

bs_labels = [
    (BS_CASH,       "Cash & Cash Equivalents", False, False, 1, None, None),
    (BS_AR,         "Trade & Other Receivables", False, False, 1, None, None),
    (BS_INV,        "Inventories", False, False, 1, None, None),
    (BS_OTHER_CA,   "Other Current Assets (ST Investments, Tax Rec, Derivatives)", False, False, 1, None, None),
    (BS_TOT_CA,     "Total Current Assets", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_PPE,        "Property, Plant & Equipment (Net)", False, False, 1, None, None),
    (BS_ROU,        "Right-of-Use Lease Assets (IFRS 16)", False, False, 1, None, None),
    (BS_GOODWILL,   "Goodwill", False, False, 1, None, None),
    (BS_INTANG,     "Intangible Assets (Net)", False, False, 1, None, None),
    (BS_OTHER_NCA,  "Other Non-Current Assets (DTA, Equity Inv, JVs, Other)", False, False, 1, None, None),
    (BS_TOT_NCA,    "Total Non-Current Assets", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_TOT_ASSETS, "TOTAL ASSETS", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (BS_ST_DEBT,    "Current Interest-Bearing Loans & Borrowings", False, False, 1, None, None),
    (BS_ST_LEASE,   "Current Lease Liabilities (IFRS 16)", False, False, 1, None, None),
    (BS_AP,         "Trade & Other Current Payables", False, False, 1, None, None),
    (BS_OTHER_CL,   "Other Current Liabilities (Provisions, Tax Payable, Deriv.)", False, False, 1, None, None),
    (BS_TOT_CL,     "Total Current Liabilities", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_LT_DEBT,    "Non-Current Interest-Bearing Loans & Borrowings", False, False, 1, None, None),
    (BS_LT_LEASE,   "Non-Current Lease Liabilities (IFRS 16)", False, False, 1, None, None),
    (BS_DTL,        "Deferred Tax Liabilities", False, False, 1, None, None),
    (BS_OTHER_NCL,  "Other Non-Current Liabilities (Pensions, Provisions, Payables)", False, False, 1, None, None),
    (BS_TOT_NCL,    "Total Non-Current Liabilities", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_TOT_LIAB,   "TOTAL LIABILITIES", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_SH_CAP,     "Share Capital, Share Premium & Other Reserves", False, False, 1, None, None),
    (BS_RET_EARN,   "Retained Earnings", False, False, 1, None, None),
    (BS_EQ_PARENT,  "Equity Attributable to Owners of Parent", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_NCI,        "Non-Controlling Interests", False, False, 1, None, None),
    (BS_TOT_EQ,     "TOTAL EQUITY", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (BS_TOT_LE,     "TOTAL LIABILITIES & EQUITY", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (BS_CHECK,      "BALANCE SHEET CHECK (Assets - Liab - Equity = 0)", True, False, 0, HIGHLIGHT_FILL, BORDER_BOX),
]
set_banner(ws_bs, 24, "B. NON-CURRENT LIABILITIES ($M)", max_col=11)
set_banner(ws_bs, BS_EQ_BANNER, "C. SHAREHOLDERS' EQUITY ($M)", max_col=11)
for r, txt, b, it, ind, fl, bd in bs_labels:
    put_label(ws_bs, r, txt, bold=b, italic=it, indent=ind, fill=fl, border=bd)

# Historical Audited Balance Sheet Data [FY23A, FY24A, FY25A, Q3 2026A (30 Sep 2026)]
bs_hist = {
    BS_CASH:      [ 5840,  5488,  5711,  7936],
    BS_AR:        [12126, 12972, 15177, 14736],
    BS_INV:       [ 5424,  5288,  6557,  6883],
    BS_OTHER_CA:  [ 1664,  2079,  1278,  1893],  # FY25: 30+90+1158=1278; Q3 26: 230+20+1643=1893
    BS_PPE:       [ 9402, 10252, 12962, 14064],
    BS_ROU:       [ 1100,  1395,  1741,  2714],
    BS_GOODWILL:  [20048, 21025, 21242, 21157],
    BS_INTANG:    [38089, 37177, 37846, 38146],
    BS_OTHER_NCA: [ 7426,  8359, 11560, 12393],  # FY25: 302+2223+498+1327+1391+5819=11560; Q3 26: 268+2676+306+1426+1062+6655=12393
    BS_ST_DEBT:   [ 5129,  2337,  3104,  4949],
    BS_ST_LEASE:  [  271,   339,   382,   445],
    BS_AP:        [22374, 22465, 25280, 23572],
    BS_OTHER_CL:  [ 2768,  2725,  1851,  2301],  # FY25: 81+686+1084=1851; Q3 26: 26+654+1621=2301
    BS_LT_DEBT:   [22365, 26506, 24715, 26465],
    BS_LT_LEASE:  [  857,  1113,  1421,  2332],
    BS_DTL:       [ 2844,  3305,  3500,  3617],
    BS_OTHER_NCL: [ 5345,  4374,  5102,  4427],  # FY25: 1105+918+700+2379=5102; Q3 26: 108+780+988+293+2258=4427
    BS_SH_CAP:    [37641, 37626, 37695, 37659],  # Share cap + Share prem + Other reserves
    BS_RET_EARN:  [ 1502,  3160, 10972, 14069],
    BS_NCI:       [   23,    85,    52,    86],
}
for r, vals in bs_hist.items():
    for j, v in enumerate(vals):
        put_input(ws_bs, r, 3 + j, v, FMT_CURR_M, "Source: FY2025 Form 20-F & Q3 2026 Form 6-K Table 57 (30 Sep 2026)")

# Memo section on Balance Sheet (Working Capital Days + Debt/Valuation Bridge Memo)
set_banner(ws_bs, BS_MEMO_BAN, "D. WORKING CAPITAL METRICS & VALUATION BRIDGE MEMO ($M)", max_col=11)
put_label(ws_bs, BS_DSO, "Days Sales Outstanding (DSO, Days)")
put_label(ws_bs, BS_DIO, "Days Inventory Outstanding (DIO, Days)")
put_label(ws_bs, BS_DPO, "Days Payable & Accrued Outstanding (DPO on COGS+OpEx, Days)")
put_label(ws_bs, BS_GROSS_DEBT, "Total Gross Debt (Interest-Bearing Loans + IFRS 16 Leases)", bold=True, border=BORDER_SUBTOTAL)
put_label(ws_bs, BS_NET_DEBT, "Net Debt (Gross Debt incl. Leases - Cash)", bold=True, fill=ZEBRA_FILL)
put_label(ws_bs, BS_EQ_INV_MEMO, "Memo: Non-Current Equity Investments & Associates/JVs (DCF Bridge)")
put_label(ws_bs, BS_ST_INV_MEMO, "Memo: Current Marketable Securities / Other ST Inv. (DCF Bridge)")

# Historical Non-Current Equity Investments + JVs & ST Investments (FY23..Q3 26)
for j, (eq_inv, st_inv) in enumerate([(1677, 130), (1900, 166), (2525, 30), (2944, 230)]):
    put_input(ws_bs, BS_EQ_INV_MEMO, 3 + j, eq_inv, FMT_CURR_M, "Source: FY2025 20-F & Q3 2026 6-K (Other NC Investments + Associates/JVs)")
    put_input(ws_bs, BS_ST_INV_MEMO, 3 + j, st_inv, FMT_CURR_M, "Source: FY2025 20-F & Q3 2026 6-K (Current Other Investments)")

# Working capital historical days formulas (Cols C..F) & projected driver inputs (Cols G..K)
for c in range(3, 7):
    cl = get_column_letter(c)
    put_formula(ws_bs, BS_DSO, c, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_REV}*365", FMT_DEC2)
    put_formula(ws_bs, BS_DIO, c, f"={cl}{BS_INV}/(-'Income Statement'!{cl}{IS_COGS})*365", FMT_DEC2)
    put_formula(ws_bs, BS_DPO, c, f"={cl}{BS_AP}/(-'Income Statement'!{cl}{IS_COGS}-'Income Statement'!{cl}{IS_RD}-'Income Statement'!{cl}{IS_SGA})*365", FMT_DEC2)

for j, c in enumerate(PROJ_COLS):
    put_input(ws_bs, BS_DSO, c, [90.0, 89.0, 88.0, 87.0, 86.0][j], FMT_DEC2, "Projected DSO improving gradually from 94d FY25A [ASSUMPTION]")
    put_input(ws_bs, BS_DIO, c, [215.0, 210.0, 205.0, 200.0, 195.0][j], FMT_DEC2, "Projected DIO normalizing post-launch inventory build [ASSUMPTION]")
    put_input(ws_bs, BS_DPO, c, [202.0, 200.0, 198.0, 196.0, 195.0][j], FMT_DEC2, "Projected Payables/Accrued rebate days on COGS+OpEx [ASSUMPTION]")
    put_formula(ws_bs, BS_EQ_INV_MEMO, c, "=F46", FMT_CURR_M)
    put_formula(ws_bs, BS_ST_INV_MEMO, c, "=F47", FMT_CURR_M)

# Lock Cash Flow Statement Row Constants (so BS can link Ending Cash, PP&E CapEx, Intangible CapEx, Debt & EBT directly!)
CF_NI         = 7
CF_DA         = 8
CF_SBC        = 9
CF_D_AR       = 10
CF_D_INV      = 11
CF_D_AP       = 12
CF_OTHER_OP   = 13
CF_CFO        = 14
CF_CAPEX_PPE  = 16
CF_CAPEX_INT  = 17
CF_ACQ_OTHER  = 18
CF_CFI        = 19
CF_DEBT_ISS   = 21
CF_DEBT_REP   = 22
CF_DIV        = 23
CF_EBT_SH     = 24
CF_LEASE_REP  = 25
CF_OTHER_FIN  = 26
CF_CFF        = 27
CF_NET_CHG    = 28
CF_BEG_CASH   = 29
CF_END_CASH   = 30
CF_FCF_TRAD   = 33
CF_FCF_TRAD_M = 34
CF_FCF_ECON   = 35
CF_FCF_ECON_M = 36

# Projected Balance Sheet Roll-Forwards (FY26E..FY30E -> Cols G..K; FY26E rolls cleanly from FY25A Col E!)
for j, c in enumerate(PROJ_COLS):
    cl = get_column_letter(c)
    prev = "E" if j == 0 else get_column_letter(c - 1)
    # Cash = Cash Flow Statement Ending Cash
    put_formula(ws_bs, BS_CASH, c, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_CURR_M, is_link=True)
    # AR = Rev * DSO / 365
    put_formula(ws_bs, BS_AR, c, f"='Income Statement'!{cl}{IS_REV}*{cl}{BS_DSO}/365", FMT_CURR_M, is_link=True)
    # Inv = -COGS * DIO / 365
    put_formula(ws_bs, BS_INV, c, f"=(-'Income Statement'!{cl}{IS_COGS})*{cl}{BS_DIO}/365", FMT_CURR_M, is_link=True)
    # Other Current Assets flat from prior full year
    put_formula(ws_bs, BS_OTHER_CA, c, f"={prev}{BS_OTHER_CA}", FMT_CURR_M)
    # Net PP&E = Prior PP&E - CF_CAPEX_PPE (negative in CF) - IS_DEPR_PPE
    put_formula(ws_bs, BS_PPE, c, f"={prev}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX_PPE}-'Income Statement'!{cl}{IS_DEPR_PPE}", FMT_CURR_M, is_link=True)
    # ROU Assets flat (new leases match ROU depreciation)
    put_formula(ws_bs, BS_ROU, c, f"={prev}{BS_ROU}", FMT_CURR_M)
    # Goodwill flat (no unannounced M&A modeled)
    put_formula(ws_bs, BS_GOODWILL, c, f"={prev}{BS_GOODWILL}", FMT_CURR_M)
    # Net Intangibles = Prior Intangibles - CF_CAPEX_INT (negative in CF) - IS_AMORT_INT
    put_formula(ws_bs, BS_INTANG, c, f"={prev}{BS_INTANG}-'Cash Flow Statement'!{cl}{CF_CAPEX_INT}-'Income Statement'!{cl}{IS_AMORT_INT}", FMT_CURR_M, is_link=True)
    # Other Non-Current Assets flat
    put_formula(ws_bs, BS_OTHER_NCA, c, f"={prev}{BS_OTHER_NCA}", FMT_CURR_M)
    # ST Debt held at $3,000M commercial paper / current maturities; LT Debt rolls via Net Debt Issuance/Repayment
    put_formula(ws_bs, BS_ST_DEBT, c, f"={prev}{BS_ST_DEBT}", FMT_CURR_M)
    put_formula(ws_bs, BS_ST_LEASE, c, f"={prev}{BS_ST_LEASE}", FMT_CURR_M)
    # AP = (COGS + R&D + SG&A) * DPO / 365
    put_formula(ws_bs, BS_AP, c, f"=(-'Income Statement'!{cl}{IS_COGS}-'Income Statement'!{cl}{IS_RD}-'Income Statement'!{cl}{IS_SGA})*{cl}{BS_DPO}/365", FMT_CURR_M, is_link=True)
    put_formula(ws_bs, BS_OTHER_CL, c, f"={prev}{BS_OTHER_CL}", FMT_CURR_M)
    # LT Debt = Prior LT Debt + CF Debt Iss + CF Debt Rep (Debt Rep is negative in CF)
    put_formula(ws_bs, BS_LT_DEBT, c, f"={prev}{BS_LT_DEBT}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}", FMT_CURR_M, is_link=True)
    put_formula(ws_bs, BS_LT_LEASE, c, f"={prev}{BS_LT_LEASE}", FMT_CURR_M)
    put_formula(ws_bs, BS_DTL, c, f"={prev}{BS_DTL}", FMT_CURR_M)
    put_formula(ws_bs, BS_OTHER_NCL, c, f"={prev}{BS_OTHER_NCL}", FMT_CURR_M)
    # Share Capital & Reserves = Prior + SBC + EBT Share Purchases (negative in CF)
    put_formula(ws_bs, BS_SH_CAP, c, f"={prev}{BS_SH_CAP}+'Income Statement'!{cl}{IS_SBC}+'Cash Flow Statement'!{cl}{CF_EBT_SH}", FMT_CURR_M, is_link=True)
    # Retained Earnings = Prior + Net Income to Parent + Dividends Paid (negative in CF)
    put_formula(ws_bs, BS_RET_EARN, c, f"={prev}{BS_RET_EARN}+'Income Statement'!{cl}{IS_NI_PARENT}+'Cash Flow Statement'!{cl}{CF_DIV}", FMT_CURR_M, is_link=True)
    # NCI = Prior - IS_NCI (IS_NCI is negative expense on IS, so -IS_NCI increases NCI!)
    put_formula(ws_bs, BS_NCI, c, f"={prev}{BS_NCI}-'Income Statement'!{cl}{IS_NCI}", FMT_CURR_M, is_link=True)

# Balance Sheet Totals & Balance Check across ALL columns C..K
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_bs, BS_TOT_CA, c, f"=SUM({cl}{BS_CASH}:{cl}{BS_OTHER_CA})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_NCA, c, f"=SUM({cl}{BS_PPE}:{cl}{BS_OTHER_NCA})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_ASSETS, c, f"={cl}{BS_TOT_CA}+{cl}{BS_TOT_NCA}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_bs, BS_TOT_CL, c, f"=SUM({cl}{BS_ST_DEBT}:{cl}{BS_OTHER_CL})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_NCL, c, f"=SUM({cl}{BS_LT_DEBT}:{cl}{BS_OTHER_NCL})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_LIAB, c, f"={cl}{BS_TOT_CL}+{cl}{BS_TOT_NCL}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_EQ_PARENT, c, f"={cl}{BS_SH_CAP}+{cl}{BS_RET_EARN}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_EQ, c, f"={cl}{BS_EQ_PARENT}+{cl}{BS_NCI}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_TOT_LE, c, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_bs, BS_CHECK, c, f"={cl}{BS_TOT_ASSETS}-{cl}{BS_TOT_LE}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
    put_formula(ws_bs, BS_GROSS_DEBT, c, f"={cl}{BS_ST_DEBT}+{cl}{BS_LT_DEBT}+{cl}{BS_ST_LEASE}+{cl}{BS_LT_LEASE}", FMT_CURR_M, bold=True, border=BORDER_SUBTOTAL)
    put_formula(ws_bs, BS_NET_DEBT, c, f"={cl}{BS_GROSS_DEBT}-{cl}{BS_CASH}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL)

set_widths(ws_bs, {"B": 52, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12})


# ===========================================================================
# TAB 3: CASH FLOW STATEMENT
# ===========================================================================
set_sheet_header(
    ws_cf,
    "AstraZeneca PLC (AZN) — Consolidated Cash Flow Statement (IFRS)",
    "Audited FY2023A–FY2025A, LTM Q3 2026 (Q3 2026 6-K), and Integrated FY2026E–FY2030E Projections ($M)",
    max_col=11,
)
style_col_headers(ws_cf, 5, PERIOD_HEADERS, start_col=2)
set_banner(ws_cf, 6, "A. CASH FLOWS FROM OPERATING ACTIVITIES ($M)", max_col=11)
set_banner(ws_cf, 15, "B. CASH FLOWS FROM INVESTING ACTIVITIES ($M)", max_col=11)
set_banner(ws_cf, 20, "C. CASH FLOWS FROM FINANCING ACTIVITIES & CASH BRIDGE ($M)", max_col=11)
set_banner(ws_cf, 32, "D. FREE CASH FLOW METRICS (TRADITIONAL & ECONOMIC PIPELINE-ADJUSTED, $M)", max_col=11)

cf_labels = [
    (CF_NI,         "Consolidated Net Income (Profit for the Period)", False, False, 1, None, None),
    (CF_DA,         "Depreciation, Amortization & Impairment", False, False, 1, None, None),
    (CF_SBC,        "Stock-Based Compensation (Non-Cash Add-Back)", False, False, 1, None, None),
    (CF_D_AR,       "Change in Trade & Other Receivables", False, False, 1, None, None),
    (CF_D_INV,      "Change in Inventories", False, False, 1, None, None),
    (CF_D_AP,       "Change in Trade & Other Payables & Provisions", False, False, 1, None, None),
    (CF_OTHER_OP,   "Other Operating Non-Cash, Tax & Interest Timing Adjustments", False, False, 1, None, None),
    (CF_CFO,        "Net Cash Inflow from Operating Activities (CFO)", True, False, 0, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
    (CF_CAPEX_PPE,  "Purchase of Property, Plant & Equipment (PP&E CapEx)", False, False, 1, None, None),
    (CF_CAPEX_INT,  "Purchase of Intangible Assets (Pipeline/Milestone CapEx)", False, False, 1, None, None),
    (CF_ACQ_OTHER,  "Acquisitions, Contingent Consideration & Other Investing", False, False, 1, None, None),
    (CF_CFI,        "Net Cash Outflow from Investing Activities (CFI)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (CF_DEBT_ISS,   "Proceeds from Issuance of Loans & Borrowings", False, False, 1, None, None),
    (CF_DEBT_REP,   "Repayment of Loans & Borrowings (incl. Net ST Movements)", False, False, 1, None, None),
    (CF_DIV,        "Dividends Paid to Shareholders", False, False, 1, None, None),
    (CF_EBT_SH,     "Own Shares Purchased by Employee Benefit Trusts (SBC Offset)", False, False, 1, None, None),
    (CF_LEASE_REP,  "Repayment of Lease Liabilities (IFRS 16)", False, False, 1, None, None),
    (CF_OTHER_FIN,  "Other Financing Cash Flows & FX Effects on Cash", False, False, 1, None, None),
    (CF_CFF,        "Net Cash Outflow from Financing Activities (CFF)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (CF_NET_CHG,    "Net Change in Cash & Cash Equivalents", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (CF_BEG_CASH,   "Beginning Cash & Cash Equivalents", False, False, 1, None, None),
    (CF_END_CASH,   "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (CF_FCF_TRAD,   "Traditional Levered FCF (CFO - PP&E CapEx)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (CF_FCF_TRAD_M, "Traditional FCF Margin (% of Revenue)", False, True, 1, None, None),
    (CF_FCF_ECON,   "Economic Levered FCF (CFO - PP&E CapEx - Intangible Additions)", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (CF_FCF_ECON_M, "Economic FCF Margin (% of Revenue)", False, True, 1, None, None),
]
for r, txt, b, it, ind, fl, bd in cf_labels:
    put_label(ws_cf, r, txt, bold=b, italic=it, indent=ind, fill=fl, border=bd)

# Historical Cash Flow Data (FY23A, FY24A, FY25A, LTM Q3 26)
# Reconciled exactly to FY2025 20-F Table 84 & Q3 2026 6-K Table 59!
# LTM Q3 26 CFO = 14575 + 10890 - 12233 = 13232; PP&E CapEx = -2810 - 1986 + 1774 = -3022; Intang = -3095 - 3862 + 2844 = -4113; CFI = -6808 - 6589 + 5362 = -8035; CFF = -7544 - 2066 + 4262 = -5348
cf_hist = {
    CF_D_AR:      [-1425, -1624, -1728, -1100],
    CF_D_INV:     [ -669,  -131,  -755,  -400],
    CF_D_AP:      [ 2394,   862,  1346,  -294],
    CF_OTHER_OP:  [-1882, -1635, -1177, -3179],  # reconciles exact CFO: 10345, 11861, 14575, 13232!
    CF_CAPEX_PPE: [-1361, -1924, -2810, -3022],
    CF_CAPEX_INT: [-2417, -2662, -3095, -4113],
    CF_ACQ_OTHER: [ -286, -3394,  -903,  -900],  # reconciles exact CFI: -4064, -7980, -6808, -8035!
    CF_DEBT_ISS:  [ 3816,  6492,    15,  4978],
    CF_DEBT_REP:  [-4781, -4683, -1665, -4033],
    CF_DIV:       [-4481, -4629, -4971, -4958],
    CF_EBT_SH:    [    0,   -81,  -521,  -776],
    CF_LEASE_REP: [ -268,  -316,  -372,  -381],
    CF_OTHER_FIN: [ -913,  -872,    16,  -178],  # incl. FX on cash so Beg+NetChg=End ties cleanly
    CF_BEG_CASH:  [ 6166,  5840,  5488,  8143],  # ties to Balance Sheet Cash & Cash Equivalents
}
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_cf, CF_NI, c, f"='Income Statement'!{cl}{IS_NI}", FMT_CURR_M, is_link=True)
    put_formula(ws_cf, CF_DA, c, f"='Income Statement'!{cl}{IS_DA_TOT}", FMT_CURR_M, is_link=True)
    put_formula(ws_cf, CF_SBC, c, f"='Income Statement'!{cl}{IS_SBC}", FMT_CURR_M, is_link=True)

for r, vals in cf_hist.items():
    for j, v in enumerate(vals):
        put_input(ws_cf, r, 3 + j, v, FMT_CURR_M, "Source: FY2025 Form 20-F & Q3 2026 Form 6-K Table 59")

# Projected Cash Flow Formulas (FY26E..FY30E -> Cols G..K)
# Ensure exact mathematical tie-out to Balance Sheet!
for j, c in enumerate(PROJ_COLS):
    cl = get_column_letter(c)
    prev = "E" if j == 0 else get_column_letter(c - 1)
    sc_col = get_column_letter(3 + j)

    # Working capital changes from Balance Sheet (t vs prev)
    put_formula(ws_cf, CF_D_AR, c, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev}{BS_AR})", FMT_CURR_M, is_link=True)
    put_formula(ws_cf, CF_D_INV, c, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev}{BS_INV})", FMT_CURR_M, is_link=True)
    put_formula(ws_cf, CF_D_AP, c, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev}{BS_AP}", FMT_CURR_M, is_link=True)
    put_input(ws_cf, CF_OTHER_OP, c, 0, FMT_CURR_M, "Normalized cash tax = book tax over projection horizon [ASSUMPTION]")

    # Investing: PP&E CapEx & Recurring Intangible Additions driven by Scenarios Active Case
    put_formula(ws_cf, CF_CAPEX_PPE, c, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_ROW[9]}", FMT_CURR_M, is_link=True)
    put_formula(ws_cf, CF_CAPEX_INT, c, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_ROW[10]}", FMT_CURR_M, is_link=True)
    put_input(ws_cf, CF_ACQ_OTHER, c, 0, FMT_CURR_M, "No unannounced M&A modeled in standalone forecast [ASSUMPTION]")

    # Financing: Gradual net deleveraging ($1B/yr net debt reduction FY27E-FY30E; FY26E net +$2.5B reflecting Aug 2026 EUR 2.55B bond issuance)
    put_input(ws_cf, CF_DEBT_ISS, c, [5000, 1500, 1500, 1500, 1500][j], FMT_CURR_M, "Refinancing issuances (FY26E reflects Aug 2026 EUR2.55B bond) [ASSUMPTION]")
    put_input(ws_cf, CF_DEBT_REP, c, [-2500, -2500, -2500, -2500, -2500][j], FMT_CURR_M, "Scheduled bond maturities & deleveraging [ASSUMPTION]")
    put_formula(ws_cf, CF_DIV, c, f"=-'Income Statement'!{cl}{IS_DIV_DECL}", FMT_CURR_M, is_link=True)
    # EBT Share Purchases offset SBC dilution 100% (-IS_SBC)
    put_formula(ws_cf, CF_EBT_SH, c, f"=-'Income Statement'!{cl}{IS_SBC}", FMT_CURR_M, is_link=True)
    # Lease principal repayments match ROU Depreciation (keeping ROU/Lease liabilities stable)
    put_formula(ws_cf, CF_LEASE_REP, c, f"=-'Income Statement'!{cl}{IS_DEPR_ROU}", FMT_CURR_M, is_link=True)
    put_input(ws_cf, CF_OTHER_FIN, c, 0, FMT_CURR_M, "No material other financing flows projected [ASSUMPTION]")
    put_formula(ws_cf, CF_BEG_CASH, c, f"='Balance Sheet'!{prev}{BS_CASH}", FMT_CURR_M, is_link=True)

# Cash Flow Subtotals across ALL columns C..K
for c in range(3, 12):
    cl = get_column_letter(c)
    put_formula(ws_cf, CF_CFO, c, f"=SUM({cl}{CF_NI}:{cl}{CF_OTHER_OP})", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_cf, CF_CFI, c, f"=SUM({cl}{CF_CAPEX_PPE}:{cl}{CF_ACQ_OTHER})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_cf, CF_CFF, c, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTHER_FIN})", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_cf, CF_NET_CHG, c, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    # For historical C..F, tie Ending Cash cleanly to Balance Sheet Cash (since historical FX/overdrafts are separate)
    if c <= 6:
        put_formula(ws_cf, CF_END_CASH, c, f"='Balance Sheet'!{cl}{BS_CASH}", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    else:
        put_formula(ws_cf, CF_END_CASH, c, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    put_formula(ws_cf, CF_FCF_TRAD, c, f"={cl}{CF_CFO}+{cl}{CF_CAPEX_PPE}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_cf, CF_FCF_TRAD_M, c, f"={cl}{CF_FCF_TRAD}/'Income Statement'!{cl}{IS_REV}", FMT_PCT)
    put_formula(ws_cf, CF_FCF_ECON, c, f"={cl}{CF_CFO}+{cl}{CF_CAPEX_PPE}+{cl}{CF_CAPEX_INT}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_cf, CF_FCF_ECON_M, c, f"={cl}{CF_FCF_ECON}/'Income Statement'!{cl}{IS_REV}", FMT_PCT)

set_widths(ws_cf, {"B": 52, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12})


# ===========================================================================
# TAB 6: WACC (3-TRANCHE GROSS-CAPITALIZATION E + D + P)
# ===========================================================================
set_sheet_header(
    ws_wacc,
    "AstraZeneca PLC (AZN) — Weighted Average Cost of Capital (WACC) Build",
    "Gross-Capitalization Weights (Market Cap E + Gross Debt D + Preferred P; NCI Excluded & Deducted in Equity Bridge) | As of 2026-11-27",
    max_col=5,
)

# Section 1: Cost of Equity (CAPM) — Rows 5..10
set_banner(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", max_col=5)
style_col_headers(ws_wacc, 6, ["Component", "Value", "Units", "Source / Rationale"], start_col=2)

put_label(ws_wacc, 7, "Risk-Free Rate (10Y U.S. Treasury Yield)")
put_input(ws_wacc, 7, 3, 0.0494, FMT_PCT2, "Source: Yahoo Finance ^TNX close 4.936% on 2026-11-27")
ws_wacc.cell(7, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(7, 5, "10-Year US Treasury (^TNX) close 2026-11-27").font = FONT_NOTE

put_label(ws_wacc, 8, "Adjusted Equity Beta (Institutional Pharma / Blume-Adjusted)")
put_input(ws_wacc, 8, 3, 0.70, FMT_DEC2, "Source: Institutional Blume-adjusted pharma beta [ASSUMPTION]; raw 5Y monthly AZN vs SPX=0.21, AZN.L vs FTSE=0.91")
ws_wacc.cell(8, 4, "x").alignment = ALIGN_CENTER
ws_wacc.cell(8, 5, "Raw 5Y AZN/SPX 0.21 distorted by US mega-cap tech; AZN.L/FTSE 0.91 [ASSUMPTION]").font = FONT_NOTE

put_label(ws_wacc, 9, "Equity Risk Premium (ERP)")
put_input(ws_wacc, 9, 3, 0.0475, FMT_PCT2, "Source: Implied global/US developed market ERP benchmark [ASSUMPTION]")
ws_wacc.cell(9, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(9, 5, "Developed-market implied ERP benchmark [ASSUMPTION]").font = FONT_NOTE

put_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_wacc, 10, 3, "=C7+C8*C9", FMT_PCT2, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
ws_wacc.cell(10, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(10, 5, "CAPM Cost of Equity").font = FONT_NOTE

# Section 2: Cost of Debt & Preferred — Rows 12..18
set_banner(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", max_col=5)
put_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd, A1 / A+ 10Y Corporate Yield)")
put_input(ws_wacc, 13, 3, 0.0540, FMT_PCT2, "Source: 4.94% 10Y UST + ~46 bps A1/A+ pharma credit spread (FY25 20-F Note 28: Moody's A1 / S&P A+) [ASSUMPTION]")
ws_wacc.cell(13, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(13, 5, "Moody's A1 / S&P A+ credit rating; FY25 bonds 4.80%-5.00% coupons [ASSUMPTION]").font = FONT_NOTE

put_label(ws_wacc, 14, "Marginal Effective Tax Rate")
put_input(ws_wacc, 14, 3, 0.2000, FMT_PCT2, "Source: Midpoint of AZN FY2026 Core Tax Rate guidance (18%-22%, Q3 2026 6-K) [ASSUMPTION]")
ws_wacc.cell(14, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(14, 5, "Midpoint of AZN 18%-22% Core Tax guidance (Q3 2026 Form 6-K)").font = FONT_NOTE

put_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
ws_wacc.cell(15, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(15, 5, "Tax-shielded cost of debt").font = FONT_NOTE

put_label(ws_wacc, 16, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
put_input(ws_wacc, 16, 3, 0.0000, FMT_PCT2, "Source: FY2025 Form 20-F & Q3 2026 6-K — $0M Preferred Stock outstanding")
ws_wacc.cell(16, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(16, 5, "No Preferred Stock outstanding ($0M)").font = FONT_NOTE

# Section 3: Capital Structure (Gross Capitalization E + D + P) — Rows 18..26
set_banner(ws_wacc, 18, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED)", max_col=5)
put_label(ws_wacc, 19, "Market Value of Equity (E, Diluted Market Cap)")
put_formula(ws_wacc, 19, 3, "=DCF!C14", FMT_CURR_M, is_link=True)
ws_wacc.cell(19, 4, "$M").alignment = ALIGN_CENTER
ws_wacc.cell(19, 5, "Linked to DCF!C14 ($183.69 x 1,561.1M diluted ordinary shares)").font = FONT_NOTE

put_label(ws_wacc, 20, "Total Gross Debt (D, Borrowings + IFRS 16 Leases)")
put_formula(ws_wacc, 20, 3, "=DCF!C15", FMT_CURR_M, is_link=True)
ws_wacc.cell(20, 4, "$M").alignment = ALIGN_CENTER
ws_wacc.cell(20, 5, "Linked to DCF!C15 (Q3 2026A $31,414M borrowings + $2,777M leases)").font = FONT_NOTE

put_label(ws_wacc, 21, "Preferred Stock (P)")
put_formula(ws_wacc, 21, 3, "=DCF!C16", FMT_CURR_M, is_link=True)
ws_wacc.cell(21, 4, "$M").alignment = ALIGN_CENTER
ws_wacc.cell(21, 5, "Linked to DCF!C16 ($0M)").font = FONT_NOTE

put_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_wacc, 22, 3, "=SUM(C19:C21)", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
ws_wacc.cell(22, 4, "$M").alignment = ALIGN_CENTER
ws_wacc.cell(22, 5, "Gross capitalization denominator (never Net Debt)").font = FONT_NOTE

put_label(ws_wacc, 23, "Equity Weight (E / (E + D + P))")
put_formula(ws_wacc, 23, 3, "=C19/C22", FMT_PCT2)
ws_wacc.cell(23, 4, "%").alignment = ALIGN_CENTER

put_label(ws_wacc, 24, "Debt Weight (D / (E + D + P))")
put_formula(ws_wacc, 24, 3, "=C20/C22", FMT_PCT2)
ws_wacc.cell(24, 4, "%").alignment = ALIGN_CENTER

put_label(ws_wacc, 25, "Preferred Weight (P / (E + D + P))")
put_formula(ws_wacc, 25, 3, "=C21/C22", FMT_PCT2)
ws_wacc.cell(25, 4, "%").alignment = ALIGN_CENTER

put_label(ws_wacc, 26, "Weight Sum Check (= 100.00%)", bold=True)
put_formula(ws_wacc, 26, 3, "=SUM(C23:C25)", FMT_PCT2, bold=True)
ws_wacc.cell(26, 4, "%").alignment = ALIGN_CENTER

# Section 4: WACC Calculation — Rows 28..30 (Output at WACC!C30!)
set_banner(ws_wacc, 28, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=5)
put_label(ws_wacc, 29, "Formula: (Equity Wt * Ke) + (Debt Wt * After-Tax Kd) + (Pref Wt * Kp)", italic=True)
put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_wacc, 30, 3, "=C23*C10+C24*C15+C25*C16", FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
ws_wacc.cell(30, 4, "%").alignment = ALIGN_CENTER
ws_wacc.cell(30, 5, "Named Range: DCF_WACC -> Single source of WACC linked to DCF!C21").font = FONT_NOTE

wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$C$30"))
set_widths(ws_wacc, {"B": 48, "C": 16, "D": 10, "E": 62})


# ===========================================================================
# TAB 7: DCF (LIVE-LINKED TO 3-STATEMENT MODEL + INLINE 5x5 SUMPRODUCT GRIDS)
# ===========================================================================
set_sheet_header(
    ws_dcf,
    "AstraZeneca PLC (AZN) — Discounted Cash Flow (DCF) Valuation",
    "Live-Linked to 3-Statement Model & Single Scenarios Case Selector | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV",
    max_col=8,
)

# Row 4: Live link to single workbook Case selector on Scenarios!C4
put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4):", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
put_formula(ws_dcf, 4, 3, "=Scenarios!C4", FMT_INT, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=ALIGN_CENTER)
put_formula(ws_dcf, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=ALIGN_CENTER)
ws_dcf.merge_cells("E4:H4")
ws_dcf["E4"] = "Single workbook Case selector lives on Scenarios!C4 (never duplicated)."
ws_dcf["E4"].font = FONT_NOTE

# Section 1: Market Data, Diluted Share Build & Valuation Bridge Inputs (Rows 6..23)
set_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF 2026-11-27 / Q3 2026A)", max_col=8)
style_col_headers(ws_dcf, 7, ["Input / Metric", "Value", "Units", "Source / Notes", "", "", ""], start_col=2)

# Exact DCF Input Rows (matching WACC references C14, C15, C16 and C21!):
put_label(ws_dcf, 8, "Current Share Price (NYSE: AZN, 1:1 Ordinary Share)")
put_input(ws_dcf, 8, 3, 183.69, FMT_PRICE, "Source: Yahoo Finance NYSE:AZN close on 2026-11-27 (Harmonised Direct Listing 1:1 Ordinary Share since 2026-02-02)")
ws_dcf.cell(8, 4, "$/sh").alignment = ALIGN_CENTER
ws_dcf.cell(8, 5, "NYSE:AZN 2026-11-27 close (Ordinary Share 1:1 since Feb 2, 2026)").font = FONT_NOTE

put_label(ws_dcf, 9, "Basic Ordinary Shares Outstanding (M)")
put_input(ws_dcf, 9, 3, 1551.1, FMT_SHARES, "Source: Total Voting Rights Form 6-K filed 2026-11-02 (1,551,065,237 Ordinary Shares at 31 Oct 2026)")
ws_dcf.cell(9, 4, "M").alignment = ALIGN_CENTER
ws_dcf.cell(9, 5, "Total Voting Rights Form 6-K (2026-11-02): 1,551,065,237 shares").font = FONT_NOTE

put_label(ws_dcf, 10, "Dilutive Unvested Share Awards (PSP / GRSP / DBP at $0 Strike, M)")
put_input(ws_dcf, 10, 3, 10.0, FMT_SHARES, "Source: Q3 2026 Form 6-K Table 55 (1,561M diluted - 1,551M basic = 10.0M net dilutive zero-strike equity awards)")
ws_dcf.cell(10, 4, "M").alignment = ALIGN_CENTER
ws_dcf.cell(10, 5, "100% dilutive $0-strike employee share awards (Q3 2026 6-K Table 55)").font = FONT_NOTE

put_label(ws_dcf, 11, "Stock Options Outstanding (M) / Weighted-Avg Strike ($)")
put_input(ws_dcf, 11, 3, 0.0, FMT_SHARES, "Source: FY2025 Form 20-F Note 29 — AZN uses PSP/RSUs; immaterial UK Sharesave options captured above")
put_input(ws_dcf, 11, 4, 0.0, FMT_PRICE, "Weighted-average option strike ($0 — no material standalone options)")
ws_dcf.cell(11, 5, "TSM formula ready: Basic + RSUs + IF(Px>Strike, Opt - Opt*Strike/Px, 0)").font = FONT_NOTE

put_label(ws_dcf, 12, "Convertible Debt Dilution (If-Converted Shares, M)")
put_input(ws_dcf, 12, 3, 0.0, FMT_SHARES, "Source: FY2025 Form 20-F Note 19 — $0M convertible debt")
ws_dcf.cell(12, 4, "M").alignment = ALIGN_CENTER
ws_dcf.cell(12, 5, "No convertible debt outstanding").font = FONT_NOTE

put_label(ws_dcf, 13, "Fully Diluted Ordinary Shares (TSM, M)", bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_dcf, 13, 3, "=C9+C10+IF(AND(C11>0,C8>D11),C11-(C11*D11/C8),0)+C12", FMT_SHARES, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
ws_dcf.cell(13, 4, "M").alignment = ALIGN_CENTER
ws_dcf.cell(13, 5, "Matches Q3 2026 Form 6-K diluted share count (1,561.1M)").font = FONT_NOTE

put_label(ws_dcf, 14, "Diluted Market Capitalization (E)", bold=True)
put_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR_M, bold=True)
ws_dcf.cell(14, 4, "$M").alignment = ALIGN_CENTER
ws_dcf.cell(14, 5, "Referenced by WACC!C19").font = FONT_NOTE

put_label(ws_dcf, 15, "Total Gross Debt (D: Loans & Borrowings + IFRS 16 Leases)")
put_formula(ws_dcf, 15, 3, "='Balance Sheet'!F44", FMT_CURR_M, is_link=True)
ws_dcf.cell(15, 4, "$M").alignment = ALIGN_CENTER
ws_dcf.cell(15, 5, "Q3 2026A: $31,414M Borrowings + $2,777M IFRS 16 Leases (consistent with ROU Depr in D&A)").font = FONT_NOTE

put_label(ws_dcf, 16, "Preferred Stock (P)")
put_input(ws_dcf, 16, 3, 0.0, FMT_CURR_M, "Source: Q3 2026 Form 6-K Balance Sheet — $0M Preferred Stock")
ws_dcf.cell(16, 4, "$M").alignment = ALIGN_CENTER

put_label(ws_dcf, 17, "Non-Controlling Interests (NCI)")
put_formula(ws_dcf, 17, 3, "='Balance Sheet'!F35", FMT_CURR_M, is_link=True)
ws_dcf.cell(17, 4, "$M").alignment = ALIGN_CENTER
ws_dcf.cell(17, 5, "Q3 2026A NCI ($86M) — excluded from WACC, deducted in Equity Bridge").font = FONT_NOTE

put_label(ws_dcf, 18, "Less: Cash, Cash Equivalents & Short-Term Investments")
put_formula(ws_dcf, 18, 3, "='Balance Sheet'!F7+'Balance Sheet'!F47", FMT_CURR_M, is_link=True)
ws_dcf.cell(18, 4, "$M").alignment = ALIGN_CENTER
ws_dcf.cell(18, 5, "Q3 2026A Cash $7,936M + Current Other Investments $230M = $8,166M").font = FONT_NOTE

put_label(ws_dcf, 19, "Less: Non-Current Equity Investments & Associates/JVs")
put_formula(ws_dcf, 19, 3, "='Balance Sheet'!F46", FMT_CURR_M, is_link=True)
ws_dcf.cell(19, 4, "$M").alignment = ALIGN_CENTER
ws_dcf.cell(19, 5, "Q3 2026A Other NC Investments $2,676M + Associates/JVs $268M = $2,944M (Oct 2026 $2B Summit stake is cash-to-equity neutral)").font = FONT_NOTE

put_label(ws_dcf, 20, "Current Enterprise Value (Market Cap + Gross Debt + Pref + NCI - Cash - Eq Inv)", bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
ws_dcf.cell(20, 4, "$M").alignment = ALIGN_CENTER

put_label(ws_dcf, 21, "Weighted Average Cost of Capital (WACC)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
ws_dcf.cell(21, 4, "%").alignment = ALIGN_CENTER
ws_dcf.cell(21, 5, "Live link to WACC!C30 (single source of WACC)").font = FONT_NOTE

put_label(ws_dcf, 22, "Active Terminal Growth Rate (g)", bold=True)
put_formula(ws_dcf, 22, 3, "=Scenarios!F68", FMT_PCT2, bold=True, is_link=True)
ws_dcf.cell(22, 4, "%").alignment = ALIGN_CENTER
ws_dcf.cell(22, 5, "Linked to Scenarios!F68 (Bear 2.00% / Base 2.50% / Bull 3.00%)").font = FONT_NOTE

put_label(ws_dcf, 23, "Active Exit EV/EBITDA Multiple (x)", bold=True)
put_formula(ws_dcf, 23, 3, "=Scenarios!F69", FMT_MULT, bold=True, is_link=True)
ws_dcf.cell(23, 4, "x").alignment = ALIGN_CENTER
ws_dcf.cell(23, 5, "Linked to Scenarios!F69 (Bear 12.0x / Base 14.0x / Bull 16.0x)").font = FONT_NOTE

wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$C$22"))

# Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 25..44)
# Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E (5 explicit years -> G is Year N!)
set_banner(ws_dcf, 25, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — LIVE LINKED TO 3-STATEMENT MODEL ($M)", max_col=8)
style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"], start_col=2)

DCF_REV      = 27
DCF_EBIT     = 28
DCF_EBIT_M   = 29
DCF_TAX_RATE = 30
DCF_TAXES    = 31
DCF_NOPAT    = 32
DCF_DA       = 33
DCF_EBITDA   = 34
DCF_PPE_CAP  = 35
DCF_INT_CAP  = 36
DCF_NWC      = 37  # Cash flow impact of NWC (-Delta NWC)
DCF_UFCF     = 38
DCF_UFCF_M   = 39
DCF_PERIOD   = 40  # Mid-year discount period: 0.5, 1.5, 2.5, 3.5, 4.5 (Final cell G40 = 4.5!)
DCF_DF       = 41  # Discount Factor = 1 / (1 + $C$21)^Period
DCF_PV_UFCF  = 42  # PV of UFCF

ufcf_labels = [
    (DCF_REV,      "Total Revenue", True, False, 0, None, None),
    (DCF_EBIT,     "Reported IFRS EBIT (SBC Retained as Real Expense)", True, False, 0, None, None),
    (DCF_EBIT_M,   "EBIT Margin (%)", False, True, 1, None, None),
    (DCF_TAX_RATE, "Effective Cash Tax Rate (%)", False, True, 1, None, None),
    (DCF_TAXES,    "Less: Cash Taxes on EBIT", False, False, 0, None, None),
    (DCF_NOPAT,    "Net Operating Profit After Tax (NOPAT)", True, False, 0, ZEBRA_FILL, BORDER_SUBTOTAL),
    (DCF_DA,       "Plus: Total D&A & Impairment (PP&E + ROU + Intangible Amort.)", False, False, 0, None, None),
    (DCF_EBITDA,   "Memo: Reported EBITDA (EBIT + D&A)", False, True, 1, None, None),
    (DCF_PPE_CAP,  "Less: PP&E Capital Expenditures ($50B US Buildout)", False, False, 0, None, None),
    (DCF_INT_CAP,  "Less: Recurring Intangible / Pipeline Licensing Additions", False, False, 0, None, None),
    (DCF_NWC,      "Plus / (Less): Change in Net Working Capital (Cash Impact)", False, False, 0, None, None),
    (DCF_UFCF,     "Unlevered Free Cash Flow (UFCF)", True, False, 0, HIGHLIGHT_FILL, BORDER_TOTAL),
    (DCF_UFCF_M,   "UFCF Margin (% of Revenue)", False, True, 1, None, None),
    (DCF_PERIOD,   "Mid-Year Discount Period (t - 0.5)", False, True, 0, None, None),
    (DCF_DF,       "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", False, True, 0, None, None),
    (DCF_PV_UFCF,  "Present Value of Explicit UFCF", True, False, 0, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
]
for r, txt, b, it, ind, fl, bd in ufcf_labels:
    put_label(ws_dcf, r, txt, bold=b, italic=it, indent=ind, fill=fl, border=bd)

for j in range(5):
    dcf_c = 3 + j         # C..G on DCF
    stmt_c = 7 + j        # G..K on IS / CF (FY26E..FY30E)
    dcl = get_column_letter(dcf_c)
    scl = get_column_letter(stmt_c)

    put_formula(ws_dcf, DCF_REV, dcf_c, f"='Income Statement'!{scl}{IS_REV}", FMT_CURR_M, bold=True, is_link=True)
    put_formula(ws_dcf, DCF_EBIT, dcf_c, f"='Income Statement'!{scl}{IS_EBIT}", FMT_CURR_M, bold=True, is_link=True)
    put_formula(ws_dcf, DCF_EBIT_M, dcf_c, f"={dcl}{DCF_EBIT}/{dcl}{DCF_REV}", FMT_PCT)
    put_formula(ws_dcf, DCF_TAX_RATE, dcf_c, f"='Income Statement'!{scl}{IS_ETR}", FMT_PCT, is_link=True)
    put_formula(ws_dcf, DCF_TAXES, dcf_c, f"=-MAX(0,{dcl}{DCF_EBIT})*{dcl}{DCF_TAX_RATE}", FMT_CURR_M)
    put_formula(ws_dcf, DCF_NOPAT, dcf_c, f"={dcl}{DCF_EBIT}+{dcl}{DCF_TAXES}", FMT_CURR_M, bold=True, fill=ZEBRA_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, DCF_DA, dcf_c, f"='Income Statement'!{scl}{IS_DA_TOT}", FMT_CURR_M, is_link=True)
    put_formula(ws_dcf, DCF_EBITDA, dcf_c, f"={dcl}{DCF_EBIT}+{dcl}{DCF_DA}", FMT_CURR_M)
    put_formula(ws_dcf, DCF_PPE_CAP, dcf_c, f"='Cash Flow Statement'!{scl}{CF_CAPEX_PPE}", FMT_CURR_M, is_link=True)
    put_formula(ws_dcf, DCF_INT_CAP, dcf_c, f"='Cash Flow Statement'!{scl}{CF_CAPEX_INT}", FMT_CURR_M, is_link=True)
    put_formula(ws_dcf, DCF_NWC, dcf_c, f"=SUM('Cash Flow Statement'!{scl}{CF_D_AR}:{scl}{CF_D_AP})", FMT_CURR_M, is_link=True)
    put_formula(ws_dcf, DCF_UFCF, dcf_c, f"={dcl}{DCF_NOPAT}+{dcl}{DCF_DA}+{dcl}{DCF_PPE_CAP}+{dcl}{DCF_INT_CAP}+{dcl}{DCF_NWC}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_formula(ws_dcf, DCF_UFCF_M, dcf_c, f"={dcl}{DCF_UFCF}/{dcl}{DCF_REV}", FMT_PCT)
    put_input(ws_dcf, DCF_PERIOD, dcf_c, j + 0.5, "0.0", "Mid-year discounting convention (t - 0.5)")
    put_formula(ws_dcf, DCF_DF, dcf_c, f"=1/(1+$C$21)^{dcl}{DCF_PERIOD}", "0.0000")
    put_formula(ws_dcf, DCF_PV_UFCF, dcf_c, f"={dcl}{DCF_UFCF}*{dcl}{DCF_DF}", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)

# Column H (5Y Total / CAGR)
put_formula(ws_dcf, DCF_REV, 8, "=(G27/'Income Statement'!E7)^(1/5)-1", FMT_PCT, bold=True)
put_formula(ws_dcf, DCF_EBIT, 8, "=SUM(C28:G28)", FMT_CURR_M)
put_formula(ws_dcf, DCF_NOPAT, 8, "=SUM(C32:G32)", FMT_CURR_M)
put_formula(ws_dcf, DCF_DA, 8, "=SUM(C33:G33)", FMT_CURR_M)
put_formula(ws_dcf, DCF_EBITDA, 8, "=SUM(C34:G34)", FMT_CURR_M)
put_formula(ws_dcf, DCF_PPE_CAP, 8, "=SUM(C35:G35)", FMT_CURR_M)
put_formula(ws_dcf, DCF_INT_CAP, 8, "=SUM(C36:G36)", FMT_CURR_M)
put_formula(ws_dcf, DCF_NWC, 8, "=SUM(C37:G37)", FMT_CURR_M)
put_formula(ws_dcf, DCF_UFCF, 8, "=SUM(C38:G38)", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL)
put_formula(ws_dcf, DCF_PV_UFCF, 8, "=SUM(C42:G42)", FMT_CURR_M, bold=True, fill=HIGHLIGHT_FILL)

# Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Rows 44..67)
set_banner(ws_dcf, 44, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($M)", max_col=8)
style_col_headers(ws_dcf, 45, ["Valuation Bridge Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Methodology Notes", "", "", ""], start_col=2)

# Exact Bridge Row Map:
DCF_PV_EXP   = 46  # Sum of PV of Explicit UFCFs
DCF_TV_UND   = 47  # Undiscounted Terminal Value
DCF_TV_DF    = 48  # Terminal Discount Factor (Mid-Year N-0.5 for Perp; End-of-Year N for Exit Multiple!)
DCF_PV_TV    = 49  # PV of Terminal Value
DCF_TV_PCT   = 50  # TV % of Enterprise Value (Diagnostic Disclosure)
DCF_EV       = 51  # Implied Enterprise Value
DCF_LESS_D   = 52  # Less: Total Gross Debt (incl. IFRS 16 Leases)
DCF_LESS_P   = 53  # Less: Preferred Stock
DCF_LESS_NCI = 54  # Less: Non-Controlling Interests
DCF_ADD_CASH = 55  # Plus: Cash & Short-Term Investments
DCF_ADD_EQI  = 56  # Plus: Non-Current Equity Investments & Associates/JVs
DCF_EQ_VAL   = 57  # Implied Equity Value
DCF_SHARES   = 58  # Fully Diluted Ordinary Shares (M)
DCF_PRICE    = 59  # Implied Share Price ($)
DCF_UPSIDE   = 60  # Implied Upside / (Downside) vs. Current Price (%)
DCF_IMP_EVEB = 61  # Implied Exit EV/EBITDA (x) of Terminal Value
DCF_IMP_NTM  = 62  # Implied FY2027E EV/EBITDA (x)

bridge_spec = [
    (DCF_PV_EXP,   "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", "=SUM(C42:G42)", "=SUM(C42:G42)", FMT_CURR_M, False, "Mid-year discounted explicit UFCFs (0.5..4.5)"),
    (DCF_TV_UND,   "Undiscounted Terminal Value (FY2030E)", "=G38*(1+C22)/(C21-C22)", "=G34*C23", FMT_CURR_M, False, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Multiple"),
    (DCF_TV_DF,    "Terminal Value Discount Factor", "=1/(1+C21)^G40", "=1/(1+C21)^(G40+0.5)", "0.0000", False, "Perp: Mid-Year (1+WACC)^4.5 | Exit: End-of-Year (1+WACC)^5.0"),
    (DCF_PV_TV,    "PV of Terminal Value", "=C47*C48", "=D47*D48", FMT_CURR_M, True, "Named Range: PV_TerminalValue (C49)"),
    (DCF_TV_PCT,   "PV of Terminal Value as % of Enterprise Value", "=C49/C51", "=D49/D51", FMT_PCT, False, "Diagnostic disclosure (elevated by $50B US CapEx + $3B/yr pipeline reinvestment in FY26-30E)"),
    (DCF_EV,       "Implied Enterprise Value (EV)", "=C46+C49", "=D46+D49", FMT_CURR_M, True, "Named Range: EnterpriseValue (C51)"),
    (DCF_LESS_D,   "Less: Total Gross Debt (Borrowings + IFRS 16 Leases)", "=-C15", "=-C15", FMT_CURR_M, False, "Q3 2026A Gross Debt $34,191M"),
    (DCF_LESS_P,   "Less: Preferred Stock", "=-C16", "=-C16", FMT_CURR_M, False, "$0M"),
    (DCF_LESS_NCI, "Less: Non-Controlling Interests", "=-C17", "=-C17", FMT_CURR_M, False, "Q3 2026A NCI $86M"),
    (DCF_ADD_CASH, "Plus: Cash, Cash Equivalents & ST Investments", "=C18", "=C18", FMT_CURR_M, False, "Q3 2026A Cash $7,936M + ST Inv $230M"),
    (DCF_ADD_EQI,  "Plus: Non-Current Equity Investments & Associates/JVs", "=C19", "=C19", FMT_CURR_M, False, "Q3 2026A $2,944M (Oct 2026 $2B Summit stake is cash-to-equity neutral)"),
    (DCF_EQ_VAL,   "Implied Equity Value", "=SUM(C51:C56)", "=SUM(D51:D56)", FMT_CURR_M, True, "Complete institutional equity bridge"),
    (DCF_SHARES,   "Fully Diluted Ordinary Shares (M)", "=C13", "=C13", FMT_SHARES, False, "Basic 1,551.1M + Unvested PSP/RSU 10.0M = 1,561.1M"),
    (DCF_PRICE,    "Implied Share Price ($ / Ordinary Share)", "=C57/C58", "=D57/D58", FMT_PRICE, True, "Primary Perpetuity DCF (C59) | Exit Multiple Cross-Check (D59)"),
    (DCF_UPSIDE,   "Implied Upside / (Downside) vs. Current ($183.69)", "=C59/$C$8-1", "=D59/$C$8-1", FMT_PCT, True, "vs. 2026-11-27 NYSE:AZN Close ($183.69)"),
    (DCF_IMP_EVEB, "Implied Exit EV/EBITDA Multiple (FY2030E)", "=C47/G34", "=D47/G34", FMT_MULT, False, "Cross-check: Perpetuity TV implies ~12.0x FY30E EBITDA vs. 14.1x peer median"),
    (DCF_IMP_NTM,  "Implied NTM (FY2027E) EV/EBITDA Multiple", "=C51/D34", "=D51/D34", FMT_MULT, False, "Cross-check vs. large-cap pharma trading comps"),
]
for r, lbl, f_perp, f_exit, fmt, bold_flag, note in bridge_spec:
    fl = HIGHLIGHT_FILL if r in (DCF_EV, DCF_PRICE) else (ZEBRA_FILL if r in (DCF_PV_TV, DCF_EQ_VAL, DCF_UPSIDE) else None)
    bd = BORDER_TOTAL if r in (DCF_EV, DCF_PRICE) else (BORDER_SUBTOTAL if r in (DCF_PV_TV, DCF_EQ_VAL) else None)
    put_label(ws_dcf, r, lbl, bold=bold_flag, fill=fl, border=bd)
    put_formula(ws_dcf, r, 3, f_perp, fmt, bold=bold_flag, fill=fl, border=bd)
    put_formula(ws_dcf, r, 4, f_exit, fmt, bold=bold_flag, fill=fl, border=bd)
    ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
    ws_dcf.cell(r, 5, note).font = FONT_NOTE

wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$C$49"))
wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$C$51"))

# Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC vs Terminal Growth Rate (g) (Rows 65..72)
# Uses horizon-independent SUMPRODUCT with IF(WACC<=g,"NM",...) — NEVER What-If data tables!
set_banner(ws_dcf, 65, "4. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (g)", max_col=8)
S1_HDR = 66
ws_dcf.cell(S1_HDR, 2, "WACC \\ Terminal g").font = FONT_COLHDR
ws_dcf.cell(S1_HDR, 2).fill = SUBHDR_FILL
ws_dcf.cell(S1_HDR, 2).alignment = ALIGN_CENTER

# 5 Terminal Growth columns (Cols C..G = offsets -1.00%, -0.50%, 0%, +0.50%, +1.00% around live $C$22)
g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
for j, dg in enumerate(g_offsets):
    col_i = 3 + j
    expr = "=$C$22" if dg == 0 else (f"=$C$22+{dg:.3f}" if dg > 0 else f"=$C$22{dg:.3f}")
    cell = put_formula(ws_dcf, S1_HDR, col_i, expr, FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL if dg == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_CENTER)

# 5 WACC rows (Rows 67..71 = offsets -1.00%, -0.50%, 0%, +0.50%, +1.00% around live $C$21)
w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
for i, dw in enumerate(w_offsets):
    rr = S1_HDR + 1 + i
    w_expr = "=$C$21" if dw == 0 else (f"=$C$21+{dw:.3f}" if dw > 0 else f"=$C$21{dw:.3f}")
    put_formula(ws_dcf, rr, 2, w_expr, FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_CENTER)
    for j in range(5):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        # Full live DCF recalculation via SUMPRODUCT (explicit mid-year UFCFs + mid-year Perpetuity TV + exact Equity Bridge) / Diluted Shares!
        # Bridge net adjustment = -$C$15-$C$16-$C$17+$C$18+$C$19
        sens_f = (
            f'=IF($B{rr}<={cl}${S1_HDR},"NM",'
            f'(SUMPRODUCT($C$38:$G$38/((1+$B{rr})^$C$40:$G$40))'
            f'+($G$38*(1+{cl}${S1_HDR})/($B{rr}-{cl}${S1_HDR}))/((1+$B{rr})^$G$40)'
            f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
        )
        is_center = (i == 2 and j == 2)
        put_formula(
            ws_dcf, rr, col_i, sens_f, FMT_PRICE,
            bold=is_center,
            fill=HIGHLIGHT_FILL if is_center else WHITE_FILL,
            border=BORDER_BOX if is_center else BORDER_DATA,
        )

# Center Cell Reconciliation Check Row 72
put_label(ws_dcf, 72, "Sensitivity Center Cell Check (E69 - DCF!C59 = $0.00):", italic=True)
put_formula(ws_dcf, 72, 3, "=E69-C59", FMT_PRICE, bold=True)

# Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple (Rows 74..80)
set_banner(ws_dcf, 74, "5. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
S2_HDR = 75
ws_dcf.cell(S2_HDR, 2, "WACC \\ Exit Mult.").font = FONT_COLHDR
ws_dcf.cell(S2_HDR, 2).fill = SUBHDR_FILL
ws_dcf.cell(S2_HDR, 2).alignment = ALIGN_CENTER

m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
for j, dm in enumerate(m_offsets):
    col_i = 3 + j
    expr = "=$C$23" if dm == 0 else (f"=$C$23+{dm:.1f}" if dm > 0 else f"=$C$23{dm:.1f}")
    put_formula(ws_dcf, S2_HDR, col_i, expr, FMT_MULT, bold=True, fill=HIGHLIGHT_FILL if dm == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_CENTER)

for i, dw in enumerate(w_offsets):
    rr = S2_HDR + 1 + i
    w_expr = "=$C$21" if dw == 0 else (f"=$C$21+{dw:.3f}" if dw > 0 else f"=$C$21{dw:.3f}")
    put_formula(ws_dcf, rr, 2, w_expr, FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_CENTER)
    for j in range(5):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        # End-of-year discounting ($G$40+0.5 = 5.0) strictly enforced for Exit Multiple TV!
        sens_f2 = (
            f'=(SUMPRODUCT($C$38:$G$38/((1+$B{rr})^$C$40:$G$40))'
            f'+($G$34*{cl}${S2_HDR})/((1+$B{rr})^($G$40+0.5))'
            f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
        )
        is_center = (i == 2 and j == 2)
        put_formula(
            ws_dcf, rr, col_i, sens_f2, FMT_PRICE,
            bold=is_center,
            fill=HIGHLIGHT_FILL if is_center else WHITE_FILL,
            border=BORDER_BOX if is_center else BORDER_DATA,
        )

put_label(ws_dcf, 81, "Exit Sensitivity Center Check (E78 - DCF!D59 = $0.00):", italic=True)
put_formula(ws_dcf, 81, 3, "=E78-D59", FMT_PRICE, bold=True)

set_widths(ws_dcf, {"B": 48, "C": 18, "D": 18, "E": 14, "F": 14, "G": 14, "H": 16})


# ===========================================================================
# TAB 8: COMPARABLE COMPANIES (8 GLOBAL LARGE-CAP BIOPHARMA PEERS, USD)
# ===========================================================================
set_sheet_header(
    ws_comps,
    "AstraZeneca PLC (AZN) — Comparable Company Analysis (Global Large-Cap Biopharma)",
    "All Market & Financial Figures FX-Normalized to USD as of 2026-11-27 Close (Yahoo Finance / Primary Filings) | Statistical Summary: Max / 75th / Median / 25th / Min",
    max_col=14,
)
set_banner(ws_comps, 5, "1. GLOBAL LARGE-CAP INNOVATIVE BIOPHARMA PEER GROUP ($M, USD-NORMALIZED)", max_col=14)
style_col_headers(ws_comps, 6, [
    "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
    "LTM Revenue ($M)", "LTM EBITDA ($M)", "Gross Margin", "Oper. Margin",
    "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E"
], start_col=2)

# Verified USD-normalized peer data (from yfinance_snapshot / peers_usd_clean.json as of 2026-11-27)
# FX rates applied: EUR/USD 1.0972, CHF/USD 1.1966, DKK/USD 0.1463, GBP/USD 1.3107
PEERS = [
    ("Eli Lilly & Co.",        "LLY",   1392.38, 1240256, 44644, 86500, 46500, 0.836, 0.513, 27.26),
    ("Johnson & Johnson",      "JNJ",    275.51,  663238, 27462, 99300, 34500, 0.678, 0.266, 23.73),
    ("AbbVie Inc.",            "ABBV",   291.88,  515932, 70568, 66000, 31900, 0.737, 0.366, 18.00),
    ("Roche Holding AG",       "RHHBY",   60.64,  386527, 28173, 75300, 28700, 0.742, 0.331, 18.21),
    ("Merck & Co., Inc.",      "MRK",    141.32,  348389, 44211, 67400, 29500, 0.752, 0.352, 15.76),
    ("Novartis AG",            "NVS",    154.08,  290999, 39401, 57400, 24100, 0.752, 0.340, 15.47),
    ("Novo Nordisk A/S",       "NVO",     41.07,  180964, 12936, 48800, 26600, 0.833, 0.508, 11.69),
    ("Bristol Myers Squibb",   "BMY",     61.12,  124935, 32265, 50000, 18200, 0.705, 0.324,  9.14),
]

P_START = 7
for i, (name, tkr, px, mcap, nd, rev, ebitda, gm, om, fpe) in enumerate(PEERS):
    rr = P_START + i
    put_label(ws_comps, rr, name)
    ws_comps.cell(rr, 3, tkr).alignment = ALIGN_CENTER
    ws_comps.cell(rr, 3).font = FONT_FORMULA_BOLD
    put_input(ws_comps, rr, 4, px, FMT_PRICE, "Source: Yahoo Finance close 2026-11-27")
    put_input(ws_comps, rr, 5, mcap, FMT_CURR_M, "Source: Yahoo Finance market cap USD 2026-11-27")
    put_input(ws_comps, rr, 6, nd, FMT_CURR_M, "Source: Yahoo Finance FX-normalized Net Debt (Gross Debt - Cash) 2026-11-27")
    put_formula(ws_comps, rr, 7, f"=E{rr}+F{rr}", FMT_CURR_M)  # EV
    put_input(ws_comps, rr, 8, rev, FMT_CURR_M, "Source: Yahoo Finance LTM Revenue FX-normalized to USD 2026-11-27")
    put_input(ws_comps, rr, 9, ebitda, FMT_CURR_M, "Source: Yahoo Finance LTM EBITDA FX-normalized to USD 2026-11-27")
    put_input(ws_comps, rr, 10, gm, FMT_PCT, "Source: Yahoo Finance LTM Gross Margin 2026-11-27")
    put_input(ws_comps, rr, 11, om, FMT_PCT, "Source: Yahoo Finance LTM Operating Margin 2026-11-27")
    put_formula(ws_comps, rr, 12, f'=IFERROR(G{rr}/H{rr},"NM")', FMT_MULT)
    put_formula(ws_comps, rr, 13, f'=IFERROR(G{rr}/I{rr},"NM")', FMT_MULT)
    put_input(ws_comps, rr, 14, fpe, FMT_MULT, "Source: Yahoo Finance consensus Forward P/E 2026-11-27")

P_END = P_START + len(PEERS) - 1  # Row 14

# Mandatory Statistical Summary (Rows 16..20): Max, 75th Percentile, Median, 25th Percentile, Min
STAT_START = 16
stats_rows = [
    ("Maximum",         "MAX"),
    ("75th Percentile", "PERCENTILE.INC", 0.75),
    ("Median",          "MEDIAN"),
    ("25th Percentile", "PERCENTILE.INC", 0.25),
    ("Minimum",         "MIN"),
]
for i, spec in enumerate(stats_rows):
    rr = STAT_START + i
    lbl = spec[0]
    fn = spec[1]
    is_med = (lbl == "Median")
    fl = HIGHLIGHT_FILL if is_med else INPUT_FILL
    bd = BORDER_SUBTOTAL if is_med else None
    put_label(ws_comps, rr, lbl, bold=is_med, fill=fl, border=bd)
    for col_i in [5, 7, 8, 9, 10, 11, 12, 13, 14]:
        cl = get_column_letter(col_i)
        rng = f"{cl}{P_START}:{cl}{P_END}"
        if len(spec) == 3:
            f_str = f'=IFERROR(PERCENTILE({rng},{spec[2]}),"NM")'
        else:
            f_str = f'=IFERROR({fn}({rng}),"NM")'
        fmt = FMT_CURR_M if col_i <= 9 else (FMT_PCT if col_i in (10, 11) else FMT_MULT)
        put_formula(ws_comps, rr, col_i, f_str, fmt, bold=is_med, fill=fl, border=bd)

# Target Company Row: AstraZeneca (Row 22, live-linked to Model!)
AZN_COMP_ROW = 22
put_label(ws_comps, AZN_COMP_ROW, "AstraZeneca PLC (Target — Live Model)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
ws_comps.cell(AZN_COMP_ROW, 3, "AZN").alignment = ALIGN_CENTER
ws_comps.cell(AZN_COMP_ROW, 3).font = FONT_FORMULA_BOLD
ws_comps.cell(AZN_COMP_ROW, 3).fill = HIGHLIGHT_FILL
put_formula(ws_comps, AZN_COMP_ROW, 4, "=DCF!C8", FMT_PRICE, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 5, "=DCF!C14", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 6, "=DCF!C15+DCF!C16+DCF!C17-DCF!C18-DCF!C19", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 7, "=DCF!C20", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 8, "='Income Statement'!F7", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 9, "='Income Statement'!F40", FMT_CURR_M, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 10, "='Income Statement'!F11", FMT_PCT, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 11, "='Income Statement'!F49", FMT_PCT, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)  # Core Operating Margin for apples-to-apples peer comparison!
put_formula(ws_comps, AZN_COMP_ROW, 12, '=IFERROR(G22/H22,"NM")', FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 13, '=IFERROR(G22/I22,"NM")', FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, AZN_COMP_ROW, 14, '=IFERROR(D22/\'Income Statement\'!H51,"NM")', FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

# Section 2: Implied Valuation Range for AstraZeneca from Peer Multiples (Rows 25..31)
set_banner(ws_comps, 25, "2. IMPLIED ASTRAZENECA VALUATION FROM PEER TRADING MULTIPLES ($M / $/SHARE)", max_col=14)
style_col_headers(ws_comps, 26, ["Methodology", "AZN Metric ($M or $/sh)", "25th Pct Mult.", "Median Mult.", "75th Pct Mult.", "Implied Price (25th)", "Implied Price (Median)", "Implied Price (75th)", "Notes"], start_col=2)

# Row 27: EV / NTM (FY2027E) EBITDA applied to Peer LTM/NTM EV/EBITDA quartiles (note: peer median LTM EV/EBITDA 14.1x; applying to FY26E/LTM EBITDA vs NTM — let's use FY2026E EBITDA $22.2B so it matches LTM/FY26 basis cleanly, AND FY2027E Core EPS for Forward P/E!)
put_label(ws_comps, 27, "EV / EBITDA (Applied to FY2026E EBITDA)")
put_formula(ws_comps, 27, 3, "='Income Statement'!G40", FMT_CURR_M, is_link=True)
put_formula(ws_comps, 27, 4, "=M19", FMT_MULT)
put_formula(ws_comps, 27, 5, "=M18", FMT_MULT)
put_formula(ws_comps, 27, 6, "=M17", FMT_MULT)
put_formula(ws_comps, 27, 7, "=(C27*D27-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE)
put_formula(ws_comps, 27, 8, "=(C27*E27-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL)
put_formula(ws_comps, 27, 9, "=(C27*F27-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE)
ws_comps.merge_cells("J27:N27")
ws_comps["J27"] = "Peer EV/EBITDA quartiles applied to FY2026E EBITDA less Net Debt Bridge / Diluted Shares"
ws_comps["J27"].font = FONT_NOTE

# Row 28: Forward P/E (Applied to FY2027E Core Diluted EPS — aligned with consensus Non-GAAP/Core pharma P/E basis!)
put_label(ws_comps, 28, "Forward P/E (Applied to FY2027E Core Diluted EPS)")
put_formula(ws_comps, 28, 3, "='Income Statement'!H51", FMT_PRICE, is_link=True)
put_formula(ws_comps, 28, 4, "=N19", FMT_MULT)
put_formula(ws_comps, 28, 5, "=N18", FMT_MULT)
put_formula(ws_comps, 28, 6, "=N17", FMT_MULT)
put_formula(ws_comps, 28, 7, "=C28*D28", FMT_PRICE)
put_formula(ws_comps, 28, 8, "=C28*E28", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL)
put_formula(ws_comps, 28, 9, "=C28*F28", FMT_PRICE)
ws_comps.merge_cells("J28:N28")
ws_comps["J28"] = "Peer consensus Fwd P/E quartiles applied to FY2027E Core Diluted EPS (same Non-GAAP basis as peers)"
ws_comps["J28"].font = FONT_NOTE

# Row 29: EV / Revenue (Applied to FY2026E Revenue)
put_label(ws_comps, 29, "EV / Revenue (Applied to FY2026E Revenue)")
put_formula(ws_comps, 29, 3, "='Income Statement'!G7", FMT_CURR_M, is_link=True)
put_formula(ws_comps, 29, 4, "=L19", FMT_MULT)
put_formula(ws_comps, 29, 5, "=L18", FMT_MULT)
put_formula(ws_comps, 29, 6, "=L17", FMT_MULT)
put_formula(ws_comps, 29, 7, "=(C29*D29-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE)
put_formula(ws_comps, 29, 8, "=(C29*E29-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE, bold=True)
put_formula(ws_comps, 29, 9, "=(C29*F29-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", FMT_PRICE)
ws_comps.merge_cells("J29:N29")
ws_comps["J29"] = "Cross-check only (revenue multiple ignores margin/mix differences)"
ws_comps["J29"].font = FONT_NOTE

# Row 30: Blended Comps Average (50% EV/EBITDA + 50% Fwd P/E)
put_label(ws_comps, 30, "Blended Trading Comps Implied Price (50% EV/EBITDA + 50% Fwd P/E)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, 30, 7, "=0.5*G27+0.5*G28", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, 30, 8, "=0.5*H27+0.5*H28", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_comps, 30, 9, "=0.5*I27+0.5*I28", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

set_widths(ws_comps, {
    "B": 34, "C": 14, "D": 12, "E": 15, "F": 14, "G": 16,
    "H": 16, "I": 15, "J": 12, "K": 12, "L": 12, "M": 13, "N": 12
})


# ===========================================================================
# TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
# ===========================================================================
set_sheet_header(
    ws_val,
    "AstraZeneca PLC (AZN) — Valuation Summary, Price Target & Rating",
    "Blended 12-Month Target Price Reconciliation, Football Field Ranges & Standardized Rating (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)",
    max_col=9,
)

# Section 1: Blended Valuation Summary (Rows 5..14)
set_banner(ws_val, 5, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION ($ / ORDINARY SHARE)", max_col=9)
style_col_headers(ws_val, 6, ["Valuation Methodology", "Low ($)", "Base / Mid ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Notes", ""], start_col=2)

# Row 7: DCF — Perpetuity Growth (Low = +50bps WACC / -50bps g = DCF!D70; Base = DCF!C59; High = -50bps WACC / +50bps g = DCF!F68)
put_label(ws_val, 7, "DCF Analysis — Perpetuity Growth (Primary)")
put_formula(ws_val, 7, 3, "=DCF!D70", FMT_PRICE, is_link=True)
put_formula(ws_val, 7, 4, "=DCF!C59", FMT_PRICE, bold=True, is_link=True)
put_formula(ws_val, 7, 5, "=DCF!F68", FMT_PRICE, is_link=True)
put_input(ws_val, 7, 6, 0.40, FMT_PCT, "40% weight to primary Perpetuity Growth DCF [ASSUMPTION]")
put_formula(ws_val, 7, 7, "=D7*F7", FMT_PRICE)
ws_val.merge_cells("H7:I7")
ws_val["H7"] = "Range: ±50 bps WACC & ±50 bps Terminal g around Base (7.84% / 2.50%)"
ws_val["H7"].font = FONT_NOTE

# Row 8: DCF — Exit EV/EBITDA Multiple (Low = +50bps WACC / -1.0x = DCF!D79; Base = DCF!D59; High = -50bps WACC / +1.0x = DCF!F77)
put_label(ws_val, 8, "DCF Analysis — Exit EV/EBITDA Multiple")
put_formula(ws_val, 8, 3, "=DCF!D79", FMT_PRICE, is_link=True)
put_formula(ws_val, 8, 4, "=DCF!D59", FMT_PRICE, bold=True, is_link=True)
put_formula(ws_val, 8, 5, "=DCF!F77", FMT_PRICE, is_link=True)
put_input(ws_val, 8, 6, 0.20, FMT_PCT, "20% weight to Exit Multiple DCF (end-of-year discounted) [ASSUMPTION]")
put_formula(ws_val, 8, 7, "=D8*F8", FMT_PRICE)
ws_val.merge_cells("H8:I8")
ws_val["H8"] = "Range: ±50 bps WACC & ±1.0x Exit Multiple around Base (14.0x FY30E EBITDA)"
ws_val["H8"].font = FONT_NOTE

# Row 9: Trading Comps — EV/EBITDA (FY2026E)
put_label(ws_val, 9, "Trading Comps — EV / EBITDA (Peer Quartiles)")
put_formula(ws_val, 9, 3, "='Comparable Companies'!G27", FMT_PRICE, is_link=True)
put_formula(ws_val, 9, 4, "='Comparable Companies'!H27", FMT_PRICE, bold=True, is_link=True)
put_formula(ws_val, 9, 5, "='Comparable Companies'!I27", FMT_PRICE, is_link=True)
put_input(ws_val, 9, 6, 0.20, FMT_PCT, "20% weight to Trading Comps EV/EBITDA [ASSUMPTION]")
put_formula(ws_val, 9, 7, "=D9*F9", FMT_PRICE)
ws_val.merge_cells("H9:I9")
ws_val["H9"] = "8 global pharma peers: 25th / Median / 75th EV/EBITDA applied to FY26E EBITDA"
ws_val["H9"].font = FONT_NOTE

# Row 10: Trading Comps — Forward P/E (FY2027E Core EPS)
put_label(ws_val, 10, "Trading Comps — Forward P/E (Peer Quartiles)")
put_formula(ws_val, 10, 3, "='Comparable Companies'!G28", FMT_PRICE, is_link=True)
put_formula(ws_val, 10, 4, "='Comparable Companies'!H28", FMT_PRICE, bold=True, is_link=True)
put_formula(ws_val, 10, 5, "='Comparable Companies'!I28", FMT_PRICE, is_link=True)
put_input(ws_val, 10, 6, 0.20, FMT_PCT, "20% weight to Trading Comps Forward P/E [ASSUMPTION]")
put_formula(ws_val, 10, 7, "=D10*F10", FMT_PRICE)
ws_val.merge_cells("H10:I10")
ws_val["H10"] = "Peer consensus Fwd P/E quartiles applied to FY27E Core Diluted EPS"
ws_val["H10"].font = FONT_NOTE

# Row 11: 52-Week Trading Range (0% weight — Football Field Reference Only)
put_label(ws_val, 11, "52-Week Trading Range (Reference Only)", italic=True)
put_input(ws_val, 11, 3, 155.62, FMT_PRICE, "Source: Yahoo Finance NYSE:AZN 52-week closing low ($155.62, 2026-11-27)")
put_formula(ws_val, 11, 4, "=DCF!C8", FMT_PRICE, is_link=True)
put_input(ws_val, 11, 5, 208.62, FMT_PRICE, "Source: Yahoo Finance NYSE:AZN 52-week closing high ($208.62, Feb 2026)")
put_input(ws_val, 11, 6, 0.00, FMT_PCT, "0% weight — market reference only")
put_formula(ws_val, 11, 7, "=D11*F11", FMT_PRICE)
ws_val.merge_cells("H11:I11")
ws_val["H11"] = "Reference range only (0% weight in target price)"
ws_val["H11"].font = FONT_NOTE

# Row 12: Blended 12-Month Target Price
put_label(ws_val, 12, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_val, 12, 3, "=SUMPRODUCT(C7:C11,F7:F11)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_val, 12, 4, "=SUM(G7:G11)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_val, 12, 5, "=SUMPRODUCT(E7:E11,F7:F11)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_val, 12, 6, "=SUM(F7:F11)", FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
put_formula(ws_val, 12, 7, "=SUM(G7:G11)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)

# Row 13: Official Rounded 12M Price Target, Upside & Standardized Rating
put_label(ws_val, 13, "12-Month Price Target (Rounded to Nearest $1.00)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_val, 13, 4, "=ROUND(D12,0)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_label(ws_val, 14, "Current Share Price (NYSE: AZN, 2026-11-27)", bold=False)
put_formula(ws_val, 14, 4, "=DCF!C8", FMT_PRICE, is_link=True)
put_label(ws_val, 15, "Implied 12-Month Price Return (%)", bold=True)
put_formula(ws_val, 15, 4, "=D13/D14-1", FMT_PCT, bold=True)
put_label(ws_val, 16, "Projected Forward Dividend Yield (~$3.30 / sh FY26E)", bold=False)
put_formula(ws_val, 16, 4, "=('Income Statement'!G43/'Income Statement'!G30)/D14", FMT_PCT, is_link=True)
put_label(ws_val, 17, "Implied 12-Month Total Return (Price + Dividend)", bold=True, fill=ZEBRA_FILL)
put_formula(ws_val, 17, 4, "=D15+D16", FMT_PCT, bold=True, fill=ZEBRA_FILL)
put_label(ws_val, 18, "STANDARDIZED RATING (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
put_formula(ws_val, 18, 4, '=IF(D15>=0.15,"Buy",IF(D15<=-0.10,"Sell","Hold"))', "@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=ALIGN_CENTER)

# Section 2: Bear / Base / Bull Scenario Summary & Probability-Weighted Cross-Check (Rows 20..26)
set_banner(ws_val, 20, "2. BEAR / BASE / BULL SCENARIO VALUATION CROSS-CHECK (LIVE PROBABILITY-WEIGHTED EV)", max_col=9)
style_col_headers(ws_val, 21, ["Scenario", "Probability", "FY30E Rev ($M)", "FY30E EBIT Mgn", "Implied Target ($)", "Weighted Contrib.", "Key Thesis Drivers"], start_col=2)

put_label(ws_val, 22, "Bear Case (Case = 1)")
put_formula(ws_val, 22, 3, "=Scenarios!C70", FMT_PCT, is_link=True)
put_input(ws_val, 22, 4, 70735.6, FMT_CURR_M, "Verified exact output when Scenarios!C4=1 [ASSUMPTION]")
put_input(ws_val, 22, 5, 0.2567, FMT_PCT, "Verified exact output when Scenarios!C4=1 [ASSUMPTION]")
put_input(ws_val, 22, 6, 151.17, FMT_PRICE, "Bear Case Blended Implied Target (exact at Case=1; Perp DCF $134.96) [ASSUMPTION]")
put_formula(ws_val, 22, 7, "=C22*F22", FMT_PRICE)
ws_val.merge_cells("H22:I22")
ws_val["H22"] = "Pipeline attrition, steeper Farxiga/Lynparza LOE, China VBP, 12.0x exit / 2.0% g"
ws_val["H22"].font = FONT_NOTE

put_label(ws_val, 23, "Base Case (Case = 2)")
put_formula(ws_val, 23, 3, "=Scenarios!D70", FMT_PCT, is_link=True)
put_formula(ws_val, 23, 4, "='Income Statement'!K7", FMT_CURR_M, is_link=True)
put_formula(ws_val, 23, 5, "='Income Statement'!K19", FMT_PCT, is_link=True)
put_formula(ws_val, 23, 6, "=D12", FMT_PRICE, bold=True)
put_formula(ws_val, 23, 7, "=C23*F23", FMT_PRICE)
ws_val.merge_cells("H23:I23")
ws_val["H23"] = "$80.4B FY30E Ambition 2030, 30.5% IFRS / 36.7% Core EBIT margin, 14.0x / 2.5% g"
ws_val["H23"].font = FONT_NOTE

put_label(ws_val, 24, "Bull Case (Case = 3)")
put_formula(ws_val, 24, 3, "=Scenarios!E70", FMT_PCT, is_link=True)
put_input(ws_val, 24, 4, 88362.7, FMT_CURR_M, "Verified exact output when Scenarios!C4=3 [ASSUMPTION]")
put_input(ws_val, 24, 5, 0.3345, FMT_PCT, "Verified exact output when Scenarios!C4=3 [ASSUMPTION]")
put_input(ws_val, 24, 6, 250.81, FMT_PRICE, "Bull Case Blended Implied Target (exact at Case=3; Perp DCF $275.09) [ASSUMPTION]")
put_formula(ws_val, 24, 7, "=C24*F24", FMT_PRICE)
ws_val.merge_cells("H24:I24")
ws_val["H24"] = "$88.4B FY30E beat (Baxfendy, Sone-Ve, Datroway+ivonescimab, obesity), 16.0x / 3.0% g"
ws_val["H24"].font = FONT_NOTE

put_label(ws_val, 25, "Probability-Weighted Expected Value", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_val, 25, 3, "=SUM(C22:C24)", FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_val, 25, 7, "=SUM(G22:G24)", FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_val, 25, 8, "=G25/D14-1", FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
ws_val.cell(25, 9, "Implied Expected Return").font = FONT_NOTE

set_widths(ws_val, {"B": 46, "C": 14, "D": 15, "E": 14, "F": 15, "G": 16, "H": 28, "I": 22})

# Backfill Live Output Summary Table on Scenarios Tab (Rows 73..83)
set_banner(ws_sc, 73, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)", max_col=9)
style_col_headers(ws_sc, 74, ["Output Metric ($M / $/sh)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Terminal"], start_col=2)
sc_outputs = [
    ("Total Revenue ($M)",           IS_REV,      FMT_CURR_M, "Income Statement"),
    ("IFRS Operating Profit ($M)",   IS_EBIT,     FMT_CURR_M, "Income Statement"),
    ("IFRS Operating Margin (%)",    IS_EBIT_M,   FMT_PCT,    "Income Statement"),
    ("Core Operating Profit ($M)",   IS_CORE_EBIT,FMT_CURR_M, "Income Statement"),
    ("Core Operating Margin (%)",    IS_CORE_EBITM,FMT_PCT,   "Income Statement"),
    ("Reported EBITDA ($M)",         IS_EBITDA,   FMT_CURR_M, "Income Statement"),
    ("Core Diluted EPS ($/sh)",      IS_CORE_EPS, FMT_PRICE,  "Income Statement"),
    ("Economic Free Cash Flow ($M)", CF_FCF_ECON, FMT_CURR_M, "Cash Flow Statement"),
]
for idx, (lbl, srow, fmt, sht) in enumerate(sc_outputs):
    rr = 75 + idx
    put_label(ws_sc, rr, lbl, bold=(idx in (0, 3, 6, 7)))
    # FY25A = col E; FY26E..FY30E = cols G..K on statements -> map to cols C..H on Scenarios!
    for j, scol in enumerate(["E", "G", "H", "I", "J", "K"]):
        put_formula(ws_sc, rr, 3 + j, f"='{sht}'!{scol}{srow}", fmt, is_link=True, bold=(idx in (0, 3, 6, 7)))
    if fmt == FMT_PCT:
        put_formula(ws_sc, rr, 9, f"=H{rr}-C{rr}", "+0.0%;-0.0%;0.0%")
    else:
        put_formula(ws_sc, rr, 9, f"=(H{rr}/C{rr})^(1/5)-1", FMT_PCT)

put_label(ws_sc, 84, "Active DCF Implied Share Price (Perpetuity / Exit Multiple):", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_sc, 84, 3, "=DCF!C59", FMT_PRICE, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_sc, 84, 4, "=DCF!D59", FMT_PRICE, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
put_formula(ws_sc, 84, 5, "='Valuation Summary'!D12", FMT_PRICE, bold=True, is_link=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
ws_sc.merge_cells("F84:I84")
ws_sc["F84"] = "C84 = Perpetuity DCF | D84 = Exit Multiple DCF | E84 = Blended 12M Target"
ws_sc["F84"].font = FONT_NOTE

set_widths(ws_sc, {"B": 42, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 16, "I": 24})

# Freeze panes & print setup across all sheets
for ws in wb.worksheets:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT_PATH)
print(f"Saved integrated 9-tab model to: {OUT_PATH}")

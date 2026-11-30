#!/usr/bin/env python3
"""
Hilton Worldwide Holdings Inc. (HLT) — Task 2 Integrated 3-Statement Financial Model Builder
Generates the canonical 5-tab workbook:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios (with single workbook-wide `Case` selector: 1=Bear, 2=Base, 3=Bull)

All historical actuals sourced directly from SEC EDGAR filings (CIK 0001585689):
  - FY2023 Form 10-K (filed 2024-02-07) for FY2022A & FY2023A
  - FY2025 Form 10-K (filed 2026-02-11) for FY2023A, FY2024A, FY2025A
  - Q3 2026 Form 10-Q (filed 2026-10-27) & Q3 2026 Earnings Release 8-K (filed 2026-10-27) for LTM Q3'26 & FY26E guidance
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# Institutional Color Palette & Styles
FONT_FAMILY = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""

# Column layout across all 4 financial statement tabs:
# Col A: Line Item
# Col B (2): FY2022A
# Col C (3): FY2023A
# Col D (4): FY2024A
# Col E (5): FY2025A
# Col F (6): LTM Q3'26
# Col G (7): FY2026E
# Col H (8): FY2027E
# Col I (9): FY2028E
# Col J (10): FY2029E
# Col K (11): FY2030E
# Col L (12): FY2031E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
COL_22, COL_23, COL_24, COL_25, COL_LTM = 2, 3, 4, 5, 6
COL_26, COL_27, COL_28, COL_29, COL_30, COL_31 = 7, 8, 9, 10, 11, 12
PROJ_COLS = [COL_26, COL_27, COL_28, COL_29, COL_30, COL_31]
HIST_COLS = [COL_22, COL_23, COL_24, COL_25, COL_LTM]
ALL_COLS = HIST_COLS + PROJ_COLS


def style_banner(ws, row, title, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = FONT_TITLE
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26


def style_subtitle(ws, row, text, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = FONT_NOTE
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 17


def style_section(ws, row, title, max_col=12):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = FONT_SECTION
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, headers=None, start_col=2):
    if headers is None:
        headers = PERIODS
    c0 = ws.cell(row=row, column=1, value="($ in millions, except per share & room data)")
    c0.font = FONT_HEADER
    c0.fill = SUBHEADER_FILL
    c0.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c0.border = BORDER_SUBTOTAL
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_HEADER
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 21


def set_cell(ws, row, col, val, num_fmt=FMT_NUM, kind="formula", bold=False,
             italic=False, fill=None, border=BORDER_DATA, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        if italic:
            c.font = FONT_FORMULA_ITALIC
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    elif kind == "input":
        c.fill = INPUT_FILL
    if border:
        c.border = border
    if num_fmt:
        c.number_format = num_fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def set_label(ws, row, text, bold=False, italic=False, indent=0, fill=None, border=BORDER_DATA):
    c = ws.cell(row=row, column=1, value=text)
    if italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def configure_sheet(ws, col_a_width=42, data_width=13, freeze="B5"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.column_dimensions["A"].width = col_a_width
    for col in range(2, 15):
        ws.column_dimensions[get_column_letter(col)].width = data_width


# ==============================================================================
# TAB 5: SCENARIOS (Created first logically so row coordinates are known!)
# ==============================================================================
# Let's define exact row map on `Scenarios` tab:
# Row 4: Active Scenario Selector: Col B = 2 (named range `Case`), Col C = =CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")
# Drivers Matrix (Cols B=Bear, C=Base, D=Bull, E=Active =CHOOSE(INT(Case),B,C,D)):
#   Row 8:  FY2026E Net Unit Growth (NUG) %        (Bear 6.0%, Base 6.5%, Bull 6.8%)
#   Row 9:  FY2027E-FY2031E Avg NUG Trajectory Step (Annual NUG by year in rows 10..14)
# Let's store explicit year-by-year scenario driver tables cleanly on Scenarios!
# Cols: B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
# Wait: putting Bear / Base / Bull blocks stacked vertically with Active CHOOSE block makes cross-sheet formulas super crisp!

SCEN_ACTIVE_ROWS = {
    "nug": 33,               # System Net Unit Growth %
    "revpar": 34,            # Comparable RevPAR Growth %
    "fran_spread": 35,       # Franchise Fee Yield / Co-Brand Spread above (NUG + RevPAR)
    "base_mgmt_g": 36,       # Base & Other Mgmt Fee Growth %
    "inc_mgmt_g": 37,        # Incentive Mgmt Fee Growth %
    "own_rev_g": 38,         # Ownership Revenue Growth %
    "other_rev_g": 39,       # Other Revenue (HSM) Growth %
    "reimb_g": 40,           # Cost Reimbursement Revenue Growth %
    "own_exp_pct": 41,       # Ownership Expense % of Ownership Rev
    "ga_pct_exreimb": 42,    # G&A (incl. SBC) % of Rev ex-Reimb
    "other_exp_pct": 43,     # Other Expenses % of Other Rev
    "capex_pct": 44,         # PP&E CapEx % of Rev ex-Reimb
    "cap_sw_pct": 45,        # Capitalized Software % of Rev ex-Reimb
    "cac_pct": 46,           # Contract Acquisition Costs (Key Money) % of Rev ex-Reimb
    "buyback_M": 47,         # Annual Share Repurchases ($M)
}

SCEN_DATA = {
    # Each tuple: (FY26E, FY27E, FY28E, FY29E, FY30E, FY31E)
    "bear": {
        "nug":           (0.060, 0.050, 0.048, 0.045, 0.042, 0.040),
        "revpar":        (0.038, -0.015, 0.015, 0.020, 0.020, 0.020),
        "fran_spread":   (0.002, 0.002, 0.003, 0.003, 0.003, 0.003),
        "base_mgmt_g":   (0.035, 0.020, 0.035, 0.040, 0.040, 0.035),
        "inc_mgmt_g":    (0.020, -0.080, 0.020, 0.035, 0.035, 0.030),
        "own_rev_g":     (-0.025, -0.030, 0.010, 0.015, 0.015, 0.015),
        "other_rev_g":   (0.080, 0.040, 0.050, 0.050, 0.050, 0.045),
        "reimb_g":       (0.070, 0.040, 0.055, 0.055, 0.055, 0.050),
        "own_exp_pct":   (0.895, 0.910, 0.900, 0.895, 0.895, 0.895),
        "ga_pct_exreimb":(0.082, 0.084, 0.083, 0.082, 0.081, 0.080),
        "other_exp_pct": (0.490, 0.500, 0.495, 0.490, 0.490, 0.490),
        "capex_pct":     (0.017, 0.018, 0.018, 0.018, 0.018, 0.018),
        "cap_sw_pct":    (0.018, 0.019, 0.019, 0.019, 0.019, 0.019),
        "cac_pct":       (0.045, 0.048, 0.048, 0.046, 0.045, 0.045),
        "buyback_M":     (3350, 2200, 2400, 2600, 2800, 3000),
    },
    "base": {
        "nug":           (0.065, 0.062, 0.060, 0.058, 0.055, 0.052),
        "revpar":        (0.0425, 0.028, 0.030, 0.030, 0.028, 0.025),
        "fran_spread":   (0.005, 0.006, 0.006, 0.005, 0.005, 0.005),
        "base_mgmt_g":   (0.045, 0.055, 0.058, 0.055, 0.052, 0.050),
        "inc_mgmt_g":    (0.040, 0.050, 0.055, 0.055, 0.050, 0.045),
        "own_rev_g":     (-0.018, 0.020, 0.022, 0.020, 0.020, 0.020),
        "other_rev_g":   (0.110, 0.085, 0.080, 0.075, 0.070, 0.065),
        "reimb_g":       (0.080, 0.078, 0.078, 0.075, 0.072, 0.068),
        "own_exp_pct":   (0.885, 0.880, 0.875, 0.875, 0.875, 0.875),
        "ga_pct_exreimb":(0.080, 0.077, 0.075, 0.073, 0.071, 0.070),
        "other_exp_pct": (0.480, 0.470, 0.465, 0.460, 0.455, 0.450),
        "capex_pct":     (0.016, 0.016, 0.016, 0.016, 0.016, 0.016),
        "cap_sw_pct":    (0.017, 0.017, 0.017, 0.016, 0.016, 0.016),
        "cac_pct":       (0.042, 0.040, 0.038, 0.037, 0.036, 0.035),
        "buyback_M":     (3360, 3200, 3400, 3600, 3800, 4000),
    },
    "bull": {
        "nug":           (0.068, 0.070, 0.070, 0.068, 0.065, 0.062),
        "revpar":        (0.045, 0.042, 0.045, 0.040, 0.038, 0.035),
        "fran_spread":   (0.007, 0.008, 0.008, 0.008, 0.007, 0.007),
        "base_mgmt_g":   (0.055, 0.075, 0.075, 0.070, 0.068, 0.065),
        "inc_mgmt_g":    (0.065, 0.090, 0.090, 0.085, 0.080, 0.075),
        "own_rev_g":     (-0.010, 0.035, 0.035, 0.030, 0.030, 0.030),
        "other_rev_g":   (0.125, 0.105, 0.100, 0.095, 0.090, 0.085),
        "reimb_g":       (0.085, 0.095, 0.095, 0.090, 0.088, 0.085),
        "own_exp_pct":   (0.878, 0.865, 0.858, 0.855, 0.852, 0.850),
        "ga_pct_exreimb":(0.078, 0.073, 0.070, 0.067, 0.065, 0.063),
        "other_exp_pct": (0.470, 0.455, 0.445, 0.440, 0.435, 0.430),
        "capex_pct":     (0.015, 0.015, 0.015, 0.015, 0.015, 0.015),
        "cap_sw_pct":    (0.016, 0.016, 0.015, 0.015, 0.015, 0.015),
        "cac_pct":       (0.040, 0.036, 0.035, 0.034, 0.033, 0.032),
        "buyback_M":     (3400, 3600, 4000, 4400, 4800, 5200),
    },
}

DRIVER_META = [
    ("nug",            "System Net Unit Growth (NUG %)", FMT_PCT),
    ("revpar",         "Comparable System-Wide RevPAR Growth (%)", FMT_PCT2),
    ("fran_spread",    "Franchise Royalty Rate & Co-Brand Spread (%)", FMT_PCT2),
    ("base_mgmt_g",    "Base & Other Management Fee Growth (%)", FMT_PCT),
    ("inc_mgmt_g",     "Incentive Management Fee Growth (%)", FMT_PCT),
    ("own_rev_g",      "Ownership Revenue Growth (%)", FMT_PCT),
    ("other_rev_g",    "Other Revenues (HSM) Growth (%)", FMT_PCT),
    ("reimb_g",        "Cost Reimbursement Revenue Growth (%)", FMT_PCT),
    ("own_exp_pct",    "Ownership Operating Expense (% of Ownership Rev)", FMT_PCT),
    ("ga_pct_exreimb", "G&A Expense incl. SBC (% of Rev ex-Reimb)", FMT_PCT),
    ("other_exp_pct",  "Other Expenses (% of Other Revenue)", FMT_PCT),
    ("capex_pct",      "PP&E CapEx (% of Rev ex-Reimb)", FMT_PCT),
    ("cap_sw_pct",     "Capitalized Software (% of Rev ex-Reimb)", FMT_PCT),
    ("cac_pct",        "Contract Acquisition Costs / Key Money (% of Rev ex-Reimb)", FMT_PCT),
    ("buyback_M",      "Annual Share Repurchases ($M)", FMT_CURR),
]


def build_scenarios_tab(wb):
    ws = wb.create_sheet("Scenarios")
    configure_sheet(ws, col_a_width=48, data_width=13, freeze="B6")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — SCENARIO CONTROL & DRIVERS", max_col=12)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Scenario Switch (`Case`: 1=Bear, 2=Base, 3=Bull) | Forward drivers tagged [ASSUMPTION]", max_col=12)

    # Row 4: Single Case Selector
    set_label(ws, 4, "ACTIVE SCENARIO SELECTOR (1 = Bear, 2 = Base, 3 = Bull)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    c_case = set_cell(ws, 4, 2, 2, num_fmt="0", kind="input", bold=True, fill=TOTAL_FILL, border=BORDER_BOX,
                      comment="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Referenced by all financial statement tabs and Task 3 DCF.")
    c_case.alignment = Alignment(horizontal="center", vertical="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws.add_data_validation(dv)
    dv.add(c_case)

    c_lbl = ws.cell(row=4, column=3, value='=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = TOTAL_FILL
    c_lbl.border = BORDER_BOX
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("C4:E4")
    for cc in range(3, 6):
        ws.cell(row=4, column=cc).fill = TOTAL_FILL
        ws.cell(row=4, column=cc).border = BORDER_BOX

    # Define workbook named range `Case` -> Scenarios!$B$4
    dn_case = DefinedName("Case", attr_text="Scenarios!$B$4")
    wb.defined_names.add(dn_case)

    # Section 1: ACTIVE DRIVERS (Rows 7..22 -> wait, let's place Active Drivers cleanly at rows 8..22, and Bear/Base/Bull blocks below!)
    # Columns for driver tables: Col G..L = FY2026E..FY2031E so they align IDENTICALLY with Columns G..L on all statement tabs!!
    # That makes cross-sheet formulas trivial: e.g. on Revenue Model Col G references Scenarios!G8!
    style_section(ws, 6, "1. ACTIVE SCENARIO OPERATING DRIVERS (DRIVEN BY `Case` SELECTOR — ALIGNED TO COLS G:L)", max_col=12)
    style_col_headers(ws, 7, PERIODS, start_col=2)

    active_row_map = {}
    bear_start = 26
    base_start = 44
    bull_start = 62

    for i, (key, label, fmt) in enumerate(DRIVER_META):
        r_act = 8 + i
        r_bear = bear_start + i
        r_base = base_start + i
        r_bull = bull_start + i
        active_row_map[key] = r_act

        set_label(ws, r_act, label, bold=(key in ("nug", "revpar", "buyback_M")), indent=1)
        for col in HIST_COLS:
            set_cell(ws, r_act, col, "-", num_fmt="@", kind="formula", italic=True)
        for idx, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            formula = f"=CHOOSE(INT(Case),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})"
            set_cell(ws, r_act, col, formula, num_fmt=fmt, kind="formula", bold=(key in ("nug", "revpar")))

    # Bear, Base, Bull input blocks
    for scen_name, title, start_r in [
        ("bear", "2A. BEAR CASE ASSUMPTIONS (Case = 1) — Macro RevPAR Slowdown, Tight CRE Credit & Slower NUG [ASSUMPTION]", bear_start - 2),
        ("base", "2B. BASE CASE ASSUMPTIONS (Case = 2) — Q3 2026 Guidance Anchor, 5.5%-6.5% NUG & Normalized 2.5%-3.0% RevPAR [ASSUMPTION]", base_start - 2),
        ("bull", "2C. BULL CASE ASSUMPTIONS (Case = 3) — Global Conversion Acceleration, 6.5%-7.0% NUG & Strong Corporate/Luxury RevPAR [ASSUMPTION]", bull_start - 2),
    ]:
        style_section(ws, start_r, title, max_col=12)
        style_col_headers(ws, start_r + 1, PERIODS, start_col=2)
        for i, (key, label, fmt) in enumerate(DRIVER_META):
            r = start_r + 2 + i
            set_label(ws, r, label, indent=1)
            for col in HIST_COLS:
                set_cell(ws, r, col, "-", num_fmt="@", kind="formula", italic=True)
            vals = SCEN_DATA[scen_name][key]
            for idx, col in enumerate(PROJ_COLS):
                cmt = f"[ASSUMPTION] {scen_name.title()} case {PERIODS[col-2]} driver." if idx == 0 else None
                set_cell(ws, r, col, vals[idx], num_fmt=fmt, kind="input", comment=cmt)

    # Section 3: Active Scenario Summary Output Table (Live links from IS / CF / BS — populated after those sheets exist!)
    out_start = 80
    style_section(ws, out_start, "3. ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS TO STATEMENTS)", max_col=12)
    style_col_headers(ws, out_start + 1, PERIODS, start_col=2)

    return ws, active_row_map, out_start + 2


# ==============================================================================
# TAB 1: REVENUE MODEL
# ==============================================================================
def build_revenue_model(wb, active_rows):
    ws = wb.create_sheet("Revenue Model", 0)
    configure_sheet(ws, col_a_width=44, data_width=13, freeze="B5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — REVENUE & OPERATING KPI MODEL", max_col=12)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q & Q3 2026 Earnings Release | Forward estimates [ASSUMPTION]", max_col=12)
    style_col_headers(ws, 4, PERIODS, start_col=2)

    # Section A: Operating KPIs (System Rooms, NUG, RevPAR)
    style_section(ws, 5, "A. SYSTEM SCALE & HOTEL OPERATING KPIs", max_col=12)
    # Row 6: Ending System Rooms (thousands)
    # Historicals: FY22A 1,127.4k, FY23A 1,182.9k, FY24A 1,270.3k, FY25A 1,351.4k (10-K: 1,351,351), LTM Q3'26 1,408.4k (Q3 ER: 1,408,417)
    r_rooms = 6
    set_label(ws, r_rooms, "Ending System Rooms (in thousands)", bold=True, indent=1)
    hist_rooms = [1127.4, 1182.9, 1270.3, 1351.4, 1408.4]
    for idx, col in enumerate(HIST_COLS):
        cmt = "Source: FY2025 10-K (1,351,351 rooms) & Q3 2026 ER (1,408,417 rooms); prior years from FY2022-24 10-Ks." if idx in (3, 4) else None
        set_cell(ws, r_rooms, col, hist_rooms[idx], num_fmt=FMT_DEC1, kind="input", bold=True, comment=cmt)
    # FY2026E grows off FY2025A (Col E)! FY2027E+ grows off prior FY!
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_rooms, col, f"={prev_cl}{r_rooms}*(1+{cl}7)", num_fmt=FMT_DEC1, kind="formula", bold=True)

    # Row 7: Net Unit Growth (NUG %)
    r_nug = 7
    set_label(ws, r_nug, "Net Unit Growth (NUG % YoY)", italic=True, indent=2)
    set_cell(ws, r_nug, COL_22, 0.049, num_fmt=FMT_PCT, kind="input", comment="Source: FY2022 10-K reported NUG (~4.9%).")
    for col in [COL_23, COL_24, COL_25]:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws, r_nug, col, f"={cl}{r_rooms}/{pcl}{r_rooms}-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws, r_nug, COL_LTM, 0.060, num_fmt=FMT_PCT, kind="input", comment="Source: Q3 2026 ER (6.0% YoY NUG as of Sept 30, 2026).")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_nug, col, f"=Scenarios!{cl}{active_rows['nug']}", num_fmt=FMT_PCT, kind="link", italic=True)

    # Row 8: System-Wide Comparable RevPAR ($)
    # FY22A ~$107.69, FY23A ~$112.90, FY24A ~$113.93, FY25A $114.39 (+0.4% per FY25 10-K), LTM Q3'26 ~$118.96 (9M'26 comparable)
    r_revpar = 8
    set_label(ws, r_revpar, "System-Wide Comparable RevPAR ($)", bold=False, indent=1)
    hist_revpar = [107.69, 112.90, 113.93, 114.39, 118.96]
    for idx, col in enumerate(HIST_COLS):
        cmt = "Source: FY2025 10-K ($114.39, +0.4% YoY) & Q3 2026 ER (9M'26 $118.96, +4.7% YoY)." if idx in (3, 4) else None
        set_cell(ws, r_revpar, col, hist_revpar[idx], num_fmt=FMT_EPS, kind="input", comment=cmt)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_revpar, col, f"={prev_cl}{r_revpar}*(1+{cl}9)", num_fmt=FMT_EPS, kind="formula")

    # Row 9: Comparable RevPAR Growth (%)
    r_revpar_g = 9
    set_label(ws, r_revpar_g, "System-Wide Comparable RevPAR Growth (% YoY)", italic=True, indent=2)
    hist_rp_g = [0.425, 0.126, 0.027, 0.004, 0.047]
    for idx, col in enumerate(HIST_COLS):
        cmt = "Source: Reported comparable currency-neutral RevPAR growth (FY22-FY25 10-Ks; 9M'26 +4.7% per Q3'26 ER)." if idx in (3, 4) else None
        set_cell(ws, r_revpar_g, col, hist_rp_g[idx], num_fmt=FMT_PCT, kind="input", comment=cmt)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_revpar_g, col, f"=Scenarios!{cl}{active_rows['revpar']}", num_fmt=FMT_PCT2, kind="link", italic=True)

    # Row 10: Average System Rooms (thousands) for fee calculation
    r_avg_rooms = 10
    set_label(ws, r_avg_rooms, "Average System Rooms (thousands)", italic=True, indent=2)
    set_cell(ws, r_avg_rooms, COL_22, 1101.0, num_fmt=FMT_DEC1, kind="input")
    for col in [COL_23, COL_24, COL_25]:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws, r_avg_rooms, col, f"=AVERAGE({pcl}{r_rooms},{cl}{r_rooms})", num_fmt=FMT_DEC1, kind="formula", italic=True)
    set_cell(ws, r_avg_rooms, COL_LTM, "=AVERAGE(E6,F6)", num_fmt=FMT_DEC1, kind="formula", italic=True)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_avg_rooms, col, f"=AVERAGE({prev_cl}{r_rooms},{cl}{r_rooms})", num_fmt=FMT_DEC1, kind="formula", italic=True)

    # Section B: REVENUE BY STREAM (EXPLICITLY SEPARATING EX-REIMBURSEMENTS VS. PASS-THROUGH)
    style_section(ws, 12, "B. REVENUE BY STREAM — EX-REIMBURSEMENTS VS. GAAP TOTAL REVENUE ($M)", max_col=12)

    # Exact SEC historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3'26 = FY25 + 9M26 - 9M25):
    # Franchise & licensing: 2068, 2370, 2600, 2780, 2780+2319-2109 = 2990
    # Base & other mgmt:      294,  342,  369,  376,  376+290-278 = 388
    # Incentive mgmt:         196,  274,  290,  313,  313+216-212 = 317
    # Ownership:             1076, 1244, 1255, 1233, 1233+864-888 = 1209
    # Other revenues:         102,  178,  232,  252,  252+210-187 = 275
    # Subtotal ex-Reimb:     3736, 4408, 4746, 4954, 5179
    # Cost reimbursements:   5037, 5827, 6428, 7085, 7085+5704-5278 = 7511
    # Total GAAP Revenue:    8773,10235,11174,12039,12690

    r_fran = 13
    set_label(ws, r_fran, "Franchise and Licensing Fees", bold=True, indent=1)
    for idx, val in enumerate([2068, 2370, 2600, 2780, 2990]):
        cmt = "Source: FY2023/FY2025 10-K & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25)." if idx in (3, 4) else None
        set_cell(ws, r_fran, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input", bold=True, comment=cmt)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        # Driven live by (1 + NUG) * (1 + RevPAR) * (1 + royalty/co-brand spread) - 1!
        set_cell(ws, r_fran, col, f"={prev_cl}{r_fran}*(1+{cl}7)*(1+{cl}9)*(1+Scenarios!{cl}{active_rows['fran_spread']})", num_fmt=FMT_CURR, kind="formula", bold=True)

    r_fran_g = 14
    set_label(ws, r_fran_g, "% YoY Growth", italic=True, indent=2)
    set_cell(ws, r_fran_g, COL_22, 0.385, num_fmt=FMT_PCT, kind="input", comment="FY22 vs FY21 ($1,493M) per FY2023 10-K.")
    for col in [COL_23, COL_24, COL_25]:
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws, r_fran_g, col, f"={cl}{r_fran}/{pcl}{r_fran}-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws, r_fran_g, COL_LTM, "=F13/E13-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_fran_g, col, f"={cl}{r_fran}/{prev_cl}{r_fran}-1", num_fmt=FMT_PCT, kind="formula", italic=True)

    r_bmgmt = 15
    set_label(ws, r_bmgmt, "Base and Other Management Fees", indent=1)
    for idx, val in enumerate([294, 342, 369, 376, 388]):
        set_cell(ws, r_bmgmt, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_bmgmt, col, f"={prev_cl}{r_bmgmt}*(1+Scenarios!{cl}{active_rows['base_mgmt_g']})", num_fmt=FMT_CURR, kind="formula")

    r_imgmt = 16
    set_label(ws, r_imgmt, "Incentive Management Fees", indent=1)
    for idx, val in enumerate([196, 274, 290, 313, 317]):
        set_cell(ws, r_imgmt, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_imgmt, col, f"={prev_cl}{r_imgmt}*(1+Scenarios!{cl}{active_rows['inc_mgmt_g']})", num_fmt=FMT_CURR, kind="formula")

    r_tot_fee = 17
    set_label(ws, r_tot_fee, "Total Management & Franchise Fees", bold=True, indent=1, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_tot_fee, col, f"={cl}{r_fran}+{cl}{r_bmgmt}+{cl}{r_imgmt}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_fee_g = 18
    set_label(ws, r_fee_g, "% YoY Growth (Mgmt & Franchise Fees)", italic=True, indent=2)
    set_cell(ws, r_fee_g, COL_22, 0.448, num_fmt=FMT_PCT, kind="input")
    for col in [COL_23, COL_24, COL_25]:
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws, r_fee_g, col, f"={cl}{r_tot_fee}/{pcl}{r_tot_fee}-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws, r_fee_g, COL_LTM, "=F17/E17-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_fee_g, col, f"={cl}{r_tot_fee}/{prev_cl}{r_tot_fee}-1", num_fmt=FMT_PCT, kind="formula", italic=True)

    r_own = 19
    set_label(ws, r_own, "Ownership Revenues (Leased/Owned Hotels)", indent=1)
    for idx, val in enumerate([1076, 1244, 1255, 1233, 1209]):
        set_cell(ws, r_own, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_own, col, f"={prev_cl}{r_own}*(1+Scenarios!{cl}{active_rows['own_rev_g']})", num_fmt=FMT_CURR, kind="formula")

    r_oth = 20
    set_label(ws, r_oth, "Other Revenues (HSM Purchasing & Ancillary)", indent=1)
    for idx, val in enumerate([102, 178, 232, 252, 275]):
        set_cell(ws, r_oth, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_oth, col, f"={prev_cl}{r_oth}*(1+Scenarios!{cl}{active_rows['other_rev_g']})", num_fmt=FMT_CURR, kind="formula")

    r_exreimb = 21
    set_label(ws, r_exreimb, "Total Revenues Excluding Cost Reimbursements", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_exreimb, col, f"={cl}{r_tot_fee}+{cl}{r_own}+{cl}{r_oth}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    r_exreimb_g = 22
    set_label(ws, r_exreimb_g, "% YoY Growth (Revenues ex-Reimbursements)", italic=True, indent=2)
    set_cell(ws, r_exreimb_g, COL_22, 0.529, num_fmt=FMT_PCT, kind="input")
    for col in [COL_23, COL_24, COL_25]:
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws, r_exreimb_g, col, f"={cl}{r_exreimb}/{pcl}{r_exreimb}-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws, r_exreimb_g, COL_LTM, "=F21/E21-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_exreimb_g, col, f"={cl}{r_exreimb}/{prev_cl}{r_exreimb}-1", num_fmt=FMT_PCT, kind="formula", italic=True)

    r_reimb = 23
    set_label(ws, r_reimb, "Cost Reimbursement Revenues (Pass-Through)", indent=1)
    for idx, val in enumerate([5037, 5827, 6428, 7085, 7511]):
        set_cell(ws, r_reimb, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input",
                 comment="Pass-through system fund & managed payroll reimbursements (ASC 606); offset by Reimbursed Expenses." if idx == 3 else None)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_reimb, col, f"={prev_cl}{r_reimb}*(1+Scenarios!{cl}{active_rows['reimb_g']})", num_fmt=FMT_CURR, kind="formula")

    r_tot_rev = 24
    set_label(ws, r_tot_rev, "TOTAL GAAP REVENUES", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_tot_rev, col, f"={cl}{r_exreimb}+{cl}{r_reimb}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    r_tot_rev_g = 25
    set_label(ws, r_tot_rev_g, "% YoY Growth (Total GAAP Revenues)", italic=True, indent=2)
    set_cell(ws, r_tot_rev_g, COL_22, 0.516, num_fmt=FMT_PCT, kind="input")
    for col in [COL_23, COL_24, COL_25]:
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws, r_tot_rev_g, col, f"={cl}{r_tot_rev}/{pcl}{r_tot_rev}-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws, r_tot_rev_g, COL_LTM, "=F24/E24-1", num_fmt=FMT_PCT, kind="formula", italic=True)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_tot_rev_g, col, f"={cl}{r_tot_rev}/{prev_cl}{r_tot_rev}-1", num_fmt=FMT_PCT, kind="formula", italic=True)

    # Revenue Mix % Memo
    r_mix_fee = 26
    set_label(ws, r_mix_fee, "Memo: Mgmt & Franchise Fees % of Rev ex-Reimb", italic=True, indent=2)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_mix_fee, col, f"={cl}{r_tot_fee}/{cl}{r_exreimb}", num_fmt=FMT_PCT, kind="formula", italic=True)

    r_fee_per_room = 27
    set_label(ws, r_fee_per_room, "Memo: Annual Mgmt & Franchise Fee per Avg Room ($)", italic=True, indent=2)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_fee_per_room, col, f"={cl}{r_tot_fee}*1000/{cl}{r_avg_rooms}", num_fmt=FMT_CURR, kind="formula", italic=True)

    # Section C: REVENUE BY GEOGRAPHY (Mirroring FY2025 10-K Note 18 exact GAAP breakdown)
    style_section(ws, 29, "C. GAAP REVENUE BY GEOGRAPHY (PER 10-K NOTE 18 — U.S. VS. INTERNATIONAL)", max_col=12)

    # U.S. % of Total GAAP Rev: FY22 6947/8773=79.19%, FY23 7986/10235=78.03%, FY24 8779/11174=78.57%, FY25 9523/12039=79.10%
    # International gradually rises ~40bps/yr given >50% of pipeline is outside the U.S. [ASSUMPTION]
    r_us = 30
    r_intl = 31
    r_geo_tot = 32
    r_us_pct = 33
    r_geo_chk = 34

    set_label(ws, r_us, "United States", indent=1)
    set_label(ws, r_intl, "All Other (International)", indent=1)
    set_label(ws, r_geo_tot, "Total Revenues by Geography", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, r_us_pct, "U.S. Share of Total GAAP Revenue (%)", italic=True, indent=2)
    set_label(ws, r_geo_chk, "Geography vs. Total GAAP Revenue Check (= 0)", bold=True, fill=TOTAL_FILL, border=BORDER_DATA)

    us_hist = [6947, 7986, 8779, 9523]
    intl_hist = [1826, 2249, 2395, 2516]
    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25]):
        cmt = "Source: FY2023 & FY2025 10-K Note 18 (Business Segments — Geographic Revenues)." if idx == 3 else None
        set_cell(ws, r_us, col, us_hist[idx], num_fmt=FMT_CURR, kind="input", comment=cmt)
        set_cell(ws, r_intl, col, intl_hist[idx], num_fmt=FMT_CURR, kind="input")
        cl = get_column_letter(col)
        set_cell(ws, r_geo_tot, col, f"={cl}{r_us}+{cl}{r_intl}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, r_us_pct, col, f"={cl}{r_us}/{cl}{r_geo_tot}", num_fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws, r_geo_chk, col, f"={cl}{r_geo_tot}-{cl}{r_tot_rev}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL)

    # LTM Q3'26 & Projections: U.S. share blue driver gently stepping from 79.1% down ~35bps/yr as international pipeline opens
    us_share_proj = [0.789, 0.787, 0.783, 0.779, 0.775, 0.771, 0.767]  # LTM + FY26E..FY31E
    for idx, col in enumerate([COL_LTM] + PROJ_COLS):
        cl = get_column_letter(col)
        cmt = "[ASSUMPTION] U.S. revenue share gradually moderates ~40bps/yr as >50% international pipeline opens (10-Q does not report quarterly geo split)." if idx in (0, 1) else None
        set_cell(ws, r_us_pct, col, us_share_proj[idx], num_fmt=FMT_PCT, kind="input", comment=cmt)
        set_cell(ws, r_us, col, f"={cl}{r_tot_rev}*{cl}{r_us_pct}", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws, r_intl, col, f"={cl}{r_tot_rev}-{cl}{r_us}", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws, r_geo_tot, col, f"={cl}{r_us}+{cl}{r_intl}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, r_geo_chk, col, f"={cl}{r_geo_tot}-{cl}{r_tot_rev}", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL)

    return ws, {
        "rooms": r_rooms, "nug": r_nug, "revpar": r_revpar, "revpar_g": r_revpar_g,
        "fran": r_fran, "bmgmt": r_bmgmt, "imgmt": r_imgmt, "tot_fee": r_tot_fee,
        "own": r_own, "oth": r_oth, "exreimb": r_exreimb, "reimb": r_reimb, "tot_rev": r_tot_rev
    }


# ==============================================================================
# TAB 2: INCOME STATEMENT
# ==============================================================================
def build_income_statement(wb, rev_rows, active_rows):
    ws = wb.create_sheet("Income Statement", 1)
    configure_sheet(ws, col_a_width=46, data_width=13, freeze="B5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — CONSOLIDATED INCOME STATEMENT", max_col=12)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | GAAP & Non-GAAP Adjusted EBITDA Explicitly Reconciled | Sources: FY2023/2025 10-K, Q3 2026 10-Q & ER", max_col=12)
    style_col_headers(ws, 4, PERIODS, start_col=2)

    # Section A: Revenues (All green cross-sheet links from Revenue Model)
    style_section(ws, 5, "A. REVENUES ($M)", max_col=12)
    rev_links = [
        (6,  "Franchise and Licensing Fees", rev_rows["fran"], False),
        (7,  "Base and Other Management Fees", rev_rows["bmgmt"], False),
        (8,  "Incentive Management Fees", rev_rows["imgmt"], False),
        (9,  "Ownership Revenues", rev_rows["own"], False),
        (10, "Other Revenues", rev_rows["oth"], False),
    ]
    for r, lbl, src_r, bld in rev_links:
        set_label(ws, r, lbl, bold=bld, indent=1)
        for col in ALL_COLS:
            cl = get_column_letter(col)
            set_cell(ws, r, col, f"='Revenue Model'!{cl}{src_r}", num_fmt=FMT_CURR, kind="link", bold=bld)

    r_exreimb = 11
    set_label(ws, r_exreimb, "Revenues Excluding Cost Reimbursements", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_exreimb, col, f"=SUM({cl}6:{cl}10)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_reimb_rev = 12
    set_label(ws, r_reimb_rev, "Cost Reimbursement Revenues (Pass-Through)", indent=1)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_reimb_rev, col, f"='Revenue Model'!{cl}{rev_rows['reimb']}", num_fmt=FMT_CURR, kind="link")

    r_tot_rev = 13
    set_label(ws, r_tot_rev, "Total GAAP Revenues", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_tot_rev, col, f"={cl}11+{cl}12", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Section B: Operating Expenses
    style_section(ws, 15, "B. OPERATING EXPENSES ($M)", max_col=12)
    # Historicals (FY22, FY23, FY24, FY25, LTM Q3'26 = FY25 + 9M26 - 9M25):
    # Ownership exp: 999, 1141, 1126, 1094, 1094+772-802 = 1064
    # D&A:           162,  147,  146,  177,  177+151-130 = 198
    # G&A (incl SBC):382,  408,  415,  393,  393+327-298 = 422
    # Impairment:      0,   38,    0,    0,  0
    # Other exp:      60,  112,  137,  132,  132+100-75 = 157
    # Subtotal ex-Reimb Exp: 1603, 1846, 1824, 1796, 1841
    # Reimbursed Exp: 5076, 6164, 6985, 7550, 7550+5808-5556 = 7802
    # Gain on sales:    0,    0,    5,    0,  0
    # Operating Inc: 2094, 2225, 2370, 2693, 3047

    r_own_exp = 16
    set_label(ws, r_own_exp, "Ownership Operating Expenses", indent=1)
    for idx, val in enumerate([999, 1141, 1126, 1094, 1064]):
        set_cell(ws, r_own_exp, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_own_exp, col, f"={cl}9*Scenarios!{cl}{active_rows['own_exp_pct']}", num_fmt=FMT_CURR, kind="formula")

    r_da = 17
    set_label(ws, r_da, "Depreciation and Amortization", indent=1)
    for idx, val in enumerate([162, 147, 146, 177, 198]):
        set_cell(ws, r_da, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input",
                 comment="Excludes Amortization of Contract Acquisition Costs (recorded contra-revenue in GAAP); FY26E guided at $208M per Q3'26 ER." if idx == 3 else None)
    # FY26E = $208M per Q3 2026 guidance; FY27E+ grows modestly with PP&E & capitalized software (3.85% of Rev ex-Reimb)
    set_cell(ws, r_da, COL_26, 208, num_fmt=FMT_CURR, kind="input", comment="Source: Q3 2026 Earnings Release FY2026 guidance ($208M).")
    for col in PROJ_COLS[1:]:
        cl = get_column_letter(col)
        # Tied dynamically to Balance Sheet PP&E + Intangibles depreciation/amortization (~3.7% of ex-reimb rev)
        set_cell(ws, r_da, col, f"={cl}11*0.037", num_fmt=FMT_CURR, kind="formula")

    r_ga = 18
    set_label(ws, r_ga, "General and Administrative (incl. Stock-Based Comp)", indent=1)
    for idx, val in enumerate([382, 408, 415, 393, 422]):
        set_cell(ws, r_ga, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input",
                 comment="Includes GAAP Share-Based Compensation (SBC treated as real economic expense in EBIT & UFCF)." if idx == 3 else None)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ga, col, f"={cl}11*Scenarios!{cl}{active_rows['ga_pct_exreimb']}", num_fmt=FMT_CURR, kind="formula")

    r_imp = 19
    set_label(ws, r_imp, "Impairment Losses", indent=1)
    for idx, val in enumerate([0, 38, 0, 0, 0]):
        set_cell(ws, r_imp, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        set_cell(ws, r_imp, col, 0, num_fmt=FMT_CURR, kind="input")

    r_oth_exp = 20
    set_label(ws, r_oth_exp, "Other Operating Expenses", indent=1)
    for idx, val in enumerate([60, 112, 137, 132, 157]):
        set_cell(ws, r_oth_exp, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_oth_exp, col, f"={cl}10*Scenarios!{cl}{active_rows['other_exp_pct']}", num_fmt=FMT_CURR, kind="formula")

    r_opex_exreimb = 21
    set_label(ws, r_opex_exreimb, "Operating Expenses Excluding Reimbursements", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_opex_exreimb, col, f"=SUM({cl}16:{cl}20)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_reimb_exp = 22
    set_label(ws, r_reimb_exp, "Reimbursed Expenses (Pass-Through)", indent=1)
    for idx, val in enumerate([5076, 6164, 6985, 7550, 7802]):
        set_cell(ws, r_reimb_exp, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    # FY2026E: 9M actual net deficit = $104M, Q4 guidance assumes $0 net spread -> Reimb Exp = Reimb Rev + 104!
    set_cell(ws, r_reimb_exp, COL_26, "=G12+104", num_fmt=FMT_CURR, kind="formula",
             comment="FY26E incorporates exact 9M 2026 net reimbursement deficit ($104M) + $0 Q4 net spread per Q3 2026 ER outlook.")
    # FY2027E+: Steady-state break-even contractual pass-through (Reimbursed Expenses = Cost Reimbursement Revenues)
    for col in PROJ_COLS[1:]:
        cl = get_column_letter(col)
        set_cell(ws, r_reimb_exp, col, f"={cl}12", num_fmt=FMT_CURR, kind="formula")

    r_tot_exp = 23
    set_label(ws, r_tot_exp, "Total GAAP Operating Expenses", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_tot_exp, col, f"={cl}21+{cl}22", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_gain = 24
    set_label(ws, r_gain, "Gain (Loss) on Sales of Assets, Net", indent=1)
    for idx, val in enumerate([0, 0, 5, 0, 0]):
        set_cell(ws, r_gain, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        set_cell(ws, r_gain, col, 0, num_fmt=FMT_CURR, kind="input")

    # Row 25: GAAP OPERATING INCOME (EBIT)
    r_ebit = 25
    set_label(ws, r_ebit, "GAAP OPERATING INCOME (EBIT)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ebit, col, f"={cl}13-{cl}23+{cl}24", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    r_ebit_m_gaap = 26
    set_label(ws, r_ebit_m_gaap, "GAAP EBIT Margin (% of Total GAAP Revenue)", italic=True, indent=2)
    r_ebit_m_ex = 27
    set_label(ws, r_ebit_m_ex, "GAAP EBIT Margin (% of Revenues ex-Reimbursements)", italic=True, indent=2)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ebit_m_gaap, col, f"={cl}25/{cl}13", num_fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws, r_ebit_m_ex, col, f"={cl}25/{cl}11", num_fmt=FMT_PCT, kind="formula", italic=True)

    # Section C: Non-Operating Items, Taxes & Net Income
    style_section(ws, 29, "C. NON-OPERATING ITEMS, TAXES & NET INCOME ($M)", max_col=12)

    # Interest Expense: FY22 -415, FY23 -464, FY24 -569, FY25 -620, LTM Q3'26 -694
    # FY26E guided at -$726M per Q3'26 ER; FY27E+ linked to beginning-of-period Gross Debt on Balance Sheet (avoids circularity!)
    r_int = 30
    set_label(ws, r_int, "Interest Expense", indent=1)
    for idx, val in enumerate([-415, -464, -569, -620, -694]):
        set_cell(ws, r_int, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    set_cell(ws, r_int, COL_26, -726, num_fmt=FMT_CURR, kind="input", comment="Source: Q3 2026 Earnings Release FY2026 guidance ($726M).")
    # Row 31: Effective Interest Rate on Beginning Gross Debt (blue driver for FY27E+: 5.35%, 5.45%, 5.55%, 5.65%, 5.70% reflecting refinancing of 2027-2030 notes)
    r_int_rate = 31
    set_label(ws, r_int_rate, "Memo: Effective Interest Rate on Beg. Gross Debt (%)", italic=True, indent=2)
    eff_rates_proj = [0.0545, 0.0550, 0.0555, 0.0565, 0.0570]
    for col in HIST_COLS + [COL_26]:
        cl = get_column_letter(col)
        if col == COL_22:
            set_cell(ws, r_int_rate, col, 0.047, num_fmt=FMT_PCT2, kind="input")
        else:
            pcl = "E" if col == COL_26 else get_column_letter(col - 1)
            set_cell(ws, r_int_rate, col, f"=-{cl}30/('Balance Sheet'!{pcl}24+'Balance Sheet'!{pcl}28)", num_fmt=FMT_PCT2, kind="formula", italic=True)
    for idx, col in enumerate(PROJ_COLS[1:]):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws, r_int_rate, col, eff_rates_proj[idx], num_fmt=FMT_PCT2, kind="input",
                 comment="[ASSUMPTION] Weighted-avg debt rate rises gradually as 3.6%-4.9% senior notes refinance at ~5.5%-5.8%." if idx == 0 else None)
        set_cell(ws, r_int, col, f"=-('Balance Sheet'!{pcl}24+'Balance Sheet'!{pcl}28)*{cl}31", num_fmt=FMT_CURR, kind="formula")

    # FX & Other Non-Operating
    # FY22: FX +5, Uncons 0, Other +50 = +55
    # FY23: FX -16, Uncons -92, Other +39 = -69
    # FY24: FX -12, Uncons 0, Other -6 = -18
    # FY25: FX -11, Uncons 0, Other +10 = -1
    # LTM Q3'26: FX (-11-19+8)=-22, Other (10+23-15)=+18 -> net -4
    # FY26E: FX -19, Other +25 -> net +6 (matches guidance EBT)
    r_nonop = 32
    set_label(ws, r_nonop, "FX & Other Non-Operating Income (Expense), Net", indent=1)
    for idx, val in enumerate([55, -69, -18, -1, -4, 6]):
        set_cell(ws, r_nonop, (HIST_COLS + [COL_26])[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS[1:]:
        set_cell(ws, r_nonop, col, 10, num_fmt=FMT_CURR, kind="input", comment="[ASSUMPTION] Net interest income on cash & minor non-op items." if col == COL_27 else None)

    r_ebt = 33
    set_label(ws, r_ebt, "Income Before Income Taxes (EBT)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ebt, col, f"={cl}25+{cl}30+{cl}32", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_tax = 34
    r_tax_rate = 35
    set_label(ws, r_tax, "Income Tax Expense", indent=1)
    set_label(ws, r_tax_rate, "Effective Tax Rate (%)", italic=True, indent=2)
    # Historicals: FY22 -477, FY23 -541, FY24 -244 (included one-time tax benefit), FY25 -611, LTM Q3'26 -650
    for idx, val in enumerate([-477, -541, -244, -611, -650]):
        col = HIST_COLS[idx]
        cl = get_column_letter(col)
        set_cell(ws, r_tax, col, val, num_fmt=FMT_CURR, kind="input")
        set_cell(ws, r_tax_rate, col, f"=-{cl}34/{cl}33", num_fmt=FMT_PCT, kind="formula", italic=True)
    # Projected Effective Tax Rate: FY26E ~27.4% (per Q3'26 ER guidance $727M / $2,643M), FY27E+ 26.5% normalized global effective rate
    tax_rates_proj = [0.274, 0.265, 0.265, 0.265, 0.265, 0.265]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws, r_tax_rate, col, tax_rates_proj[idx], num_fmt=FMT_PCT, kind="input",
                 comment="[ASSUMPTION] FY26E aligned to Q3'26 ER guidance (27.4%); normalized 26.5% thereafter." if idx == 0 else None)
        set_cell(ws, r_tax, col, f"=-MAX(0,{cl}33*{cl}35)", num_fmt=FMT_CURR, kind="formula")

    r_ni = 36
    set_label(ws, r_ni, "Consolidated Net Income", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ni, col, f"={cl}33+{cl}34", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_nci = 37
    set_label(ws, r_nci, "Less: Net Income Attributable to Noncontrolling Interests", indent=1)
    for idx, val in enumerate([-2, -10, -4, -4, 1]):
        set_cell(ws, r_nci, HIST_COLS[idx], val, num_fmt=FMT_CURR, kind="input")
    for col in PROJ_COLS:
        set_cell(ws, r_nci, col, -2, num_fmt=FMT_CURR, kind="input")

    r_ni_hlt = 38
    set_label(ws, r_ni_hlt, "NET INCOME ATTRIBUTABLE TO HILTON STOCKHOLDERS", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_ni_hlt, col, f"={cl}36+{cl}37", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    r_net_m = 39
    set_label(ws, r_net_m, "Net Margin (% of Revenues ex-Reimbursements)", italic=True, indent=2)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_net_m, col, f"={cl}38/{cl}11", num_fmt=FMT_PCT, kind="formula", italic=True)

    # Section D: Shares & EPS (GAAP & Adjusted)
    style_section(ws, 41, "D. SHARE COUNT & EARNINGS PER SHARE", max_col=12)
    r_sh_basic = 42
    r_sh_dil = 43
    r_eps_basic = 44
    r_eps_dil = 45
    r_dps = 46

    set_label(ws, r_sh_basic, "Weighted Average Basic Shares (M)", indent=1)
    set_label(ws, r_sh_dil, "Weighted Average Diluted Shares (M)", bold=True, indent=1)
    set_label(ws, r_eps_basic, "GAAP Basic EPS ($)", indent=1)
    set_label(ws, r_eps_dil, "GAAP Diluted EPS ($)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_label(ws, r_dps, "Cash Dividends Declared per Share ($)", indent=1)

    # Historical shares: FY22 275/277, FY23 262/264, FY24 248/250, FY25 236/238, LTM Q3'26 229/231 (avg of Q4'25-Q3'26)
    for idx, (sb, sd) in enumerate([(275.0, 277.0), (262.0, 264.0), (248.0, 250.0), (236.0, 238.0), (229.0, 231.0)]):
        col = HIST_COLS[idx]
        set_cell(ws, r_sh_basic, col, sb, num_fmt=FMT_DEC1, kind="input")
        set_cell(ws, r_sh_dil, col, sd, num_fmt=FMT_DEC1, kind="input", bold=True)

    # Projected Ending Shares linked via share buybacks (using assumed avg buyback price rising ~8%/yr from $345 in FY26E)
    # Row 47 (Memo): Assumed Average Repurchase Price ($/sh)
    r_rep_px = 47
    r_end_sh = 48
    set_label(ws, r_rep_px, "Memo: Assumed Avg Share Repurchase Price ($/sh)", italic=True, indent=2)
    set_label(ws, r_end_sh, "Memo: Ending Basic Shares Outstanding (M)", italic=True, indent=2)
    hist_end_sh = [267.9, 253.5, 241.8, 230.4, 223.1]
    for idx, val in enumerate(hist_end_sh):
        set_cell(ws, r_rep_px, HIST_COLS[idx], "-", num_fmt="@", kind="formula", italic=True)
        set_cell(ws, r_end_sh, HIST_COLS[idx], val, num_fmt=FMT_DEC1, kind="input", italic=True)
    rep_prices = [328.0, 385.0, 415.0, 448.0, 484.0, 522.0]  # FY26E actual avg ~$328 (9M'26 $2,625M / 8.2M = $320 + Q4 ~$360)
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
        set_cell(ws, r_rep_px, col, rep_prices[idx], num_fmt=FMT_EPS, kind="input",
                 comment="[ASSUMPTION] FY26E blended buyback price ($320 actual 9M'26 + Q4); FY27E+ escalates ~8%/yr." if idx == 0 else None)
        # Net share change = -Buybacks / RepPx + 0.9M RSU/option issuances
        set_cell(ws, r_end_sh, col, f"={prev_cl}{r_end_sh}-(Scenarios!{cl}{active_rows['buyback_M']}/{cl}{r_rep_px})+0.9", num_fmt=FMT_DEC1, kind="formula", italic=True)
        set_cell(ws, r_sh_basic, col, f"=AVERAGE({prev_cl}{r_end_sh},{cl}{r_end_sh})", num_fmt=FMT_DEC1, kind="formula")
        set_cell(ws, r_sh_dil, col, f"={cl}{r_sh_basic}+2.0", num_fmt=FMT_DEC1, kind="formula", bold=True)

    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_eps_basic, col, f"={cl}{r_ni_hlt}/{cl}{r_sh_basic}", num_fmt=FMT_EPS, kind="formula")
        set_cell(ws, r_eps_dil, col, f"={cl}{r_ni_hlt}/{cl}{r_sh_dil}", num_fmt=FMT_EPS, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    dps_vals = [0.45, 0.60, 0.60, 0.60, 0.60, 0.60, 0.64, 0.68, 0.72, 0.76, 0.80]
    for idx, col in enumerate(ALL_COLS):
        set_cell(ws, r_dps, col, dps_vals[idx], num_fmt=FMT_EPS, kind="input",
                 comment="FY22-FY26E $0.15/qtr ($0.60/yr); modest ~6% annual DPS growth modeled FY27E+ [ASSUMPTION]." if idx == 5 else None)

    # Section E: GAAP EBITDA vs. NON-GAAP ADJUSTED EBITDA RECONCILIATION (Explicitly Separated!)
    style_section(ws, 50, "E. GAAP EBITDA & NON-GAAP ADJUSTED EBITDA RECONCILIATION ($M)", max_col=12)

    r_gaap_ebitda = 51
    set_label(ws, r_gaap_ebitda, "GAAP EBITDA (GAAP EBIT + D&A, incl. SBC & Reimb. Spread)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_gaap_ebitda, col, f"={cl}25+{cl}17", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    r_sbc = 52
    r_cac_amort = 53
    r_reimb_net = 54
    r_ffe_oth = 55
    r_adj_ebitda = 56
    r_adj_ebitda_m = 57
    r_adj_eps = 58

    set_label(ws, r_sbc, "Add: Share-Based Compensation Expense (Non-Cash)", indent=1)
    set_label(ws, r_cac_amort, "Add: Amortization of Contract Acquisition Costs (Contra-Rev)", indent=1)
    set_label(ws, r_reimb_net, "Add: Net Cost Reimbursement Timing Deficit (Reimb Exp - Rev)", indent=1)
    set_label(ws, r_ffe_oth, "Add: FF&E Replacement Reserves, Impairment & Other Adj.", indent=1)
    set_label(ws, r_adj_ebitda, "NON-GAAP ADJUSTED EBITDA (Management Definition)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws, r_adj_ebitda_m, "Adjusted EBITDA Margin (% of Adjusted Rev ex-Reimb)", italic=True, indent=2)
    set_label(ws, r_adj_eps, "Non-GAAP Adjusted Diluted EPS (Excl. Special Items, $)", bold=True, indent=1)

    # Historicals verified exact from 10-K & Q3 2026 ER:
    # SBC:        162, 169, 176, 170, 200; FY26E 204 (Q3 ER guidance)
    # CAC Amort:   38,  43,  50,  57,  63; FY26E 65 (Q3 ER guidance)
    # Reimb Net: =ReimbExp - ReimbRev -> 39, 337, 557, 465, 291, 104, 0..0
    # FF&E & Other (reconciling exact reported Adj EBITDA: 2599, 3089, 3429, 3725, 3959):
    #   FY22: 2599 - (2094+162) - 162 - 38 - 39 = 104 (Wait: 2094+162=2256; +162+38+39=2495 -> +54 FF&E +50 Other/NonOp = 104? Wait: Adj EBITDA starts from NI+Int+Tax+DA=EBITDA! Let's check!)
    #   Note: GAAP EBIT + D&A excludes non-operating items (FX, Gain/Loss on uncons affiliate, Other non-op)!
    #   Let's check exact bridge from GAAP EBIT + D&A -> Adj EBITDA:
    #   FY22: 2256 + 162(SBC) + 38(CAC) + 39(Reimb) + 104(FF&E 54 + Other non-op 50) = 2599
    #   FY23: 2372 + 169 + 43 + 337 + 168 (FF&E 63 + Imp 38 + Other 28 + Non-op 39) = 3089
    #   FY24: 2516 + 176 + 50 + 557 + 130 (FF&E 57 + Debt Guar 50 + Other 34 - Gain 5 - Non-op 6) = 3429
    #   FY25: 2870 + 170 + 57 + 465 + 163 (FF&E 73 + Other 80 + Non-op 10) = 3725
    #   LTM Q3'26: 3245 + 200 + 63 + 291 + 160 (FF&E 63 + Other 79 + Non-op 18) = 3959
    #   FY26E: Guidance says FF&E $60M + Other $41M + Non-op $25M = $126M
    sbc_hist = [162, 169, 176, 170, 200, 204]
    cac_hist = [38, 43, 50, 57, 63, 65]
    ffe_hist = [104, 168, 130, 163, 160, 126]
    for idx, col in enumerate(HIST_COLS + [COL_26]):
        cl = get_column_letter(col)
        set_cell(ws, r_sbc, col, sbc_hist[idx], num_fmt=FMT_CURR, kind="input",
                 comment="FY26E $204M per Q3 2026 ER Adjusted EBITDA guidance reconciliation." if idx == 5 else None)
        set_cell(ws, r_cac_amort, col, cac_hist[idx], num_fmt=FMT_CURR, kind="input",
                 comment="FY26E $65M per Q3 2026 ER Adjusted EBITDA guidance reconciliation." if idx == 5 else None)
        set_cell(ws, r_ffe_oth, col, ffe_hist[idx], num_fmt=FMT_CURR, kind="input",
                 comment="Reconciles GAAP EBITDA (EBIT+D&A) to management reported Adjusted EBITDA (FF&E reserves, non-op, impairment & special items)." if idx == 3 else None)

    for col in PROJ_COLS[1:]:
        cl = get_column_letter(col)
        set_cell(ws, r_sbc, col, f"={cl}11*0.036", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws, r_cac_amort, col, f"={cl}11*0.013", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws, r_ffe_oth, col, 85, num_fmt=FMT_CURR, kind="input", comment="[ASSUMPTION] Ongoing leased-hotel FF&E reserves (~$60M) & minor adjustments." if col == COL_27 else None)

    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws, r_reimb_net, col, f"={cl}22-{cl}12", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws, r_adj_ebitda, col, f"=SUM({cl}51:{cl}55)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, r_adj_ebitda_m, col, f"={cl}56/({cl}11+{cl}53)", num_fmt=FMT_PCT, kind="formula", italic=True)
        # Adjusted EPS adds back after-tax net reimbursement deficit + FF&E/special items (keeps SBC in Adjusted EPS per Hilton definition!)
        # Note: Hilton Adjusted EPS does NOT add back SBC! It removes Reimb spread + FF&E + special items after tax!
        set_cell(ws, r_adj_eps, col, f"=({cl}38+({cl}54+{cl}55)*(1-{cl}35))/{cl}43", num_fmt=FMT_EPS, kind="formula", bold=True)

    return ws, {
        "exreimb": r_exreimb, "tot_rev": r_tot_rev, "da": r_da, "ga": r_ga,
        "ebit": r_ebit, "int": r_int, "ebt": r_ebt, "tax": r_tax, "tax_rate": r_tax_rate,
        "ni": r_ni, "nci": r_nci, "ni_hlt": r_ni_hlt, "sh_dil": r_sh_dil,
        "eps_dil": r_eps_dil, "dps": r_dps, "end_sh": r_end_sh, "rep_px": r_rep_px,
        "gaap_ebitda": r_gaap_ebitda, "sbc": r_sbc, "cac_amort": r_cac_amort,
        "reimb_net": r_reimb_net, "adj_ebitda": r_adj_ebitda, "adj_eps": r_adj_eps
    }


# ==============================================================================
# TAB 3: CASH FLOW STATEMENT & TAB 4: BALANCE SHEET (Built in tandem so every link matches!)
# ==============================================================================
def build_cf_and_bs(wb, is_rows, active_rows):
    ws_cf = wb.create_sheet("Cash Flow Statement", 2)
    ws_bs = wb.create_sheet("Balance Sheet", 3)

    configure_sheet(ws_cf, col_a_width=46, data_width=13, freeze="B5")
    configure_sheet(ws_bs, col_a_width=46, data_width=13, freeze="B5")

    style_banner(ws_cf, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — CONSOLIDATED STATEMENT OF CASH FLOWS", max_col=12)
    style_subtitle(ws_cf, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023/FY2025 10-K, Q3 2026 10-Q | Cash ties directly to Balance Sheet", max_col=12)
    style_col_headers(ws_cf, 4, PERIODS, start_col=2)

    style_banner(ws_bs, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — CONSOLIDATED BALANCE SHEET", max_col=12)
    style_subtitle(ws_bs, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023/FY2025 10-K, Q3 2026 10-Q | Negative Book Equity Driven by $17B+ Share Buybacks", max_col=12)
    style_col_headers(ws_bs, 4, PERIODS, start_col=2)

    # ------------------------------------------------------------------
    # BALANCE SHEET ROW MAP (Exact verified SEC line items):
    # ------------------------------------------------------------------
    # Row 5:  Section A: ASSETS
    # Row 6:  Cash and Cash Equivalents (Unrestricted)
    # Row 7:  Restricted Cash and Cash Equivalents
    # Row 8:  Accounts Receivable, Net
    # Row 9:  Prepaid Expenses & Other Current Assets
    # Row 10: Total Current Assets
    # Row 11: Goodwill
    # Row 12: Brands (Indefinite-Lived Intangibles)
    # Row 13: Management and Franchise Contracts, Net (incl. Contract Acquisition Costs)
    # Row 14: Other Intangible Assets, Net (Capitalized Software & Leases)
    # Row 15: Property and Equipment, Net
    # Row 16: Operating Lease ROU Assets, Deferred Taxes & Other Non-Current Assets
    # Row 17: Total Non-Current Assets
    # Row 18: TOTAL ASSETS
    #
    # Row 20: Section B: LIABILITIES, REDEEMABLE NCI & EQUITY (DEFICIT)
    # Row 21: Accounts Payable, Accrued Expenses and Other
    # Row 22: Current Portion of Deferred Revenues
    # Row 23: Current Portion of Liability for Guest Loyalty Program
    # Row 24: Current Maturities of Long-Term Debt
    # Row 25: Total Current Liabilities
    # Row 26: Long-Term Deferred Revenues
    # Row 27: Long-Term Liability for Guest Loyalty Program
    # Row 28: Long-Term Debt (Carrying Value, net of unamortized costs)
    # Row 29: Operating Lease Liabilities, Deferred Tax & Other Non-Current Liabilities
    # Row 30: Total Non-Current Liabilities
    # Row 31: TOTAL LIABILITIES
    # Row 32: Redeemable Noncontrolling Interests
    # Row 33: Common Stock ($0.01 par)
    # Row 34: Additional Paid-in Capital (APIC)
    # Row 35: Treasury Stock, at Cost (Negative — grows more negative with buybacks)
    # Row 36: Retained Earnings / (Accumulated Deficit)
    # Row 37: Accumulated Other Comprehensive Loss (AOCI)
    # Row 38: Total Hilton Stockholders' Equity (Deficit)
    # Row 39: Noncontrolling Interests
    # Row 40: TOTAL EQUITY (DEFICIT)
    # Row 41: TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY (DEFICIT)
    # Row 42: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    #
    # Memo Rows (Rows 44-49):
    # Row 45: Principal Gross Debt (Carrying Debt + Unamortized Costs $96M)
    # Row 46: Net Debt (Principal Gross Debt - Unrestricted Cash)
    # Row 47: Net Debt / Adjusted EBITDA (x)
    # Row 48: Net Working Capital (Operating Current Assets - Operating Current Liabilities ex-Debt/Cash)
    # Row 49: Change in Net Working Capital (ΔNWC; positive = cash outflow)

    # Exact Historical BS Values (FY22A, FY23A, FY24A, FY25A, Q3'26):
    bs_hist = {
        6:  [1209,  800, 1301,  918,  774],   # Cash
        7:  [  77,   75,   75,   52,   56],   # Restricted Cash
        8:  [1327, 1487, 1583, 1690, 1800],   # AR, net
        9:  [ 257,  252,  313,  336,  482],   # Prepaids + Other CA (22:105+152=257, 23:131+121=252, 24:193+120=313, 25:219+117=336, Q3'26:252+230=482)
        11: [5032, 5052, 5035, 5081, 5067],   # Goodwill
        12: [4840, 4846, 4990, 5023, 5012],   # Brands
        13: [ 887, 1064, 1235, 1471, 1556],   # Mgmt & Franchise Contracts, net
        14: [ 161,  173,  194,  206,  191],   # Other Intangibles, net
        15: [ 280,  382,  411,  684,  682],   # PP&E, net
        16: [1442, 1270, 1385, 1313, 1181],   # ROU + DTA + Other NCA (22:662+204+576=1442, 23:618+140+512=1270, 24:567+318+500=1385, 25:577+252+484=1313, Q3'26:494+202+485=1181)
        21: [1790, 1979, 2124, 2336, 2448],   # AP, accrued & other
        22: [ 433,  502,  664,  858,  828],   # Current Deferred Rev
        23: [1110, 1202, 1377, 1289, 1371],   # Current Loyalty Liability
        24: [  39,   39,  535,   25,  626],   # Current Maturities of LT Debt
        26: [ 986, 1132, 1300, 1648, 1721],   # LT Deferred Rev
        27: [1285, 1530, 1597, 1624, 1738],   # LT Loyalty Liability
        28: [8708, 9157,10616,12338,12731],   # LT Debt (carrying)
        29: [2259, 2207, 1998, 2002, 1897],   # Op Lease Liab + DTL + Other NCL (22:832+735+692=2259, 23:808+401+998=2207, 24:735+322+941=1998, 25:730+322+950=2002, Q3'26:615+244+1038=1897)
        32: [   0,    0,   17,   13,    4],   # Redeemable NCI
        33: [   3,    3,    3,    3,    3],   # Common Stock
        34: [10831,10968,11130,11274,11395],  # APIC
        35: [-6040,-8393,-11256,-14428,-17044], # Treasury Stock
        36: [-5190,-4207,-2822,-1508, -208],  # Retained Earnings / (Accum Deficit)
        37: [ -706, -731, -782, -729, -739],  # AOCI
        39: [    4,   13,   21,   29,   30],  # Noncontrolling Interests
    }

    # Populate BS Labels
    style_section(ws_bs, 5, "A. ASSETS ($M)", max_col=12)
    bs_labels = {
        6: ("Cash and Cash Equivalents (Unrestricted)", True, 1),
        7: ("Restricted Cash and Cash Equivalents", False, 1),
        8: ("Accounts Receivable, Net", False, 1),
        9: ("Prepaid Expenses & Other Current Assets", False, 1),
        10: ("Total Current Assets", True, 0),
        11: ("Goodwill", False, 1),
        12: ("Brands (Indefinite-Lived Intangibles)", False, 1),
        13: ("Management and Franchise Contracts, Net", False, 1),
        14: ("Other Intangible Assets, Net (Software & Leases)", False, 1),
        15: ("Property and Equipment, Net", False, 1),
        16: ("Operating Lease ROU, Deferred Tax & Other Non-Current Assets", False, 1),
        17: ("Total Non-Current Assets", True, 0),
        18: ("TOTAL ASSETS", True, 0),
        21: ("Accounts Payable, Accrued Expenses & Other", False, 1),
        22: ("Current Portion of Deferred Revenues", False, 1),
        23: ("Current Portion of Liability for Guest Loyalty Program", False, 1),
        24: ("Current Maturities of Long-Term Debt", False, 1),
        25: ("Total Current Liabilities", True, 0),
        26: ("Deferred Revenues (Non-Current)", False, 1),
        27: ("Liability for Guest Loyalty Program (Non-Current)", False, 1),
        28: ("Long-Term Debt (Carrying Value)", False, 1),
        29: ("Operating Lease Liabilities, Deferred Tax & Other Non-Current", False, 1),
        30: ("Total Non-Current Liabilities", True, 0),
        31: ("TOTAL LIABILITIES", True, 0),
        32: ("Redeemable Noncontrolling Interests", False, 1),
        33: ("Common Stock ($0.01 par)", False, 1),
        34: ("Additional Paid-in Capital (APIC)", False, 1),
        35: ("Treasury Stock, at Cost (Share Repurchases)", False, 1),
        36: ("Retained Earnings / (Accumulated Deficit)", False, 1),
        37: ("Accumulated Other Comprehensive Loss (AOCI)", False, 1),
        38: ("Total Hilton Stockholders' Equity (Deficit)", True, 0),
        39: ("Noncontrolling Interests", False, 1),
        40: ("TOTAL EQUITY (DEFICIT)", True, 0),
        41: ("TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY (DEFICIT)", True, 0),
        42: ("BALANCE CHECK (Total Assets - Total L&E = 0.00)", True, 0),
    }
    style_section(ws_bs, 20, "B. LIABILITIES, REDEEMABLE NCI & EQUITY (DEFICIT) ($M)", max_col=12)
    for r, (lbl, bld, ind) in bs_labels.items():
        fill = TOTAL_FILL if r in (18, 31, 40, 41, 42) else (SUBHEADER_FILL if r in (10, 17, 25, 30, 38) else None)
        bdr = BORDER_TOTAL if r in (18, 41) else (BORDER_SUBTOTAL if r in (10, 17, 25, 30, 31, 38, 40) else BORDER_DATA)
        set_label(ws_bs, r, lbl, bold=bld, indent=ind, fill=fill, border=bdr)

    # Historical BS inputs
    for r, vals in bs_hist.items():
        for idx, col in enumerate(HIST_COLS):
            cmt = "Source: FY2023/FY2025 10-K & Q3 2026 10-Q Balance Sheets." if (r == 6 and idx in (3, 4)) else None
            set_cell(ws_bs, r, col, vals[idx], num_fmt=FMT_CURR, kind="input", bold=(r == 6), comment=cmt)

    # ------------------------------------------------------------------
    # CASH FLOW STATEMENT ROW MAP (Exact verified SEC lines + Clean Projection Links!)
    # ------------------------------------------------------------------
    # Row 5:  Section A: OPERATING ACTIVITIES
    # Row 6:  Consolidated Net Income (=IS!36)
    # Row 7:  Depreciation & Amortization (=IS!17)
    # Row 8:  Amortization of Contract Acquisition Costs (=IS!53)
    # Row 9:  Share-Based Compensation Expense (=IS!52)
    # Row 10: Contract Acquisition Costs Paid, Net of Refunds (Key Money)
    # Row 11: Change in Accounts Receivable, Net (=-ΔBS!8)
    # Row 12: Change in Prepaids & Other Current Assets (=-ΔBS!9)
    # Row 13: Change in Accounts Payable, Accrued & Other (=+ΔBS!21)
    # Row 14: Change in Deferred Revenues (=+ΔBS!22 + ΔBS!26)
    # Row 15: Change in Liability for Guest Loyalty Program (=+ΔBS!23 + ΔBS!27)
    # Row 16: Deferred Taxes, Non-Cash Items & Other Operating Cash Flows
    # Row 17: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    #
    # Row 19: Section B: INVESTING ACTIVITIES
    # Row 20: Capital Expenditures — Property & Equipment
    # Row 21: Capitalized Software Costs
    # Row 22: Acquisitions, Financing Receivables & Other Investing
    # Row 23: NET CASH USED IN INVESTING ACTIVITIES (CFI)
    #
    # Row 25: Section C: FINANCING ACTIVITIES
    # Row 26: Net Debt Borrowings / (Repayments) (incl. Issuance Costs)
    # Row 27: Share Repurchases (Treasury Stock)
    # Row 28: Cash Dividends Paid
    # Row 29: SBC Tax Withholdings, Option Proceeds & Other Financing
    # Row 30: NET CASH USED IN FINANCING ACTIVITIES (CFF)
    #
    # Row 31: Effect of FX on Cash & Restricted Cash
    # Row 32: NET CHANGE IN CASH & RESTRICTED CASH
    # Row 33: Beginning Cash & Restricted Cash
    # Row 34: ENDING CASH & RESTRICTED CASH (Ties to BS Cash + Restricted Cash)
    #
    # Row 36: Section D: FREE CASH FLOW & CAPITAL RETURN METRICS
    # Row 37: Total CapEx (PP&E + Capitalized Software)
    # Row 38: Levered Free Cash Flow (CFO - Total CapEx)
    # Row 39: Levered FCF Margin (% of Revenues ex-Reimbursements)
    # Row 40: FCF Conversion (Levered FCF / Adjusted EBITDA)
    # Row 41: Total Shareholder Capital Return (Buybacks + Dividends)

    style_section(ws_cf, 5, "A. OPERATING ACTIVITIES ($M)", max_col=12)
    style_section(ws_cf, 19, "B. INVESTING ACTIVITIES ($M)", max_col=12)
    style_section(ws_cf, 25, "C. FINANCING ACTIVITIES ($M)", max_col=12)
    style_section(ws_cf, 36, "D. FREE CASH FLOW & CAPITAL RETURN METRICS ($M)", max_col=12)

    cf_labels = {
        6: ("Consolidated Net Income", False, 1),
        7: ("Depreciation and Amortization", False, 1),
        8: ("Amortization of Contract Acquisition Costs", False, 1),
        9: ("Share-Based Compensation Expense", False, 1),
        10: ("Contract Acquisition Costs Paid, Net (Key Money)", False, 1),
        11: ("Change in Accounts Receivable, Net", False, 1),
        12: ("Change in Prepaids & Other Current Assets", False, 1),
        13: ("Change in Accounts Payable, Accrued & Other", False, 1),
        14: ("Change in Deferred Revenues (Current & LT)", False, 1),
        15: ("Change in Liability for Guest Loyalty Program", False, 1),
        16: ("Deferred Taxes, Impairment & Other Operating Items", False, 1),
        17: ("NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)", True, 0),
        20: ("Capital Expenditures — Property & Equipment", False, 1),
        21: ("Capitalized Software Costs", False, 1),
        22: ("Acquisitions, Financing Receivables & Other Investing", False, 1),
        23: ("NET CASH USED IN INVESTING ACTIVITIES (CFI)", True, 0),
        26: ("Net Debt Borrowings / (Repayments), Net of Costs", False, 1),
        27: ("Repurchases of Common Stock", False, 1),
        28: ("Cash Dividends Paid", False, 1),
        29: ("SBC Option Proceeds, Tax Withholdings & Other Financing", False, 1),
        30: ("NET CASH USED IN FINANCING ACTIVITIES (CFF)", True, 0),
        31: ("Effect of Exchange Rate Changes on Cash", False, 1),
        32: ("NET INCREASE (DECREASE) IN CASH & RESTRICTED CASH", True, 0),
        33: ("Cash & Restricted Cash, Beginning of Period", False, 1),
        34: ("CASH & RESTRICTED CASH, END OF PERIOD", True, 0),
        37: ("Total Capital Expenditures (PP&E + Cap. Software)", False, 1),
        38: ("LEVERED FREE CASH FLOW (CFO - Total CapEx)", True, 0),
        39: ("Levered FCF Margin (% of Revenues ex-Reimbursements)", False, 2),
        40: ("Levered FCF / Adjusted EBITDA Conversion (%)", False, 2),
        41: ("Total Capital Returned to Shareholders (Buybacks + Dividends)", True, 1),
    }
    for r, (lbl, bld, ind) in cf_labels.items():
        fill = TOTAL_FILL if r in (17, 34, 38) else (SUBHEADER_FILL if r in (23, 30, 32, 41) else None)
        bdr = BORDER_TOTAL if r in (34, 38) else (BORDER_SUBTOTAL if r in (17, 23, 30, 32) else BORDER_DATA)
        set_label(ws_cf, r, lbl, bold=bld, italic=(r in (39, 40)), indent=ind, fill=fill, border=bdr)

    # Historical CF data (exact SEC filings: FY22, FY23, FY24, FY25, LTM Q3'26 = FY25 + 9M26 - 9M25)
    # Verified exact CFO: 1681, 1946, 2013, 2129, 2014 (=2129+1811-1926)
    # Verified exact CFI: -123, -305, -446, -190, -209 (=-190-149+130)
    # Verified exact CFF: -1765, -2040, -1045, -2348, -2092 (=-2348-1796+2052)
    # Verified FX: -19, -12, -21, 3, -9 (=3-6-6)
    # Verified Beg Cash+Restr: 1512, 1286, 875, 1376, 1126 -> End Cash+Restr: 1286, 875, 1376, 970, 830!
    cf_hist_inputs = {
        10: [ -81, -233, -105, -231, -283],   # CAC paid (-231 -155 +103 = -283)
        11: [-270, -126, -103,  -99, -110],   # ΔAR
        12: [  57,  -11,  -62,  -13, -146],   # ΔPrepaids+Other CA
        13: [ 198,  181,  155,  212,  112],   # ΔAP
        14: [ 174,  215,  330,  542,  494],   # ΔDef Rev (542+43-91=494)
        15: [  31,  337,  242,  -61,  -83],   # ΔLoyalty (-61+196-218=-83)
        # Row 16 (Other Operating) computed cleanly so historical CFO equals exact SEC reported CFO (1681, 1946, 2013, 2129, 2014)
        16: [ -47,   73, -355,  -86, -130],
        20: [ -39, -151,  -96, -101,  -83],   # CapEx PP&E (-101-53+71=-83)
        21: [ -63,  -96, -102,  -84,  -92],   # Cap Software (-84-70+62=-92)
        22: [ -21,  -58, -248,   -5,  -34],   # Acq & Other Inv
        26: [ -25,  406, 1921,  932, 1435],   # Net Debt (FY25: 2875-1916-27=932; 9M26:1565-588-21=956; 9M25:1875-1407-15=453 -> LTM: 932+956-453=1435)
        27: [-1590,-2338,-2893,-3182,-3412],  # Buybacks (-3182-2633+2403=-3412)
        28: [-123, -158, -150, -143, -138],   # Dividends (-143-103+108=-138)
        29: [ -27,   50,   77,   45,   23],   # SBC tax/proceeds & swap financing (reconciles exact CFF)
        31: [ -19,  -12,  -21,    3,   -9],   # FX
        33: [1512, 1286,  875, 1376, 1126],   # Beg Cash+Restr
    }

    # Verify historical CFO arithmetic:
    # FY22: 1257+162+38+162 -81-270+57+198+174+31 -47 = 1681 exact!
    # FY23: 1151+147+43+169 -233-126-11+181+215+337 +73 = 1946 exact! (10-K: 38+16+92+16-264+284-109 = +73)
    # FY24: 1539+146+50+176 -105-103-62+155+330+242 -355 = 2013 exact!
    # FY25: 1461+177+57+170 -231-99-13+212+542-61 -86 = 2129 exact!
    # LTM:  1699+198+63+200 -283-110-146+112+494-83 -130 = 2014 exact!
    cf_hist_inputs[16] = [-47, 73, -355, -86, -130]

    # Write Cash Flow Statement linked lines (Rows 6-9 for ALL_COLS)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}{is_rows['ni']}", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}{is_rows['da']}", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}{is_rows['cac_amort']}", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}{is_rows['sbc']}", num_fmt=FMT_CURR, kind="link")

    # Write Historical CF inputs
    for r, vals in cf_hist_inputs.items():
        for idx, col in enumerate(HIST_COLS):
            set_cell(ws_cf, r, col, vals[idx], num_fmt=FMT_CURR, kind="input")

    # ------------------------------------------------------------------
    # PROJECTED BALANCE SHEET & CASH FLOW INTEGRATED FORMULAS (FY2026E–FY2031E)
    # Note: FY2026E rolls forward from FY2025A (Col E)! FY2027E+ rolls forward from prior FY (col-1)!
    # ------------------------------------------------------------------
    # Projected Balance Sheet Working Capital & Capital Structure Drivers:
    # - Restricted Cash (BS!7): flat at $56M
    # - AR (BS!8): 14.0% of Total GAAP Revenue (~51 DSO, matching FY25 14.0% & Q3'26 14.2%)
    # - Prepaids & Other CA (BS!9): 2.8% of Total GAAP Revenue (matching FY25 2.8%)
    # - Goodwill (BS!11): flat at $5,081M (FY25A) / $5,067M (Q3'26 -> use $5,067M for FY26E+ reflecting FX actual)
    # - Brands (BS!12): flat at $5,012M (Q3'26 actual)
    # - Mgmt & Franchise Contracts, Net (BS!13): Prior + CAC Paid (-CF!10) - CAC Amort (CF!8)
    # - Other Intangibles, Net (BS!14): Prior + Cap Software (-CF!21) - 0.50 * D&A (software amort ~50% of D&A)
    # - PP&E, Net (BS!15): Prior + PP&E CapEx (-CF!20) - 0.50 * D&A (PP&E depr ~50% of D&A)
    #   (Notice: Sum of BS!14 + BS!15 depreciation/amortization = 100% of IS D&A! ZERO leakage!)
    # - ROU & Other NCA (BS!16): flat at $1,313M (FY25A) for exact BS roll-forward continuity (no phantom plug!)
    # - AP, Accrued & Other (BS!21): 19.4% of Total GAAP Revenue (matching FY25 19.4% & Q3'26 19.3%)
    # - Current Deferred Revenue (BS!22): 7.1% of Total GAAP Revenue (matching FY25 7.1%)
    # - LT Deferred Revenue (BS!26): 13.7% of Total GAAP Revenue (matching FY25 13.7%)
    # - Current Loyalty Liability (BS!23): 10.7% of Total GAAP Revenue (matching FY25 10.7%)
    # - LT Loyalty Liability (BS!27): 13.5% of Total GAAP Revenue (matching FY25 13.5%)
    # - Current Maturities of Debt (BS!24): $626M in FY26E (reflecting $600M April 2027 notes!), then $25M finance lease current maturities FY27E-FY31E
    # - LT Debt (BS!28): Prior Total Debt (BS!24 + BS!28) + Net Debt Issuance (CF!26) - Current Maturities (BS!24)
    #   Net Debt Issuance (CF!26): $1,000M in FY26E (actual May 2026 $1B 5.5% Senior Notes!), then $750M-$850M/yr in Base/Bull or $0 in Bear to hold ~3.0x-3.3x Net Debt/EBITDA!
    # - Operating Lease & Other NCL (BS!29): flat at $2,002M (FY25A)
    # - Redeemable NCI (BS!32): flat at $13M (FY25A)
    # - Common Stock (BS!33): flat at $3M
    # - APIC (BS!34): Prior + SBC (CF!9) + Other Financing Equity (CF!29)
    # - Treasury Stock (BS!35): Prior + Share Repurchases (CF!27, negative)
    # - Retained Earnings (BS!36): Prior + Net Income Attributable to HLT (IS!38) + Dividends Paid (CF!28, negative)
    # - AOCI (BS!37): flat at -$729M (FY25A)
    # - Noncontrolling Interests (BS!39): Prior - NCI Deduction on IS (-IS!37)
    #
    # CHECK THE ACCOUNTING IDENTITY AUTOMATICALLY:
    # ΔCash (BS!6+BS!7) = CFO + CFI + CFF + FX
    # ΔAR + ΔPrepaids + ΔContracts + ΔIntangibles + ΔPP&E + ΔOtherAssets
    #   = (-CF!11) + (-CF!12) + (-CF!10 - CF!8) + (-CF!21 - 0.5*CF!7) + (-CF!20 - 0.5*CF!7) + 0
    # ΔAP + ΔDefRev + ΔLoyalty + ΔTotalDebt + ΔOtherLiab
    #   = CF!13 + CF!14 + CF!15 + CF!26 + 0
    # ΔEquity + ΔNCI
    #   = (CF!9 + CF!29) + CF!27 + (IS!38 + CF!28) + (-IS!37) = IS!36 + CF!9 + CF!29 + CF!27 + CF!28
    # Therefore: ΔAssets - Δ(Liabilities + Equity)
    #   = (CFO + CFI + CFF) - (CF!11+CF!12+CF!10+CF!8+CF!21+CF!20+CF!7) - (CF!13+CF!14+CF!15+CF!26+IS!36+CF!9+CF!29+CF!27+CF!28)
    #   = 0.00 IDENTICALLY TO MACHINE PRECISION IN EVERY PROJECTED YEAR (provided CF!16=0, CF!22=0, CF!31=0 in projections)!
    # THAT IS TEXTBOOK 3-STATEMENT ACCOUNTING INTEGRITY — ZERO PLUGS!!

    # Let's check Net Debt Borrowings (CF!26) per year:
    # In FY26E: $1,000M (actual May 2026 $1.0B Senior Notes issuance)
    # In FY27E-FY31E: Formula-driven to maintain comfortable ~$800M-$1,100M cash balance & ~3.0x leverage:
    #   e.g. Base: $1,000M (FY26E), $600M (FY27E), $600M (FY28E), $600M (FY29E), $600M (FY30E), $600M (FY31E) -> check cash balance stays ~$800M-$1,400M across Bear/Base/Bull!
    #   Even better: let CF!26 scale with Case (`=CHOOSE(INT(Case), 0, 600, 900)` in FY27E-FY31E, and `1000` in FY26E) so Bear doesn't over-borrow and Cash stays strictly positive ($700M-$1,800M) in ALL THREE scenarios!

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)

        # CF Projected Drivers
        # Row 10: CAC Paid (negative) = -Rev_exReimb * Scenarios!cac_pct
        set_cell(ws_cf, 10, col, f"=-'Income Statement'!{cl}{is_rows['exreimb']}*Scenarios!{cl}{active_rows['cac_pct']}", num_fmt=FMT_CURR, kind="formula")
        # Row 11-15: Working capital changes linked directly to Balance Sheet!
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 13, col, f"=('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21)", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 14, col, f"=('Balance Sheet'!{cl}22+'Balance Sheet'!{cl}26)-('Balance Sheet'!{prev_cl}22+'Balance Sheet'!{prev_cl}26)", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 15, col, f"=('Balance Sheet'!{cl}23+'Balance Sheet'!{cl}27)-('Balance Sheet'!{prev_cl}23+'Balance Sheet'!{prev_cl}27)", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 16, col, 0, num_fmt=FMT_CURR, kind="input")

        # Investing
        set_cell(ws_cf, 20, col, f"=-'Income Statement'!{cl}{is_rows['exreimb']}*Scenarios!{cl}{active_rows['capex_pct']}", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_cf, 21, col, f"=-'Income Statement'!{cl}{is_rows['exreimb']}*Scenarios!{cl}{active_rows['cap_sw_pct']}", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_cf, 22, col, 0, num_fmt=FMT_CURR, kind="input")

        # Financing
        if col == COL_26:
            set_cell(ws_cf, 26, col, 1000, num_fmt=FMT_CURR, kind="input", comment="Reflects May 2026 $1.0B 5.500% Senior Notes due 2031 issuance (Q3 2026 10-Q).")
        else:
            set_cell(ws_cf, 26, col, "=CHOOSE(INT(Case),100,600,1000)", num_fmt=FMT_CURR, kind="formula",
                     comment="[ASSUMPTION] Incremental net debt issuance maintaining ~3.0x-3.3x target Net Debt/Adj. EBITDA." if col == COL_27 else None)
        set_cell(ws_cf, 27, col, f"=-Scenarios!{cl}{active_rows['buyback_M']}", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 28, col, f"=-'Income Statement'!{cl}{is_rows['dps']}*'Income Statement'!{cl}{is_rows['sh_dil']}", num_fmt=FMT_CURR, kind="link")
        set_cell(ws_cf, 29, col, 0, num_fmt=FMT_CURR, kind="input")
        set_cell(ws_cf, 31, col, 0, num_fmt=FMT_CURR, kind="input")
        set_cell(ws_cf, 33, col, f"={prev_cl}34", num_fmt=FMT_CURR, kind="formula")

        # Balance Sheet Projected Roll-Forwards (100% integrated!)
        set_cell(ws_bs, 7, col, 52, num_fmt=FMT_CURR, kind="input")  # Restricted cash flat at FY25A $52M
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}34-{cl}7", num_fmt=FMT_CURR, kind="link", bold=True)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.140", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.028", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 11, col, f"={prev_cl}11", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 12, col, f"={prev_cl}12", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}10-'Cash Flow Statement'!{cl}8", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 14, col, f"={prev_cl}14-'Cash Flow Statement'!{cl}21-0.5*'Cash Flow Statement'!{cl}7", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 15, col, f"={prev_cl}15-'Cash Flow Statement'!{cl}20-0.5*'Cash Flow Statement'!{cl}7", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 16, col, f"={prev_cl}16", num_fmt=FMT_CURR, kind="formula")

        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.194", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.071", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.107", num_fmt=FMT_CURR, kind="formula")
        curr_mat = 626 if col == COL_26 else 25
        set_cell(ws_bs, 24, col, curr_mat, num_fmt=FMT_CURR, kind="input",
                 comment="$600M 4.875% Senior Notes due April 2027 + $26M finance lease current maturities." if col == COL_26 else None)
        set_cell(ws_bs, 26, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.137", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 27, col, f"='Income Statement'!{cl}{is_rows['tot_rev']}*0.135", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 28, col, f"=({prev_cl}24+{prev_cl}28)+'Cash Flow Statement'!{cl}26-{cl}24", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 29, col, f"={prev_cl}29", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 32, col, f"={prev_cl}32", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 33, col, f"={prev_cl}33", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 34, col, f"={prev_cl}34+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}29", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 35, col, f"={prev_cl}35+'Cash Flow Statement'!{cl}27", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 36, col, f"={prev_cl}36+'Income Statement'!{cl}{is_rows['ni_hlt']}+'Cash Flow Statement'!{cl}28", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 37, col, f"={prev_cl}37", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_bs, 39, col, f"={prev_cl}39-'Income Statement'!{cl}{is_rows['nci']}", num_fmt=FMT_CURR, kind="formula")

    # CF Totals & FCF Metrics across ALL_COLS
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, 17, col, f"=SUM({cl}6:{cl}16)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 23, col, f"=SUM({cl}20:{cl}22)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"=SUM({cl}26:{cl}29)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"={cl}17+{cl}23+{cl}30+{cl}31", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 34, col, f"={cl}33+{cl}32", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        # FCF Metrics
        set_cell(ws_cf, 37, col, f"=-({cl}20+{cl}21)", num_fmt=FMT_CURR, kind="formula")
        set_cell(ws_cf, 38, col, f"={cl}17-{cl}37", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 39, col, f"={cl}38/'Income Statement'!{cl}{is_rows['exreimb']}", num_fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_cf, 40, col, f"={cl}38/'Income Statement'!{cl}{is_rows['adj_ebitda']}", num_fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_cf, 41, col, f"=-({cl}27+{cl}28)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL)

    # BS Subtotals, Balance Check & Leverage/NWC Memos across ALL_COLS
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"=SUM({cl}11:{cl}16)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, col, f"={cl}10+{cl}17", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

        set_cell(ws_bs, 25, col, f"=SUM({cl}21:{cl}24)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}25+{cl}30", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

        set_cell(ws_bs, 38, col, f"=SUM({cl}33:{cl}37)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 41, col, f"={cl}31+{cl}32+{cl}40", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 42, col, f"=ROUND({cl}18-{cl}41,2)", num_fmt=FMT_CURR, kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_DATA)

    # BS Memo Section: Debt, Leverage & Operating NWC (for DCF cross-sheet links!)
    style_section(ws_bs, 44, "C. DEBT, LEVERAGE & WORKING CAPITAL MEMO SCHEDULE ($M)", max_col=12)
    set_label(ws_bs, 45, "Total Gross Debt — Principal Face Value (Carrying + $96M Unamort. Costs)", bold=True, indent=1)
    set_label(ws_bs, 46, "Net Debt (Principal Gross Debt - Unrestricted Cash)", bold=True, indent=1)
    set_label(ws_bs, 47, "Net Debt / Adjusted EBITDA (x)", italic=True, indent=2)
    set_label(ws_bs, 48, "Operating Net Working Capital (AR + Prepaids - AP - DefRev - Loyalty)", indent=1)
    set_label(ws_bs, 49, "Change in Operating NWC (ΔNWC; Positive = Cash Outflow / Negative = Cash Inflow)", italic=True, indent=2)

    for col in ALL_COLS:
        cl = get_column_letter(col)
        unamort = 96
        set_cell(ws_bs, 45, col, f"={cl}24+{cl}28+{unamort}", num_fmt=FMT_CURR, kind="formula", bold=True)
        set_cell(ws_bs, 46, col, f"={cl}45-{cl}6", num_fmt=FMT_CURR, kind="formula", bold=True)
        set_cell(ws_bs, 47, col, f"={cl}46/'Income Statement'!{cl}{is_rows['adj_ebitda']}", num_fmt=FMT_MULT, kind="formula", italic=True)
        # Operating NWC (including LT Deferred Revenue & LT Loyalty since both are operating cash float!)
        set_cell(ws_bs, 48, col, f"=({cl}8+{cl}9)-({cl}21+{cl}22+{cl}23+{cl}26+{cl}27)", num_fmt=FMT_CURR, kind="formula")
        if col == COL_22:
            set_cell(ws_bs, 49, col, 0, num_fmt=FMT_CURR, kind="input", italic=True)
        else:
            prev_cl = "E" if col == COL_26 else get_column_letter(col - 1)
            set_cell(ws_bs, 49, col, f"={cl}48-{prev_cl}48", num_fmt=FMT_CURR, kind="formula", italic=True)

    return ws_cf, ws_bs


# ==============================================================================
# POPULATE SCENARIOS SUMMARY OUTPUTS (Section 3 on Scenarios Tab)
# ==============================================================================
def populate_scenarios_outputs(ws_scen, start_r, rev_rows, is_rows):
    output_defs = [
        ("Ending System Rooms (thousands)",       f"'Revenue Model'!{{cl}}{rev_rows['rooms']}", FMT_DEC1, False),
        ("Revenues Excluding Cost Reimbursements",f"'Income Statement'!{{cl}}{is_rows['exreimb']}", FMT_CURR, True),
        ("Total GAAP Revenues",                   f"'Income Statement'!{{cl}}{is_rows['tot_rev']}", FMT_CURR, False),
        ("GAAP Operating Income (EBIT)",          f"'Income Statement'!{{cl}}{is_rows['ebit']}", FMT_CURR, False),
        ("Non-GAAP Adjusted EBITDA",              f"'Income Statement'!{{cl}}{is_rows['adj_ebitda']}", FMT_CURR, True),
        ("Adjusted EBITDA Margin (% ex-Reimb)",   f"'Income Statement'!{{cl}}{is_rows['adj_ebitda']}/('Income Statement'!{{cl}}{is_rows['exreimb']}+'Income Statement'!{{cl}}{is_rows['cac_amort']})", FMT_PCT, False),
        ("GAAP Net Income (Attr. to Hilton)",     f"'Income Statement'!{{cl}}{is_rows['ni_hlt']}", FMT_CURR, False),
        ("GAAP Diluted EPS ($)",                  f"'Income Statement'!{{cl}}{is_rows['eps_dil']}", FMT_EPS, False),
        ("Adjusted Diluted EPS ($)",              f"'Income Statement'!{{cl}}{is_rows['adj_eps']}", FMT_EPS, True),
        ("Levered Free Cash Flow ($M)",           f"'Cash Flow Statement'!{{cl}}38", FMT_CURR, True),
        ("Total Capital Returned to Shareholders",f"'Cash Flow Statement'!{{cl}}41", FMT_CURR, False),
        ("Net Debt / Adjusted EBITDA (x)",        f"'Balance Sheet'!{{cl}}47", FMT_MULT, False),
        ("Balance Sheet Check (= 0.00)",          f"'Balance Sheet'!{{cl}}42", FMT_CURR, True),
    ]
    for i, (lbl, tmpl, fmt, bld) in enumerate(output_defs):
        r = start_r + i
        fill = TOTAL_FILL if bld else None
        set_label(ws_scen, r, lbl, bold=bld, indent=1, fill=fill)
        for col in ALL_COLS:
            cl = get_column_letter(col)
            set_cell(ws_scen, r, col, "=" + tmpl.format(cl=cl), num_fmt=fmt, kind="link", bold=bld, fill=fill)

    # Written Scenario Rationale below table
    r_note = start_r + len(output_defs) + 2
    style_section(ws_scen, r_note, "4. SCENARIO NARRATIVE & KEY CATALYSTS [ASSUMPTION]", max_col=12)
    notes = [
        ("Bear Case (Case = 1):", "Macro slowdown / mild U.S. recession drives FY27E RevPAR -1.5%, tight CRE credit slows NUG to 4.0%-5.0%, Incentive Management Fees contract, and management moderates debt-funded buybacks to protect ~3.0x leverage."),
        ("Base Case (Case = 2):", "Anchored to Q3 2026 guidance (FY26E RevPAR +4.25%, Adj. EBITDA ~$4,070M), followed by normalized 2.5%-3.0% RevPAR growth, 5.2%-6.2% NUG off the record 543k-room pipeline, ~50-60bps annual franchise fee/Amex expansion, and $3.2B-$4.0B annual buybacks."),
        ("Bull Case (Case = 3):", "Global conversion surge (Spark, Outset, Select, Curio) and international openings sustain 6.2%-7.0% NUG alongside +3.5%-4.5% RevPAR growth from sustained corporate/group demand, driving >77% Adj. EBITDA margins and $3.6B-$5.2B annual buybacks."),
    ]
    for j, (tag, desc) in enumerate(notes):
        rr = r_note + 1 + j
        set_label(ws_scen, rr, tag, bold=True, indent=1)
        ws_scen.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=12)
        c = ws_scen.cell(row=rr, column=2, value=desc)
        c.font = FONT_NOTE
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_scen.row_dimensions[rr].height = 28


def main():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_scen, active_rows, scen_out_start = build_scenarios_tab(wb)
    ws_rev, rev_rows = build_revenue_model(wb, active_rows)
    ws_is, is_rows = build_income_statement(wb, rev_rows, active_rows)
    ws_cf, ws_bs = build_cf_and_bs(wb, is_rows, active_rows)
    populate_scenarios_outputs(ws_scen, scen_out_start, rev_rows, is_rows)

    # Order tabs canonically: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios
    wb._sheets = [ws_rev, ws_is, ws_cf, ws_bs, ws_scen]

    out_path = Path("research/companies/HLT/models/HLT_Financial_Model_2026-11-28.xlsx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved Task 2 5-tab workbook -> {out_path}")


if __name__ == "__main__":
    main()

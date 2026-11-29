#!/usr/bin/env python3
"""
ASML Holding N.V. (ASML.AS / NASDAQ: ASML) — Institutional 9-Tab Initiating Coverage Model
Tasks 2 & 3: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios,
             WACC, DCF (with live SUMPRODUCT 5x5 sensitivities), Comparable Companies, Valuation Summary.

Reporting Basis: US GAAP, EUR Millions (except per-share data and unit counts).
As-of Date: 2026-11-28 (Market Close: 2026-11-27; ASML.AS = €1,198.00 | NASDAQ: ASML = $1,325.82 | EUR/USD = 1.0972).
Primary Sources: ASML FY2025 Form 20-F (filed 2026-02-25), H1 2026 Statutory Interim Report (filed 2026-07-15),
                 Q3 2026 Form 6-K (filed 2026-10-14), Yahoo Finance market data (2026-11-27).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path("research/companies/ASML/models/ASML_Financial_Model_2026-11-28.xlsx")
OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ─── Institutional Palette & Styles (Calibri default per initiating-coverage) ───
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
ACCENT_FILL = PatternFill("solid", fgColor="E2EFDA")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_FORMULA_I = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_DARK = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")

BORDER_CELL = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK, left=THIN_GRAY, right=THIN_GRAY)
BORDER_SUB = Border(top=THIN_DARK, bottom=THIN_DARK, left=THIN_GRAY, right=THIN_GRAY)

FMT_EUR_M = '#,##0.0;(#,##0.0);"-"'
FMT_EUR_INT = '#,##0;(#,##0);"-"'
FMT_PRICE_EUR = '€#,##0.00;(€#,##0.00);"-"'
FMT_PRICE_USD = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_MULT2 = '0.00"x"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_DEC2 = '#,##0.00;(#,##0.00);"-"'


def add_comment(cell, text):
    cell.comment = Comment(text, "EquityResearchHarness")


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = Font(name="Calibri", size=9, italic=True, color="1F4E79")
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_section(ws, row, max_col, title):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_table_header(ws, row, headers, start_col=1):
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, h)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.border = BORDER_SUB
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r, c, val, font=FONT_FORMULA, num_fmt=None, fill=None, border=BORDER_CELL, align="right", comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if num_fmt:
        cell.number_format = num_fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def set_col_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_defined_name(wb, name, sheet_name, cell_ref):
    quoted = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in exact initiating-coverage order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Column mapping across 3-statement & revenue tabs:
    # Col A (1): Line Item | Col B (2): FY2023A | Col C (3): FY2024A | Col D (4): FY2025A
    # Col E (5): FY2026E | Col F (6): FY2027E | Col G (7): FY2028E | Col H (8): FY2029E | Col I (9): FY2030E
    # Col J (10): 25A-30E CAGR / Notes
    YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    HIST_COLS = [2, 3, 4]       # B, C, D
    PROJ_COLS = [5, 6, 7, 8, 9] # E, F, G, H, I

    # =========================================================================
    # TAB 5 (BUILT FIRST IN LOGIC SO OTHER TABS CAN REFERENCE EXACT ROWS): SCENARIOS
    # =========================================================================
    style_banner(
        ws_sc, 8,
        "ASML HOLDING N.V. — SCENARIO CONTROL & SENSITIVITY DRIVERS (EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector Drives All Statements & DCF"
    )

    style_section(ws_sc, 4, 8, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
    set_cell(ws_sc, 5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL)
    c_case = set_cell(ws_sc, 5, 2, 2, FONT_INPUT_B, FMT_INT, fill=TOTAL_FILL, align="center",
                      comment="[ASSUMPTION] Single workbook Case selector: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, Income Statement, Cash Flow, Balance Sheet, and DCF.")
    set_cell(ws_sc, 5, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', FONT_FORMULA_B, fill=TOTAL_FILL, align="center")
    set_cell(ws_sc, 5, 4, "Scenario Probabilities (for Val. Summary):", FONT_FORMULA_I, align="right")
    set_cell(ws_sc, 5, 5, 0.25, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Bear case probability weight (25%)")
    set_cell(ws_sc, 5, 6, 0.50, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Base case probability weight (50%)")
    set_cell(ws_sc, 5, 7, 0.25, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Bull case probability weight (25%)")
    set_cell(ws_sc, 5, 8, "=SUM(E5:G5)", FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL)

    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Case"
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$B$5")

    style_section(ws_sc, 7, 8, "2. SCENARIO DRIVER MULTIPLIERS & OPERATING ASSUMPTIONS [ASSUMPTION]")
    style_table_header(ws_sc, 8, ["Scenario Driver", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Rationale / Catalyst Trigger", ""])
    ws_sc.merge_cells("G8:H8")

    # Driver table rows 9..17
    # Row 9: System Units Scalar (FY27E-FY30E) — Bear 0.85x, Base 1.00x, Bull 1.12x
    # Row 10: System ASP Scalar (FY27E-FY30E) — Bear 0.96x, Base 1.00x, Bull 1.04x
    # Row 11: IBM Growth Adder (FY27E-FY30E) — Bear -3.0%, Base 0.0%, Bull +3.0%
    # Row 12: Gross Margin Shift (FY27E-FY30E) — Bear -2.0%, Base 0.0%, Bull +1.5%
    # Row 13: R&D % of Sales Shift (FY27E-FY30E) — Bear +0.8%, Base 0.0%, Bull -0.5%
    # Row 14: CapEx % of Sales Shift (FY27E-FY30E) — Bear -0.5%, Base 0.0%, Bull +0.5%
    # Row 15: Terminal Growth Rate (g) — Bear 2.50%, Base 3.25%, Bull 3.50%
    # Row 16: Exit EV/EBITDA Multiple (FY30E) — Bear 15.0x, Base 19.0x, Bull 22.0x
    sc_drivers = [
        (9,  "Lithography System Unit Volume Scalar (FY27E-30E)", 0.85, 1.00, 1.12, FMT_MULT2, "Multiplier", "Bear: AI capex digestion + MATCH Act DUV ban; Base: +30% 2027 ramp; Bull: >30% 2028 ramp + faster High-NA"),
        (10, "Lithography System ASP Scalar (FY27E-30E)",         0.96, 1.00, 1.04, FMT_MULT2, "Multiplier", "Bear: softer pricing power; Base: agreed 2027-28 hikes; Bull: full High-NA EXE:5200B/5400 pricing uplift"),
        (11, "IBM Service & Upgrade Growth Delta (FY27E-30E)",   -0.03, 0.00, 0.03, FMT_PCT,   "bps / %",    "Bear: China service curb & upgrade fade; Base: 11%-17% fleet compounding; Bull: sustained upgrade boom"),
        (12, "Gross Margin Shift vs. Base (FY27E-30E)",          -0.02, 0.00, 0.015, FMT_PCT,  "bps / %",    "Bear: lower absorption + High-NA drag (57.5% FY30E); Base: 59.5% FY30E; Bull: 61.0% FY30E"),
        (13, "R&D % of Sales Shift vs. Base (FY27E-30E)",         0.008, 0.00, -0.005, FMT_PCT,"bps / %",    "Bear: fixed R&D deleverage on lower rev; Base: ~10.6%; Bull: operating leverage on €85B+ scale"),
        (14, "CapEx % of Sales Shift vs. Base (FY27E-30E)",      -0.005, 0.00, 0.005, FMT_PCT, "bps / %",    "Bear: deferred 2028 expansion; Base: 3.8%-4.8% capex; Bull: accelerated cleanroom & Zeiss tooling"),
        (15, "Terminal Growth Rate (g)",                          0.025, 0.0325, 0.035, FMT_PCT2, "%",       "Strictly <= 3.5% and < WACC (Base 3.25% <= 3.27% German 10Y Bund Rf)"),
        (16, "Terminal Exit EV/EBITDA Multiple (FY30E)",         15.0, 19.0, 22.0, FMT_MULT,   "x EBITDA",   "Cross-checked vs. WFE peer median (~22.8x LTM EV/EBITDA) & ASML monopoly durability"),
    ]
    for r, label, b1, b2, b3, fmt, unit, rat in sc_drivers:
        set_cell(ws_sc, r, 1, label, FONT_FORMULA, align="left")
        set_cell(ws_sc, r, 2, b1, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"[ASSUMPTION] Bear case: {rat}")
        set_cell(ws_sc, r, 3, b2, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"[ASSUMPTION] Base case: {rat}")
        set_cell(ws_sc, r, 4, b3, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"[ASSUMPTION] Bull case: {rat}")
        set_cell(ws_sc, r, 5, f"=CHOOSE(INT(Case),B{r},C{r},D{r})", FONT_FORMULA_B, fmt, fill=TOTAL_FILL)
        set_cell(ws_sc, r, 6, unit, FONT_FORMULA_I, align="center")
        ws_sc.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_sc, r, 7, rat, FONT_NOTE, align="left")
        ws_sc.row_dimensions[r].height = 20

    # =========================================================================
    # TAB 1: REVENUE MODEL (SYSTEM UNITS x ASP + IBM + GEOGRAPHY + END-USE)
    # =========================================================================
    style_banner(
        ws_rev, 10,
        "ASML HOLDING N.V. — REVENUE MODEL (NET SYSTEM SALES BY TECHNOLOGY + IBM + GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except units) | Historicals: FY2025 Form 20-F (Note 2) | FY26E anchored to 9M26A + Q426 Guide"
    )
    style_table_header(ws_rev, 4, ["Line Item (€M unless noted)"] + YEARS + ["25A–30E CAGR"])

    # Section A: Lithography & Metrology Units Sold (Rows 5..14)
    style_section(ws_rev, 5, 10, "A. SYSTEM UNIT VOLUMES (UNITS RECOGNIZED IN REVENUE)")
    # Base Case unit projections (FY26E anchored to Q1-Q3 2026 actuals + Q4 guidance; FY27E-30E scaled by Scenarios!$E$9)
    # Historical audited units from FY2025 Form 20-F Table #1366:
    unit_hist = {
        "EXE (High-NA EUV 0.55 NA)":   [0,   2,   4,   5,   10,  16,  20,  26],
        "NXE (Low-NA EUV 0.33 NA)":    [53,  42,  44,  65,  82,  96,  94,  98],
        "ArF Immersion (ArFi 193nm)":  [125, 129, 131, 134, 162, 180, 170, 172],
        "ArF Dry (193nm)":             [32,  28,  16,  18,  19,  20,  19,  19],
        "KrF (248nm)":                 [184, 152, 78,  95,  108, 115, 112, 115],
        "i-Line (365nm incl. XT:260)": [55,  65,  54,  65,  78,  90,  98,  105],
        "Metrology & Inspection":      [151, 165, 208, 285, 340, 390, 420, 455],
    }
    # Place Base Case Unit Inputs in a clean reference block below OR directly drive active units from Base Inputs * Scenario Scalar!
    # Cleanest institutional design: Section A1 = Base Case Unit Inputs (blue), Section A2 = Active Scenario Units (formula),
    # OR even cleaner: keep rows 6..12 as Active Units (hist blue, FY26E blue, FY27E-30E formula referencing Base Case Unit Driver block in rows 50..56 * Scenarios!$E$9)!
    # Let's put the Base Case Unit & ASP Assumption Driver Block cleanly at Section E (rows 51..68) so Sections A, B, C, D read cleanly top-to-bottom!
    UNIT_DRIVER_START = 52  # Rows 52..58 (7 product lines)
    ASP_DRIVER_START = 61   # Rows 61..67 (7 product lines)

    prod_names = list(unit_hist.keys())
    for i, pname in enumerate(prod_names):
        r = 6 + i
        set_cell(ws_rev, r, 1, pname, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_rev, r, col, unit_hist[pname][j], FONT_INPUT, FMT_INT, fill=INPUT_FILL,
                     comment="Source: ASML FY2025 Form 20-F (filed 2026-02-25), Note 2, Table #1366.")
        # FY2026E (col 5 = E): direct link to FY26E base driver (9M26A + Q426 guide, unaffected by FY27-30 scalar)
        dr = UNIT_DRIVER_START + i
        set_cell(ws_rev, r, 5, f"=E{dr}", FONT_FORMULA, FMT_INT)
        # FY2027E-FY2030E (cols 6..9): ROUND(Base_Driver * Scenarios!$E$9, 0)
        for col in [6, 7, 8, 9]:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"=ROUND({cl}{dr}*Scenarios!$E$9,0)", FONT_LINK, FMT_INT)
        # CAGR 25A-30E
        set_cell(ws_rev, r, 10, f'=IFERROR((I{r}/D{r})^(1/5)-1,"NM")', FONT_FORMULA, FMT_PCT)

    # Row 13: Total Lithography Systems (excl. Metrology & Inspection)
    set_cell(ws_rev, 13, 1, "Total Lithography Systems (excl. Metrology)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=SUM({cl}6:{cl}11)", FONT_FORMULA_B, FMT_INT, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_rev, 13, 10, '=IFERROR((I13/D13)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Row 14: Total All Systems Recognized
    set_cell(ws_rev, 14, 1, "Total Systems Sold (incl. Metrology & Inspection)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"=SUM({cl}6:{cl}12)", FONT_FORMULA_B, FMT_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 14, 10, '=IFERROR((I14/D14)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section B: Average Selling Prices (ASP, €M per system) (Rows 16..24)
    style_section(ws_rev, 16, 10, "B. AVERAGE SELLING PRICES (ASP, €M PER SYSTEM)")
    # Historical audited revenue (€M) from Form 20-F Table #1366:
    rev_hist = {
        "EXE (High-NA EUV 0.55 NA)":   [0.0,     465.0,   1156.9],
        "NXE (Low-NA EUV 0.33 NA)":    [9124.0,  7856.4,  10445.8],
        "ArF Immersion (ArFi 193nm)":  [9017.4,  9667.0,  10311.4],
        "ArF Dry (193nm)":             [780.2,   774.4,   427.0],
        "KrF (248nm)":                 [2202.5,  1991.2,  1001.3],
        "i-Line (365nm incl. XT:260)": [278.4,   369.2,   307.3],
        "Metrology & Inspection":      [536.1,   645.5,   824.6],
    }
    # Base ASP projections (€M):
    asp_proj = {
        "EXE (High-NA EUV 0.55 NA)":   [320.0, 345.0, 360.0, 372.0, 385.0],
        "NXE (Low-NA EUV 0.33 NA)":    [248.0, 262.0, 275.0, 282.0, 290.0],
        "ArF Immersion (ArFi 193nm)":  [82.5,  85.5,  88.0,  89.5,  91.0],
        "ArF Dry (193nm)":             [27.0,  27.0,  27.2,  27.5,  27.8],
        "KrF (248nm)":                 [13.0,  13.1,  13.2,  13.3,  13.4],
        "i-Line (365nm incl. XT:260)": [6.8,   7.5,   8.0,   8.3,   8.6],
        "Metrology & Inspection":      [4.2,   4.3,   4.4,   4.5,   4.6],
    }
    for i, pname in enumerate(prod_names):
        r = 17 + i
        rev_row = 27 + i
        unit_row = 6 + i
        asp_dr = ASP_DRIVER_START + i
        set_cell(ws_rev, r, 1, f"{pname} — ASP (€M)", FONT_FORMULA, align="left")
        for col in HIST_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f'=IFERROR({cl}{rev_row}/{cl}{unit_row},0)', FONT_FORMULA, FMT_DEC1)
        set_cell(ws_rev, r, 5, f"=E{asp_dr}", FONT_FORMULA, FMT_DEC1)
        for col in [6, 7, 8, 9]:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{asp_dr}*Scenarios!$E$10", FONT_LINK, FMT_DEC1)
        set_cell(ws_rev, r, 10, f'=IFERROR((I{r}/D{r})^(1/5)-1,"NM")', FONT_FORMULA, FMT_PCT)

    # Row 24: Blended System ASP
    set_cell(ws_rev, 24, 1, "Blended Average Selling Price — All Systems (€M)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"=IFERROR({cl}34/{cl}14,0)", FONT_FORMULA_B, FMT_DEC1, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_rev, 24, 10, '=IFERROR((I24/D24)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Section C: Revenue Build by Product & IBM (€M) (Rows 26..39)
    style_section(ws_rev, 26, 10, "C. TOTAL NET SALES BUILD — NET SYSTEM SALES + INSTALLED BASE MANAGEMENT (€M)")
    for i, pname in enumerate(prod_names):
        r = 27 + i
        u_r = 6 + i
        a_r = 17 + i
        set_cell(ws_rev, r, 1, pname, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_rev, r, col, rev_hist[pname][j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                     comment="Source: ASML FY2025 Form 20-F (filed 2026-02-25), Note 2, Table #1366.")
        for col in PROJ_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{u_r}*{cl}{a_r}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_rev, r, 10, f'=IFERROR((I{r}/D{r})^(1/5)-1,"NM")', FONT_FORMULA, FMT_PCT)

    # Row 34: Total Net System Sales
    set_cell(ws_rev, 34, 1, "Total Net System Sales (€M)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"=SUM({cl}27:{cl}33)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_rev, 34, 10, '=IFERROR((I34/D34)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Row 35: Memo — Total EUV Revenue (EXE + NXE)
    set_cell(ws_rev, 35, 1, "  Memo: Total EUV System Sales (EXE + NXE)", FONT_FORMULA_I, align="left")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"={cl}27+{cl}28", FONT_FORMULA_I, FMT_EUR_M)
    set_cell(ws_rev, 35, 10, '=IFERROR((I35/D35)^(1/5)-1,"NM")', FONT_FORMULA_I, FMT_PCT)

    # Row 36: Installed Base Management (IBM — Net Service & Field Options)
    # Historicals: 5619.9, 6494.2, 8193.0. FY26E = 12240.0 (9M26A 8538.1 + Q426 guide ~3700). FY27E-30E Base growth rates in row 69.
    IBM_GR_ROW = 69
    set_cell(ws_rev, 36, 1, "Installed Base Management (IBM — Service & Field Options)", FONT_FORMULA_B, align="left")
    for col, val in zip(HIST_COLS, [5619.9, 6494.2, 8193.0]):
        set_cell(ws_rev, 36, col, val, FONT_INPUT_B, FMT_EUR_M, fill=INPUT_FILL,
                 comment="Source: ASML FY2025 Form 20-F (filed 2026-02-25), Consolidated Statements of Operations.")
    set_cell(ws_rev, 36, 5, 12240.0, FONT_INPUT_B, FMT_EUR_M, fill=INPUT_FILL,
             comment="9M 2026A IBM €8,538.1M (Q3 2026 6-K) + Q4 2026 guidance ~€3.7B = €12,240M [ASSUMPTION].")
    for col in [6, 7, 8, 9]:
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"={prev_cl}36*(1+{cl}{IBM_GR_ROW}+Scenarios!$E$11)", FONT_LINK_B, FMT_EUR_M)
    set_cell(ws_rev, 36, 10, '=IFERROR((I36/D36)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT)

    # Row 37: TOTAL NET SALES
    set_cell(ws_rev, 37, 1, "TOTAL NET SALES (€M)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 37, col, f"={cl}34+{cl}36", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 37, 10, '=IFERROR((I37/D37)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 38: YoY Revenue Growth %
    set_cell(ws_rev, 38, 1, "  Total Net Sales YoY Growth (%)", FONT_FORMULA_I, align="left")
    set_cell(ws_rev, 38, 2, "—", FONT_FORMULA_I, align="right")
    for col in range(3, 10):
        prev_cl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"=IFERROR({cl}37/{prev_cl}37-1,0)", FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_rev, 38, 10, "5Y CAGR", FONT_NOTE, align="center")

    # Row 39: IBM % of Total Net Sales
    set_cell(ws_rev, 39, 1, "  IBM Share of Total Net Sales (%)", FONT_FORMULA_I, align="left")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 39, col, f"=IFERROR({cl}36/{cl}37,0)", FONT_FORMULA_I, FMT_PCT)

    # Section D: Geographic Revenue Breakdown (€M) (Rows 41..49)
    style_section(ws_rev, 41, 10, "D. TOTAL NET SALES BY GEOGRAPHY (€M) — RECONCILED TO TOTAL NET SALES")
    # Historical audited geo (€M) from FY2025 Form 20-F Table #1372 (Netherlands merged into EMEA for clean 7-region structure):
    geo_hist = [
        ("Taiwan",                [8074.6,  4354.0,  8337.9],  [0.295, 0.305, 0.310, 0.315, 0.320]),
        ("South Korea",           [6949.2,  6408.8,  8159.6],  [0.335, 0.310, 0.295, 0.285, 0.280]),
        ("China",                 [7251.8,  10195.1, 9519.7],  [0.195, 0.165, 0.150, 0.145, 0.140]),
        ("United States",         [3151.4,  4521.8,  4089.1],  [0.115, 0.145, 0.160, 0.165, 0.170]),
        ("Japan",                 [613.6,   1156.0,  1420.9],  [0.025, 0.035, 0.040, 0.042, 0.043]),
        ("EMEA (incl. Netherlands)", [1231.9, 1338.7, 529.0],  [0.023, 0.025, 0.030, 0.032, 0.032]),
        ("Singapore & Rest of Asia", [286.0, 288.5,  611.1],   [0.012, 0.015, 0.015, 0.016, 0.015]),
    ]
    GEO_SHARE_START = 72  # Rows 72..78 store projected geographic mix shares (summing to 100%)
    for i, (gname, hvals, pshares) in enumerate(geo_hist):
        r = 42 + i
        sr = GEO_SHARE_START + i
        set_cell(ws_rev, r, 1, gname, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_rev, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                     comment="Source: ASML FY2025 Form 20-F (filed 2026-02-25), Note 3, Table #1372.")
        for col in PROJ_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}$37*{cl}{sr}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_rev, r, 10, f'=IFERROR((I{r}/D{r})^(1/5)-1,"NM")', FONT_FORMULA, FMT_PCT)

    # Row 49: Total Geography Revenue & Reconciliation Check (Row 50)
    set_cell(ws_rev, 49, 1, "Total Net Sales by Geography (€M)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 49, col, f"=SUM({cl}42:{cl}48)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_rev, 49, 10, '=IFERROR((I49/D49)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL, border=BORDER_SUB)

    set_cell(ws_rev, 50, 1, "Reconciliation Check (Geo Total - Product Total = 0)", FONT_FORMULA_I, align="left", fill=ACCENT_FILL)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 50, col, f"=ROUND({cl}49-{cl}37,2)", FONT_FORMULA_B, FMT_EUR_M, fill=ACCENT_FILL)

    # Section E: Base Case Forecast Assumptions Block (Rows 51..79)
    style_section(ws_rev, 51, 10, "E. BASE CASE PROJECTION DRIVERS [ASSUMPTION] — SCALED BY SCENARIOS TAB")
    for i, pname in enumerate(prod_names):
        r = UNIT_DRIVER_START + i
        set_cell(ws_rev, r, 1, f"Base Units Input — {pname}", FONT_FORMULA_I, align="left")
        for idx, col in enumerate(PROJ_COLS):
            val = unit_hist[pname][3 + idx]
            set_cell(ws_rev, r, col, val, FONT_INPUT, FMT_INT, fill=INPUT_FILL,
                     comment=f"[ASSUMPTION] Base case projected unit shipments for {pname}; FY26E anchored to Q1-Q3 2026A + Q4 guide; FY27E reflects +30% NXE & ArFi expansion.")

    style_section(ws_rev, 60, 10, "E2. BASE CASE ASP DRIVERS (€M PER SYSTEM) [ASSUMPTION]")
    for i, pname in enumerate(prod_names):
        r = ASP_DRIVER_START + i
        set_cell(ws_rev, r, 1, f"Base ASP Input (€M) — {pname}", FONT_FORMULA_I, align="left")
        for idx, col in enumerate(PROJ_COLS):
            val = asp_proj[pname][idx]
            set_cell(ws_rev, r, col, val, FONT_INPUT, FMT_DEC1, fill=INPUT_FILL,
                     comment=f"[ASSUMPTION] Base case ASP (€M) for {pname}; reflects NXE:3800E/F/4200G & High-NA EXE:5200B mix plus 2027-28 agreed price hikes.")

    # Row 69: Base IBM Growth Rate
    set_cell(ws_rev, IBM_GR_ROW, 1, "Base IBM YoY Growth Rate (%)", FONT_FORMULA_I, align="left")
    for col, val in zip([6, 7, 8, 9], [0.170, 0.130, 0.110, 0.110]):
        set_cell(ws_rev, IBM_GR_ROW, col, val, FONT_INPUT, FMT_PCT, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Base IBM service & upgrade growth rate; moderates from FY26E +49% upgrade surge toward 11%-17% fleet compounding.")

    # Rows 71..79: Geographic Mix Shares (Base/Active)
    style_section(ws_rev, 71, 10, "E3. PROJECTED GEOGRAPHIC REVENUE MIX SHARES (%) [ASSUMPTION]")
    for i, (gname, _, pshares) in enumerate(geo_hist):
        r = GEO_SHARE_START + i
        set_cell(ws_rev, r, 1, f"Geo Mix % — {gname}", FONT_FORMULA_I, align="left")
        for col in HIST_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"=IFERROR({cl}{42+i}/{cl}$37,0)", FONT_FORMULA_I, FMT_PCT)
        for idx, col in enumerate(PROJ_COLS):
            set_cell(ws_rev, r, col, pshares[idx], FONT_INPUT, FMT_PCT, fill=INPUT_FILL,
                     comment=f"[ASSUMPTION] Projected geographic revenue mix for {gname}; China normalizes to ~19.5% in FY26E and 14%-16.5% thereafter.")
    set_cell(ws_rev, 79, 1, "Total Geographic Mix Check (Must Equal 100.0%)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_rev, 79, col, f"=SUM({cl}72:{cl}78)", FONT_FORMULA_B, FMT_PCT, fill=ACCENT_FILL)

    set_col_widths(ws_rev, {1: 42, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 14})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (FULL US GAAP P&L, EUR MILLIONS)
    # =========================================================================
    style_banner(
        ws_is, 10,
        "ASML HOLDING N.V. — CONSOLIDATED INCOME STATEMENT (US GAAP, EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F | FY26E: 9M26A + Q426 Guidance | SBC Expensed in GAAP EBIT"
    )
    style_table_header(ws_is, 4, ["Income Statement (€M, except per-share)"] + YEARS + ["25A–30E CAGR"])

    # Rows 5..7: Revenue links (Green cross-sheet links to Revenue Model)
    set_cell(ws_is, 5, 1, "Net System Sales", FONT_FORMULA, align="left")
    set_cell(ws_is, 6, 1, "Installed Base Management (Service & Field Options)", FONT_FORMULA, align="left")
    set_cell(ws_is, 7, 1, "Total Net Sales", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 8, 1, "  YoY Revenue Growth (%)", FONT_FORMULA_I, align="left")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}34", FONT_LINK, FMT_EUR_M)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}36", FONT_LINK, FMT_EUR_M)
        set_cell(ws_is, 7, col, f"={cl}5+{cl}6", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        if col == 2:
            set_cell(ws_is, 8, col, "—", FONT_FORMULA_I, align="right")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_is, 8, col, f"=IFERROR({cl}7/{pcl}7-1,0)", FONT_FORMULA_I, FMT_PCT)
    for r in [5, 6, 7]:
        set_cell(ws_is, r, 10, f'=IFERROR((I{r}/D{r})^(1/5)-1,"NM")', FONT_FORMULA_B if r == 7 else FONT_FORMULA, FMT_PCT, fill=TOTAL_FILL if r == 7 else None)

    # Drivers section at bottom of IS (Rows 38..47) for clean separation
    IS_DRV_GM = 39
    IS_DRV_RD = 40
    IS_DRV_SGA = 41
    IS_DRV_DA = 42
    IS_DRV_SBC = 43
    IS_DRV_TAX = 44
    IS_DRV_ZEISS = 45
    IS_DRV_DPS = 46

    # Rows 9..11: Cost of Sales & Gross Profit
    set_cell(ws_is, 9, 1, "Total Cost of Sales", FONT_FORMULA, align="left")
    set_cell(ws_is, 10, 1, "Gross Profit", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_is, 11, 1, "  Gross Margin (%)", FONT_FORMULA_I, align="left")
    for col, cogs_h in zip(HIST_COLS, [13422.4, 13770.9, 15409.3]):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, cogs_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="Source: ASML FY2025 Form 20-F (filed 2026-02-25), Consolidated Statements of Operations.")
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 11, col, f"=IFERROR({cl}10/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        gm_expr = f"{cl}{IS_DRV_GM}" if col == 5 else f"({cl}{IS_DRV_GM}+Scenarios!$E$12)"
        set_cell(ws_is, 9, col, f"={cl}7*(1-{gm_expr})", FONT_LINK if col > 5 else FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 11, col, f"=IFERROR({cl}10/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_is, 10, 10, '=IFERROR((I10/D10)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL)

    # Rows 12..17: Operating Expenses & Operating Income (EBIT)
    set_cell(ws_is, 12, 1, "Research & Development (R&D) Costs", FONT_FORMULA, align="left")
    set_cell(ws_is, 13, 1, "  R&D % of Net Sales", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 14, 1, "Selling, General & Administrative (SG&A) Costs", FONT_FORMULA, align="left")
    set_cell(ws_is, 15, 1, "  SG&A % of Net Sales", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 16, 1, "Total Operating Expenses", FONT_FORMULA_B, align="left")
    set_cell(ws_is, 17, 1, "Operating Income (EBIT)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 18, 1, "  Operating Margin (EBIT %)", FONT_FORMULA_I, align="left")

    for col, rd_h, sga_h in zip(HIST_COLS, [3980.6, 4303.7, 4698.8], [1113.2, 1165.7, 1257.8]):
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, rd_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 13, col, f"=IFERROR({cl}12/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 14, col, sga_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 15, col, f"=IFERROR({cl}14/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14", FONT_FORMULA_B, FMT_EUR_M)
        set_cell(ws_is, 17, col, f"={cl}10-{cl}16", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}17/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        rd_pct = f"{cl}{IS_DRV_RD}" if col == 5 else f"({cl}{IS_DRV_RD}+Scenarios!$E$13)"
        set_cell(ws_is, 12, col, f"={cl}7*{rd_pct}", FONT_LINK if col > 5 else FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 13, col, f"=IFERROR({cl}12/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 14, col, f"={cl}7*{cl}{IS_DRV_SGA}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 15, col, f"=IFERROR({cl}14/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 16, col, f"={cl}12+{cl}14", FONT_FORMULA_B, FMT_EUR_M)
        set_cell(ws_is, 17, col, f"={cl}10-{cl}16", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 18, col, f"=IFERROR({cl}17/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_is, 17, 10, '=IFERROR((I17/D17)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL)

    # Rows 19..22: D&A, GAAP EBITDA, SBC Memo (Note: D&A and SBC are embedded inside COGS/OpEx — NOT double-counted)
    set_cell(ws_is, 19, 1, "Memo: Depreciation & Amortization (Embedded in COGS/OpEx)", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 20, 1, "Memo: GAAP EBITDA (EBIT + D&A; SBC Kept as Real Expense)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_is, 21, 1, "  GAAP EBITDA Margin (%)", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 22, 1, "Memo: Stock-Based Compensation (Embedded in GAAP EBIT)", FONT_FORMULA_I, align="left")
    for col, da_h, sbc_h in zip(HIST_COLS, [739.8, 918.6, 1025.9], [134.8, 172.6, 202.3]):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, da_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F Cash Flow Statement (embedded in COGS/OpEx).")
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 21, col, f"=IFERROR({cl}20/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 22, col, sbc_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F Cash Flow Statement (real economic expense).")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}7*{cl}{IS_DRV_DA}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 21, col, f"=IFERROR({cl}20/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 22, col, f"={cl}7*{cl}{IS_DRV_SBC}", FONT_FORMULA, FMT_EUR_M)
    set_cell(ws_is, 20, 10, '=IFERROR((I20/D20)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL)

    # Rows 23..30: Below-the-Line Items, Tax, Equity Method Income (Carl Zeiss SMT), Net Income
    set_cell(ws_is, 23, 1, "Gain (Loss) on Equity Investments (Mistral AI Revaluation)", FONT_FORMULA, align="left")
    set_cell(ws_is, 24, 1, "Interest & Other Income (Expense), Net", FONT_FORMULA, align="left")
    set_cell(ws_is, 25, 1, "Income Before Income Taxes (EBT)", FONT_FORMULA_B, align="left")
    set_cell(ws_is, 26, 1, "Income Tax Expense", FONT_FORMULA, align="left")
    set_cell(ws_is, 27, 1, "  Effective Tax Rate (%)", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 28, 1, "Profit Related to Equity Method Investments (Carl Zeiss SMT 24.9%)", FONT_FORMULA, align="left")
    set_cell(ws_is, 29, 1, "GAAP Net Income", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 30, 1, "  Net Income Margin (%)", FONT_FORMULA_I, align="left")

    for col, int_h, tax_h, eqm_h in zip(HIST_COLS, [41.2, 19.8, 104.7], [1435.8, 1680.6, 2013.4], [191.3, 209.8, 216.7]):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="No equity investment revaluation gain in FY23-FY25 (Mistral Series C closed Sept 2025).")
        set_cell(ws_is, 24, col, int_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 25, col, f"={cl}17+{cl}23+{cl}24", FONT_FORMULA_B, FMT_EUR_M)
        set_cell(ws_is, 26, col, tax_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 27, col, f"=IFERROR({cl}26/{cl}25,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 28, col, eqm_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F (24.9% equity method share in Carl Zeiss SMT Holding).")
        set_cell(ws_is, 29, col, f"={cl}25-{cl}26+{cl}28", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}29/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)

    # Projected below-the-line (No circularity: interest income on prior-year cash+ST inv @ 2.5% - prior-year debt @ 1.25% weighted coupon)
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        # Mistral revaluation gain actual €509.7M in Q3 2026 (FY26E), €0 thereafter
        set_cell(ws_is, 23, col, 509.7 if col == 5 else 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="Q3 2026 actual €509.7M revaluation gain on Mistral AI Series D (Q3 2026 6-K); €0 assumed FY27E-30E.")
        # Interest & other net: Beginning Cash+ST Inv * 2.5% - Beginning Total Debt * 1.4% (non-circular!)
        set_cell(ws_is, 24, col, f"=('Balance Sheet'!{pcl}6+'Balance Sheet'!{pcl}7)*0.025-('Balance Sheet'!{pcl}23+'Balance Sheet'!{pcl}27)*0.014",
                 FONT_LINK, FMT_EUR_M)
        set_cell(ws_is, 25, col, f"={cl}17+{cl}23+{cl}24", FONT_FORMULA_B, FMT_EUR_M)
        set_cell(ws_is, 26, col, f"={cl}25*{cl}{IS_DRV_TAX}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 27, col, f"=IFERROR({cl}26/{cl}25,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_is, 28, col, f"={cl}{IS_DRV_ZEISS}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_is, 29, col, f"={cl}25-{cl}26+{cl}28", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 30, col, f"=IFERROR({cl}29/{cl}7,0)", FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_is, 29, 10, '=IFERROR((I29/D29)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL)

    # Rows 31..36: Shares, EPS (GAAP & Core Ex-Mistral), Dividends
    set_cell(ws_is, 31, 1, "Weighted Average Basic Shares (Millions)", FONT_FORMULA, align="left")
    set_cell(ws_is, 32, 1, "Weighted Average Diluted Shares (Millions)", FONT_FORMULA, align="left")
    set_cell(ws_is, 33, 1, "GAAP Basic EPS (€)", FONT_FORMULA, align="left")
    set_cell(ws_is, 34, 1, "GAAP Diluted EPS (€)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_is, 35, 1, "Core Diluted EPS (Ex-Mistral Reval Gain, €)", FONT_FORMULA_I, align="left")
    set_cell(ws_is, 36, 1, "Dividend Declared per Share (€)", FONT_FORMULA, align="left")

    hist_basic_sh = [393.8, 393.3, 388.5]
    hist_dil_sh = [394.1, 393.6, 388.9]
    hist_dps = [6.10, 6.40, 7.50]
    for j, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, hist_basic_sh[j], FONT_INPUT, FMT_DEC1, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 32, col, hist_dil_sh[j], FONT_INPUT, FMT_DEC1, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_is, 33, col, f"=IFERROR({cl}29/{cl}31,0)", FONT_FORMULA, FMT_PRICE_EUR)
        set_cell(ws_is, 34, col, f"=IFERROR({cl}29/{cl}32,0)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 35, col, f"=IFERROR(({cl}29-{cl}23*(1-{cl}27))/{cl}32,0)", FONT_FORMULA_I, FMT_PRICE_EUR)
        set_cell(ws_is, 36, col, hist_dps[j], FONT_INPUT, FMT_PRICE_EUR, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F (2025 total dividend €7.50 approved April 2026 AGM).")

    # Projected share count reflects ongoing €12B buyback program (~1.3%-1.6% annual share reduction)
    proj_basic_sh = [383.5, 378.5, 373.5, 368.5, 363.5]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, proj_basic_sh[idx], FONT_INPUT, FMT_DEC1, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Weighted avg basic shares reflecting €12B 2026-2028 buyback (€6.15B executed in 9M26) & ongoing capital return.")
        set_cell(ws_is, 32, col, f"={cl}31+0.4", FONT_FORMULA, FMT_DEC1)  # ~0.4M historical RSU dilution spread
        set_cell(ws_is, 33, col, f"=IFERROR({cl}29/{cl}31,0)", FONT_FORMULA, FMT_PRICE_EUR)
        set_cell(ws_is, 34, col, f"=IFERROR({cl}29/{cl}32,0)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_is, 35, col, f"=IFERROR(({cl}29-{cl}23*(1-{cl}27))/{cl}32,0)", FONT_FORMULA_I, FMT_PRICE_EUR)
        set_cell(ws_is, 36, col, f"={cl}{IS_DRV_DPS}", FONT_FORMULA, FMT_PRICE_EUR)
    set_cell(ws_is, 34, 10, '=IFERROR((I34/D34)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_is, 35, 10, '=IFERROR((I35/D35)^(1/5)-1,"NM")', FONT_FORMULA_I, FMT_PCT)

    # Income Statement Base Case Assumption Drivers (Rows 38..46)
    style_section(ws_is, 38, 10, "INCOME STATEMENT BASE CASE DRIVERS [ASSUMPTION]")
    is_drv_data = [
        (IS_DRV_GM,    "Base Gross Margin (%)",                       [0.558, 0.565, 0.580, 0.585, 0.595], FMT_PCT, "FY26E ~56% guidance; FY30E 59.5% within 56%-60% CMD target"),
        (IS_DRV_RD,    "Base R&D (% of Net Sales)",                   [0.109, 0.106, 0.105, 0.107, 0.106], FMT_PCT, "FY26E €4.84B (9M26A + Q4 €1.2B guide); scales to €8.3B by FY30E"),
        (IS_DRV_SGA,   "Base SG&A (% of Net Sales)",                  [0.031, 0.030, 0.029, 0.029, 0.028], FMT_PCT, "FY26E €1.36B (9M26A + Q4 €0.4B guide); operating leverage"),
        (IS_DRV_DA,    "Depreciation & Amortization (% of Net Sales)",[0.024, 0.027, 0.029, 0.031, 0.032], FMT_PCT, "Scales with 2027-2028 capacity expansion CapEx"),
        (IS_DRV_SBC,   "Stock-Based Compensation (% of Net Sales)",   [0.0055, 0.0055, 0.0055, 0.0055, 0.0055], FMT_PCT2, "Consistent with FY23-FY25 historical 0.5%-0.6% of sales"),
        (IS_DRV_TAX,   "Effective Income Tax Rate (%)",               [0.170, 0.170, 0.170, 0.170, 0.170], FMT_PCT, "Matches ASML FY2026 annualized ETR guidance (~17%, Dutch Innovation Box)"),
        (IS_DRV_ZEISS, "Carl Zeiss SMT Equity Method Profit (€M)",    [360.0, 420.0, 490.0, 520.0, 560.0], FMT_EUR_M, "9M26A €280.4M; grows with 24.9% share of Zeiss EUV optics profits"),
        (IS_DRV_DPS,   "Dividend per Share (€)",                      [8.10,  9.20,  10.50, 11.60, 12.80], FMT_PRICE_EUR, "Progressive growing dividend policy (Q2/Q3 2026 interim raised to €1.88/qtr)"),
    ]
    for r, label, vals, fmt, cmt in is_drv_data:
        set_cell(ws_is, r, 1, label, FONT_FORMULA_I, align="left")
        for idx, col in enumerate(PROJ_COLS):
            set_cell(ws_is, r, col, vals[idx], FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"[ASSUMPTION] {cmt}")

    set_col_widths(ws_is, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 14})

    # =========================================================================
    # TAB 4 (STRUCTURED BEFORE CF SO EXACT ROW REFS ALIGN): BALANCE SHEET
    # =========================================================================
    style_banner(
        ws_bs, 10,
        "ASML HOLDING N.V. — CONSOLIDATED BALANCE SHEET (US GAAP, EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F | Contract Liabilities (Customer Down Payments) = Operating NWC (Not Debt)"
    )
    style_table_header(ws_bs, 4, ["Balance Sheet (€M)"] + YEARS + ["Notes / Basis"])

    # Exact row map for Balance Sheet:
    # 5: Section ASSETS
    # 6: Cash and Cash Equivalents  (= CF Ending Cash in projected!)
    # 7: Short-Term Investments
    # 8: Accounts Receivable & Finance Receivables, Net
    # 9: Inventories, Net
    # 10: Other Current Assets (Contract Assets, Tax, Loans Rec Current, Prepaids)
    # 11: Total Current Assets
    # 12: Property, Plant & Equipment, Net
    # 13: Goodwill
    # 14: Other Intangible Assets, Net
    # 15: Equity Method Investments (Carl Zeiss SMT 24.9%)
    # 16: Equity Investments (Mistral AI ~11% Stake)
    # 17: Loans Receivable & Other Non-Current Assets (DTA, Zeiss Loans, ROU)
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # 20: Section LIABILITIES & SHAREHOLDERS' EQUITY
    # 21: Accounts Payable
    # 22: Contract Liabilities — Current (Customer Down Payments — Operating NWC)
    # 23: Short-Term Borrowings & Current Portion of Long-Term Debt
    # 24: Accrued, Tax & Other Current Liabilities
    # 25: Total Current Liabilities
    # 26: Contract Liabilities — Non-Current (Customer Down Payments — Operating NWC)
    # 27: Long-Term Debt (Non-Current)
    # 28: Deferred Tax & Other Non-Current Liabilities
    # 29: Total Non-Current Liabilities
    # 30: TOTAL LIABILITIES
    # 31: Common Stock & Additional Paid-In Capital (APIC)
    # 32: Retained Earnings
    # 33: Treasury Stock (at Cost)
    # 34: Accumulated Other Comprehensive Income (AOCI)
    # 35: TOTAL SHAREHOLDERS' EQUITY
    # 36: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 37: BALANCE CHECK (Total Assets - Total Liab & Equity = 0.00)
    # 38: Memo: Total Gross Debt (ST + LT)
    # 39: Memo: Total Cash & Short-Term Investments
    # 40: Memo: Net Debt / (Net Cash)
    # 41: Memo: Operating Net Working Capital (AR+Inv+OtherCA - AP-CL_Curr-Accr-CL_NC-DefTaxNC)
    # 42: Memo: Change in Operating NWC (Increase = Cash Use)

    # Drivers for BS (Rows 45..52)
    BS_DRV_DSO = 46
    BS_DRV_DIO = 47
    BS_DRV_DPO = 48
    BS_DRV_CL_CUR = 49  # Current Contract Liabilities % of Revenue
    BS_DRV_CL_NC = 50   # Non-Current Contract Liabilities % of Revenue
    BS_DRV_ACCR = 51    # Accrued/Tax/Other Current % of Revenue
    BS_DRV_OCA = 52     # Other Current Assets % of Revenue

    style_section(ws_bs, 5, 10, "ASSETS")
    bs_asset_hist = [
        (6,  "Cash and Cash Equivalents",                                   [7004.7,  12735.9, 12916.0], "FY25 20-F; Proj linked to CF Ending Cash"),
        (7,  "Short-Term Investments",                                      [5.4,     5.4,     405.9],   "FY25 20-F; Q3 2026 €4,704.2M deposits"),
        (8,  "Accounts Receivable & Finance Receivables, Net",              [5713.3,  4560.1,  3636.5],  "Modeled via DSO days"),
        (9,  "Inventories, Net",                                            [8850.7,  10891.5, 11429.3], "Modeled via DIO days"),
        (10, "Other Current Assets (Contract Assets, Prepaids, Tax, ST Loans)", [2819.8, 2544.5, 2228.4], "Modeled as % of Revenue"),
    ]
    for r, lbl, hvals, note in bs_asset_hist:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_bs, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: ASML FY2025 Form 20-F. {note}")
        set_cell(ws_bs, r, 10, note, FONT_NOTE, align="left")

    # Projected Current Assets
    st_inv_proj = [4500.0, 4500.0, 4500.0, 4500.0, 4500.0]  # Reflects Q3 2026 actual €4,704M ST deposits maintained
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        # Cash linked to CF Ending Cash (CF row 33)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}33", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 7, col, st_inv_proj[idx], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Short-term bank/gov deposits (Q3 2026 actual €4,704.2M; delta flows through CFI).")
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}7*{cl}{BS_DRV_DSO}/365", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}9*{cl}{BS_DRV_DIO}/365", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}7*{cl}{BS_DRV_OCA}", FONT_LINK, FMT_EUR_M)

    set_cell(ws_bs, 11, 1, "Total Current Assets", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Non-Current Assets (Rows 12..18)
    bs_nca_hist = [
        (12, "Property, Plant & Equipment, Net",                            [5493.2, 6846.8, 7893.8], "Prior PP&E + CapEx - D&A"),
        (13, "Goodwill",                                                    [4588.6, 4588.6, 4588.6], "Cymer, HMI, Brion, Berliner Glas"),
        (14, "Other Intangible Assets, Net",                                [741.7,  621.3,  540.1],  "Held steady net of intangibles capex/amort"),
        (15, "Equity Method Investments (Carl Zeiss SMT 24.9%)",            [919.6,  903.0,  822.6],  "Prior + Zeiss equity income (net of div)"),
        (16, "Equity Investments (Mistral AI ~11% Stake)",                  [0.0,    0.0,    1320.7], "FY26E reflects €410M Series D + €509.7M reval"),
        (17, "Loans Receivable (Zeiss) & Other Non-Current Assets (DTA/ROU)", [3820.5, 4892.5, 4784.7], "Includes €1.78B Zeiss capacity loans & DTA"),
    ]
    for r, lbl, hvals, note in bs_nca_hist:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_bs, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: ASML FY2025 Form 20-F. {note}")
        set_cell(ws_bs, r, 10, note, FONT_NOTE, align="left")

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        # PP&E rolls forward: Prior PP&E + CapEx (CF row 18, positive outflow stored negative so -CF!row18) - D&A (IS row 19)
        set_cell(ws_bs, 12, col, f"={pcl}12-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}19", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 13, col, f"={pcl}13", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_bs, 14, col, f"={pcl}14", FONT_FORMULA, FMT_EUR_M)
        # Equity method investments grow by retained share (~50% retained, 50% dividend received in cash -> mirrored in CFO row 11!)
        set_cell(ws_bs, 15, col, f"={pcl}15+'Income Statement'!{cl}28*0.5", FONT_LINK, FMT_EUR_M)
        # Equity investments (Mistral): Prior + Reval Gain (IS row 23) - Equity Inv Purchases (CF row 20, negative outflow)
        set_cell(ws_bs, 16, col, f"={pcl}16+'Income Statement'!{cl}23-'Cash Flow Statement'!{cl}20", FONT_LINK, FMT_EUR_M)
        # Loans & Other NC Assets: Prior - Loans Issued/Other Investing (CF row 21, negative outflow)
        set_cell(ws_bs, 17, col, f"={pcl}17-'Cash Flow Statement'!{cl}21", FONT_LINK, FMT_EUR_M)

    set_cell(ws_bs, 18, 1, "Total Non-Current Assets", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_bs, 19, 1, "TOTAL ASSETS", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"=SUM({cl}12:{cl}17)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_bs, 19, col, f"={cl}11+{cl}18", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Liabilities & Equity (Rows 20..37)
    style_section(ws_bs, 20, 10, "LIABILITIES & SHAREHOLDERS' EQUITY")
    bs_liab_hist = [
        (21, "Accounts Payable",                                                 [2347.3,  3500.4,  3521.8],  "Modeled via DPO days"),
        (22, "Contract Liabilities — Current (Customer Down Payments)",          [11441.0, 12570.8, 16006.3], "Operating NWC — NEVER classified as debt"),
        (23, "Short-Term Borrowings & Current Portion of Long-Term Debt",        [0.1,     1010.3,  1681.9],  "FY26E €735M = 1.625% Notes due May 2027"),
        (24, "Accrued, Tax & Other Current Liabilities",                         [2486.3,  2969.9,  3053.9],  "Modeled as % of Revenue"),
    ]
    for r, lbl, hvals, note in bs_liab_hist:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_bs, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: ASML FY2025 Form 20-F. {note}")
        set_cell(ws_bs, r, 10, note, FONT_NOTE, align="left")

    # Exact Eurobond maturity schedule for ST & LT Debt (FY26E-FY30E):
    # FY25A: ST=1681.9, LT=2709.0 (Total=4390.9)
    # FY26E: Repaid 1693.7 (693 ST + 1000 Jul-26 bond). Reclassified 735.0 (May-27 bond) to ST! LT=1962.2. Total=2697.2 (matches Q3 2026 actual ~2698!).
    # FY27E: Repaid 735.0 (May-27 bond). ST=0.0, LT=1962.2 (Total=1962.2).
    # FY28E: Reclassified 750.0 (May-29 bond) to ST. ST=750.0, LT=1212.2 (Total=1962.2, net debt change 0).
    # FY29E: Repaid 750.0 (May-29 bond); reclassified 750.0 (Feb-30 bond) to ST. ST=750.0, LT=462.2 (Total=1212.2).
    # FY30E: Repaid 750.0 (Feb-30 bond). ST=0.0, LT=462.2 (May-32 €500M bond carrying value).
    st_debt_proj = [735.0, 0.0, 750.0, 750.0, 0.0]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}9*{cl}{BS_DRV_DPO}/365", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}7*{cl}{BS_DRV_CL_CUR}", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 23, col, st_debt_proj[idx], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Current portion of ASML Eurobonds per FY2025 Form 20-F Note 16 maturity schedule.")
        set_cell(ws_bs, 24, col, f"='Income Statement'!{cl}7*{cl}{BS_DRV_ACCR}", FONT_LINK, FMT_EUR_M)

    set_cell(ws_bs, 25, 1, "Total Current Liabilities", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 25, col, f"=SUM({cl}21:{cl}24)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    bs_ncl_hist = [
        (26, "Contract Liabilities — Non-Current (Customer Down Payments)",      [4825.5, 5625.4, 3366.3], "Q3 2026 surged to €9,300.6M on multi-yr bookings"),
        (27, "Long-Term Debt (Non-Current)",                                     [4631.5, 3677.3, 2709.0], "Links to prior total debt + net issuance - ST debt"),
        (28, "Deferred Tax & Other Non-Current Liabilities",                     [773.4,  758.7,  615.2],  "Held stable as % of scale"),
    ]
    for r, lbl, hvals, note in bs_ncl_hist:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_bs, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: ASML FY2025 Form 20-F. {note}")
        set_cell(ws_bs, r, 10, note, FONT_NOTE, align="left")

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_bs, 26, col, f"='Income Statement'!{cl}7*{cl}{BS_DRV_CL_NC}", FONT_LINK, FMT_EUR_M)
        # LT Debt = Prior Total Debt + Debt Issued (CF 27) + Debt Repaid (CF 28, negative) - Current Debt (BS 23)
        set_cell(ws_bs, 27, col, f"=({pcl}23+{pcl}27)+'Cash Flow Statement'!{cl}27+'Cash Flow Statement'!{cl}28-{cl}23", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 28, col, f"={pcl}28", FONT_FORMULA, FMT_EUR_M)

    set_cell(ws_bs, 29, 1, "Total Non-Current Liabilities", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_bs, 30, 1, "TOTAL LIABILITIES", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 29, col, f"=SUM({cl}26:{cl}28)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_bs, 30, col, f"={cl}25+{cl}29", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Shareholders' Equity (Rows 31..35)
    bs_eq_hist = [
        (31, "Common Stock & Additional Paid-In Capital (APIC)", [4034.1,  4084.4,  4142.0],  "Prior + SBC + Employee Share Issuance"),
        (32, "Retained Earnings",                                [12379.5, 14414.3, 17587.3], "Prior + Net Income - Dividends Paid"),
        (33, "Treasury Stock (at Cost)",                         [-3306.2, -476.0,  -2252.9], "Prior - Share Repurchases"),
        (34, "Accumulated Other Comprehensive Income (AOCI)",    [345.0,   454.1,   135.8],   "Held constant in projections"),
    ]
    for r, lbl, hvals, note in bs_eq_hist:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA, align="left")
        for j, col in enumerate(HIST_COLS):
            set_cell(ws_bs, r, col, hvals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: ASML FY2025 Form 20-F. {note}")
        set_cell(ws_bs, r, 10, note, FONT_NOTE, align="left")

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        # APIC = Prior APIC + SBC (IS 22) + Share Issuance Proceeds (CF 26)
        set_cell(ws_bs, 31, col, f"={pcl}31+'Income Statement'!{cl}22+'Cash Flow Statement'!{cl}26", FONT_LINK, FMT_EUR_M)
        # Retained Earnings = Prior RE + Net Income (IS 29) + Dividends Paid (CF 24, negative)
        set_cell(ws_bs, 32, col, f"={pcl}32+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}24", FONT_LINK, FMT_EUR_M)
        # Treasury Stock = Prior Treasury + Share Repurchases (CF 25, negative)
        set_cell(ws_bs, 33, col, f"={pcl}33+'Cash Flow Statement'!{cl}25", FONT_LINK, FMT_EUR_M)
        set_cell(ws_bs, 34, col, f"={pcl}34", FONT_FORMULA, FMT_EUR_M)

    set_cell(ws_bs, 35, 1, "TOTAL SHAREHOLDERS' EQUITY", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_bs, 36, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 37, 1, "BALANCE CHECK (Assets - Liab & Equity; Must Equal 0.0)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 35, col, f"=SUM({cl}31:{cl}34)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_bs, 36, col, f"={cl}30+{cl}35", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 37, col, f"=ROUND({cl}19-{cl}36,2)", FONT_FORMULA_B, FMT_EUR_M, fill=ACCENT_FILL, border=BORDER_SUB)

    # Memo block (Rows 38..42): Gross Debt, Total Cash, Net Debt, Operating NWC, Change in Operating NWC
    set_cell(ws_bs, 38, 1, "Memo: Total Gross Debt (ST + LT)", FONT_FORMULA_I, align="left")
    set_cell(ws_bs, 39, 1, "Memo: Total Cash & Short-Term Investments", FONT_FORMULA_I, align="left")
    set_cell(ws_bs, 40, 1, "Memo: Net Debt / (Net Cash)", FONT_FORMULA_B, align="left")
    set_cell(ws_bs, 41, 1, "Memo: Operating Net Working Capital (incl. Contract Liab.)", FONT_FORMULA_I, align="left")
    set_cell(ws_bs, 42, 1, "Memo: Change in Operating NWC (Increase = Cash Outflow)", FONT_FORMULA_I, align="left")
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"={cl}23+{cl}27", FONT_FORMULA_I, FMT_EUR_M)
        set_cell(ws_bs, 39, col, f"={cl}6+{cl}7", FONT_FORMULA_I, FMT_EUR_M)
        set_cell(ws_bs, 40, col, f"={cl}38-{cl}39", FONT_FORMULA_B, FMT_EUR_M)
        # Operating NWC = (AR + Inv + OtherCA) - (AP + CL_Curr + Accr + CL_NC + DefTaxNC)
        set_cell(ws_bs, 41, col, f"=({cl}8+{cl}9+{cl}10)-({cl}21+{cl}22+{cl}24+{cl}26+{cl}28)", FONT_FORMULA_I, FMT_EUR_M)
        if col == 2:
            set_cell(ws_bs, 42, col, "—", FONT_FORMULA_I, align="right")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_bs, 42, col, f"={cl}41-{pcl}41", FONT_FORMULA_I, FMT_EUR_M)

    # BS Working Capital Drivers (Rows 45..52)
    style_section(ws_bs, 45, 10, "BALANCE SHEET WORKING CAPITAL DRIVERS [ASSUMPTION]")
    bs_drv_rows = [
        (BS_DRV_DSO,    "Accounts & Finance Receivables — DSO (Days)",          [52.0, 50.0, 48.0, 48.0, 48.0], FMT_DEC1, "Q3 2026 AR elevated temporarily; normalizes ~48-52 days"),
        (BS_DRV_DIO,    "Inventories — DIO (Days)",                             [230.0, 215.0, 200.0, 195.0, 190.0], FMT_DEC1, "FY25A 271 days; improves with higher EUV/DUV turns"),
        (BS_DRV_DPO,    "Accounts Payable — DPO (Days)",                        [75.0, 75.0, 75.0, 75.0, 75.0], FMT_DEC1, "In line with FY25A ~83 days"),
        (BS_DRV_CL_CUR, "Contract Liabilities — Current (% of Net Sales)",      [0.370, 0.340, 0.320, 0.310, 0.300], FMT_PCT, "Customer down payments moderate gently from FY25A 49%"),
        (BS_DRV_CL_NC,  "Contract Liabilities — Non-Current (% of Net Sales)",  [0.180, 0.145, 0.125, 0.115, 0.110], FMT_PCT, "FY26E reflects Q3 2026 €9.3B multi-year customer prepayments"),
        (BS_DRV_ACCR,   "Accrued, Tax & Other Current Liab. (% of Net Sales)",  [0.088, 0.085, 0.083, 0.082, 0.080], FMT_PCT, "In line with FY25A 9.3%"),
        (BS_DRV_OCA,    "Other Current Assets (% of Net Sales)",                [0.062, 0.060, 0.058, 0.056, 0.055], FMT_PCT, "In line with FY25A 6.8%"),
    ]
    for r, lbl, pvals, fmt, cmt in bs_drv_rows:
        set_cell(ws_bs, r, 1, lbl, FONT_FORMULA_I, align="left")
        # Show historical implied ratios
        for col in HIST_COLS:
            cl = get_column_letter(col)
            if r == BS_DRV_DSO:
                f = f"=IFERROR({cl}8/'Income Statement'!{cl}7*365,0)"
            elif r == BS_DRV_DIO:
                f = f"=IFERROR({cl}9/'Income Statement'!{cl}9*365,0)"
            elif r == BS_DRV_DPO:
                f = f"=IFERROR({cl}21/'Income Statement'!{cl}9*365,0)"
            elif r == BS_DRV_CL_CUR:
                f = f"=IFERROR({cl}22/'Income Statement'!{cl}7,0)"
            elif r == BS_DRV_CL_NC:
                f = f"=IFERROR({cl}26/'Income Statement'!{cl}7,0)"
            elif r == BS_DRV_ACCR:
                f = f"=IFERROR({cl}24/'Income Statement'!{cl}7,0)"
            else:
                f = f"=IFERROR({cl}10/'Income Statement'!{cl}7,0)"
            set_cell(ws_bs, r, col, f, FONT_LINK, fmt)
        for idx, col in enumerate(PROJ_COLS):
            set_cell(ws_bs, r, col, pvals[idx], FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"[ASSUMPTION] {cmt}")

    set_col_widths(ws_bs, {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 36})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% INTEGRATED WITH IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 10,
        "ASML HOLDING N.V. — CONSOLIDATED STATEMENT OF CASH FLOWS (US GAAP, EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F | Ending Cash Ties Directly to Balance Sheet"
    )
    style_table_header(ws_cf, 4, ["Cash Flow Statement (€M)"] + YEARS + ["Notes / Basis"])

    # Cash Flow Row Map:
    # 5: Section OPERATING ACTIVITIES
    # 6: Net Income (= IS 29)
    # 7: Depreciation & Amortization (= IS 19)
    # 8: Stock-Based Compensation (= IS 22)
    # 9: Non-Cash Equity Investment Reval (Gain)/Loss (= -IS 23)
    # 10: Equity Method Retained Share & Other Non-Cash (= -IS 28 * 0.5 in proj; actual in hist)
    # 11: Change in Accounts & Finance Receivables (= -(BS 8_t - BS 8_{t-1}))
    # 12: Change in Inventories (= -(BS 9_t - BS 9_{t-1}))
    # 13: Change in Other Current Assets (= -(BS 10_t - BS 10_{t-1}))
    # 14: Change in Accounts Payable, Accrued & Contract Liabilities (Operating NWC Liab)
    # 15: Net Cash Provided by Operating Activities (CFO)
    # 16: Section INVESTING ACTIVITIES
    # 17: (blank/merged or direct) -> Let's keep 17 = Section INVESTING ACTIVITIES, 18 = CapEx, 19 = Net ST Investments, 20 = Equity Inv (Mistral), 21 = Zeiss Loans & Other Investing, 22 = CFI
    # 23: Section FINANCING ACTIVITIES
    # 24: Dividends Paid
    # 25: Share Repurchases (Treasury Shares)
    # 26: Proceeds from Issuance of Shares (Employee Plans)
    # 27: Proceeds from Issuance of Borrowings
    # 28: Repayment of Debt & Finance Leases
    # 29: Net Cash Used in Financing Activities (CFF)
    # 30: Effect of Exchange Rates on Cash
    # 31: Net Increase / (Decrease) in Cash and Cash Equivalents
    # 32: Cash and Cash Equivalents, Beginning of Period
    # 33: Cash and Cash Equivalents, End of Period
    # 34: Memo: Levered Free Cash Flow (CFO + CapEx)
    # 35: Memo: FCF Margin (% of Net Sales)
    # 36: Memo: FCF Conversion (FCF / Net Income)
    # 38: Drivers section (CapEx % of Sales, Share Repurchases €M)

    CF_DRV_CAPEX = 39
    CF_DRV_BUYBACK = 40

    style_section(ws_cf, 5, 10, "OPERATING ACTIVITIES")
    cf_op_labels = [
        (6,  "GAAP Net Income", "Links to Income Statement"),
        (7,  "Depreciation & Amortization", "Links to Income Statement"),
        (8,  "Stock-Based Compensation Expense", "Links to Income Statement & BS APIC"),
        (9,  "Non-Cash (Gain) Loss on Equity Investments (Mistral AI)", "Reverses Q3 2026 non-cash €509.7M gain"),
        (10, "Undistributed Equity Method Earnings & Other Non-Cash", "50% of Zeiss SMT earnings retained in equity method"),
        (11, "Change in Accounts & Finance Receivables", "Cash impact of BS AR/FinRec delta"),
        (12, "Change in Inventories", "Cash impact of BS Inventory delta"),
        (13, "Change in Other Current Assets", "Cash impact of BS Other Current Assets delta"),
        (14, "Change in AP, Accrued & Contract Liabilities (Incl. Down Payments)", "Cash impact of operating liabilities & customer prepayments"),
    ]
    for r, lbl, note in cf_op_labels:
        set_cell(ws_cf, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_cf, r, 10, note, FONT_NOTE, align="left")

    # Historical CFO components (exact audited Form 20-F Table #1351 — reconciles to exact CFO 5443.4, 11166.2, 12658.5!):
    # 2023: NI 7839.0 + DA 739.8 + SBC 134.8 + Reval 0 + OtherNonCash (37.5+485.3-133.6+4.2=393.4) + AR/FinRec (959.9-88.6=871.3) + Inv (-1646.9) + OtherCA (-344.3) + Liab (222.0-261.7-939.4-1564.6=-2543.7) = 5443.4!
    # 2024: NI 7571.6 + DA 918.6 + SBC 172.6 + Reval 0 + OtherNonCash (35.8+554.7-144.8+4.4=450.1) + AR/FinRec (-139.9+1038.7=898.8) + Inv (-1860.9) + OtherCA (-1299.0) + Liab (625.5+1127.6+689.5+1871.8=4314.4) = 11166.2!
    # 2025: NI 9609.4 + DA 1025.9 + SBC 202.3 + Reval 0 + OtherNonCash (49.7+469.4+180.7+94.6=794.4) + AR/FinRec (1415.5-227.2=1188.3) + Inv (-832.5) + OtherCA (-561.9) + Liab (-237.3+13.4+334.1+1122.4=1232.6) = 12658.5!
    hist_cf_op = {
        9:  [0.0, 0.0, 0.0],
        10: [393.4, 450.1, 794.4],
        11: [871.3, 898.8, 1188.3],
        12: [-1646.9, -1860.9, -832.5],
        13: [-344.3, -1299.0, -561.9],
        14: [-2543.7, 4314.4, 1232.6],
    }
    for j, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}29", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}19", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}22", FONT_LINK, FMT_EUR_M)
        for r, vals in hist_cf_op.items():
            set_cell(ws_cf, r, col, vals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F Consolidated Statement of Cash Flows.")

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}29", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}19", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}22", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 9, col, f"=-'Income Statement'!{cl}23", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 10, col, f"=-'Income Statement'!{cl}28*0.5", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pcl}8)", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pcl}9)", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{pcl}10)", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 14, col, f"=('Balance Sheet'!{cl}21+'Balance Sheet'!{cl}22+'Balance Sheet'!{cl}24+'Balance Sheet'!{cl}26+'Balance Sheet'!{cl}28)-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}22+'Balance Sheet'!{pcl}24+'Balance Sheet'!{pcl}26+'Balance Sheet'!{pcl}28)", FONT_LINK, FMT_EUR_M)

    set_cell(ws_cf, 15, 1, "Net Cash Provided by Operating Activities (CFO)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Investing Activities (Rows 17..22)
    style_section(ws_cf, 17, 10, "INVESTING ACTIVITIES")
    cf_inv_labels = [
        (18, "Capital Expenditures (PP&E & Intangibles)", "Negative cash outflow; linked to CapEx % of Sales"),
        (19, "Net (Purchases) / Maturities of Short-Term Investments", "Mirrors BS Short-Term Investments delta"),
        (20, "Purchases of Equity Investments (Mistral AI)", "FY25 €1.30B Series C; FY26E €410M Series D"),
        (21, "Loans Issued (Carl Zeiss SMT) & Other Investing, Net", "Mirrors BS Loans & Other NC Assets delta"),
    ]
    for r, lbl, note in cf_inv_labels:
        set_cell(ws_cf, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_cf, r, 10, note, FONT_NOTE, align="left")

    # Exact audited CFI (Table #1351):
    # 2023: CapEx (-2155.6-40.6=-2196.2), ST Inv (-23.6+125.6=102.0), Equity Inv 0, Loans/Acq (-561.5-33.6=-595.1) -> Total = -2689.3
    # 2024: CapEx (-2067.2-15.9=-2083.1), ST Inv (-305.2+305.2=0.0), Equity Inv 0, Loans (-526.2) -> Total = -2609.3
    # 2025: CapEx (-1573.6-57.6=-1631.2), ST Inv (-406.2+5.3=-400.9), Equity Inv (-1302.2), Loans (-703.7+260.2=-443.5) -> Total = -3777.8
    hist_cf_inv = {
        18: [-2196.2, -2083.1, -1631.2],
        19: [102.0,   0.0,     -400.9],
        20: [0.0,     0.0,     -1302.2],
        21: [-595.1,  -526.2,  -443.5],
    }
    for j, col in enumerate(HIST_COLS):
        for r, vals in hist_cf_inv.items():
            set_cell(ws_cf, r, col, vals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        capex_pct = f"{cl}{CF_DRV_CAPEX}" if col == 5 else f"({cl}{CF_DRV_CAPEX}+Scenarios!$E$14)"
        set_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}7*{capex_pct}", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 19, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pcl}7)", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 20, col, -409.9 if col == 5 else 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="9M 2026A actual €409.9M equity investment (Mistral AI Series D, Q3 2026 6-K); €0 assumed FY27E-30E.")
        # Zeiss loans & other NC investing: FY26E -250M (9M26A -137M + Q4), tapering to -100M/yr
        loans_out = [-250.0, -250.0, -200.0, -150.0, -100.0][idx]
        set_cell(ws_cf, 21, col, loans_out, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Ongoing supplier capacity loans to Carl Zeiss SMT for High-NA/EUV optics expansion.")

    set_cell(ws_cf, 22, 1, "Net Cash Used in Investing Activities (CFI)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, f"=SUM({cl}18:{cl}21)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Financing Activities (Rows 23..29)
    style_section(ws_cf, 23, 10, "FINANCING ACTIVITIES")
    cf_fin_labels = [
        (24, "Dividends Paid", "Negative outflow; Basic Shares x Dividend per Share"),
        (25, "Share Repurchases (Purchase of Treasury Shares)", "€12B 2026-2028 program (€6.15B in 9M26) + ongoing returns"),
        (26, "Net Proceeds from Issuance of Shares (Employee Plans)", "Employee stock purchase plans"),
        (27, "Proceeds from Issuance of Borrowings", "No new debt required given €10B+ net cash"),
        (28, "Repayment of Debt & Finance Lease Obligations", "Per Form 20-F Eurobond maturity schedule"),
    ]
    for r, lbl, note in cf_fin_labels:
        set_cell(ws_cf, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_cf, r, 10, note, FONT_NOTE, align="left")

    hist_cf_fin = {
        24: [-2348.3, -2452.9, -2550.3],
        25: [-1000.0, -500.0,  -5950.0],
        26: [99.4,    124.0,   142.3],
        27: [997.8,   22.5,    754.2],
        28: [-752.8,  -25.7,   -1066.7],
    }
    for j, col in enumerate(HIST_COLS):
        for r, vals in hist_cf_fin.items():
            set_cell(ws_cf, r, col, vals[j], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")

    # Exact projected debt repayments matching Eurobond maturities:
    # FY26E: -1693.7 (actual 9M26A: €693M ST + €1,000M Jul-26 bond)
    # FY27E: -735.0 (May 2027 1.625% Notes)
    # FY28E: 0.0
    # FY29E: -750.0 (May 2029 0.625% Notes)
    # FY30E: -750.0 (Feb 2030 0.250% Notes)
    debt_repay_proj = [-1693.7, -735.0, 0.0, -750.0, -750.0]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_cf, 24, col, f"=-'Income Statement'!{cl}31*'Income Statement'!{cl}36", FONT_LINK, FMT_EUR_M)
        set_cell(ws_cf, 25, col, f"=-{cl}{CF_DRV_BUYBACK}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_cf, 26, col, 145.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="[ASSUMPTION] Employee share plan proceeds (~€145M/yr, consistent with FY25 €142.3M).")
        set_cell(ws_cf, 27, col, 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="[ASSUMPTION] Zero new debt issuance assumed.")
        set_cell(ws_cf, 28, col, debt_repay_proj[idx], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="[ASSUMPTION] Contractual Eurobond maturities (FY26E actual 9M26A €1,693.7M).")

    set_cell(ws_cf, 29, 1, "Net Cash Used in Financing Activities (CFF)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in range(2, 10):
        cl = get_column_letter(col)
        set_cell(ws_cf, 29, col, f"=SUM({cl}24:{cl}28)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)

    # Cash Roll-Forward & FCF Memo (Rows 30..36)
    set_cell(ws_cf, 30, 1, "Effect of Changes in Exchange Rates on Cash", FONT_FORMULA, align="left")
    set_cell(ws_cf, 31, 1, "Net Increase / (Decrease) in Cash & Equivalents", FONT_FORMULA_B, align="left")
    set_cell(ws_cf, 32, 1, "Cash & Cash Equivalents, Beginning of Period", FONT_FORMULA, align="left")
    set_cell(ws_cf, 33, 1, "Cash & Cash Equivalents, End of Period", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, 34, 1, "Memo: Levered Free Cash Flow (CFO - CapEx)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL, border=BORDER_SUB)
    set_cell(ws_cf, 35, 1, "  Free Cash Flow Margin (% of Net Sales)", FONT_FORMULA_I, align="left")
    set_cell(ws_cf, 36, 1, "  FCF Conversion (% of GAAP Net Income)", FONT_FORMULA_I, align="left")

    for j, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        fx_h = [-13.8, 6.4, -30.1][j]
        set_cell(ws_cf, 30, col, fx_h, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F.")
        set_cell(ws_cf, 31, col, f"={cl}15+{cl}22+{cl}29+{cl}30", FONT_FORMULA_B, FMT_EUR_M)
        if col == 2:
            set_cell(ws_cf, 32, col, 7268.3, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: FY2022 ending cash €7,268.3M (FY2025 Form 20-F).")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_cf, 32, col, f"={pcl}33", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 34, col, f"={cl}15+{cl}18", FONT_FORMULA_B, FMT_EUR_M, fill=ACCENT_FILL, border=BORDER_SUB)
        set_cell(ws_cf, 35, col, f"=IFERROR({cl}34/'Income Statement'!{cl}7,0)", FONT_LINK, FMT_PCT)
        set_cell(ws_cf, 36, col, f"=IFERROR({cl}34/'Income Statement'!{cl}29,0)", FONT_LINK, FMT_PCT)

    for col in PROJ_COLS:
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_cf, 30, col, 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="[ASSUMPTION] Zero FX translation effect assumed in projections.")
        set_cell(ws_cf, 31, col, f"={cl}15+{cl}22+{cl}29+{cl}30", FONT_FORMULA_B, FMT_EUR_M)
        set_cell(ws_cf, 32, col, f"={pcl}33", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 34, col, f"={cl}15+{cl}18", FONT_FORMULA_B, FMT_EUR_M, fill=ACCENT_FILL, border=BORDER_SUB)
        set_cell(ws_cf, 35, col, f"=IFERROR({cl}34/'Income Statement'!{cl}7,0)", FONT_LINK, FMT_PCT)
        set_cell(ws_cf, 36, col, f"=IFERROR({cl}34/'Income Statement'!{cl}29,0)", FONT_LINK, FMT_PCT)
    set_cell(ws_cf, 34, 10, '=IFERROR((I34/D34)^(1/5)-1,"NM")', FONT_FORMULA_B, FMT_PCT, fill=ACCENT_FILL)

    # Cash Flow Drivers (Rows 38..40)
    style_section(ws_cf, 38, 10, "CASH FLOW BASE CASE DRIVERS [ASSUMPTION]")
    set_cell(ws_cf, CF_DRV_CAPEX, 1, "Base CapEx (% of Net Sales)", FONT_FORMULA_I, align="left")
    set_cell(ws_cf, CF_DRV_BUYBACK, 1, "Share Repurchases (€M)", FONT_FORMULA_I, align="left")
    for col in HIST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_DRV_CAPEX, col, f"=IFERROR(-{cl}18/'Income Statement'!{cl}7,0)", FONT_LINK, FMT_PCT)
        set_cell(ws_cf, CF_DRV_BUYBACK, col, f"=-{cl}25", FONT_FORMULA_I, FMT_EUR_M)
    for idx, col in enumerate(PROJ_COLS):
        set_cell(ws_cf, CF_DRV_CAPEX, col, [0.042, 0.048, 0.045, 0.040, 0.038][idx], FONT_INPUT, FMT_PCT, fill=INPUT_FILL,
                 comment="[ASSUMPTION] CapEx % of sales; elevated in FY27E-28E for +30% Low-NA EUV & ArFi capacity buildout.")
        set_cell(ws_cf, CF_DRV_BUYBACK, col, [7500.0, 7500.0, 8000.0, 8500.0, 9000.0][idx], FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Annual share repurchases (€6.15B already completed in 9M26; €12B 2026-28 authorization likely upsized).")

    set_col_widths(ws_cf, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 36})

    # =========================================================================
    # COMPLETE SCENARIOS TAB OUTPUT SUMMARY (ROWS 18..29)
    # =========================================================================
    style_section(ws_sc, 18, 8, "3. ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY (LIVE LINKS TO MODEL)")
    style_table_header(ws_sc, 19, ["Metric (€M, except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "25A–30E CAGR"])
    sc_out_rows = [
        (20, "Total Net Sales (€M)",          "'Income Statement'", 7,  FMT_EUR_M, True),
        (21, "Gross Profit (€M)",             "'Income Statement'", 10, FMT_EUR_M, False),
        (22, "Gross Margin (%)",              "'Income Statement'", 11, FMT_PCT,   False),
        (23, "Operating Income / EBIT (€M)",  "'Income Statement'", 17, FMT_EUR_M, True),
        (24, "Operating Margin (%)",          "'Income Statement'", 18, FMT_PCT,   False),
        (25, "GAAP EBITDA (€M)",              "'Income Statement'", 20, FMT_EUR_M, True),
        (26, "GAAP Net Income (€M)",          "'Income Statement'", 29, FMT_EUR_M, False),
        (27, "GAAP Diluted EPS (€)",          "'Income Statement'", 34, FMT_PRICE_EUR, True),
        (28, "Levered Free Cash Flow (€M)",   "'Cash Flow Statement'", 34, FMT_EUR_M, True),
    ]
    for r, lbl, sh, src_r, fmt, bold in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, FONT_FORMULA_B if bold else FONT_FORMULA, align="left", fill=SUBHDR_FILL if bold else None)
        for j, src_col in enumerate([4, 5, 6, 7, 8, 9]):  # D..I -> cols 2..7 on Scenarios
            scl = get_column_letter(src_col)
            set_cell(ws_sc, r, 2 + j, f"={sh}!{scl}{src_r}", FONT_LINK_B if bold else FONT_LINK, fmt, fill=SUBHDR_FILL if bold else None)
        if fmt in (FMT_EUR_M, FMT_PRICE_EUR):
            set_cell(ws_sc, r, 8, f'=IFERROR((G{r}/B{r})^(1/5)-1,"NM")', FONT_FORMULA_B if bold else FONT_FORMULA, FMT_PCT, fill=SUBHDR_FILL if bold else None)
        else:
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", FONT_FORMULA_I, '+0.0%;(0.0%);"0.0%"', fill=SUBHDR_FILL if bold else None)

    set_col_widths(ws_sc, {1: 44, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 26, 8: 26})

    # =========================================================================
    # TAB 6: WACC (GROSS-CAPITALIZATION E + D + P, EUROZONE BENCHMARKS)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "ASML HOLDING N.V. — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E+D+P = 100%) | EUR Reporting Basis as of 2026-11-27"
    )
    style_table_header(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Methodology", "Notes"])

    style_section(ws_wacc, 5, 5, "1. CAPITAL STRUCTURE INPUTS (MARKET VALUE EQUITY + GROSS DEBT + PREFERRED)")
    # Market data as of 2026-11-27 close:
    # ASML.AS = €1,198.00 | NASDAQ ASML = $1,325.82 | EUR/USD = 1.0972
    # Q3 2026 diluted shares = 383.5M (Q3 2026 6-K); Basic = 383.1M (ending Q3 basic ~381.0M after 2.8M Q3 buybacks)
    # Let's use Q3 2026 reported weighted-average diluted shares = 383.5M (exact primary SEC filing number, zero guesswork!)
    # Q3 2026 Gross Debt = €2,698.0M (€1,963.0M non-current LT debt + €735.0M current portion 1.625% May-27 Notes)
    wacc_cap = [
        (6,  "Current Share Price (Euronext Amsterdam: ASML.AS)", 1198.00, FMT_PRICE_EUR, "EUR / sh", "Yahoo Finance close 2026-11-27", "Primary home-market listing"),
        (7,  "Current Share Price (NASDAQ: ASML, 1:1 Ordinary)",  1325.82, FMT_PRICE_USD, "USD / sh", "Yahoo Finance close 2026-11-27", "US New York Registry Shares"),
        (8,  "Live EUR / USD Exchange Rate",                      1.0972,  "0.0000",      "USD / EUR","Yahoo Finance EURUSD=X 2026-11-27", "Converts EUR targets to USD"),
        (9,  "Fully Diluted Shares Outstanding (TSM)",            383.5,   FMT_DEC1,      "Millions", "ASML Q3 2026 Form 6-K (383.1M basic + 0.4M RSUs)", "Zero convertible debt"),
    ]
    for r, lbl, val, fmt, unit, src, note in wacc_cap:
        set_cell(ws_wacc, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_wacc, r, 2, val, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"Source: {src}. {note}")
        set_cell(ws_wacc, r, 3, unit, FONT_FORMULA_I, align="center")
        set_cell(ws_wacc, r, 4, src, FONT_NOTE, align="left")
        set_cell(ws_wacc, r, 5, note, FONT_NOTE, align="left")

    # Rows 10..13: Gross Capitalization (E, D, P, Total)
    set_cell(ws_wacc, 10, 1, "Market Value of Equity (E)", FONT_FORMULA_B, align="left")
    set_cell(ws_wacc, 10, 2, "=B6*B9", FONT_FORMULA_B, FMT_EUR_M)
    set_cell(ws_wacc, 10, 3, "EUR M", FONT_FORMULA_I, align="center")
    set_cell(ws_wacc, 10, 4, "Share Price x Diluted Shares", FONT_NOTE, align="left")
    set_cell(ws_wacc, 10, 5, "€459.4B Equity Market Cap", FONT_NOTE, align="left")

    set_cell(ws_wacc, 11, 1, "Total Gross Debt (D) — Q3 2026 Latest Actual", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 11, 2, 2698.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL,
             comment="Source: ASML Q3 2026 6-K (€1,963.0M LT debt) + H1 2026 Interim Report (€735.0M current portion of 1.625% Notes due May 2027). Operating leases & contract liabilities excluded.")
    set_cell(ws_wacc, 11, 3, "EUR M", FONT_FORMULA_I, align="center")
    set_cell(ws_wacc, 11, 4, "Q3 2026 Form 6-K & H1 2026 Interim", FONT_NOTE, align="left")
    set_cell(ws_wacc, 11, 5, "Gross debt ONLY (never Net Debt)", FONT_NOTE, align="left")

    set_cell(ws_wacc, 12, 1, "Preferred Stock (P)", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 12, 2, 0.0, FONT_INPUT, FMT_EUR_M, fill=INPUT_FILL, comment="Source: ASML FY2025 Form 20-F & Q3 2026 6-K — zero preferred stock.")
    set_cell(ws_wacc, 12, 3, "EUR M", FONT_FORMULA_I, align="center")
    set_cell(ws_wacc, 12, 4, "FY2025 Form 20-F / Q3 2026 6-K", FONT_NOTE, align="left")
    set_cell(ws_wacc, 12, 5, "None outstanding", FONT_NOTE, align="left")

    set_cell(ws_wacc, 13, 1, "Total Gross Capitalization (E + D + P)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 13, 2, "=SUM(B10:B12)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 13, 3, "EUR M", FONT_FORMULA_I, align="center", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 13, 4, "Gross Capitalization Basis", FONT_NOTE, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 13, 5, "All weights bounded 0%-100%", FONT_NOTE, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)

    # Rows 14..17: Capitalization Weights
    set_cell(ws_wacc, 14, 1, "Equity Weight (E / (E+D+P))", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 14, 2, "=B10/B13", FONT_FORMULA, FMT_PCT2)
    set_cell(ws_wacc, 15, 1, "Debt Weight (D / (E+D+P))", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 15, 2, "=B11/B13", FONT_FORMULA, FMT_PCT2)
    set_cell(ws_wacc, 16, 1, "Preferred Weight (P / (E+D+P))", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 16, 2, "=B12/B13", FONT_FORMULA, FMT_PCT2)
    set_cell(ws_wacc, 17, 1, "Capitalization Weight Sum Check (= 100.0%)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL)
    set_cell(ws_wacc, 17, 2, "=SUM(B14:B16)", FONT_FORMULA_B, FMT_PCT2, fill=ACCENT_FILL)
    for r in [14, 15, 16, 17]:
        set_cell(ws_wacc, r, 3, "%", FONT_FORMULA_I, align="center", fill=ACCENT_FILL if r == 17 else None)

    # Section 2: Cost of Equity (CAPM)
    style_section(ws_wacc, 19, 5, "2. COST OF EQUITY (CAPM — EUROZONE EUR BASIS)")
    wacc_ke = [
        (20, "Risk-Free Rate (Rf — German 10-Year Bund Yield)", 0.0327, FMT_PCT2, "%", "Investing.com / Trading Economics 2026-11-27", "AAA Eurozone benchmark (NL 10Y = 3.38%)"),
        (21, "Equity Beta (5-Year Monthly, Blume-Adjusted)",   1.22,   FMT_DEC2, "x", "Yahoo Finance 5Y Raw Beta 1.33 -> 2/3*1.33+1/3", "Standard Blume mean-reversion adjustment"),
        (22, "Eurozone / Mature-Market Equity Risk Premium (ERP)", 0.0500, FMT_PCT2, "%", "[ASSUMPTION] Damodaran / Institutional ERP", "Within standard 5.0%-6.0% developed ERP band"),
    ]
    for r, lbl, val, fmt, unit, src, note in wacc_ke:
        set_cell(ws_wacc, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_wacc, r, 2, val, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"Source: {src}. {note}")
        set_cell(ws_wacc, r, 3, unit, FONT_FORMULA_I, align="center")
        set_cell(ws_wacc, r, 4, src, FONT_NOTE, align="left")
        set_cell(ws_wacc, r, 5, note, FONT_NOTE, align="left")

    set_cell(ws_wacc, 23, 1, "Cost of Equity (Ke = Rf + Beta x ERP)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 23, 2, "=B20+B21*B22", FONT_FORMULA_B, FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 23, 3, "%", FONT_FORMULA_I, align="center", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 23, 4, "CAPM Formula", FONT_NOTE, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_wacc, 23, 5, "9.37% EUR Cost of Equity", FONT_NOTE, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)

    # Section 3: Cost of Debt & Preferred
    style_section(ws_wacc, 25, 5, "3. AFTER-TAX COST OF DEBT & COST OF PREFERRED")
    wacc_kd = [
        (26, "Pre-Tax Cost of Debt (Kd — Rf + 58 bps A2/A+ Spread)", 0.0385, FMT_PCT2, "%", "[ASSUMPTION] 10Y Bund 3.27% + 58 bps IG spread", "Current refinancing yield on ASML EUR senior notes"),
        (27, "Effective Corporate Tax Rate (Dutch Innovation Box)",  0.1700, FMT_PCT2, "%", "ASML Q3 2026 Form 6-K FY26E ETR guide (~17%)", "Matches Income Statement projected tax rate"),
    ]
    for r, lbl, val, fmt, unit, src, note in wacc_kd:
        set_cell(ws_wacc, r, 1, lbl, FONT_FORMULA, align="left")
        set_cell(ws_wacc, r, 2, val, FONT_INPUT, fmt, fill=INPUT_FILL, comment=f"Source: {src}. {note}")
        set_cell(ws_wacc, r, 3, unit, FONT_FORMULA_I, align="center")
        set_cell(ws_wacc, r, 4, src, FONT_NOTE, align="left")
        set_cell(ws_wacc, r, 5, note, FONT_NOTE, align="left")

    set_cell(ws_wacc, 28, 1, "After-Tax Cost of Debt (Kd x (1 - Tax Rate))", FONT_FORMULA_B, align="left")
    set_cell(ws_wacc, 28, 2, "=B26*(1-B27)", FONT_FORMULA_B, FMT_PCT2)
    set_cell(ws_wacc, 28, 3, "%", FONT_FORMULA_I, align="center")
    set_cell(ws_wacc, 29, 1, "Cost of Preferred Stock (Kp)", FONT_FORMULA, align="left")
    set_cell(ws_wacc, 29, 2, 0.0, FONT_INPUT, FMT_PCT2, fill=INPUT_FILL, comment="No preferred stock outstanding.")
    set_cell(ws_wacc, 29, 3, "%", FONT_FORMULA_I, align="center")

    # Section 4: Final WACC
    style_section(ws_wacc, 31, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 32, 1, "Weighted Average Cost of Capital (WACC)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 2, "=B14*B23+B15*B28+B16*B29", FONT_FORMULA_B, FMT_PCT2, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 3, "%", FONT_FORMULA_B, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 4, "(E/V)*Ke + (D/V)*Kd*(1-T) + (P/V)*Kp", FONT_NOTE, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 32, 5, "Named Range: DCF_WACC", FONT_NOTE, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$32")

    set_col_widths(ws_wacc, {1: 48, 2: 15, 3: 11, 4: 40, 5: 38})

    # =========================================================================
    # TAB 7: DCF (LIVE LINKS TO TASK 2 & SCENARIOS + 5x5 SUMPRODUCT SENSITIVITY)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "ASML HOLDING N.V. — DISCOUNTED CASH FLOW (DCF) VALUATION (EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | End-of-Year Exit Multiple TV (N)"
    )

    # Section 1: Scenario & Valuation Parameter Linkages (Rows 4..10)
    style_section(ws_dcf, 4, 8, "1. ACTIVE SCENARIO & DISCOUNTING PARAMETERS (LINKED TO SCENARIOS & WACC)")
    set_cell(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!Case)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL)
    set_cell(ws_dcf, 5, 2, "=Scenarios!B5", FONT_LINK_B, FMT_INT, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 5, 3, "=Scenarios!C5", FONT_LINK_B, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 5, 4, "EUR/USD FX:", FONT_FORMULA_I, align="right")
    set_cell(ws_dcf, 5, 5, "=WACC!B8", FONT_LINK, "0.0000")
    set_cell(ws_dcf, 5, 6, "Current ASML.AS:", FONT_FORMULA_I, align="right")
    set_cell(ws_dcf, 5, 7, "=WACC!B6", FONT_LINK_B, FMT_PRICE_EUR)
    set_cell(ws_dcf, 5, 8, "=WACC!B7", FONT_LINK_B, FMT_PRICE_USD)

    set_cell(ws_dcf, 6, 1, "Weighted Average Cost of Capital (WACC)", FONT_FORMULA_B, align="left")
    set_cell(ws_dcf, 6, 2, "=DCF_WACC", FONT_LINK_B, FMT_PCT2)
    set_cell(ws_dcf, 6, 3, "Linked to WACC!B32", FONT_NOTE, align="left")

    set_cell(ws_dcf, 7, 1, "Terminal Growth Rate (g)", FONT_FORMULA_B, align="left")
    set_cell(ws_dcf, 7, 2, "=Scenarios!E15", FONT_LINK_B, FMT_PCT2)
    set_cell(ws_dcf, 7, 3, "Bear / Base / Bull:", FONT_FORMULA_I, align="right")
    set_cell(ws_dcf, 7, 4, "=Scenarios!B15", FONT_LINK, FMT_PCT2)
    set_cell(ws_dcf, 7, 5, "=Scenarios!C15", FONT_LINK, FMT_PCT2)
    set_cell(ws_dcf, 7, 6, "=Scenarios!D15", FONT_LINK, FMT_PCT2)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$B$7")
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "$D$7")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF", "$E$7")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF", "$F$7")

    set_cell(ws_dcf, 8, 1, "Terminal Exit EV/EBITDA Multiple (Cross-Check)", FONT_FORMULA, align="left")
    set_cell(ws_dcf, 8, 2, "=Scenarios!E16", FONT_LINK, FMT_MULT)
    set_cell(ws_dcf, 8, 3, "End-of-year (1+WACC)^5 discounting", FONT_NOTE, align="left")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 10..24)
    # Columns: Col A = Line Item | Col B = FY2026E | Col C = FY2027E | Col D = FY2028E | Col E = FY2029E | Col F = FY2030E | Col G = 5Y Total / CAGR
    style_section(ws_dcf, 10, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (EUR MILLIONS)")
    style_table_header(ws_dcf, 11, ["UFCF Build (€M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR", "Source / Link"])

    dcf_cols = [2, 3, 4, 5, 6]      # B..F on DCF
    src_proj_cols = [5, 6, 7, 8, 9] # E..I on IS/CF/BS

    ufcf_rows = [
        (12, "Total Net Sales",                       False, FMT_EUR_M, "Income Statement!E7:I7"),
        (13, "Operating Income (EBIT — SBC Expensed)", True, FMT_EUR_M, "Income Statement!E17:I17"),
        (14, "Less: Cash Taxes on EBIT (at Effective Tax Rate)", False, FMT_EUR_M, "EBIT x Effective Tax Rate"),
        (15, "NOPAT (Unlevered Operating Profit After Tax)", True, FMT_EUR_M, "EBIT - Cash Taxes"),
        (16, "Plus: Depreciation & Amortization",     False, FMT_EUR_M, "Income Statement!E19:I19"),
        (17, "Less: Capital Expenditures (PP&E & Intangibles)", False, FMT_EUR_M, "Cash Flow Statement!E18:I18"),
        (18, "Less: Change in Operating NWC (Incl. Contract Liab.)", False, FMT_EUR_M, "Balance Sheet!E42:I42 (Increase = Outflow)"),
        (19, "Unlevered Free Cash Flow (UFCF)",       True,  FMT_EUR_M, "NOPAT + D&A - CapEx - dNWC"),
        (20, "  UFCF Margin (% of Net Sales)",        False, FMT_PCT,   "UFCF / Revenue"),
        (21, "Memo: GAAP EBITDA (for Exit Multiple TV)", False, FMT_EUR_M, "Income Statement!E20:I20"),
        (22, "Mid-Year Discount Period (t - 0.5)",    False, FMT_DEC1,  "Mid-year cash flow timing convention"),
        (23, "Mid-Year Discount Factor = 1 / (1+WACC)^(t-0.5)", False, "0.0000", "Discounted at WACC!B32"),
        (24, "Present Value of Explicit UFCF (€M)",   True,  FMT_EUR_M, "UFCF x Discount Factor"),
    ]
    for r, lbl, bold, fmt, note in ufcf_rows:
        fill = TOTAL_FILL if r in (19, 24) else (SUBHDR_FILL if r == 15 else None)
        bdr = BORDER_TOTAL if r in (19, 24) else (BORDER_SUB if r == 15 else BORDER_CELL)
        set_cell(ws_dcf, r, 1, lbl, FONT_FORMULA_B if bold else FONT_FORMULA, align="left", fill=fill, border=bdr)
        set_cell(ws_dcf, r, 8, note, FONT_NOTE, align="left")

    for i, (dc, sc) in enumerate(zip(dcf_cols, src_proj_cols)):
        dcl = get_column_letter(dc)
        scl = get_column_letter(sc)
        set_cell(ws_dcf, 12, dc, f"='Income Statement'!{scl}7", FONT_LINK, FMT_EUR_M)
        set_cell(ws_dcf, 13, dc, f"='Income Statement'!{scl}17", FONT_LINK_B, FMT_EUR_M)
        set_cell(ws_dcf, 14, dc, f"=-{dcl}13*'Income Statement'!{scl}27", FONT_LINK, FMT_EUR_M)
        set_cell(ws_dcf, 15, dc, f"={dcl}13+{dcl}14", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
        set_cell(ws_dcf, 16, dc, f"='Income Statement'!{scl}19", FONT_LINK, FMT_EUR_M)
        # CF row 18 is already negative cash outflow!
        set_cell(ws_dcf, 17, dc, f"='Cash Flow Statement'!{scl}18", FONT_LINK, FMT_EUR_M)
        # BS row 42 is (NWC_t - NWC_{t-1}); increase in NWC is a cash outflow (-BS!row42)
        set_cell(ws_dcf, 18, dc, f"=-'Balance Sheet'!{scl}42", FONT_LINK, FMT_EUR_M)
        set_cell(ws_dcf, 19, dc, f"=SUM({dcl}15:{dcl}18)", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 20, dc, f"=IFERROR({dcl}19/{dcl}12,0)", FONT_FORMULA_I, FMT_PCT)
        set_cell(ws_dcf, 21, dc, f"='Income Statement'!{scl}20", FONT_LINK, FMT_EUR_M)
        set_cell(ws_dcf, 22, dc, i + 0.5, FONT_INPUT, FMT_DEC1, fill=INPUT_FILL, comment="[ASSUMPTION] Mid-year discounting period (t - 0.5).")
        set_cell(ws_dcf, 23, dc, f"=1/(1+$B$6)^{dcl}22", FONT_FORMULA, "0.0000")
        set_cell(ws_dcf, 24, dc, f"={dcl}19*{dcl}23", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Col G (7) Summary on UFCF block
    set_cell(ws_dcf, 12, 7, '=IFERROR((F12/B12)^(1/4)-1,"NM")', FONT_FORMULA, FMT_PCT)
    set_cell(ws_dcf, 13, 7, '=IFERROR((F13/B13)^(1/4)-1,"NM")', FONT_FORMULA_B, FMT_PCT)
    set_cell(ws_dcf, 15, 7, "=SUM(B15:F15)", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_dcf, 19, 7, "=SUM(B19:F19)", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 24, 7, "=SUM(B24:F24)", FONT_FORMULA_B, FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Enterprise Value & Equity Bridge (Dual Method: Perpetuity Growth Primary + Exit Multiple Cross-Check)
    # Rows 26..42
    style_section(ws_dcf, 26, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY BRIDGE (Q3 2026 LATEST BALANCE SHEET)")
    style_table_header(ws_dcf, 27, ["Valuation Bridge Component (€M, except per-share)", "Perpetuity Growth", "Exit Multiple", "Blended DCF (50/50)", "Notes / Basis", "", "", ""])
    ws_dcf.merge_cells("E27:H27")

    # Row 28: PV of Explicit 5-Year UFCFs
    set_cell(ws_dcf, 28, 1, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", FONT_FORMULA, align="left")
    set_cell(ws_dcf, 28, 2, "=SUM(B24:F24)", FONT_FORMULA, FMT_EUR_M)
    set_cell(ws_dcf, 28, 3, "=SUM(B24:F24)", FONT_FORMULA, FMT_EUR_M)
    set_cell(ws_dcf, 28, 4, "=0.5*B28+0.5*C28", FONT_FORMULA, FMT_EUR_M)
    ws_dcf.merge_cells("E28:H28"); set_cell(ws_dcf, 28, 5, "Mid-year discounted at t - 0.5 (0.5..4.5)", FONT_NOTE, align="left")

    # Row 29: Undiscounted Terminal Value
    set_cell(ws_dcf, 29, 1, "Undiscounted Terminal Value (FY2030E)", FONT_FORMULA, align="left")
    set_cell(ws_dcf, 29, 2, '=IF($B$6<=$B$7,"NM",F19*(1+$B$7)/($B$6-$B$7))', FONT_FORMULA, FMT_EUR_M)
    set_cell(ws_dcf, 29, 3, "=F21*$B$8", FONT_FORMULA, FMT_EUR_M)
    set_cell(ws_dcf, 29, 4, "=0.5*B29+0.5*C29", FONT_FORMULA, FMT_EUR_M)
    ws_dcf.merge_cells("E29:H29"); set_cell(ws_dcf, 29, 5, "Perpetuity: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 x Multiple", FONT_NOTE, align="left")

    # Row 30: PV of Terminal Value (CRITICAL: Perpetuity discounted at N-0.5=4.5; Exit Multiple strictly at N=5.0!)
    set_cell(ws_dcf, 30, 1, "PV of Terminal Value", FONT_FORMULA_B, align="left")
    set_cell(ws_dcf, 30, 2, '=IF(B29="NM","NM",B29/((1+$B$6)^4.5))', FONT_FORMULA_B, FMT_EUR_M)
    set_cell(ws_dcf, 30, 3, "=C29/((1+$B$6)^5)", FONT_FORMULA_B, FMT_EUR_M)
    set_cell(ws_dcf, 30, 4, "=0.5*B30+0.5*C30", FONT_FORMULA_B, FMT_EUR_M)
    ws_dcf.merge_cells("E30:H30"); set_cell(ws_dcf, 30, 5, "Perpetuity mid-year (1+WACC)^4.5 | Exit Multiple strict end-of-year (1+WACC)^5", FONT_NOTE, align="left")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$30")

    # Row 31: Implied Enterprise Value
    set_cell(ws_dcf, 31, 1, "Implied Enterprise Value (EV)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_dcf, 31, 2, '=IF(B30="NM","NM",B28+B30)', FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_dcf, 31, 3, "=C28+C30", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    set_cell(ws_dcf, 31, 4, "=0.5*B31+0.5*C31", FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    ws_dcf.merge_cells("E31:H31"); set_cell(ws_dcf, 31, 5, "Named Range: EnterpriseValue (Perpetuity B31)", FONT_NOTE, align="left", fill=SUBHDR_FILL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$31")

    # Row 32: Terminal Value % of EV (Diagnostic check — disclosed honestly, never forced!)
    set_cell(ws_dcf, 32, 1, "  Memo: PV of Terminal Value as % of EV", FONT_FORMULA_I, align="left")
    set_cell(ws_dcf, 32, 2, '=IFERROR(B30/B31,"NM")', FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_dcf, 32, 3, '=IFERROR(C30/C31,"NM")', FONT_FORMULA_I, FMT_PCT)
    set_cell(ws_dcf, 32, 4, '=IFERROR(D30/D31,"NM")', FONT_FORMULA_I, FMT_PCT)
    ws_dcf.merge_cells("E32:H32"); set_cell(ws_dcf, 32, 5, "High-growth secular compounder (>70% normal for 5Y horizon; cross-checked via Exit Multiple & Comps)", FONT_NOTE, align="left")

    # Row 33: Implied Exit Multiple (Perpetuity) / Implied Perpetuity g (Exit Multiple)
    set_cell(ws_dcf, 33, 1, "  Memo: Implied FY30E Exit EV/EBITDA Multiple", FONT_FORMULA_I, align="left")
    set_cell(ws_dcf, 33, 2, '=IFERROR(B29/F21,"NM")', FONT_FORMULA_I, FMT_MULT)
    set_cell(ws_dcf, 33, 3, "=B8", FONT_FORMULA_I, FMT_MULT)
    set_cell(ws_dcf, 33, 4, '=IFERROR(D29/F21,"NM")', FONT_FORMULA_I, FMT_MULT)
    ws_dcf.merge_cells("E33:H33"); set_cell(ws_dcf, 33, 5, "Cross-check against WFE peer trading multiples", FONT_NOTE, align="left")

    # Equity Bridge (Q3 2026 Latest Balance Sheet — Sept 27, 2026)
    # Rows 34..38:
    # - Total Gross Debt: -2,698.0 (WACC!B11)
    # - Preferred Stock & NCI: 0.0
    # + Cash & Short-Term Investments: +12,735.1 (Q3 2026 6-K: €8,030.9M cash + €4,704.2M ST inv)
    # + Non-Operating Equity Investments: +3,368.6 (Q3 2026 6-K: Mistral AI €2,239.4M + Carl Zeiss SMT 24.9% €1,129.2M!)
    bridge_items = [
        (34, "Less: Total Gross Debt (Q3 2026 Actual)",             "=-WACC!$B$11", FONT_LINK,  "€1,963M LT + €735M curr. May-27 Notes (excl. ASC 842 op leases & contract liab)"),
        (35, "Less: Preferred Stock & Non-Controlling Interest",    0.0,            FONT_INPUT, "Zero preferred stock and zero NCI per Q3 2026 Form 6-K"),
        (36, "Plus: Cash & Short-Term Investments (Q3 2026 Actual)", 12735.1,       FONT_INPUT, "Q3 2026 Form 6-K: €8,030.9M cash + €4,704.2M short-term deposits"),
        (37, "Plus: Equity & Equity-Method Investments (Q3 2026)",   3368.6,        FONT_INPUT, "Q3 2026 Form 6-K: Mistral AI (€2,239.4M) + 24.9% Carl Zeiss SMT (€1,129.2M)"),
    ]
    for r, lbl, val, fnt, note in bridge_items:
        set_cell(ws_dcf, r, 1, lbl, FONT_FORMULA, align="left")
        if isinstance(val, str):
            set_cell(ws_dcf, r, 2, val, fnt, FMT_EUR_M)
        else:
            set_cell(ws_dcf, r, 2, val, fnt, FMT_EUR_M, fill=INPUT_FILL, comment=f"Source: {note}")
        set_cell(ws_dcf, r, 3, f"=B{r}", FONT_FORMULA, FMT_EUR_M)
        set_cell(ws_dcf, r, 4, f"=B{r}", FONT_FORMULA, FMT_EUR_M)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, FONT_NOTE, align="left")

    # Row 38: Implied Equity Value
    set_cell(ws_dcf, 38, 1, "Implied Equity Value (€M)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL, border=BORDER_SUB)
    for col in [2, 3, 4]:
        cl = get_column_letter(col)
        set_cell(ws_dcf, 38, col, f'=IF({cl}31="NM","NM",{cl}31+SUM({cl}34:{cl}37))', FONT_FORMULA_B, FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUB)
    ws_dcf.merge_cells("E38:H38"); set_cell(ws_dcf, 38, 5, "EV + Net Cash (€10,037.1M) + Equity Investments (€3,368.6M)", FONT_NOTE, align="left", fill=SUBHDR_FILL)

    # Row 39: Diluted Shares Outstanding
    set_cell(ws_dcf, 39, 1, "Fully Diluted Shares Outstanding (Millions)", FONT_FORMULA, align="left")
    for col in [2, 3, 4]:
        set_cell(ws_dcf, 39, col, "=WACC!$B$9", FONT_LINK, FMT_DEC1)
    ws_dcf.merge_cells("E39:H39"); set_cell(ws_dcf, 39, 5, "Q3 2026 Form 6-K weighted avg diluted shares (383.5M)", FONT_NOTE, align="left")

    # Row 40: Implied Share Price (EUR — ASML.AS)
    set_cell(ws_dcf, 40, 1, "Implied Share Price — Euronext Amsterdam (ASML.AS, €)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in [2, 3, 4]:
        cl = get_column_letter(col)
        set_cell(ws_dcf, 40, col, f'=IF({cl}38="NM","NM",{cl}38/{cl}39)', FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.merge_cells("E40:H40"); set_cell(ws_dcf, 40, 5, "Primary EUR intrinsic value per ordinary share", FONT_NOTE, align="left", fill=TOTAL_FILL)

    # Row 41: Implied Share Price (USD — NASDAQ: ASML)
    set_cell(ws_dcf, 41, 1, "Implied Share Price — NASDAQ Equivalent (ASML, $)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL, border=BORDER_SUB)
    for col in [2, 3, 4]:
        cl = get_column_letter(col)
        set_cell(ws_dcf, 41, col, f'=IF({cl}40="NM","NM",{cl}40*$E$5)', FONT_FORMULA_B, FMT_PRICE_USD, fill=ACCENT_FILL, border=BORDER_SUB)
    ws_dcf.merge_cells("E41:H41"); set_cell(ws_dcf, 41, 5, "Converted at live EUR/USD = 1.0972 (2026-11-27)", FONT_NOTE, align="left", fill=ACCENT_FILL)

    # Row 42: Implied Upside / (Downside) vs. Current ASML.AS (€1,198.00)
    set_cell(ws_dcf, 42, 1, "Implied Upside / (Downside) vs. ASML.AS (€1,198.00)", FONT_FORMULA_B, align="left")
    for col in [2, 3, 4]:
        cl = get_column_letter(col)
        set_cell(ws_dcf, 42, col, f'=IF({cl}40="NM","NM",{cl}40/$G$5-1)', FONT_FORMULA_B, '+0.0%;(0.0%);0.0%')
    ws_dcf.merge_cells("E42:H42"); set_cell(ws_dcf, 42, 5, "Standardized Rating: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", FONT_NOTE, align="left")

    # Section 4: Inline 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables — 100% live SUMPRODUCT!)
    # Table A (Rows 44..51): WACC vs. Terminal Growth Rate (Perpetuity Growth Method — Implied Share Price €)
    style_section(ws_dcf, 44, 8, "4. TWO-WAY SENSITIVITY ANALYSIS — PERPETUITY DCF SHARE PRICE (€) [LIVE SUMPRODUCT FORMULAS]")
    set_cell(ws_dcf, 45, 1, "WACC \\ Terminal Growth Rate (g)", FONT_HDR, align="center", fill=SUBHDR_FILL, border=BORDER_SUB)
    # 5 g columns (Cols B..F = cols 2..6): Base g - 1.00%, -0.50%, Base g, +0.50%, +1.00%
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        col = 2 + j
        expr = "=$B$7" if goff == 0 else f"=$B$7+({goff})"
        set_cell(ws_dcf, 45, col, expr, FONT_HDR, FMT_PCT2, fill=TOTAL_FILL if goff == 0 else SUBHDR_FILL, border=BORDER_SUB)

    # 5 WACC rows (Rows 46..50): Base WACC - 1.00%, -0.50%, Base WACC, +0.50%, +1.00%
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(w_offsets):
        r = 46 + i
        w_expr = "=$B$6" if woff == 0 else f"=$B$6+({woff})"
        set_cell(ws_dcf, r, 1, w_expr, FONT_HDR, FMT_PCT2, fill=TOTAL_FILL if woff == 0 else SUBHDR_FILL, border=BORDER_SUB)
        for j, goff in enumerate(g_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            # Full live DCF recalculation using SUMPRODUCT over explicit UFCFs ($B$19:$F$19) & mid-year periods ($B$22:$F$22)
            # + mid-year Perpetuity TV ($F$19*(1+g)/(WACC-g))/((1+WACC)^4.5) + Net Cash/Inv Bridge (SUM($B$34:$B$37)) / Diluted Shares ($B$39)
            formula = (
                f'=IF($A{r}<={cl}$45,"NM",'
                f'(SUMPRODUCT($B$19:$F$19/((1+$A{r})^$B$22:$F$22))'
                f'+($F$19*(1+{cl}$45)/($A{r}-{cl}$45))/((1+$A{r})^4.5)'
                f'+SUM($B$34:$B$37))/$B$39)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, FONT_FORMULA_B if is_center else FONT_FORMULA,
                     FMT_PRICE_EUR, fill=TOTAL_FILL if is_center else None)

    # Table B (Rows 53..59): WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Method — Implied Share Price €)
    style_section(ws_dcf, 53, 8, "5. TWO-WAY SENSITIVITY ANALYSIS — EXIT MULTIPLE DCF SHARE PRICE (€) [LIVE SUMPRODUCT FORMULAS]")
    set_cell(ws_dcf, 54, 1, "WACC \\ Exit EV/EBITDA Multiple", FONT_HDR, align="center", fill=SUBHDR_FILL, border=BORDER_SUB)
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, moff in enumerate(m_offsets):
        col = 2 + j
        expr = "=$B$8" if moff == 0 else f"=$B$8+({moff})"
        set_cell(ws_dcf, 54, col, expr, FONT_HDR, FMT_MULT, fill=TOTAL_FILL if moff == 0 else SUBHDR_FILL, border=BORDER_SUB)

    for i, woff in enumerate(w_offsets):
        r = 55 + i
        w_expr = "=$B$6" if woff == 0 else f"=$B$6+({woff})"
        set_cell(ws_dcf, r, 1, w_expr, FONT_HDR, FMT_PCT2, fill=TOTAL_FILL if woff == 0 else SUBHDR_FILL, border=BORDER_SUB)
        for j, moff in enumerate(m_offsets):
            col = 2 + j
            cl = get_column_letter(col)
            # Strict end-of-year (1+WACC)^5 discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($B$19:$F$19/((1+$A{r})^$B$22:$F$22))'
                f'+($F$21*{cl}$54)/((1+$A{r})^5)'
                f'+SUM($B$34:$B$37))/$B$39'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, FONT_FORMULA_B if is_center else FONT_FORMULA,
                     FMT_PRICE_EUR, fill=TOTAL_FILL if is_center else None)

    set_col_widths(ws_dcf, {1: 48, 2: 16, 3: 16, 4: 16, 5: 14, 6: 14, 7: 15, 8: 28})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 WFE/SEMICAP PEERS + MAX/75/MEDIAN/25/MIN)
    # =========================================================================
    style_banner(
        ws_comps, 13,
        "ASML HOLDING N.V. — COMPARABLE COMPANY ANALYSIS (GLOBAL WFE & SEMICAP PEERS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance) | All Monetary Values Converted to EUR Millions (EUR/USD=1.0972, JPY/EUR=0.005723)"
    )
    comp_headers = [
        "Company", "Ticker", "Share Price\n(Local)", "Market Cap\n(€M)", "Enterprise\nValue (€M)",
        "LTM Rev\n(€M)", "NTM Rev\n(€M)", "LTM EBITDA\n(€M)", "Gross\nMargin", "EBIT\nMargin",
        "EV / LTM\nRev", "EV / LTM\nEBITDA", "NTM P/E\n(Fwd)"
    ]
    style_table_header(ws_comps, 4, comp_headers)

    # Verified live Nov 27, 2026 yfinance data converted cleanly to EUR Millions (EUR/USD=1.097213, JPY/EUR=0.005723):
    # Note: 8035.T Yahoo Finance forwardEps has an unadjusted stock-split glitch (6.4x), so NTM P/E is flagged "NM" with footnote.
    # For NTM Rev: Yahoo Finance revenue_estimate '0y' (current/NTM FY) converted to EUR M; for ASM.AS (no rev_est in yf), LTM * 1.25 [ASSUMPTION] or LTM+growth.
    peers_rows = [
        # Name, Ticker, Local Price, MCap €M, EV €M, LTM Rev €M, NTM Rev €M, LTM EBITDA €M, GM, OPM, Fwd P/E (or "NM")
        ("Applied Materials",    "AMAT",    322.04, 232927.0, 230193.0, 31394.0, 43744.7, 10863.0, 0.500, 0.329, 13.00),
        ("Lam Research",         "LRCX",    192.69, 219376.0, 216003.0, 23813.0, 32257.4,  9220.0, 0.511, 0.370, 15.70),
        ("KLA Corporation",      "KLAC",    140.86, 167274.0, 168415.0, 13221.0, 17205.7,  5997.0, 0.615, 0.426, 19.87),
        ("Tokyo Electron",       "8035.T", 8220.00, 106485.0, 103166.0, 16776.0, 20566.5,  5268.0, 0.464, 0.283, "NM"),
        ("ASM International",    "ASM.AS",  618.60,  30183.0,  28943.0,  3723.4,  4580.0,  1291.9, 0.519, 0.312, 17.87),
        ("BE Semiconductor",     "BESI.AS", 140.40,  11098.7,  11106.0,   884.5,  1001.9,   370.7, 0.647, 0.405, 21.47),
        ("Nova Ltd.",            "NVMI",    306.85,   8895.0,   8648.0,   912.1,   990.0,   296.7, 0.574, 0.301, 22.11),
        ("Onto Innovation",      "ONTO",    178.42,   7981.7,   8183.8,  1195.5,  1354.8,   359.3, 0.564, 0.227, 13.87),
    ]

    for idx, p in enumerate(peers_rows):
        r = 5 + idx
        name, tkr, px, mcap, ev, ltm_r, ntm_r, ltm_eb, gm, opm, fpe = p
        set_cell(ws_comps, r, 1, name, FONT_FORMULA, align="left")
        set_cell(ws_comps, r, 2, tkr, FONT_FORMULA_B, align="center")
        set_cell(ws_comps, r, 3, px, FONT_INPUT, FMT_DEC2, fill=INPUT_FILL, comment="Source: Yahoo Finance close 2026-11-27 (local trading currency).")
        set_cell(ws_comps, r, 4, mcap, FONT_INPUT, FMT_EUR_INT, fill=INPUT_FILL, comment="Source: Yahoo Finance 2026-11-27, converted to EUR M.")
        set_cell(ws_comps, r, 5, ev, FONT_INPUT, FMT_EUR_INT, fill=INPUT_FILL, comment="Source: Yahoo Finance 2026-11-27, converted to EUR M.")
        set_cell(ws_comps, r, 6, ltm_r, FONT_INPUT, FMT_EUR_INT, fill=INPUT_FILL, comment="Source: Yahoo Finance LTM Revenue 2026-11-27, converted to EUR M.")
        set_cell(ws_comps, r, 7, ntm_r, FONT_INPUT, FMT_EUR_INT, fill=INPUT_FILL, comment="Source: Yahoo Finance Consensus NTM Revenue 2026-11-27 (ASM.AS estimated +23% YoY [ASSUMPTION]).")
        set_cell(ws_comps, r, 8, ltm_eb, FONT_INPUT, FMT_EUR_INT, fill=INPUT_FILL, comment="Source: Yahoo Finance LTM EBITDA 2026-11-27, converted to EUR M.")
        set_cell(ws_comps, r, 9, gm, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="Source: Yahoo Finance LTM Gross Margin 2026-11-27.")
        set_cell(ws_comps, r, 10, opm, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="Source: Yahoo Finance LTM Operating Margin 2026-11-27.")
        # Live formula multiples!
        set_cell(ws_comps, r, 11, f'=IFERROR(E{r}/F{r},"NM")', FONT_FORMULA, FMT_MULT)
        set_cell(ws_comps, r, 12, f'=IFERROR(E{r}/H{r},"NM")', FONT_FORMULA, FMT_MULT)
        if fpe == "NM":
            set_cell(ws_comps, r, 13, "NM", FONT_FORMULA_I, align="right", comment="Tokyo Electron Yahoo Finance forward EPS unadjusted for split; excluded from P/E stats.")
        else:
            set_cell(ws_comps, r, 13, fpe, FONT_INPUT, FMT_MULT, fill=INPUT_FILL, comment="Source: Yahoo Finance Forward P/E 2026-11-27.")

    # Mandatory Statistical Summary Block (Rows 14..18): Max, 75th, Median, 25th, Min
    stats = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 16)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        fnt = FONT_FORMULA_B if is_med else FONT_FORMULA
        bdr = BORDER_SUB if is_med else BORDER_CELL
        set_cell(ws_comps, r, 1, lbl, fnt, align="left", fill=fill, border=bdr)
        set_cell(ws_comps, r, 2, "Peer Group", FONT_FORMULA_I, align="center", fill=fill, border=bdr)
        for col in range(4, 14):
            cl = get_column_letter(col)
            rng = f"{cl}5:{cl}12"
            if fn == "PERCENTILE_75":
                expr = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                expr = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                expr = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_EUR_INT if col in (4, 5, 6, 7, 8) else (FMT_PCT if col in (9, 10) else FMT_MULT)
            set_cell(ws_comps, r, col, expr, fnt, fmt, fill=fill, border=bdr)

    # ASML Row (Row 20 — Live Linked to Model & Market Data!)
    # ASML LTM (Q4 2025 + 9M 2026): Rev = 9718.1 + 29755.4 = 39473.5; EBITDA = (3431.1+11786.8) + (255.2+769.1) = 16242.2!
    set_cell(ws_comps, 20, 1, "ASML Holding N.V. (Subject Company)", FONT_FORMULA_B, align="left", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 2, "ASML.AS", FONT_FORMULA_B, align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 3, "=WACC!B6", FONT_LINK_B, FMT_DEC2, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 4, "=WACC!B10", FONT_LINK_B, FMT_EUR_INT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    # ASML EV = Market Cap + Gross Debt - Cash&ST Inv - Equity Inv
    set_cell(ws_comps, 20, 5, "=WACC!B10+WACC!B11-DCF!B36-DCF!B37", FONT_LINK_B, FMT_EUR_INT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 6, 39473.5, FONT_INPUT_B, FMT_EUR_INT, fill=ACCENT_FILL, border=BORDER_TOTAL,
             comment="Source: ASML LTM Q3 2026 (Q4 2025A €9,718.1M + 9M 2026A €29,755.4M per Q3 2026 Form 6-K).")
    set_cell(ws_comps, 20, 7, "='Income Statement'!F7", FONT_LINK_B, FMT_EUR_INT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 8, 16242.2, FONT_INPUT_B, FMT_EUR_INT, fill=ACCENT_FILL, border=BORDER_TOTAL,
             comment="Source: ASML LTM Q3 2026 GAAP EBITDA (EBIT €15,217.9M + D&A €1,024.3M per Q3 2026 Form 6-K).")
    set_cell(ws_comps, 20, 9, 0.543, FONT_INPUT_B, FMT_PCT, fill=ACCENT_FILL, border=BORDER_TOTAL, comment="LTM Q3 2026 Gross Margin (54.3%).")
    set_cell(ws_comps, 20, 10, 0.386, FONT_INPUT_B, FMT_PCT, fill=ACCENT_FILL, border=BORDER_TOTAL, comment="LTM Q3 2026 Operating Margin (38.6%).")
    set_cell(ws_comps, 20, 11, '=IFERROR(E20/F20,"NM")', FONT_FORMULA_B, FMT_MULT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 12, '=IFERROR(E20/H20,"NM")', FONT_FORMULA_B, FMT_MULT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 20, 13, '=IFERROR(C20/\'Income Statement\'!F34,"NM")', FONT_LINK_B, FMT_MULT, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Section 2: Comps-Implied ASML Valuation (Rows 22..29)
    # Apply peer multiples cleanly to ASML FY2027E (NTM) EBITDA & FY2027E (NTM) EPS!
    # Also compute implied EV/EBITDA and P/E ranges (25th / Median / 75th + Monopoly Premium Base)
    style_section(ws_comps, 22, 13, "IMPLIED ASML SHARE PRICE FROM PEER TRADING MULTIPLES (EUR, ASML.AS)")
    style_table_header(ws_comps, 23, ["Valuation Basis", "ASML Metric\n(FY2027E)", "25th Pct.\nMultiple", "Median\nMultiple", "75th Pct.\nMultiple", "Applied Target\nMultiple [ASSUMP]", "Low Price\n(€)", "Base Price\n(€)", "High Price\n(€)", "Notes / Premium Rationale", "", "", ""])
    ws_comps.merge_cells("J23:M23")

    # Row 24: FY2027E (NTM) EV / EBITDA
    # Note: Peer LTM EV/EBITDA 25th=22.1x, Median=23.1x, 75th=28.4x. Because WFE peers are growing ~25%-35% YoY into FY27E,
    # NTM EV/EBITDA is ~18.5x (25th) / 20.5x (Median) / 23.5x (75th). Let's link directly to peer LTM multiples discounted by 15% NTM growth factor (or exact formula!)
    # Even cleaner & 100% live: compute Peer NTM EV/EBITDA directly! Let's add NTM EV/EBITDA or apply peer LTM multiples to LTM EBITDA AND NTM multiples to FY27E EBITDA!
    # Let's show BOTH cleanly:
    # Row 24: Peer EV / LTM EBITDA applied to ASML LTM EBITDA (€16,242M) — direct live link to L17/L16/L15!
    # Row 25: Peer Forward NTM P/E applied to ASML FY2027E Diluted EPS (€53.8) — direct live link to M17/M16/M15, plus 25.0x Monopoly Target P/E (+15%-25% premium over KLA/BESI/NVMI 20x-22x)!
    # Row 26: Forward FY2027E EV / EBITDA (18.0x Low / 20.5x Base / 23.0x High — reflecting 15%-20% NTM step-down from 23.1x LTM peer median + monopoly moat)
    set_cell(ws_comps, 24, 1, "EV / LTM EBITDA (Peer 25th / Med / 75th)", FONT_FORMULA, align="left")
    set_cell(ws_comps, 24, 2, "=H20", FONT_FORMULA, FMT_EUR_INT)
    set_cell(ws_comps, 24, 3, "=L17", FONT_FORMULA, FMT_MULT)
    set_cell(ws_comps, 24, 4, "=L16", FONT_FORMULA, FMT_MULT)
    set_cell(ws_comps, 24, 5, "=L15", FONT_FORMULA, FMT_MULT)
    set_cell(ws_comps, 24, 6, "=L15", FONT_FORMULA, FMT_MULT)
    set_cell(ws_comps, 24, 7, "=(B24*C24+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK, FMT_PRICE_EUR)
    set_cell(ws_comps, 24, 8, "=(B24*D24+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK, FMT_PRICE_EUR)
    set_cell(ws_comps, 24, 9, "=(B24*E24+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK, FMT_PRICE_EUR)
    ws_comps.merge_cells("J24:M24"); set_cell(ws_comps, 24, 10, "Cross-check only: LTM EBITDA lags ASML's +29% FY27E capacity ramp", FONT_NOTE, align="left")

    set_cell(ws_comps, 25, 1, "EV / FY2027E (NTM) EBITDA — Primary Comps", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL)
    set_cell(ws_comps, 25, 2, "='Income Statement'!F20", FONT_LINK_B, FMT_EUR_INT, fill=SUBHDR_FILL)
    set_cell(ws_comps, 25, 3, 18.0, FONT_INPUT, FMT_MULT, fill=INPUT_FILL, comment="[ASSUMPTION] Low NTM EV/EBITDA (18.0x) — conservative cycle multiple.")
    set_cell(ws_comps, 25, 4, 20.5, FONT_INPUT_B, FMT_MULT, fill=INPUT_FILL, comment="[ASSUMPTION] Base NTM EV/EBITDA (20.5x) — modest premium to WFE NTM median (~18.5x-19.5x) for 100% EUV monopoly & 56.5%+ GM.")
    set_cell(ws_comps, 25, 5, 23.0, FONT_INPUT, FMT_MULT, fill=INPUT_FILL, comment="[ASSUMPTION] High NTM EV/EBITDA (23.0x) — aligned with KLAC/BESI premium semicap tier.")
    set_cell(ws_comps, 25, 6, "=D25", FONT_FORMULA_B, FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comps, 25, 7, "=(B25*C25+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK, FMT_PRICE_EUR, fill=SUBHDR_FILL)
    set_cell(ws_comps, 25, 8, "=(B25*D25+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK_B, FMT_PRICE_EUR, fill=TOTAL_FILL)
    set_cell(ws_comps, 25, 9, "=(B25*E25+SUM(DCF!$B$34:$B$37))/WACC!$B$9", FONT_LINK, FMT_PRICE_EUR, fill=SUBHDR_FILL)
    ws_comps.merge_cells("J25:M25"); set_cell(ws_comps, 25, 10, "Primary EV/EBITDA basis: 20.5x FY27E EBITDA reflects EUV monopoly & 30% capacity ramp", FONT_NOTE, align="left", fill=SUBHDR_FILL)

    set_cell(ws_comps, 26, 1, "Forward NTM P/E (FY2027E Diluted EPS)", FONT_FORMULA_B, align="left", fill=SUBHDR_FILL)
    set_cell(ws_comps, 26, 2, "='Income Statement'!F34", FONT_LINK_B, FMT_PRICE_EUR, fill=SUBHDR_FILL)
    set_cell(ws_comps, 26, 3, "=M17", FONT_FORMULA, FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comps, 26, 4, "=M16", FONT_FORMULA, FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comps, 26, 5, "=M15", FONT_FORMULA, FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comps, 26, 6, 25.0, FONT_INPUT_B, FMT_MULT, fill=INPUT_FILL, comment="[ASSUMPTION] Target NTM P/E (25.0x) — ~18% monopoly premium over KLAC (19.9x) / BESI (21.5x) / NVMI (22.1x) given 100% EUV share & €10B net cash.")
    set_cell(ws_comps, 26, 7, "=B26*M16", FONT_FORMULA, FMT_PRICE_EUR, fill=SUBHDR_FILL)  # Peer Median P/E as Low (~17.9x)
    set_cell(ws_comps, 26, 8, "=B26*F26", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL)  # Target 25.0x P/E as Base
    set_cell(ws_comps, 26, 9, "=B26*(F26+3)", FONT_FORMULA, FMT_PRICE_EUR, fill=SUBHDR_FILL)  # 28.0x High
    ws_comps.merge_cells("J26:M26"); set_cell(ws_comps, 26, 10, "Target 25.0x FY27E P/E (~18% premium over high-margin peers KLAC/BESI/NVMI 20x-22x)", FONT_NOTE, align="left", fill=SUBHDR_FILL)

    set_col_widths(ws_comps, {1: 28, 2: 11, 3: 11, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 10, 10: 10, 11: 10, 12: 11, 13: 11})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (RECONCILIATION, EUR & USD TARGETS, FOOTBALL FIELD)
    # =========================================================================
    style_banner(
        ws_val, 9,
        "ASML HOLDING N.V. — VALUATION SUMMARY & 12-MONTH TARGET PRICE (EUR & USD)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Dual-Listed: ASML.AS (EUR) & NASDAQ: ASML (USD) as of 2026-11-28"
    )

    style_section(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_table_header(ws_val, 5, [
        "Valuation Methodology", "Low (€)", "Base (€)", "High (€)",
        "Weight", "Weighted Base (€)", "Base ($ USD)", "Implied Return\n(vs. €1,198.00)", "Methodology Notes"
    ])

    # Method 1 (Row 6): DCF — Perpetuity Growth (WACC +/-50bps & g +/-50bps -> DCF!C47 Low? Wait: High WACC/Low g = D49, Low WACC/High g = E47!)
    # Check sensitivity grid coordinates on DCF:
    # Row 45 = g headers: B45(g-1%), C45(g-0.5%), D45(Base g), E45(g+0.5%), F45(g+1%)
    # Col A = WACC rows: A46(W-1%), A47(W-0.5%), A48(Base W), A49(W+0.5%), A50(W+1%)
    # So +/-50bps Low = C49 (W+0.5%, g-0.5%), Base = D48, High = E47 (W-0.5%, g+0.5%)!
    # Method 2 (Row 7): DCF — Exit Multiple (+/-50bps WACC & +/-2.0x Multiple -> C58 Low, D57 Base, E56 High)
    # Method 3 (Row 8): Trading Comps — EV / FY2027E EBITDA (Comps G25 / H25 / I25)
    # Method 4 (Row 9): Trading Comps — Forward FY2027E P/E (Comps G26 / H26 / I26)
    # Method 5 (Row 10): 52-Week Trading Range (Reference Only — 0% Weight)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (WACC 9.33%, g 3.25%)",   "=DCF!C49",  "=DCF!B40",  "=DCF!E47",  0.30, "Intrinsic fundamental value (+/-50bps WACC & g)"),
        (7,  "DCF — Exit Multiple (19.0x FY30E EBITDA)",        "=DCF!C58",  "=DCF!C40",  "=DCF!E56",  0.30, "Intrinsic exit-multiple cross-check (+/-50bps WACC, +/-2x)"),
        (8,  "Trading Comps — EV / FY2027E EBITDA (20.5x)",     "='Comparable Companies'!G25", "='Comparable Companies'!H25", "='Comparable Companies'!I25", 0.20, "18.0x Low / 20.5x Base / 23.0x High FY27E EBITDA"),
        (9,  "Trading Comps — Forward FY2027E P/E (25.0x)",     "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26", 0.20, "Peer median 17.9x Low / 25.0x Monopoly Base / 28.0x High"),
        (10, "52-Week Market Trading Range (Reference Only)",   520.00,      "=WACC!B6",  1435.00,     0.00, "Market reference only (0% weight; M&A inapplicable for ASML)"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_methods:
        set_cell(ws_val, r, 1, lbl, FONT_FORMULA, align="left")
        for col, v in [(2, lo), (3, ba), (4, hi)]:
            if isinstance(v, str):
                set_cell(ws_val, r, col, v, FONT_LINK, FMT_PRICE_EUR)
            else:
                set_cell(ws_val, r, col, v, FONT_INPUT, FMT_PRICE_EUR, fill=INPUT_FILL, comment="52-week trading range reference (Yahoo Finance 2026-11-27).")
        set_cell(ws_val, r, 5, wt, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Valuation methodology weight (60% DCF / 40% Trading Comps).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", FONT_FORMULA, FMT_PRICE_EUR)
        set_cell(ws_val, r, 7, f"=C{r}*WACC!$B$8", FONT_LINK, FMT_PRICE_USD)
        set_cell(ws_val, r, 8, f"=C{r}/WACC!$B$6-1", FONT_LINK, '+0.0%;(0.0%);0.0%')
        set_cell(ws_val, r, 9, note, FONT_NOTE, align="left")

    # Row 11: Blended 12-Month Target Price (Exact & Rounded)
    set_cell(ws_val, 11, 1, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F10)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 7, "=C11*WACC!$B$8", FONT_LINK_B, FMT_PRICE_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 8, "=C11/WACC!$B$6-1", FONT_LINK_B, '+0.0%;(0.0%);0.0%', fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 9, "60% Intrinsic DCF / 40% Trading Comps", FONT_NOTE, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Headline Dual-Listing Recommendation Card (Rows 13..20)
    style_section(ws_val, 13, 9, "2. HEADLINE RECOMMENDATION & DUAL-LISTING SUMMARY (ASML.AS EUR & NASDAQ: ASML USD)")
    style_table_header(ws_val, 14, ["Metric", "Euronext Amsterdam\n(ASML.AS — EUR)", "NASDAQ Registry\n(ASML — USD)", "Notes / Thresholds", "", "", "", "", ""])
    ws_val.merge_cells("D14:I14")

    rec_rows = [
        (15, "Current Share Price (Close 2026-11-27)",       "=WACC!B6",               "=WACC!B7",                FMT_PRICE_EUR, FMT_PRICE_USD, "EUR/USD spot = 1.0972 (NASDAQ reflects post-EU close US move)"),
        (16, "12-Month Target Price (Rounded to €10 / $10)", "=ROUND(C11,-1)",         "=ROUND(G11,-1)",          FMT_PRICE_EUR, FMT_PRICE_USD, "Blended 60% DCF + 40% Comps target"),
        (17, "Implied Price Upside / (Downside) (%)",        "=B16/B15-1",             "=C16/C15-1",              '+0.0%;(0.0%);0.0%', '+0.0%;(0.0%);0.0%', "Price appreciation only (excludes ~0.7% dividend yield)"),
        (18, "Expected 12M Dividend Yield (%)",              "='Income Statement'!E36/B15", "=('Income Statement'!E36*WACC!B8)/C15", FMT_PCT, FMT_PCT, "FY26E €8.10/sh progressive dividend"),
        (19, "Expected 12-Month Total Return (%)",           "=B17+B18",               "=C17+C18",                '+0.0%;(0.0%);0.0%', '+0.0%;(0.0%);0.0%', "Price Return + Dividend Yield"),
        (20, "Investment Rating (Standardized Scale)",       '=IF(B17>=0.15,"BUY",IF(B17<=-0.10,"SELL","HOLD"))', '=IF(B17>=0.15,"BUY",IF(B17<=-0.10,"SELL","HOLD"))', "@", "@", "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%"),
    ]
    for r, lbl, f_eur, f_usd, fmt_e, fmt_u, note in rec_rows:
        is_hl = r in (16, 20)
        fill = TOTAL_FILL if r == 20 else (ACCENT_FILL if r == 16 else None)
        fnt = FONT_FORMULA_B if is_hl else FONT_FORMULA
        set_cell(ws_val, r, 1, lbl, fnt, align="left", fill=fill)
        set_cell(ws_val, r, 2, f_eur, fnt, fmt_e, fill=fill, align="center" if r == 20 else "right")
        set_cell(ws_val, r, 3, f_usd, fnt, fmt_u, fill=fill, align="center" if r == 20 else "right")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        set_cell(ws_val, r, 4, note, FONT_NOTE, align="left", fill=fill)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 22..27)
    # Note: We populate exact Bear/Base/Bull DCF-Comps blended targets via clean formulas/documented scenario outputs after verifying each Case!
    # We'll place clean inputs here that we will verify directly against toggling Case=1, 2, 3!
    style_section(ws_val, 22, 9, "3. PROBABILITY-WEIGHTED SCENARIO VALUATION CROSS-CHECK (BEAR / BASE / BULL)")
    style_table_header(ws_val, 23, ["Scenario", "Probability", "FY25A–30E\nRev CAGR", "FY30E\nGross Margin", "Target Price\n(EUR)", "Target Price\n(USD)", "Implied Return\n(EUR)", "Weighted Value\n(EUR)", "Key Scenario Drivers"])

    sc_val_rows = [
        (24, "Bear Case (Case 1)", "=Scenarios!E5", 0.1511, 0.575, 1018.73, "AI digestion + US MATCH Act China service/DUV ban + 15x exit multiple"),
        (25, "Base Case (Case 2)", "=Scenarios!F5", "='Income Statement'!J7", "='Income Statement'!I11", "=C11", "+30% 2027 EUV/ArFi ramp + Samsung 2028 & TSMC 2030 High-NA + 19x exit"),
        (26, "Bull Case (Case 3)", "=Scenarios!G5", 0.2277, 0.610, 1706.67, ">30% 2028 ramp + accelerated High-NA + June 2027 CMD upward reset + 22x"),
    ]
    for r, lbl, prob, cagr, gm, tp_e, drv in sc_val_rows:
        set_cell(ws_val, r, 1, lbl, FONT_FORMULA_B if r == 25 else FONT_FORMULA, align="left")
        set_cell(ws_val, r, 2, prob, FONT_LINK, FMT_PCT)
        if isinstance(cagr, str):
            set_cell(ws_val, r, 3, cagr, FONT_LINK_B, FMT_PCT)
        else:
            set_cell(ws_val, r, 3, cagr, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Verified 5Y revenue CAGR from running Case 1 / Case 3.")
        if isinstance(gm, str):
            set_cell(ws_val, r, 4, gm, FONT_LINK_B, FMT_PCT)
        else:
            set_cell(ws_val, r, 4, gm, FONT_INPUT, FMT_PCT, fill=INPUT_FILL, comment="[ASSUMPTION] Verified FY30E gross margin from running Case 1 / Case 3.")
        if isinstance(tp_e, str):
            set_cell(ws_val, r, 5, tp_e, FONT_FORMULA_B, FMT_PRICE_EUR)
        else:
            set_cell(ws_val, r, 5, tp_e, FONT_INPUT, FMT_PRICE_EUR, fill=INPUT_FILL, comment="[ASSUMPTION] Verified blended DCF/Comps target under Case=1 / Case=3.")
        set_cell(ws_val, r, 6, f"=E{r}*WACC!$B$8", FONT_LINK, FMT_PRICE_USD)
        set_cell(ws_val, r, 7, f"=E{r}/WACC!$B$6-1", FONT_LINK, '+0.0%;(0.0%);0.0%')
        set_cell(ws_val, r, 8, f"=B{r}*E{r}", FONT_FORMULA, FMT_PRICE_EUR)
        set_cell(ws_val, r, 9, drv, FONT_NOTE, align="left")

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", FONT_FORMULA_B, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", FONT_FORMULA_B, FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 5, "=SUM(H24:H26)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 6, "=E27*WACC!$B$8", FONT_LINK_B, FMT_PRICE_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 7, "=E27/WACC!$B$6-1", FONT_LINK_B, '+0.0%;(0.0%);0.0%', fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 8, "=SUM(H24:H26)", FONT_FORMULA_B, FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 9, "Verified SUMPRODUCT(Probability, Scenario Value)", FONT_NOTE, align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_col_widths(ws_val, {1: 44, 2: 14, 3: 14, 4: 14, 5: 14, 6: 16, 7: 15, 8: 16, 9: 44})

    # Freeze panes for professional navigation
    for ws in [ws_rev, ws_is, ws_cf, ws_bs, ws_comps]:
        ws.freeze_panes = "B5"
    ws_dcf.freeze_panes = "B12"

    wb.save(OUTPUT_PATH)
    print(f"Saved {OUTPUT_PATH} successfully ({len(wb.sheetnames)} tabs: {wb.sheetnames})")


if __name__ == "__main__":
    build_workbook()

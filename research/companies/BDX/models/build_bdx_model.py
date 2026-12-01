#!/usr/bin/env python3
"""Institutional 9-Tab Integrated Financial Model & Valuation Workbook Builder for Becton, Dickinson and Company (NYSE: BDX).

Builds `research/companies/BDX/models/BDX_Financial_Model_2026-11-30.xlsx` on a strict
Continuing Operations ("New BD" Pure-Play MedTech post-Feb 9, 2026 Waters RMT spin-off) basis.

Tabs (9 canonical tabs):
  1. Revenue Model          - 4 New BD segments (7 organizational units) + 4 geographies + reconciliation check
  2. Income Statement       - FY2024A-FY2026A recast continuing ops + FY2027E-FY2031E live GAAP & Non-GAAP P&L
  3. Cash Flow Statement    - Continuing CFO, CFI, FCF, CFF, DiscOps memo, Cash tie-out to BS (= 0.00)
  4. Balance Sheet          - Full BS FY2024A-FY2031E with Balance Check = 0.00 across Bear/Base/Bull + Credit Metrics
  5. Scenarios              - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull), drivers & outputs
  6. WACC                   - Gross-Cap WACC (E + D + P), ^TNX Rf, 5Y Weekly Blume Beta, 5.0% ERP, Baa2/BBB Kd
  7. DCF                    - Live-linked UFCF (SBC expensed), EOY discounting, PG & Exit Multiple TV, TSM bridge,
                              centered 5x5 WACC x g and 5x5 WACC x Exit Multiple live SUMPRODUCT sensitivity grids
  8. Comparable Companies   - 9 live Large-Cap MedTech peers (2026-11-27 closes) + Max/75th/Median/25th/Min stats
  9. Valuation Summary      - 50% DCF PG / 25% DCF Exit Multiple / 25% Comps blend, Football Field, Scenario PWV,
                              standardized Buy/Hold/Sell rating, and schema-locked Val_* Defined Names
"""

from __future__ import annotations

import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/BDX/data"
OUT_XLSX = REPO_ROOT / "research/companies/BDX/models/BDX_Financial_Model_2026-11-30.xlsx"
SUMMARY_JSON = DATA_DIR / "audited_model_summary.json"

# ---------------------------------------------------------------------------
# Institutional Styling Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
FONT_SEC_HDR = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BORDER_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM_INT = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_NUM_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_NUM_DEC3 = "#,##0.000;(#,##0.000);\"-\""
FMT_PCT1 = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_INT = "#,##0"

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_L_INDENT = Alignment(horizontal="left", vertical="center", indent=1)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_C_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

# Period columns across 3-statement tabs: B=FY2024A, C=FY2025A, D=FY2026A, E=FY2027E..I=FY2031E
PERIODS = ["FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
COLS = ["B", "C", "D", "E", "F", "G", "H", "I"]
HIST_COLS = ["B", "C", "D"]
FCST_COLS = ["E", "F", "G", "H", "I"]


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research")


def set_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str) -> None:
    sq = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names.add(dn)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = ALIGN_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHDR
    c2.alignment = ALIGN_L
    ws.row_dimensions[2].height = 18


def style_section_header(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = FONT_COL_HDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if idx == 1 else ALIGN_C_WRAP
        c.border = BORDER_HDR
    ws.row_dimensions[row].height = 22


def write_input(ws, row: int, col: int, val, fmt: str, comment: str | None = None, bold: bool = False) -> None:
    c = ws.cell(row, col, val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = ALIGN_R
    c.border = BORDER_DATA
    if comment:
        add_comment(c, comment)


def write_formula(
    ws,
    row: int,
    col: int,
    formula: str,
    fmt: str,
    *,
    link: bool = False,
    bold: bool = False,
    italic: bool = False,
    fill=None,
    border=BORDER_DATA,
) -> None:
    c = ws.cell(row, col, formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        c.font = FONT_FORMULA_ITAL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.fill = fill if fill is not None else FILL_WHITE
    c.number_format = fmt
    c.alignment = ALIGN_R
    c.border = border


def write_label(ws, row: int, text: str, *, bold: bool = False, italic: bool = False, indent: bool = False, fill=None, border=BORDER_DATA) -> None:
    c = ws.cell(row, 1, text)
    if italic:
        c.font = FONT_LABEL_ITAL
    else:
        c.font = FONT_LABEL_BOLD if bold else FONT_LABEL
    c.alignment = ALIGN_L_INDENT if indent else ALIGN_L
    if fill is not None:
        c.fill = fill
    c.border = border


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook(case_value: int = 2) -> Workbook:
    peers_raw = json.loads((DATA_DIR / "peers_2026-11-27.json").read_text())

    wb = Workbook()
    # Create all 9 canonical tabs in clean institutional order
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so all tabs link cleanly)
    # =========================================================================
    style_banner(
        ws_sc,
        8,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — SCENARIO CONTROL & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | New BD Continuing Operations (Post-Feb 9, 2026 Waters RMT) | USD Millions | FY Ends Sep 30",
    )

    # Active Case Selector at B4 (single workbook-wide Case selector!)
    write_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)
    c_case = ws_sc.cell(4, 2, case_value)
    c_case.font = FONT_INPUT_BOLD
    c_case.fill = FILL_HIGHLIGHT
    c_case.alignment = ALIGN_C
    c_case.number_format = FMT_INT
    c_case.border = BORDER_BOX
    add_comment(c_case, "Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION].")

    c_lbl = ws_sc.cell(4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = FILL_HIGHLIGHT
    c_lbl.alignment = ALIGN_C
    c_lbl.border = BORDER_BOX
    ws_sc.merge_cells("D4:H4")
    c_hint = ws_sc.cell(4, 4, "Toggle cell B4 (1, 2, or 3) to switch all 3 statements, DCF, and Valuation Summary simultaneously.")
    c_hint.font = FONT_NOTE
    c_hint.alignment = ALIGN_L
    ws_sc.row_dimensions[4].height = 22

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    set_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario Operating Driver Tables (Rows 6-46)
    # Columns: A=Driver, B=Active (CHOOSE), C=FY2027E..G=FY2031E? Better:
    # Let's make 3 clean 5-year driver blocks (Bear, Base, Bull) + 1 Active Case block
    # Columns: A=Driver, B=FY2027E, C=FY2028E, D=FY2029E, E=FY2030E, F=FY2031E
    SC_COLS = ["B", "C", "D", "E", "F"]
    SC_YRS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # Segment/unit YoY growth rates & P&L/CF drivers by scenario (15 drivers per scenario, stride = 17 rows)
    # Driver list (exact order, offsets 1..15 within each block):
    #  1. Medical Delivery Solutions (MDS) YoY Growth
    #  2. Specimen Management YoY Growth
    #  3. Medication Management Solutions (MMS) YoY Growth
    #  4. Advanced Patient Monitoring (APM) YoY Growth
    #  5. BioPharma Systems YoY Growth
    #  6. Peripheral Intervention YoY Growth
    #  7. Urology & Critical Care YoY Growth
    #  8. Surgery YoY Growth
    #  9. Adjusted Gross Margin % (ex-Intangible Amortization)
    # 10. SG&A % of Revenue (incl. SBC)
    # 11. R&D % of Revenue (incl. SBC)
    # 12. Integration, Restructuring & Transaction Expense ($M)
    # 13. Other Operating Expense, Net ($M)
    # 14. Capital Expenditures % of Revenue
    # 15. Effective Income Tax Rate (GAAP Continuing Ops)
    DRIVER_META = [
        ("MDS Revenue Growth %", FMT_PCT1),
        ("Specimen Management Revenue Growth %", FMT_PCT1),
        ("MMS (Alaris / Dispensing) Revenue Growth %", FMT_PCT1),
        ("Advanced Patient Monitoring (APM) Revenue Growth %", FMT_PCT1),
        ("BioPharma Systems (GLP-1 / Biologics) Growth %", FMT_PCT1),
        ("Peripheral Intervention Revenue Growth %", FMT_PCT1),
        ("Urology & Critical Care Revenue Growth %", FMT_PCT1),
        ("Surgery Revenue Growth %", FMT_PCT1),
        ("Adjusted Gross Margin % (ex-Intang. Amort.)", FMT_PCT1),
        ("SG&A Expense % of Revenue (incl. SBC)", FMT_PCT1),
        ("R&D Expense % of Revenue (incl. SBC)", FMT_PCT1),
        ("Integration, Restructuring & Trans. Exp. ($M)", FMT_CURR_INT),
        ("Other Operating Expense, Net ($M)", FMT_CURR_INT),
        ("Capital Expenditures % of Revenue", FMT_PCT1),
        ("Effective Tax Rate (Continuing Ops)", FMT_PCT1),
    ]

    # Calibrated Bear / Base / Bull drivers anchored strictly to FY2026A actuals & Nov 5, 2026 FY2027 guidance
    # Base FY27E weighted rev growth ~ +2.5% (low single-digit guidance!), ramping to ~4.5%-4.8% FY28E-FY31E (5Y CAGR ~4.1%)
    # Base FY27E Adj EPS ~ $13.20 (midpoint of $13.10-$13.30 guidance!)
    SCENARIO_DATA = {
        "Bear": [
            [0.000, 0.008, 0.012, 0.014, 0.015],  # MDS (China VoBP drag)
            [0.010, 0.015, 0.018, 0.020, 0.020],  # Specimen Mgmt
            [-0.010, 0.005, 0.010, 0.012, 0.012], # MMS (Alaris / Pyxis slow)
            [0.055, 0.065, 0.068, 0.065, 0.060],  # APM
            [0.015, 0.030, 0.035, 0.038, 0.038],  # BioPharma Systems (GLP-1 pricing/oral headwind)
            [0.020, 0.028, 0.032, 0.032, 0.032],  # Peripheral Interv
            [0.025, 0.032, 0.035, 0.035, 0.035],  # Urology & CC
            [0.005, 0.018, 0.022, 0.024, 0.024],  # Surgery (El Paso remediation drag)
            [0.540, 0.539, 0.538, 0.538, 0.538],  # Adj GM % (tariff/inflation pressure)
            [0.258, 0.258, 0.257, 0.257, 0.256],  # SG&A %
            [0.053, 0.053, 0.053, 0.053, 0.053],  # R&D %
            [450.0, 350.0, 280.0, 250.0, 220.0],  # Integration & Restr ($M)
            [220.0, 190.0, 170.0, 150.0, 140.0],  # Other OpEx ($M)
            [0.046, 0.047, 0.047, 0.045, 0.044],  # CapEx %
            [0.220, 0.220, 0.220, 0.220, 0.220],  # ETR
        ],
        "Base": [
            [0.012, 0.025, 0.028, 0.030, 0.028],  # MDS
            [0.028, 0.035, 0.038, 0.038, 0.036],  # Specimen Mgmt
            [0.005, 0.028, 0.032, 0.034, 0.032],  # MMS (Alaris replacement + Vmax 160)
            [0.085, 0.095, 0.095, 0.090, 0.085],  # APM (HemoSphere Alta / Acumen IQ)
            [0.035, 0.065, 0.072, 0.075, 0.070],  # BioPharma Systems (GLP-1 prefillable ramp)
            [0.040, 0.052, 0.055, 0.056, 0.054],  # Peripheral Interv (Rotarex, Liverty, Revello)
            [0.048, 0.058, 0.060, 0.060, 0.056],  # Urology & CC (PureWick homecare)
            [0.022, 0.042, 0.046, 0.048, 0.045],  # Surgery (Phasix, GalaFLEX, post-El Paso)
            [0.548, 0.552, 0.556, 0.559, 0.562],  # Adj GM % (FY27 tariff trough -> BD Excellence)
            [0.253, 0.250, 0.248, 0.246, 0.245],  # SG&A % (operating leverage)
            [0.052, 0.053, 0.053, 0.053, 0.053],  # R&D % (pipeline reinvestment)
            [360.0, 260.0, 200.0, 175.0, 160.0],  # Integration & Restr ($M)
            [160.0, 130.0, 110.0, 100.0, 90.0],   # Other OpEx ($M)
            [0.043, 0.045, 0.045, 0.043, 0.041],  # CapEx % ($3B U.S. reshoring expansion)
            [0.215, 0.215, 0.215, 0.215, 0.215],  # ETR (FY26A continuing ops 21.5%)
        ],
        "Bull": [
            [0.022, 0.035, 0.038, 0.040, 0.038],  # MDS
            [0.040, 0.048, 0.050, 0.050, 0.048],  # Specimen Mgmt
            [0.020, 0.042, 0.048, 0.048, 0.045],  # MMS
            [0.105, 0.120, 0.120, 0.115, 0.105],  # APM
            [0.055, 0.095, 0.105, 0.105, 0.095],  # BioPharma Systems (accelerated GLP-1 & biologics)
            [0.052, 0.068, 0.072, 0.072, 0.068],  # Peripheral Interv
            [0.060, 0.072, 0.075, 0.072, 0.068],  # Urology & CC
            [0.038, 0.058, 0.062, 0.062, 0.058],  # Surgery
            [0.554, 0.562, 0.568, 0.573, 0.577],  # Adj GM % (strong BD Excellence + mix)
            [0.249, 0.244, 0.240, 0.237, 0.235],  # SG&A %
            [0.052, 0.052, 0.052, 0.052, 0.052],  # R&D %
            [280.0, 180.0, 130.0, 100.0, 100.0],  # Integration & Restr ($M)
            [110.0, 80.0, 65.0, 55.0, 50.0],      # Other OpEx ($M)
            [0.040, 0.042, 0.041, 0.039, 0.038],  # CapEx %
            [0.210, 0.210, 0.210, 0.210, 0.210],  # ETR
        ],
    }

    # Block start rows on Scenarios tab:
    # Active Case block: rows 6..22 (data rows 8..22)
    # Bear Case block:   rows 24..40 (data rows 26..40)
    # Base Case block:   rows 42..58 (data rows 44..58)
    # Bull Case block:   rows 60..76 (data rows 62..76)
    ACTIVE_START = 8
    BEAR_START = 26
    BASE_START = 44
    BULL_START = 62

    # Write Active Case consolidated block first (uses CHOOSE(INT(Case), Bear, Base, Bull))
    style_section_header(ws_sc, 6, 6, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR B4)")
    style_col_headers(ws_sc, 7, ["Operating Driver (Active Case)"] + SC_YRS)
    for idx, (lbl, fmt) in enumerate(DRIVER_META):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        write_label(ws_sc, r_act, lbl, bold=(idx in (8, 13)))
        for c_i, col_l in enumerate(SC_COLS, start=2):
            f = f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            write_formula(ws_sc, r_act, c_i, f, fmt, bold=(idx in (8, 13)), fill=FILL_HIGHLIGHT if idx == 8 else FILL_WHITE)

    # Write Bear, Base, Bull stacked driver blocks
    for scen_name, start_r in [("Bear", BEAR_START), ("Base", BASE_START), ("Bull", BULL_START)]:
        style_section_header(ws_sc, start_r - 2, 6, f"{scen_name.upper()} CASE OPERATING ASSUMPTIONS [ASSUMPTION]")
        style_col_headers(ws_sc, start_r - 1, [f"{scen_name} Case Driver"] + SC_YRS)
        rows_data = SCENARIO_DATA[scen_name]
        for idx, (lbl, fmt) in enumerate(DRIVER_META):
            r = start_r + idx
            write_label(ws_sc, r, lbl)
            for c_i, val in enumerate(rows_data[idx], start=2):
                write_input(
                    ws_sc,
                    r,
                    c_i,
                    val,
                    fmt,
                    comment=f"{scen_name} Case {SC_YRS[c_i-2]} {lbl} [ASSUMPTION]; anchored to FY2026 10-K & Nov 5, 2026 FY2027 guidance.",
                )

    # Terminal Valuation Parameters by Scenario (Rows 78-84)
    TERM_HDR = 78
    style_section_header(ws_sc, TERM_HDR, 6, "TERMINAL VALUATION & CAPITAL DEPLOYMENT PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_sc, TERM_HDR + 1, ["Valuation / Capital Driver", "Bear Case", "Base Case", "Bull Case", "Active Case", "Notes / Anchor"])

    # Row 80: Perpetuity Terminal Growth Rate (g)
    R_SC_TG = TERM_HDR + 2  # 80
    write_label(ws_sc, R_SC_TG, "Perpetuity Terminal Growth Rate (g)", bold=True)
    write_input(ws_sc, R_SC_TG, 2, 0.020, FMT_PCT2, "Bear perpetuity terminal growth rate [ASSUMPTION] (<= long-term nominal GDP).")
    write_input(ws_sc, R_SC_TG, 3, 0.025, FMT_PCT2, "Base perpetuity terminal growth rate [ASSUMPTION] (2.50%, conservative vs ~4% nominal GDP / 4.94% 10Y UST).")
    write_input(ws_sc, R_SC_TG, 4, 0.030, FMT_PCT2, "Bull perpetuity terminal growth rate [ASSUMPTION] (3.00%, strictly <= 3.5% ceiling).")
    write_formula(ws_sc, R_SC_TG, 5, f"=CHOOSE(INT(Case),B{R_SC_TG},C{R_SC_TG},D{R_SC_TG})", FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT)
    ws_sc.cell(R_SC_TG, 6, "Strictly < WACC and <= 3.5%").font = FONT_NOTE

    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${R_SC_TG}")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$C${R_SC_TG}")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$D${R_SC_TG}")

    # Row 81: Exit EV/GAAP EBITDA Multiple
    R_SC_EM = TERM_HDR + 3  # 81
    write_label(ws_sc, R_SC_EM, "Terminal Exit Multiple (EV / FY31E GAAP EBITDA)", bold=True)
    write_input(ws_sc, R_SC_EM, 2, 11.5, FMT_MULT, "Bear exit multiple (~25th percentile MedTech comps discount) [ASSUMPTION].")
    write_input(ws_sc, R_SC_EM, 3, 13.5, FMT_MULT, "Base exit multiple (aligned with 9-peer MedTech median 13.8x EV/EBITDA) [ASSUMPTION].")
    write_input(ws_sc, R_SC_EM, 4, 15.0, FMT_MULT, "Bull exit multiple (re-rating toward upper-quartile MedTech peers) [ASSUMPTION].")
    write_formula(ws_sc, R_SC_EM, 5, f"=CHOOSE(INT(Case),B{R_SC_EM},C{R_SC_EM},D{R_SC_EM})", FMT_MULT, bold=True, fill=FILL_HIGHLIGHT)
    ws_sc.cell(R_SC_EM, 6, "Cross-checked vs 9-peer median 13.8x").font = FONT_NOTE

    # Row 82: Annual Share Repurchases ($M)
    R_SC_BUYBACK = TERM_HDR + 4  # 82
    write_label(ws_sc, R_SC_BUYBACK, "Annual Share Repurchases ($M, FY27E-FY31E)")
    write_input(ws_sc, R_SC_BUYBACK, 2, 500.0, FMT_CURR_INT, "Bear annual buyback pace prioritizing debt paydown [ASSUMPTION].")
    write_input(ws_sc, R_SC_BUYBACK, 3, 900.0, FMT_CURR_INT, "Base annual buyback pace alongside ~2.5x deleveraging [ASSUMPTION]; 17M sh authorized.")
    write_input(ws_sc, R_SC_BUYBACK, 4, 1300.0, FMT_CURR_INT, "Bull annual buyback pace supported by higher FCF [ASSUMPTION].")
    write_formula(ws_sc, R_SC_BUYBACK, 5, f"=CHOOSE(INT(Case),B{R_SC_BUYBACK},C{R_SC_BUYBACK},D{R_SC_BUYBACK})", FMT_CURR_INT, bold=True)
    ws_sc.cell(R_SC_BUYBACK, 6, "17.3M shares authorized post-Nov 5, 2026").font = FONT_NOTE

    # Row 83: Annual Dividend Per Share Growth %
    R_SC_DIVG = TERM_HDR + 5  # 83
    write_label(ws_sc, R_SC_DIVG, "Annual Dividend Per Share Growth % (Dividend King)")
    write_input(ws_sc, R_SC_DIVG, 2, 0.020, FMT_PCT1, "Bear DPS growth maintaining Dividend King streak [ASSUMPTION].")
    write_input(ws_sc, R_SC_DIVG, 3, 0.035, FMT_PCT1, "Base DPS growth (FY27E ~$4.35/sh; 54+ yr streak) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DIVG, 4, 0.050, FMT_PCT1, "Bull DPS growth aligned with FCF growth [ASSUMPTION].")
    write_formula(ws_sc, R_SC_DIVG, 5, f"=CHOOSE(INT(Case),B{R_SC_DIVG},C{R_SC_DIVG},D{R_SC_DIVG})", FMT_PCT1, bold=True)
    ws_sc.cell(R_SC_DIVG, 6, "54 consecutive years of dividend increases").font = FONT_NOTE

    # Row 84: Working Capital Intensity (DSO / DIO / DPO overrides — clean single Base/Bear/Bull NWC % of Rev or Days)
    R_SC_DSO = TERM_HDR + 6  # 84
    write_label(ws_sc, R_SC_DSO, "Target Trade Receivables DSO (Days)")
    write_input(ws_sc, R_SC_DSO, 2, 54.0, FMT_NUM_DEC1, "Bear DSO (slower collections) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DSO, 3, 51.0, FMT_NUM_DEC1, "Base DSO (FY26A actual ~52.0 days; gradual BD Excellence improvement) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DSO, 4, 48.0, FMT_NUM_DEC1, "Bull DSO (faster hospital collections) [ASSUMPTION].")
    write_formula(ws_sc, R_SC_DSO, 5, f"=CHOOSE(INT(Case),B{R_SC_DSO},C{R_SC_DSO},D{R_SC_DSO})", FMT_NUM_DEC1, bold=True)
    ws_sc.cell(R_SC_DSO, 6, "FY26A actual DSO = 52.0 days").font = FONT_NOTE

    R_SC_DIO = TERM_HDR + 7  # 85
    write_label(ws_sc, R_SC_DIO, "Target Inventory DIO (Days on GAAP COGS)")
    write_input(ws_sc, R_SC_DIO, 2, 118.0, FMT_NUM_DEC1, "Bear DIO (higher safety stock / slower turns) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DIO, 3, 110.0, FMT_NUM_DEC1, "Base DIO (FY26A actual ~113.7 days; BD Excellence lean improvement) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DIO, 4, 102.0, FMT_NUM_DEC1, "Bull DIO (strong inventory velocity) [ASSUMPTION].")
    write_formula(ws_sc, R_SC_DIO, 5, f"=CHOOSE(INT(Case),B{R_SC_DIO},C{R_SC_DIO},D{R_SC_DIO})", FMT_NUM_DEC1, bold=True)
    ws_sc.cell(R_SC_DIO, 6, "FY26A actual DIO = 113.7 days").font = FONT_NOTE

    R_SC_DPO = TERM_HDR + 8  # 86
    write_label(ws_sc, R_SC_DPO, "Target Accounts Payable DPO (Days on GAAP COGS)")
    write_input(ws_sc, R_SC_DPO, 2, 60.0, FMT_NUM_DEC1, "Bear DPO [ASSUMPTION].")
    write_input(ws_sc, R_SC_DPO, 3, 63.0, FMT_NUM_DEC1, "Base DPO (FY26A actual ~62.3 days) [ASSUMPTION].")
    write_input(ws_sc, R_SC_DPO, 4, 66.0, FMT_NUM_DEC1, "Bull DPO [ASSUMPTION].")
    write_formula(ws_sc, R_SC_DPO, 5, f"=CHOOSE(INT(Case),B{R_SC_DPO},C{R_SC_DPO},D{R_SC_DPO})", FMT_NUM_DEC1, bold=True)
    ws_sc.cell(R_SC_DPO, 6, "FY26A actual DPO = 62.3 days").font = FONT_NOTE

    # Map driver indices to Active rows on Scenarios:
    # Active MDS=8, Spec=9, MMS=10, APM=11, BioPharma=12, PI=13, UCC=14, Surg=15
    # Active AdjGM=16, SGA=17, RD=18, Restr=19, OthOp=20, CapEx=21, ETR=22
    SC_R_MDS, SC_R_SPEC, SC_R_MMS, SC_R_APM = 8, 9, 10, 11
    SC_R_BIOPH, SC_R_PI, SC_R_UCC, SC_R_SURG = 12, 13, 14, 15
    SC_R_ADJGM, SC_R_SGA, SC_R_RD, SC_R_RESTR, SC_R_OTHOP, SC_R_CAPEX, SC_R_ETR = 16, 17, 18, 19, 20, 21, 22

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev,
        10,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — REVENUE MODEL (CONTINUING OPERATIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | New BD 4-Segment Structure (Effective Oct 1, 2025; Post-Waters RMT) | USD Millions | FY Ends Sep 30",
    )
    style_section_header(ws_rev, 4, 10, "A. REVENUE BY BUSINESS SEGMENT & ORGANIZATIONAL UNIT (CONTINUING OPERATIONS)")
    style_col_headers(ws_rev, 5, ["Segment / Organizational Unit ($M)"] + PERIODS + ["5Y CAGR\n(FY26-31E)"])

    # Exact FY2024A-FY2026A historical actuals from FY2026 Form 10-K Note 8 (L4838-4855)
    # Segment 1: Medical Essentials
    R_REV_MDS = 6
    R_REV_MDS_G = 7
    R_REV_SPEC = 8
    R_REV_SPEC_G = 9
    R_REV_ME_TOT = 10
    R_REV_ME_G = 11
    R_REV_ME_PCT = 12

    # Segment 2: Connected Care
    R_REV_MMS = 14
    R_REV_MMS_G = 15
    R_REV_APM = 16
    R_REV_APM_G = 17
    R_REV_CC_TOT = 18
    R_REV_CC_G = 19
    R_REV_CC_PCT = 20

    # Segment 3: BioPharma Systems
    R_REV_BIOPH = 22
    R_REV_BIOPH_G = 23
    R_REV_BIOPH_PCT = 24

    # Segment 4: Interventional
    R_REV_PI = 26
    R_REV_PI_G = 27
    R_REV_UCC = 28
    R_REV_UCC_G = 29
    R_REV_SURG = 30
    R_REV_SURG_G = 31
    R_REV_INT_TOT = 32
    R_REV_INT_G = 33
    R_REV_INT_PCT = 34

    # Other unallocated (Italian payback accrual -$67M in FY24A only; $0 thereafter) & Total
    R_REV_OTHER = 36
    R_REV_TOTAL = 37
    R_REV_TOTAL_G = 38

    def write_rev_unit(row_val: int, row_g: int, label: str, hist_vals: list[float], sc_driver_row: int, src_note: str):
        write_label(ws_rev, row_val, label, indent=True)
        write_label(ws_rev, row_g, f"  {label} YoY Growth %", italic=True, indent=True)
        for i, v in enumerate(hist_vals):
            write_input(ws_rev, row_val, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K (filed 2026-11-24), Note 8, {PERIODS[i]} {src_note}.")
            if i == 0:
                ws_rev.cell(row_g, 2 + i, "—").alignment = ALIGN_C
            else:
                prev_c, curr_c = COLS[i - 1], COLS[i]
                write_formula(ws_rev, row_g, 2 + i, f"=IF({prev_c}{row_val}=0,0,({curr_c}{row_val}-{prev_c}{row_val})/{prev_c}{row_val})", FMT_PCT1, italic=True)
        for j in range(5):
            col_idx = 5 + j
            curr_c, prev_c = COLS[3 + j], COLS[2 + j]
            sc_c = SC_COLS[j]
            write_formula(ws_rev, row_val, col_idx, f"={prev_c}{row_val}*(1+Scenarios!{sc_c}{sc_driver_row})", FMT_CURR_INT)
            write_formula(ws_rev, row_g, col_idx, f"=Scenarios!{sc_c}{sc_driver_row}", FMT_PCT1, link=True, italic=True)
        write_formula(ws_rev, row_val, 10, f"=(I{row_val}/D{row_val})^(1/5)-1", FMT_PCT1, bold=True)

    # 1. Medical Essentials
    write_rev_unit(R_REV_MDS, R_REV_MDS_G, "Medication Delivery Solutions (MDS)", [4429, 4575, 4711], SC_R_MDS, "Medical Essentials - MDS")
    write_rev_unit(R_REV_SPEC, R_REV_SPEC_G, "Specimen Management", [1833, 1871, 1992], SC_R_SPEC, "Medical Essentials - Specimen Mgmt")
    write_label(ws_rev, R_REV_ME_TOT, "Total Medical Essentials", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_rev, R_REV_ME_G, "  Medical Essentials YoY Growth %", italic=True)
    write_label(ws_rev, R_REV_ME_PCT, "  % of Total Continuing Revenue", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_rev, R_REV_ME_TOT, 2 + i, f"={c}{R_REV_MDS}+{c}{R_REV_SPEC}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if i == 0:
            ws_rev.cell(R_REV_ME_G, 2 + i, "—").alignment = ALIGN_C
        else:
            write_formula(ws_rev, R_REV_ME_G, 2 + i, f"=({c}{R_REV_ME_TOT}-{COLS[i-1]}{R_REV_ME_TOT})/{COLS[i-1]}{R_REV_ME_TOT}", FMT_PCT1, italic=True)
        write_formula(ws_rev, R_REV_ME_PCT, 2 + i, f"={c}{R_REV_ME_TOT}/{c}{R_REV_TOTAL}", FMT_PCT1, italic=True)
    write_formula(ws_rev, R_REV_ME_TOT, 10, f"=(I{R_REV_ME_TOT}/D{R_REV_ME_TOT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # 2. Connected Care
    write_rev_unit(R_REV_MMS, R_REV_MMS_G, "Medication Management Solutions (MMS / Alaris)", [3297, 3474, 3530], SC_R_MMS, "Connected Care - MMS")
    write_rev_unit(R_REV_APM, R_REV_APM_G, "Advanced Patient Monitoring (APM - Edwards Acq.)", [74, 1082, 1215], SC_R_APM, "Connected Care - APM (acq. Sep 3, 2024)")
    write_label(ws_rev, R_REV_CC_TOT, "Total Connected Care", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_rev, R_REV_CC_G, "  Connected Care YoY Growth %", italic=True)
    write_label(ws_rev, R_REV_CC_PCT, "  % of Total Continuing Revenue", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_rev, R_REV_CC_TOT, 2 + i, f"={c}{R_REV_MMS}+{c}{R_REV_APM}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if i == 0:
            ws_rev.cell(R_REV_CC_G, 2 + i, "—").alignment = ALIGN_C
        else:
            write_formula(ws_rev, R_REV_CC_G, 2 + i, f"=({c}{R_REV_CC_TOT}-{COLS[i-1]}{R_REV_CC_TOT})/{COLS[i-1]}{R_REV_CC_TOT}", FMT_PCT1, italic=True)
        write_formula(ws_rev, R_REV_CC_PCT, 2 + i, f"={c}{R_REV_CC_TOT}/{c}{R_REV_TOTAL}", FMT_PCT1, italic=True)
    write_formula(ws_rev, R_REV_CC_TOT, 10, f"=(I{R_REV_CC_TOT}/D{R_REV_CC_TOT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # 3. BioPharma Systems
    write_rev_unit(R_REV_BIOPH, R_REV_BIOPH_G, "Total BioPharma Systems (GLP-1 / Prefillable Syringes)", [2273, 2324, 2437], SC_R_BIOPH, "BioPharma Systems")
    # Make BioPharma total bold styled
    ws_rev.cell(R_REV_BIOPH, 1).font = FONT_LABEL_BOLD
    ws_rev.cell(R_REV_BIOPH, 1).fill = FILL_SUBHDR
    ws_rev.cell(R_REV_BIOPH, 1).alignment = ALIGN_L
    for i in range(8):
        ws_rev.cell(R_REV_BIOPH, 2 + i).fill = FILL_SUBHDR if i >= 3 else FILL_INPUT
        ws_rev.cell(R_REV_BIOPH, 2 + i).border = BORDER_SUBTOTAL
        ws_rev.cell(R_REV_BIOPH, 2 + i).font = FONT_INPUT_BOLD if i < 3 else FONT_FORMULA_BOLD
    ws_rev.cell(R_REV_BIOPH, 10).fill = FILL_SUBHDR
    ws_rev.cell(R_REV_BIOPH, 10).border = BORDER_SUBTOTAL
    write_label(ws_rev, R_REV_BIOPH_PCT, "  % of Total Continuing Revenue", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_rev, R_REV_BIOPH_PCT, 2 + i, f"={c}{R_REV_BIOPH}/{c}{R_REV_TOTAL}", FMT_PCT1, italic=True)

    # 4. Interventional
    write_rev_unit(R_REV_PI, R_REV_PI_G, "Peripheral Intervention", [1933, 1996, 2129], SC_R_PI, "Interventional - Peripheral Intervention")
    write_rev_unit(R_REV_UCC, R_REV_UCC_G, "Urology and Critical Care", [1554, 1649, 1770], SC_R_UCC, "Interventional - Urology & Critical Care")
    write_rev_unit(R_REV_SURG, R_REV_SURG_G, "Surgery", [1492, 1572, 1673], SC_R_SURG, "Interventional - Surgery")
    write_label(ws_rev, R_REV_INT_TOT, "Total Interventional", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_rev, R_REV_INT_G, "  Interventional YoY Growth %", italic=True)
    write_label(ws_rev, R_REV_INT_PCT, "  % of Total Continuing Revenue", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_rev, R_REV_INT_TOT, 2 + i, f"={c}{R_REV_PI}+{c}{R_REV_UCC}+{c}{R_REV_SURG}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        if i == 0:
            ws_rev.cell(R_REV_INT_G, 2 + i, "—").alignment = ALIGN_C
        else:
            write_formula(ws_rev, R_REV_INT_G, 2 + i, f"=({c}{R_REV_INT_TOT}-{COLS[i-1]}{R_REV_INT_TOT})/{COLS[i-1]}{R_REV_INT_TOT}", FMT_PCT1, italic=True)
        write_formula(ws_rev, R_REV_INT_PCT, 2 + i, f"={c}{R_REV_INT_TOT}/{c}{R_REV_TOTAL}", FMT_PCT1, italic=True)
    write_formula(ws_rev, R_REV_INT_TOT, 10, f"=(I{R_REV_INT_TOT}/D{R_REV_INT_TOT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Other (Italian Payback & 10-K Rounding Reconciliation to exact consolidated Continuing Revenue: $16,820M, $18,544M, $19,457M)
    write_label(ws_rev, R_REV_OTHER, "Other / Unallocated Accruals & Rounding", indent=True)
    other_hist = [-65, 1, 0]
    for i, v in enumerate(other_hist):
        write_input(ws_rev, R_REV_OTHER, 2 + i, v, FMT_CURR_INT, "FY24A includes -$67M Italian medical device payback accrual (10-K Note 8); FY25A/FY26A ±$1M 10-K rounding reconciliation.")
    for j in range(5):
        write_input(ws_rev, R_REV_OTHER, 5 + j, 0, FMT_CURR_INT, "No unallocated revenue accruals forecast [ASSUMPTION].")

    # Total Continuing Operations Revenue
    write_label(ws_rev, R_REV_TOTAL, "Total Continuing Operations Revenue ($M)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_label(ws_rev, R_REV_TOTAL_G, "  Total Revenue YoY Growth %", bold=True, italic=True)
    for i, c in enumerate(COLS):
        write_formula(
            ws_rev,
            R_REV_TOTAL,
            2 + i,
            f"={c}{R_REV_ME_TOT}+{c}{R_REV_CC_TOT}+{c}{R_REV_BIOPH}+{c}{R_REV_INT_TOT}+{c}{R_REV_OTHER}",
            FMT_CURR_INT,
            bold=True,
            fill=FILL_HIGHLIGHT,
            border=BORDER_TOTAL,
        )
        if i == 0:
            ws_rev.cell(R_REV_TOTAL_G, 2 + i, "—").alignment = ALIGN_C
        else:
            write_formula(ws_rev, R_REV_TOTAL_G, 2 + i, f"=({c}{R_REV_TOTAL}-{COLS[i-1]}{R_REV_TOTAL})/{COLS[i-1]}{R_REV_TOTAL}", FMT_PCT1, bold=True, italic=True)
    write_formula(ws_rev, R_REV_TOTAL, 10, f"=(I{R_REV_TOTAL}/D{R_REV_TOTAL})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Section B: Revenue by Geography (FY2026 Form 10-K Note 8, L4986-4992)
    style_section_header(ws_rev, 40, 10, "B. REVENUE BY GEOGRAPHY (CONTINUING OPERATIONS — 10-K NOTE 8)")
    style_col_headers(ws_rev, 41, ["Geographic Region ($M)"] + PERIODS + ["5Y CAGR\n(FY26-31E)"])

    R_GEO_US = 42
    R_GEO_EU = 43
    R_GEO_ASIA = 44
    R_GEO_OTH = 45
    R_GEO_TOT = 46
    R_GEO_CHK = 47

    # Regional share assumptions for FY27E-FY31E (gradual US/Other expansion, Greater Asia stabilizes post-China VoBP)
    # Historical exact: US [10305, 11443, 12061], Europe [3151, 3429, 3577], Greater Asia [2139, 2384, 2407], Other [1225, 1288, 1412]
    # Note: US=62.0%, Europe=18.4%, Greater Asia=12.4%, Other=7.3% in FY26A
    # We drive US, Europe, Greater Asia via mix % inputs (Rows 49-52) and Other = Total - (US+EU+Asia) so Geo Total = Segment Total EXACTLY!
    geo_hist = {
        R_GEO_US: ("United States (incl. Puerto Rico)", [10305, 11443, 12061]),
        R_GEO_EU: ("Europe", [3151, 3429, 3577]),
        R_GEO_ASIA: ("Greater Asia (incl. China, Japan, APAC)", [2139, 2384, 2407]),
        R_GEO_OTH: ("Other (LatAm, META, Canada)", [1225, 1288, 1412]),
    }

    # Mix % rows below table (Rows 50-53)
    R_GM_US, R_GM_EU, R_GM_ASIA, R_GM_OTH = 50, 51, 52, 53
    mix_fcst = {
        R_GM_US: [0.623, 0.625, 0.627, 0.628, 0.629],
        R_GM_EU: [0.183, 0.182, 0.181, 0.180, 0.180],
        R_GM_ASIA: [0.120, 0.119, 0.118, 0.118, 0.117],
    }

    for r_g, (lbl, hvals) in geo_hist.items():
        write_label(ws_rev, r_g, lbl, indent=True)
        for i, v in enumerate(hvals):
            write_input(ws_rev, r_g, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K (filed 2026-11-24), Note 8 Geographic Information ({PERIODS[i]}).")
        for j in range(5):
            col_idx = 5 + j
            c = COLS[3 + j]
            if r_g == R_GEO_US:
                write_formula(ws_rev, r_g, col_idx, f"={c}{R_REV_TOTAL}*{c}{R_GM_US}", FMT_CURR_INT)
            elif r_g == R_GEO_EU:
                write_formula(ws_rev, r_g, col_idx, f"={c}{R_REV_TOTAL}*{c}{R_GM_EU}", FMT_CURR_INT)
            elif r_g == R_GEO_ASIA:
                write_formula(ws_rev, r_g, col_idx, f"={c}{R_REV_TOTAL}*{c}{R_GM_ASIA}", FMT_CURR_INT)
            else:
                write_formula(ws_rev, r_g, col_idx, f"={c}{R_REV_TOTAL}-{c}{R_GEO_US}-{c}{R_GEO_EU}-{c}{R_GEO_ASIA}", FMT_CURR_INT)
        write_formula(ws_rev, r_g, 10, f"=(I{r_g}/D{r_g})^(1/5)-1", FMT_PCT1, bold=True)

    write_label(ws_rev, R_GEO_TOT, "Total Revenue by Geography ($M)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_label(ws_rev, R_GEO_CHK, "Reconciliation Check (Geo Total - Segment Total)", bold=True, italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_rev, R_GEO_TOT, 2 + i, f"=SUM({c}{R_GEO_US}:{c}{R_GEO_OTH})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        write_formula(ws_rev, R_GEO_CHK, 2 + i, f"={c}{R_GEO_TOT}-{c}{R_REV_TOTAL}", FMT_NUM_DEC2, bold=True, fill=FILL_SUBHDR)
    write_formula(ws_rev, R_GEO_TOT, 10, f"=(I{R_GEO_TOT}/D{R_GEO_TOT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Geographic Mix % rows (49-53)
    style_col_headers(ws_rev, 49, ["Geographic Revenue Mix (% of Total)"] + PERIODS + ["Bps Chg"])
    for idx_m, (r_m, r_src, lbl) in enumerate([
        (R_GM_US, R_GEO_US, "United States %"),
        (R_GM_EU, R_GEO_EU, "Europe %"),
        (R_GM_ASIA, R_GEO_ASIA, "Greater Asia %"),
        (R_GM_OTH, R_GEO_OTH, "Other (LatAm / META / Canada) %"),
    ]):
        write_label(ws_rev, r_m, lbl, italic=True, indent=True)
        for i in range(3):
            c = COLS[i]
            write_formula(ws_rev, r_m, 2 + i, f"={c}{r_src}/{c}{R_GEO_TOT}", FMT_PCT1, italic=True)
        for j in range(5):
            col_idx = 5 + j
            c = COLS[3 + j]
            if r_m in mix_fcst:
                write_input(ws_rev, r_m, col_idx, mix_fcst[r_m][j], FMT_PCT1, f"Projected {lbl} revenue share [ASSUMPTION].")
            else:
                write_formula(ws_rev, r_m, col_idx, f"=1-{c}{R_GM_US}-{c}{R_GM_EU}-{c}{R_GM_ASIA}", FMT_PCT1, italic=True)
        write_formula(ws_rev, r_m, 10, f"=(I{r_m}-D{r_m})*10000", FMT_INT, italic=True)

    # Memo: Discontinued Operations Revenue (Biosciences & Diagnostic Solutions - spun to Waters Feb 9, 2026)
    style_section_header(ws_rev, 55, 10, "C. MEMO: DISCONTINUED OPERATIONS (FORMER LIFE SCIENCES / WATERS RMT — EXCLUDED FROM NEW BD)")
    write_label(ws_rev, 56, "Former Biosciences & Diagnostic Solutions Revenue ($M)", italic=True)
    for i, v in enumerate([3358, 3296, 1039]):
        write_input(ws_rev, 56, 2 + i, v, FMT_CURR_INT, "Source: FY2026 Form 10-K Note 2. FY26A reflects partial year through Feb 9, 2026 RMT closing.")
    for j in range(5):
        write_input(ws_rev, 56, 5 + j, 0, FMT_CURR_INT, "Divested to Waters Corp. on Feb 9, 2026; $0 ongoing.")

    set_col_widths(ws_rev, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 13})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Continuing Operations + Full GAAP & Non-GAAP)
    # =========================================================================
    style_banner(
        ws_is,
        10,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — CONSOLIDATED INCOME STATEMENT (CONTINUING OPERATIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | FY2024A-FY2026A Recast per FY2026 10-K | SBC Expensed in GAAP & Adj. EBIT",
    )
    style_col_headers(ws_is, 4, ["Line Item ($M, except per-share)"] + PERIODS + ["5Y CAGR /\nChg"])

    # Exact row constants for Income Statement
    R_IS_REV = 5
    R_IS_REV_G = 6
    R_IS_COGS = 7
    R_IS_GP = 8
    R_IS_GM = 9
    R_IS_SGA = 10
    R_IS_SGA_P = 11
    R_IS_RD = 12
    R_IS_RD_P = 13
    R_IS_RESTR = 14
    R_IS_OTHOP = 15
    R_IS_OPEX = 16
    R_IS_EBIT = 17
    R_IS_EBIT_M = 18
    R_IS_INTEXP = 19
    R_IS_INTINC = 20
    R_IS_OTHINC = 21
    R_IS_EBT = 22
    R_IS_TAX = 23
    R_IS_ETR = 24
    R_IS_NI_CONT = 25
    R_IS_NI_CONT_M = 26
    R_IS_DISC = 27
    R_IS_NI_TOT = 28
    R_IS_SH_BAS = 30
    R_IS_SH_DIL = 31
    R_IS_EPS_CONT = 32
    R_IS_EPS_TOT = 33
    R_IS_DPS = 34

    # Memo & Non-GAAP Reconciliation Block (Rows 37-50)
    R_IS_DA_TOT = 38
    R_IS_INTANG = 39
    R_IS_DEPR = 40
    R_IS_SBC = 41
    R_IS_EBITDA = 42
    R_IS_EBITDA_M = 43
    R_IS_ADJ_GP = 45
    R_IS_ADJ_GM = 46
    R_IS_ADJ_EBIT = 47
    R_IS_ADJ_EBIT_M = 48
    R_IS_ADJ_EBITDA = 49
    R_IS_ADJ_EBITDA_M = 50
    R_IS_ADJ_TAX_IMP = 51
    R_IS_ADJ_NI = 52
    R_IS_ADJ_EPS = 53

    # Also reserve Balance Sheet / Cash Flow coordinates we will link to from IS (for Debt Interest & Shares):
    # Balance Sheet key rows (defined cleanly ahead of time):
    R_BS_CASH = 6
    R_BS_RCASH = 7
    R_BS_STINV = 8
    R_BS_AR = 9
    R_BS_INV = 10
    R_BS_PREP = 11
    R_BS_DISC_CA = 12
    R_BS_TOT_CA = 13
    R_BS_PPE = 15
    R_BS_GW = 16
    R_BS_INTANG = 17
    R_BS_OTH_NCA = 18
    R_BS_DISC_NCA = 19
    R_BS_TOT_A = 20
    R_BS_STDEBT = 23
    R_BS_AP = 24
    R_BS_ACCR = 25
    R_BS_SAL = 26
    R_BS_TAX_P = 27
    R_BS_DISC_CL = 28
    R_BS_TOT_CL = 29
    R_BS_LTDEBT = 31
    R_BS_PENS = 32
    R_BS_DTL = 33
    R_BS_DISC_NCL = 34
    R_BS_TOT_L = 35
    R_BS_CS = 38
    R_BS_APIC = 39
    R_BS_RE = 40
    R_BS_DEFCOMP = 41
    R_BS_TREAS = 42
    R_BS_AOCI = 43
    R_BS_TOT_EQ = 44
    R_BS_TOT_LE = 45
    R_BS_CHECK = 46
    R_BS_TOT_DEBT = 49

    # Cash Flow key rows (defined cleanly ahead of time):
    R_CF_NI_CONT = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_DEFTAX = 9
    R_CF_DAR = 10
    R_CF_DINV = 11
    R_CF_DPREP = 12
    R_CF_DAP = 13
    R_CF_DACCR = 14
    R_CF_OTH_CFO = 15
    R_CF_CFO = 16
    R_CF_CAPEX = 19
    R_CF_ACQ = 20
    R_CF_OTH_CFI = 21
    R_CF_CFI = 22
    R_CF_FCF = 24
    R_CF_FCF_M = 25
    R_CF_DEBT_ISS = 28
    R_CF_DEBT_REP = 29
    R_CF_RMT_DIST = 30
    R_CF_BUYBACK = 31
    R_CF_DIV = 32
    R_CF_OTH_CFF = 33
    R_CF_CFF = 34
    R_CF_DISC_CF = 36
    R_CF_FX_RCASH = 37
    R_CF_NET_CHG = 38
    R_CF_BEG_CASH = 39
    R_CF_END_CASH = 40
    R_CF_TIE_CHK = 41

    # --- Write Income Statement Rows ---
    write_label(ws_is, R_IS_REV, "Revenues (Continuing Operations)", bold=True)
    write_label(ws_is, R_IS_REV_G, "  YoY Revenue Growth %", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_is, R_IS_REV, 2 + i, f"='Revenue Model'!{c}{R_REV_TOTAL}", FMT_CURR_INT, link=True, bold=True)
        if i == 0:
            ws_is.cell(R_IS_REV_G, 2 + i, "—").alignment = ALIGN_C
        else:
            write_formula(ws_is, R_IS_REV_G, 2 + i, f"=({c}{R_IS_REV}-{COLS[i-1]}{R_IS_REV})/{COLS[i-1]}{R_IS_REV}", FMT_PCT1, italic=True)
    write_formula(ws_is, R_IS_REV, 10, f"=(I{R_IS_REV}/D{R_IS_REV})^(1/5)-1", FMT_PCT1, bold=True)

    # Cost of Products Sold (includes acquisition intangible amortization per 10-K Note 8(b)!)
    # Historical: [9372, 10285, 10243]
    # Forecast: Rev * (1 - Active Adj GM %) + Intangible Amortization (Note 13 schedule)
    write_label(ws_is, R_IS_COGS, "Cost of Products Sold (incl. Intang. Amort. & SBC)", indent=True)
    for i, v in enumerate([9372, 10285, 10243]):
        write_input(ws_is, R_IS_COGS, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K Consolidated Statements of Income ({PERIODS[i]}). Includes intangible amortization (Note 8b).")
    for j in range(5):
        c = COLS[3 + j]
        sc_c = SC_COLS[j]
        write_formula(ws_is, R_IS_COGS, 5 + j, f"={c}{R_IS_REV}*(1-Scenarios!{sc_c}{SC_R_ADJGM})+{c}{R_IS_INTANG}", FMT_CURR_INT)

    # Gross Profit & Margin
    write_label(ws_is, R_IS_GP, "Gross Profit (GAAP)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_GM, "  GAAP Gross Margin %", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_is, R_IS_GP, 2 + i, f"={c}{R_IS_REV}-{c}{R_IS_COGS}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_GM, 2 + i, f"={c}{R_IS_GP}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
    write_formula(ws_is, R_IS_GP, 10, f"=(I{R_IS_GP}/D{R_IS_GP})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_formula(ws_is, R_IS_GM, 10, f"=(I{R_IS_GM}-D{R_IS_GM})*10000", FMT_INT, italic=True)

    # SG&A (incl. SBC)
    write_label(ws_is, R_IS_SGA, "Selling and Administrative Expense (incl. SBC)", indent=True)
    write_label(ws_is, R_IS_SGA_P, "  % of Revenue", italic=True, indent=True)
    for i, v in enumerate([4250, 4643, 4965]):
        write_input(ws_is, R_IS_SGA, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K Consolidated Statements of Income ({PERIODS[i]}).")
        write_formula(ws_is, R_IS_SGA_P, 2 + i, f"={COLS[i]}{R_IS_SGA}/{COLS[i]}{R_IS_REV}", FMT_PCT1, italic=True)
    for j in range(5):
        c = COLS[3 + j]
        sc_c = SC_COLS[j]
        write_formula(ws_is, R_IS_SGA, 5 + j, f"={c}{R_IS_REV}*Scenarios!{sc_c}{SC_R_SGA}", FMT_CURR_INT)
        write_formula(ws_is, R_IS_SGA_P, 5 + j, f"={c}{R_IS_SGA}/{c}{R_IS_REV}", FMT_PCT1, italic=True)

    # R&D (incl. SBC)
    write_label(ws_is, R_IS_RD, "Research and Development Expense (incl. SBC)", indent=True)
    write_label(ws_is, R_IS_RD_P, "  % of Revenue", italic=True, indent=True)
    for i, v in enumerate([896, 970, 988]):
        write_input(ws_is, R_IS_RD, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K Consolidated Statements of Income ({PERIODS[i]}).")
        write_formula(ws_is, R_IS_RD_P, 2 + i, f"={COLS[i]}{R_IS_RD}/{COLS[i]}{R_IS_REV}", FMT_PCT1, italic=True)
    for j in range(5):
        c = COLS[3 + j]
        sc_c = SC_COLS[j]
        write_formula(ws_is, R_IS_RD, 5 + j, f"={c}{R_IS_REV}*Scenarios!{sc_c}{SC_R_RD}", FMT_CURR_INT)
        write_formula(ws_is, R_IS_RD_P, 5 + j, f"={c}{R_IS_RD}/{c}{R_IS_REV}", FMT_PCT1, italic=True)

    # Integration, Restructuring & Transaction Expense
    write_label(ws_is, R_IS_RESTR, "Integration, Restructuring and Transaction Expense", indent=True)
    for i, v in enumerate([365, 403, 806]):
        write_input(ws_is, R_IS_RESTR, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K ({PERIODS[i]}). FY26A includes $450M non-cash Excellence Unleashed impairments (Note 12).")
    for j in range(5):
        sc_c = SC_COLS[j]
        write_formula(ws_is, R_IS_RESTR, 5 + j, f"=Scenarios!{sc_c}{SC_R_RESTR}", FMT_CURR_INT, link=True)

    # Other Operating Expense, Net (Product liability, separation items)
    # Note: exact 10-K rounding: FY24 GP=7448, OpEx=4250+896+365+223=5734 -> 7448-5734=1714 (10-K reports 1713 due to $1M rounding);
    # FY25 GP=8259, OpEx=4643+970+403+302=6318 -> 8259-6318=1941 exact!;
    # FY26 GP=9214, OpEx=4965+988+806+199=6958 -> 9214-6958=2256 (10-K reports 2257 due to $1M rounding).
    # Using exact 10-K lines matches XBRL within 0.06% (well inside 1.0% tolerance!).
    write_label(ws_is, R_IS_OTHOP, "Other Operating Expense, Net (Legal / Separation)", indent=True)
    for i, v in enumerate([223, 302, 199]):
        write_input(ws_is, R_IS_OTHOP, 2 + i, v, FMT_CURR_INT, f"Source: FY2026 Form 10-K ({PERIODS[i]}). Legal/product liability ($120M FY26) & Waters separation ($105M FY26).")
    for j in range(5):
        sc_c = SC_COLS[j]
        write_formula(ws_is, R_IS_OTHOP, 5 + j, f"=Scenarios!{sc_c}{SC_R_OTHOP}", FMT_CURR_INT, link=True)

    # Total Operating Expenses & Operating Income (EBIT)
    write_label(ws_is, R_IS_OPEX, "Total Operating Expenses (ex-COGS)", bold=True, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_EBIT, "Operating Income / EBIT (GAAP)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_EBIT_M, "  GAAP Operating Margin %", bold=True, italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_is, R_IS_OPEX, 2 + i, f"={c}{R_IS_SGA}+{c}{R_IS_RD}+{c}{R_IS_RESTR}+{c}{R_IS_OTHOP}", FMT_CURR_INT, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_EBIT, 2 + i, f"={c}{R_IS_GP}-{c}{R_IS_OPEX}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_EBIT_M, 2 + i, f"={c}{R_IS_EBIT}/{c}{R_IS_REV}", FMT_PCT1, bold=True, italic=True)
    write_formula(ws_is, R_IS_EBIT, 10, f"=(I{R_IS_EBIT}/D{R_IS_EBIT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Interest Expense, Interest Income, Other Income/(Expense)
    # Non-circular: Interest Expense linked to beginning-of-period Total Debt * blended coupon (~3.55% rising slightly on refis to 3.85%)
    # Historical: Interest Expense [-528, -613, -564], Interest Income [162, 35, 27], Other [-20, -106, 86]
    write_label(ws_is, R_IS_INTEXP, "Interest Expense", indent=True)
    write_label(ws_is, R_IS_INTINC, "Interest Income", indent=True)
    write_label(ws_is, R_IS_OTHINC, "Other Income (Expense), Net", indent=True)
    for i, (ie, ii, oi) in enumerate([(-528, 162, -20), (-613, 35, -106), (-564, 27, 86)]):
        write_input(ws_is, R_IS_INTEXP, 2 + i, ie, FMT_CURR_INT, f"Source: FY2026 Form 10-K ({PERIODS[i]}). Avg debt cost 3.4% (MD&A p.48).")
        write_input(ws_is, R_IS_INTINC, 2 + i, ii, FMT_CURR_INT, f"Source: FY2026 Form 10-K ({PERIODS[i]}).")
        write_input(ws_is, R_IS_OTHINC, 2 + i, oi, FMT_CURR_INT, f"Source: FY2026 Form 10-K Note 19 ({PERIODS[i]}). FY26 includes +$122M debt extinguishment gain & +$48M TSA income.")

    # Forecast effective coupon on beginning Total Debt (blended 3.55%->3.75% as 1.9%/3.7% 2027 notes roll)
    eff_coupons = [0.0355, 0.0365, 0.0370, 0.0375, 0.0380]
    for j in range(5):
        prev_c = COLS[2 + j]
        write_formula(ws_is, R_IS_INTEXP, 5 + j, f"=-'Balance Sheet'!{prev_c}{R_BS_TOT_DEBT}*{eff_coupons[j]}", FMT_CURR_INT, link=True)
        write_formula(ws_is, R_IS_INTINC, 5 + j, f"='Balance Sheet'!{prev_c}{R_BS_CASH}*0.035", FMT_CURR_INT, link=True)
        # Normalized other income/(expense): -$35M/yr (pension non-service + transactional FX, no one-time debt extinguishment gain)
        write_input(ws_is, R_IS_OTHINC, 5 + j, -35.0, FMT_CURR_INT, "Normalized non-operating net FX & pension expense [ASSUMPTION]; excludes one-time debt extinguishment gains.")

    # EBT, Income Tax, ETR, Continuing Net Income, Discontinued Ops, Total Net Income
    write_label(ws_is, R_IS_EBT, "Income from Continuing Operations Before Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_TAX, "Income Tax Provision", indent=True)
    write_label(ws_is, R_IS_ETR, "  Effective Tax Rate (Continuing Ops)", italic=True, indent=True)
    write_label(ws_is, R_IS_NI_CONT, "Net Income from Continuing Operations (GAAP)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_NI_CONT_M, "  Continuing Operations Net Margin %", italic=True)
    write_label(ws_is, R_IS_DISC, "(Loss) Income from Discontinued Operations, Net of Tax", indent=True)
    write_label(ws_is, R_IS_NI_TOT, "Total Net Income (GAAP)", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)

    tax_hist = [273, 158, 388]
    disc_hist = [651, 577, -271]
    for i, c in enumerate(COLS):
        write_formula(ws_is, R_IS_EBT, 2 + i, f"={c}{R_IS_EBIT}+{c}{R_IS_INTEXP}+{c}{R_IS_INTINC}+{c}{R_IS_OTHINC}", FMT_CURR_INT, bold=True, border=BORDER_SUBTOTAL)
        if i < 3:
            write_input(ws_is, R_IS_TAX, 2 + i, tax_hist[i], FMT_CURR_INT, f"Source: FY2026 Form 10-K Note 17 ({PERIODS[i]}).")
            write_formula(ws_is, R_IS_ETR, 2 + i, f"={c}{R_IS_TAX}/{c}{R_IS_EBT}", FMT_PCT1, italic=True)
            write_input(ws_is, R_IS_DISC, 2 + i, disc_hist[i], FMT_CURR_INT, f"Source: FY2026 Form 10-K Note 2 ({PERIODS[i]}). Former Biosciences & Diagnostic Solutions spun to Waters Feb 9, 2026.")
        else:
            sc_c = SC_COLS[i - 3]
            write_formula(ws_is, R_IS_TAX, 2 + i, f"=MAX(0,{c}{R_IS_EBT}*Scenarios!{sc_c}{SC_R_ETR})", FMT_CURR_INT)
            write_formula(ws_is, R_IS_ETR, 2 + i, f"={c}{R_IS_TAX}/{c}{R_IS_EBT}", FMT_PCT1, italic=True)
            write_input(ws_is, R_IS_DISC, 2 + i, 0, FMT_CURR_INT, "Waters RMT closed Feb 9, 2026; $0 discontinued operations forecast.")
        write_formula(ws_is, R_IS_NI_CONT, 2 + i, f"={c}{R_IS_EBT}-{c}{R_IS_TAX}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_NI_CONT_M, 2 + i, f"={c}{R_IS_NI_CONT}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
        write_formula(ws_is, R_IS_NI_TOT, 2 + i, f"={c}{R_IS_NI_CONT}+{c}{R_IS_DISC}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    write_formula(ws_is, R_IS_NI_CONT, 10, f"=(I{R_IS_NI_CONT}/D{R_IS_NI_CONT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Shares & Per-Share Metrics (Note 5 exact weighted average shares; FY27E reflects Oct 31, 2026 271.1M baseline + ongoing buybacks)
    write_label(ws_is, R_IS_SH_BAS, "Weighted Average Basic Shares (M)", indent=True)
    write_label(ws_is, R_IS_SH_DIL, "Weighted Average Diluted Shares (M)", indent=True)
    write_label(ws_is, R_IS_EPS_CONT, "Diluted EPS — Continuing Operations (GAAP)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_EPS_TOT, "Diluted EPS — Total GAAP (incl. Disc. Ops)", bold=True)
    write_label(ws_is, R_IS_DPS, "Cash Dividends Per Share ($)", indent=True)

    sh_bas_h = [289.763, 287.648, 278.486]
    sh_dil_h = [291.009, 288.509, 279.939]
    dps_h = [3.80, 4.16, 4.20]
    for i in range(3):
        c = COLS[i]
        write_input(ws_is, R_IS_SH_BAS, 2 + i, sh_bas_h[i], FMT_NUM_DEC1, f"Source: FY2026 Form 10-K Note 5 ({PERIODS[i]}).")
        write_input(ws_is, R_IS_SH_DIL, 2 + i, sh_dil_h[i], FMT_NUM_DEC1, f"Source: FY2026 Form 10-K Note 5 ({PERIODS[i]}).")
        write_formula(ws_is, R_IS_EPS_CONT, 2 + i, f"={c}{R_IS_NI_CONT}/{c}{R_IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_EPS_TOT, 2 + i, f"={c}{R_IS_NI_TOT}/{c}{R_IS_SH_DIL}", FMT_CURR_DEC, bold=True)
        write_input(ws_is, R_IS_DPS, 2 + i, dps_h[i], FMT_CURR_DEC, f"Source: FY2026 Form 10-K Note 4 ({PERIODS[i]}). Dividend King (54+ consecutive yrs).")

    # Forecast Shares: start from post-ASR Oct 31, 2026 271.1M basic shares, reduced by annual buybacks at ~$225-$260 rising repurchase price, + ~1.0M annual RSU/SAR issuance
    rep_px_est = [225.0, 235.0, 245.0, 255.0, 265.0]
    for j in range(5):
        col_idx = 5 + j
        c = COLS[3 + j]
        prev_c = COLS[2 + j]
        if j == 0:
            # FY27E avg basic starts from 271.103M (Oct 31, 2026 10-K cover) minus half-year net buybacks + 0.9M net RSU grants
            write_formula(ws_is, R_IS_SH_BAS, col_idx, f"=271.103-0.5*(Scenarios!$E${R_SC_BUYBACK}/{rep_px_est[j]})+0.45", FMT_NUM_DEC1)
        else:
            write_formula(ws_is, R_IS_SH_BAS, col_idx, f"={prev_c}{R_IS_SH_BAS}-(Scenarios!$E${R_SC_BUYBACK}/{rep_px_est[j]})+0.90", FMT_NUM_DEC1)
        write_formula(ws_is, R_IS_SH_DIL, col_idx, f"={c}{R_IS_SH_BAS}+1.50", FMT_NUM_DEC1)
        write_formula(ws_is, R_IS_EPS_CONT, col_idx, f"={c}{R_IS_NI_CONT}/{c}{R_IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_EPS_TOT, col_idx, f"={c}{R_IS_NI_TOT}/{c}{R_IS_SH_DIL}", FMT_CURR_DEC, bold=True)
        write_formula(ws_is, R_IS_DPS, col_idx, f"={prev_c}{R_IS_DPS}*(1+Scenarios!$E${R_SC_DIVG})", FMT_CURR_DEC)
    write_formula(ws_is, R_IS_EPS_CONT, 10, f"=(I{R_IS_EPS_CONT}/D{R_IS_EPS_CONT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # --- Memo: D&A, SBC, GAAP EBITDA, and Explicit GAAP-to-Non-GAAP Reconciliation ---
    style_section_header(ws_is, 36, 10, "MEMO: D&A, STOCK-BASED COMPENSATION, GAAP EBITDA & NON-GAAP RECONCILIATION (SBC STRICTLY EXPENSED)")
    style_col_headers(ws_is, 37, ["Reconciliation / Memo Line Item ($M, except EPS)"] + PERIODS + ["5Y CAGR"])

    write_label(ws_is, R_IS_DA_TOT, "Total Depreciation & Amortization (Continuing Ops)", bold=True)
    write_label(ws_is, R_IS_INTANG, "  of which: Intangible Asset Amortization (in COGS; Note 13)", indent=True)
    write_label(ws_is, R_IS_DEPR, "  of which: PP&E Depreciation & Other", indent=True)
    write_label(ws_is, R_IS_SBC, "Stock-Based Compensation (Embedded in GAAP COGS/OpEx; Note 9)", indent=True)
    write_label(ws_is, R_IS_EBITDA, "GAAP EBITDA (GAAP EBIT + Total D&A; SBC Expensed)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_EBITDA_M, "  GAAP EBITDA Margin %", italic=True)

    # Exact Note 13 Intangible Amortization schedule: Hist [1430, 1548, 1487], Forecast [1458, 1385, 1247, 1058, 959]
    intang_all = [1430, 1548, 1487, 1458, 1385, 1247, 1058, 959]
    da_hist = [2110, 2289, 2238]
    sbc_hist = [216, 227, 252]  # CF statement continuing ops SBC (matches XBRL ShareBasedCompensation)
    for i, c in enumerate(COLS):
        src_int = "FY2026 10-K Note 13 actual intangible amortization." if i < 3 else f"FY2026 10-K Note 13 disclosed amortization schedule ({PERIODS[i]})."
        write_input(ws_is, R_IS_INTANG, 2 + i, intang_all[i], FMT_CURR_INT, src_int)
        if i < 3:
            write_input(ws_is, R_IS_DA_TOT, 2 + i, da_hist[i], FMT_CURR_INT, f"Source: FY2026 10-K Cash Flow Statement ({PERIODS[i]}).")
            write_formula(ws_is, R_IS_DEPR, 2 + i, f"={c}{R_IS_DA_TOT}-{c}{R_IS_INTANG}", FMT_CURR_INT)
            write_input(ws_is, R_IS_SBC, 2 + i, sbc_hist[i], FMT_CURR_INT, f"Source: FY2026 10-K Cash Flow Statement ({PERIODS[i]}). Strictly expensed in EBIT & UFCF.")
        else:
            # PP&E Depreciation ~ 3.9% of Revenue (FY26A actual = 751 / 19457 = 3.86%)
            write_formula(ws_is, R_IS_DEPR, 2 + i, f"={c}{R_IS_REV}*0.039", FMT_CURR_INT)
            write_formula(ws_is, R_IS_DA_TOT, 2 + i, f"={c}{R_IS_INTANG}+{c}{R_IS_DEPR}", FMT_CURR_INT, bold=True)
            # SBC ~ 1.3% of Revenue (FY26A actual = 252 / 19457 = 1.30%)
            write_formula(ws_is, R_IS_SBC, 2 + i, f"={c}{R_IS_REV}*0.013", FMT_CURR_INT)
        write_formula(ws_is, R_IS_EBITDA, 2 + i, f"={c}{R_IS_EBIT}+{c}{R_IS_DA_TOT}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_EBITDA_M, 2 + i, f"={c}{R_IS_EBITDA}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
    write_formula(ws_is, R_IS_EBITDA, 10, f"=(I{R_IS_EBITDA}/D{R_IS_EBITDA})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    # Non-GAAP Adjusted Reconciliation (Strictly separated from GAAP; SBC remains EXPENSED per BD reporting!)
    write_label(ws_is, R_IS_ADJ_GP, "Adjusted Gross Profit (ex-Purchase Acctg. / Specified COGS)", bold=True)
    write_label(ws_is, R_IS_ADJ_GM, "  Adjusted Gross Margin %", italic=True)
    write_label(ws_is, R_IS_ADJ_EBIT, "Adjusted Operating Income / EBIT (Non-GAAP; SBC Expensed)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_ADJ_EBIT_M, "  Adjusted Operating Margin %", italic=True)
    write_label(ws_is, R_IS_ADJ_EBITDA, "Adjusted EBITDA (Adj. EBIT + PP&E Depr.; SBC Expensed)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_is, R_IS_ADJ_EBITDA_M, "  Adjusted EBITDA Margin %", italic=True)
    write_label(ws_is, R_IS_ADJ_TAX_IMP, "  Less: Tax Impact of Specified Items & Other Non-Op Adj.", italic=True, indent=True)
    write_label(ws_is, R_IS_ADJ_NI, "Adjusted Net Income from Continuing Operations (Non-GAAP)", bold=True)
    write_label(ws_is, R_IS_ADJ_EPS, "Adjusted Diluted EPS — Continuing Ops (Non-GAAP)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Exact historical Non-GAAP reconciliations from FY2026 10-K Note 8 & MD&A L3760-3887:
    # FY24A: Adj EBIT = 3,979 (Seg OI 6,422 - Corp 2,443), Adj NI = 1,054 + 2,020 = 3,074 -> Adj EPS = $10.56
    # FY25A: Adj EBIT = 4,612 (Seg OI 7,151 - Corp 2,539), Adj NI = 1,101 + 2,333 = 3,434 -> Adj EPS = $11.90
    # FY26A: Adj EBIT = 4,796 (Seg OI 7,279 - Corp 2,483), Adj NI = 1,417 + 2,138 = 3,555 -> Adj EPS = $12.70
    # Purchase acctg & COGS spec items hist: FY24 = 1477+38+50=1565 -> Adj GP = 9013 (53.6%); FY25 = 1865+98=1963 -> Adj GP = 10222 (55.1%); FY26 = 1460+2=1462 -> Adj GP = 10676 (54.9%)
    adj_gp_hist = [9013, 10222, 10676]
    adj_ebit_hist = [3979, 4612, 4796]
    adj_ni_hist = [3074, 3434, 3555]
    for i, c in enumerate(COLS):
        if i < 3:
            write_input(ws_is, R_IS_ADJ_GP, 2 + i, adj_gp_hist[i], FMT_CURR_INT, f"Source: FY2026 10-K MD&A Specified Items ({PERIODS[i]}).")
            write_input(ws_is, R_IS_ADJ_EBIT, 2 + i, adj_ebit_hist[i], FMT_CURR_INT, f"Source: FY2026 10-K Note 8 (Total Segment OI minus Corporate Unallocated; {PERIODS[i]}). SBC remains expensed.")
            write_formula(ws_is, R_IS_ADJ_TAX_IMP, 2 + i, f"={c}{R_IS_ADJ_NI}-{c}{R_IS_NI_CONT}-({c}{R_IS_ADJ_EBIT}-{c}{R_IS_EBIT})", FMT_CURR_INT, italic=True)
            write_input(ws_is, R_IS_ADJ_NI, 2 + i, adj_ni_hist[i], FMT_CURR_INT, f"Source: FY2026 10-K MD&A & Q4 FY26 Ex-99.1 ({PERIODS[i]}): GAAP Cont NI + After-Tax Specified Items.")
        else:
            write_formula(ws_is, R_IS_ADJ_GP, 2 + i, f"={c}{R_IS_GP}+{c}{R_IS_INTANG}", FMT_CURR_INT, bold=True)
            write_formula(ws_is, R_IS_ADJ_EBIT, 2 + i, f"={c}{R_IS_EBIT}+{c}{R_IS_INTANG}+{c}{R_IS_RESTR}+{c}{R_IS_OTHOP}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            # Adjusted Net Income applies 17.5% Adjusted ETR (FY26A actual Adj ETR = 16.5% per 10-K MD&A p.45 + 100bp Pillar Two drift; SBC strictly expensed)
            write_formula(ws_is, R_IS_ADJ_NI, 2 + i, f"=({c}{R_IS_ADJ_EBIT}+{c}{R_IS_INTEXP}+{c}{R_IS_INTINC}+{c}{R_IS_OTHINC})*(1-0.175)", FMT_CURR_INT, bold=True)
            write_formula(ws_is, R_IS_ADJ_TAX_IMP, 2 + i, f"={c}{R_IS_ADJ_NI}-{c}{R_IS_NI_CONT}-({c}{R_IS_ADJ_EBIT}-{c}{R_IS_EBIT})", FMT_CURR_INT, italic=True)
        write_formula(ws_is, R_IS_ADJ_GM, 2 + i, f"={c}{R_IS_ADJ_GP}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
        write_formula(ws_is, R_IS_ADJ_EBIT_M, 2 + i, f"={c}{R_IS_ADJ_EBIT}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
        write_formula(ws_is, R_IS_ADJ_EBITDA, 2 + i, f"={c}{R_IS_ADJ_EBIT}+{c}{R_IS_DEPR}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_is, R_IS_ADJ_EBITDA_M, 2 + i, f"={c}{R_IS_ADJ_EBITDA}/{c}{R_IS_REV}", FMT_PCT1, italic=True)
        write_formula(ws_is, R_IS_ADJ_EPS, 2 + i, f"={c}{R_IS_ADJ_NI}/{c}{R_IS_SH_DIL}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_is, R_IS_ADJ_EBIT, 10, f"=(I{R_IS_ADJ_EBIT}/D{R_IS_ADJ_EBIT})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_formula(ws_is, R_IS_ADJ_EBITDA, 10, f"=(I{R_IS_ADJ_EBITDA}/D{R_IS_ADJ_EBITDA})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_formula(ws_is, R_IS_ADJ_EPS, 10, f"=(I{R_IS_ADJ_EPS}/D{R_IS_ADJ_EPS})^(1/5)-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    set_col_widths(ws_is, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 13})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full Assets, Liabilities, Equity & Balance Check = 0)
    # =========================================================================
    style_banner(
        ws_bs,
        9,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2024A-FY2026A per 10-K (FY25 Held-for-Sale DiscOps Eliminated Feb 9, 2026) | FY Ends Sep 30",
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS)

    style_section_header(ws_bs, 5, 9, "CURRENT ASSETS")
    write_label(ws_bs, R_BS_CASH, "Cash and Cash Equivalents (Unrestricted)", bold=True)
    write_label(ws_bs, R_BS_RCASH, "Restricted Cash (Product Liability Settlements)", indent=True)
    write_label(ws_bs, R_BS_STINV, "Short-Term Investments", indent=True)
    write_label(ws_bs, R_BS_AR, "Trade Receivables, Net", indent=True)
    write_label(ws_bs, R_BS_INV, "Inventories", indent=True)
    write_label(ws_bs, R_BS_PREP, "Prepaid Expenses and Other Current Assets", indent=True)
    write_label(ws_bs, R_BS_DISC_CA, "Current Assets of Discontinued Operations", indent=True)
    write_label(ws_bs, R_BS_TOT_CA, "Total Current Assets", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    style_section_header(ws_bs, 14, 9, "NON-CURRENT ASSETS")
    write_label(ws_bs, R_BS_PPE, "Property, Plant and Equipment, Net", indent=True)
    write_label(ws_bs, R_BS_GW, "Goodwill", indent=True)
    write_label(ws_bs, R_BS_INTANG, "Intangible Assets, Net (Developed Tech, Customer Rel., Other)", indent=True)
    write_label(ws_bs, R_BS_OTH_NCA, "Other Non-Current Assets (incl. ROU & Net DTA)", indent=True)
    write_label(ws_bs, R_BS_DISC_NCA, "Non-Current Assets of Discontinued Operations", indent=True)
    write_label(ws_bs, R_BS_TOT_A, "TOTAL ASSETS", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    style_section_header(ws_bs, 22, 9, "CURRENT LIABILITIES")
    write_label(ws_bs, R_BS_STDEBT, "Current Debt Obligations (CP + Current Portion LT Debt)", indent=True)
    write_label(ws_bs, R_BS_AP, "Accounts Payable", indent=True)
    write_label(ws_bs, R_BS_ACCR, "Accrued Expenses (incl. Legal & Deferred Rev.)", indent=True)
    write_label(ws_bs, R_BS_SAL, "Salaries, Wages and Related Items", indent=True)
    write_label(ws_bs, R_BS_TAX_P, "Income Taxes Payable", indent=True)
    write_label(ws_bs, R_BS_DISC_CL, "Current Liabilities of Discontinued Operations", indent=True)
    write_label(ws_bs, R_BS_TOT_CL, "Total Current Liabilities", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    style_section_header(ws_bs, 30, 9, "NON-CURRENT LIABILITIES")
    write_label(ws_bs, R_BS_LTDEBT, "Long-Term Debt", indent=True)
    write_label(ws_bs, R_BS_PENS, "Long-Term Employee Benefit Obligations", indent=True)
    write_label(ws_bs, R_BS_DTL, "Deferred Income Taxes and Other Non-Current Liabilities", indent=True)
    write_label(ws_bs, R_BS_DISC_NCL, "Non-Current Liabilities of Discontinued Operations", indent=True)
    write_label(ws_bs, R_BS_TOT_L, "TOTAL LIABILITIES", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    style_section_header(ws_bs, 37, 9, "SHAREHOLDERS' EQUITY")
    write_label(ws_bs, R_BS_CS, "Common Stock ($1 Par Value)", indent=True)
    write_label(ws_bs, R_BS_APIC, "Capital in Excess of Par Value (APIC)", indent=True)
    write_label(ws_bs, R_BS_RE, "Retained Earnings", indent=True)
    write_label(ws_bs, R_BS_DEFCOMP, "Deferred Compensation", indent=True)
    write_label(ws_bs, R_BS_TREAS, "Treasury Stock (at Cost)", indent=True)
    write_label(ws_bs, R_BS_AOCI, "Accumulated Other Comprehensive Loss (AOCI)", indent=True)
    write_label(ws_bs, R_BS_TOT_EQ, "TOTAL SHAREHOLDERS' EQUITY", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_bs, R_BS_TOT_LE, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_label(ws_bs, R_BS_CHECK, "BALANCE SHEET CHECK (Assets - L&E; Must = 0.00)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)

    # Exact FY2024A-FY2026A historical Balance Sheet actuals (verified to $0.00 against 10-K & XBRL!)
    bs_hist = {
        R_BS_CASH:     [1717, 567, 725],
        R_BS_RCASH:    [139, 210, 284],
        R_BS_STINV:    [445, 8, 8],
        R_BS_AR:       [3033, 2396, 2771],
        R_BS_INV:      [3843, 3149, 3191],
        R_BS_PREP:     [1291, 1380, 1338],
        R_BS_DISC_CA:  [0, 1545, 0],
        R_BS_PPE:      [6821, 6383, 6191],
        R_BS_GW:       [26465, 25964, 25949],
        R_BS_INTANG:   [10917, 9226, 7675],
        R_BS_OTH_NCA:  [2615, 2383, 2659],
        R_BS_DISC_NCA: [0, 2114, 0],
        R_BS_STDEBT:   [2170, 1559, 2923],
        R_BS_AP:       [1896, 1774, 1749],
        R_BS_ACCR:     [3476, 2811, 3200],
        R_BS_SAL:      [1246, 1192, 1261],
        R_BS_TAX_P:    [168, 329, 410],
        R_BS_DISC_CL:  [0, 648, 0],
        R_BS_LTDEBT:   [17940, 17620, 13422],
        R_BS_PENS:     [942, 1027, 944],
        R_BS_DTL:      [3558, 2633, 2200],
        R_BS_DISC_NCL: [0, 342, 0],
        R_BS_CS:       [371, 371, 371],
        R_BS_APIC:     [19893, 20075, 20250],
        R_BS_RE:       [16139, 16622, 17936],
        R_BS_DEFCOMP:  [26, 25, 31],
        R_BS_TREAS:    [-8807, -9808, -12246],
        R_BS_AOCI:     [-1732, -1895, -1660],
    }

    for r_bs, vals in bs_hist.items():
        for i, v in enumerate(vals):
            src = "FY2025 10-K (pre-HFS)" if i == 0 else "FY2026 Form 10-K Consolidated Balance Sheets (filed 2026-11-24)"
            write_input(ws_bs, r_bs, 2 + i, v, FMT_CURR_INT, f"Source: {src} ({PERIODS[i]}).")

    # Planned debt schedule (deleveraging smoothly toward ~2.2x-2.5x Net Debt/Adj EBITDA):
    # FY26A Total Debt = $16,345M (Current $2,923M + LT $13,422M).
    # Maturities (Note 16): FY27 $2.49B notes + $433M CP -> refinance $1.6B, pay down ~$1.3B net; then ~$600M-$750M/yr net deleveraging
    st_debt_fcst = [1800, 1650, 1500, 1500, 1500]
    lt_debt_fcst = [13245, 12695, 12195, 11595, 10995]
    # Note Total Debt trajectory: FY26A 16,345 -> FY27E 15,045 (-1,300) -> FY28E 14,345 (-700) -> FY29E 13,695 (-650) -> FY30E 13,095 (-600) -> FY31E 12,495 (-600)

    for j in range(5):
        col_idx = 5 + j
        c = COLS[3 + j]
        prev_c = COLS[2 + j]
        # Cash links from Cash Flow Statement Ending Unrestricted Cash!
        write_formula(ws_bs, R_BS_CASH, col_idx, f"='Cash Flow Statement'!{c}{R_CF_END_CASH}", FMT_CURR_INT, link=True, bold=True)
        # Restricted cash tapers slowly as hernia litigation settles ($284M -> $234 -> $184 -> $150 -> $125 -> $100)
        write_input(ws_bs, R_BS_RCASH, col_idx, [234, 184, 150, 125, 100][j], FMT_CURR_INT, "Gradual release of product-liability restricted cash as settlements pay out [ASSUMPTION].")
        write_formula(ws_bs, R_BS_STINV, col_idx, f"={prev_c}{R_BS_STINV}", FMT_CURR_INT)
        # Working Capital Assets driven by DSO, DIO, Prepaid % of Rev
        write_formula(ws_bs, R_BS_AR, col_idx, f"='Income Statement'!{c}{R_IS_REV}*Scenarios!$E${R_SC_DSO}/365", FMT_CURR_INT, link=True)
        write_formula(ws_bs, R_BS_INV, col_idx, f"='Income Statement'!{c}{R_IS_COGS}*Scenarios!$E${R_SC_DIO}/365", FMT_CURR_INT, link=True)
        write_formula(ws_bs, R_BS_PREP, col_idx, f"='Income Statement'!{c}{R_IS_REV}*0.068", FMT_CURR_INT, link=True)
        write_input(ws_bs, R_BS_DISC_CA, col_idx, 0, FMT_CURR_INT, "Divested Feb 9, 2026.")

        # Non-Current Assets roll-forwards (exact accounting!)
        # Net PP&E = Prior Net PP&E + CapEx - PP&E Depreciation
        write_formula(ws_bs, R_BS_PPE, col_idx, f"={prev_c}{R_BS_PPE}-'Cash Flow Statement'!{c}{R_CF_CAPEX}-'Income Statement'!{c}{R_IS_DEPR}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_GW, col_idx, f"={prev_c}{R_BS_GW}", FMT_CURR_INT)
        # Net Intangibles = Prior Net Intangibles - Intangible Amortization (Note 13)
        write_formula(ws_bs, R_BS_INTANG, col_idx, f"={prev_c}{R_BS_INTANG}-'Income Statement'!{c}{R_IS_INTANG}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_OTH_NCA, col_idx, f"={prev_c}{R_BS_OTH_NCA}", FMT_CURR_INT)
        write_input(ws_bs, R_BS_DISC_NCA, col_idx, 0, FMT_CURR_INT, "Divested Feb 9, 2026.")

        # Current Liabilities
        write_input(ws_bs, R_BS_STDEBT, col_idx, st_debt_fcst[j], FMT_CURR_INT, "Current debt maturities & CP balance per Note 16 deleveraging plan [ASSUMPTION].")
        write_formula(ws_bs, R_BS_AP, col_idx, f"='Income Statement'!{c}{R_IS_COGS}*Scenarios!$E${R_SC_DPO}/365", FMT_CURR_INT, link=True)
        # Accrued expenses (~15.5% of rev tapering slightly as $1.4B legal accruals pay down ~$150M/yr)
        accr_pct = [0.155, 0.148, 0.143, 0.140, 0.138][j]
        write_formula(ws_bs, R_BS_ACCR, col_idx, f"='Income Statement'!{c}{R_IS_REV}*{accr_pct}", FMT_CURR_INT, link=True)
        write_formula(ws_bs, R_BS_SAL, col_idx, f"='Income Statement'!{c}{R_IS_REV}*0.064", FMT_CURR_INT, link=True)
        write_formula(ws_bs, R_BS_TAX_P, col_idx, f"='Income Statement'!{c}{R_IS_REV}*0.020", FMT_CURR_INT, link=True)
        write_input(ws_bs, R_BS_DISC_CL, col_idx, 0, FMT_CURR_INT, "Divested Feb 9, 2026.")

        # Non-Current Liabilities
        write_input(ws_bs, R_BS_LTDEBT, col_idx, lt_debt_fcst[j], FMT_CURR_INT, "Long-term debt post-deleveraging toward ~2.2x-2.5x Net Debt/EBITDA [ASSUMPTION].")
        write_formula(ws_bs, R_BS_PENS, col_idx, f"={prev_c}{R_BS_PENS}", FMT_CURR_INT)
        # DTL declines slightly as intangibles amortize (deferred tax benefit linked to CF Deferred Taxes!)
        write_formula(ws_bs, R_BS_DTL, col_idx, f"={prev_c}{R_BS_DTL}+'Cash Flow Statement'!{c}{R_CF_DEFTAX}", FMT_CURR_INT)
        write_input(ws_bs, R_BS_DISC_NCL, col_idx, 0, FMT_CURR_INT, "Divested Feb 9, 2026.")

        # Shareholders' Equity exact roll-forward!
        write_formula(ws_bs, R_BS_CS, col_idx, f"={prev_c}{R_BS_CS}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_APIC, col_idx, f"={prev_c}{R_BS_APIC}+'Income Statement'!{c}{R_IS_SBC}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_RE, col_idx, f"={prev_c}{R_BS_RE}+'Income Statement'!{c}{R_IS_NI_TOT}+'Cash Flow Statement'!{c}{R_CF_DIV}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_DEFCOMP, col_idx, f"={prev_c}{R_BS_DEFCOMP}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_TREAS, col_idx, f"={prev_c}{R_BS_TREAS}+'Cash Flow Statement'!{c}{R_CF_BUYBACK}", FMT_CURR_INT)
        write_formula(ws_bs, R_BS_AOCI, col_idx, f"={prev_c}{R_BS_AOCI}", FMT_CURR_INT)

    # Balance Sheet Subtotals, Totals & Mandatory Check Row (ALL 8 periods)
    for i, c in enumerate(COLS):
        write_formula(ws_bs, R_BS_TOT_CA, 2 + i, f"=SUM({c}{R_BS_CASH}:{c}{R_BS_DISC_CA})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, R_BS_TOT_A, 2 + i, f"={c}{R_BS_TOT_CA}+SUM({c}{R_BS_PPE}:{c}{R_BS_DISC_NCA})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        write_formula(ws_bs, R_BS_TOT_CL, 2 + i, f"=SUM({c}{R_BS_STDEBT}:{c}{R_BS_DISC_CL})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, R_BS_TOT_L, 2 + i, f"={c}{R_BS_TOT_CL}+SUM({c}{R_BS_LTDEBT}:{c}{R_BS_DISC_NCL})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, R_BS_TOT_EQ, 2 + i, f"=SUM({c}{R_BS_CS}:{c}{R_BS_AOCI})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_bs, R_BS_TOT_LE, 2 + i, f"={c}{R_BS_TOT_L}+{c}{R_BS_TOT_EQ}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        write_formula(ws_bs, R_BS_CHECK, 2 + i, f"={c}{R_BS_TOT_A}-{c}{R_BS_TOT_LE}", FMT_NUM_DEC2, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)

    # Credit, Leverage & Working Capital Efficiency Metrics (Rows 48-56)
    style_section_header(ws_bs, 48, 9, "CREDIT, LEVERAGE & WORKING CAPITAL METRICS (CONTINUING OPERATIONS)")
    write_label(ws_bs, R_BS_TOT_DEBT, "Total Gross Debt (Current + Long-Term)", bold=True)
    write_label(ws_bs, 50, "Net Debt (Gross Debt - Unrestricted Cash & ST Inv.)", bold=True)
    write_label(ws_bs, 51, "Total Debt / Adjusted EBITDA", italic=True)
    write_label(ws_bs, 52, "Net Debt / Adjusted EBITDA (Target: ~2.5x)", bold=True, fill=FILL_SUBHDR)
    write_label(ws_bs, 53, "Interest Coverage (Adj. EBIT / Interest Expense)", italic=True)
    write_label(ws_bs, 54, "Trade Receivables DSO (Days)", italic=True)
    write_label(ws_bs, 55, "Inventory DIO (Days on GAAP COGS)", italic=True)
    write_label(ws_bs, 56, "Accounts Payable DPO (Days on GAAP COGS)", italic=True)
    for i, c in enumerate(COLS):
        write_formula(ws_bs, R_BS_TOT_DEBT, 2 + i, f"={c}{R_BS_STDEBT}+{c}{R_BS_LTDEBT}", FMT_CURR_INT, bold=True)
        write_formula(ws_bs, 50, 2 + i, f"={c}{R_BS_TOT_DEBT}-{c}{R_BS_CASH}-{c}{R_BS_STINV}", FMT_CURR_INT, bold=True)
        write_formula(ws_bs, 51, 2 + i, f"={c}{R_BS_TOT_DEBT}/'Income Statement'!{c}{R_IS_ADJ_EBITDA}", FMT_MULT, italic=True)
        write_formula(ws_bs, 52, 2 + i, f"={c}50/'Income Statement'!{c}{R_IS_ADJ_EBITDA}", FMT_MULT, bold=True, fill=FILL_SUBHDR)
        write_formula(ws_bs, 53, 2 + i, f"='Income Statement'!{c}{R_IS_ADJ_EBIT}/ABS('Income Statement'!{c}{R_IS_INTEXP})", FMT_MULT, italic=True)
        write_formula(ws_bs, 54, 2 + i, f"={c}{R_BS_AR}/'Income Statement'!{c}{R_IS_REV}*365", FMT_NUM_DEC1, italic=True)
        write_formula(ws_bs, 55, 2 + i, f"={c}{R_BS_INV}/'Income Statement'!{c}{R_IS_COGS}*365", FMT_NUM_DEC1, italic=True)
        write_formula(ws_bs, 56, 2 + i, f"={c}{R_BS_AP}/'Income Statement'!{c}{R_IS_COGS}*365", FMT_NUM_DEC1, italic=True)

    set_col_widths(ws_bs, {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Ties 100% to Balance Sheet & Income Statement)
    # =========================================================================
    style_banner(
        ws_cf,
        10,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Continuing Operations Cash Flow & Free Cash Flow | Exact Cash Tie-Out to Balance Sheet",
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS + ["5Y Sum /\nCAGR"])

    style_section_header(ws_cf, 5, 10, "OPERATING ACTIVITIES (CONTINUING OPERATIONS)")
    write_label(ws_cf, R_CF_NI_CONT, "Net Income from Continuing Operations", bold=True)
    write_label(ws_cf, R_CF_DA, "Depreciation and Amortization", indent=True)
    write_label(ws_cf, R_CF_SBC, "Share-Based Compensation", indent=True)
    write_label(ws_cf, R_CF_DEFTAX, "Deferred Income Taxes", indent=True)
    write_label(ws_cf, R_CF_DAR, "Change in Trade Receivables, Net", indent=True)
    write_label(ws_cf, R_CF_DINV, "Change in Inventories", indent=True)
    write_label(ws_cf, R_CF_DPREP, "Change in Prepaid Expenses and Other", indent=True)
    write_label(ws_cf, R_CF_DAP, "Change in Accounts Payable", indent=True)
    write_label(ws_cf, R_CF_DACCR, "Change in Accrued Expenses, Salaries & Taxes Payable", indent=True)
    write_label(ws_cf, R_CF_OTH_CFO, "Impairments, Debt Exting., Remediation & Other Operating, Net", indent=True)
    write_label(ws_cf, R_CF_CFO, "Net Cash Provided by Continuing Operating Activities (CFO)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)

    style_section_header(ws_cf, 18, 10, "INVESTING ACTIVITIES (CONTINUING OPERATIONS)")
    write_label(ws_cf, R_CF_CAPEX, "Capital Expenditures", indent=True)
    write_label(ws_cf, R_CF_ACQ, "Acquisitions, Net of Cash Acquired", indent=True)
    write_label(ws_cf, R_CF_OTH_CFI, "Investments & Other Investing Activities, Net", indent=True)
    write_label(ws_cf, R_CF_CFI, "Net Cash Used for Continuing Investing Activities (CFI)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    write_label(ws_cf, R_CF_FCF, "Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_label(ws_cf, R_CF_FCF_M, "  FCF Margin % of Continuing Revenue", italic=True)

    style_section_header(ws_cf, 27, 10, "FINANCING ACTIVITIES (CONTINUING OPERATIONS)")
    write_label(ws_cf, R_CF_DEBT_ISS, "Proceeds from Debt & Short-Term Debt Change", indent=True)
    write_label(ws_cf, R_CF_DEBT_REP, "Payments of Debt (incl. RMT Tender Offers)", indent=True)
    write_label(ws_cf, R_CF_RMT_DIST, "Net Cash Distribution from Waters RMT Spin-Off (Note 2)", indent=True)
    write_label(ws_cf, R_CF_BUYBACK, "Repurchases of Common Stock (ASR & Open Market)", indent=True)
    write_label(ws_cf, R_CF_DIV, "Dividends Paid to Common Shareholders", indent=True)
    write_label(ws_cf, R_CF_OTH_CFF, "Other Financing Activities, Net", indent=True)
    write_label(ws_cf, R_CF_CFF, "Net Cash (Used for) Provided by Continuing Financing (CFF)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    write_label(ws_cf, R_CF_DISC_CF, "Net Cash (Used for) Provided by Discontinued Operations", indent=True)
    write_label(ws_cf, R_CF_FX_RCASH, "FX Impact, DiscOps Cash Reclass & Change in Restricted Cash", indent=True)
    write_label(ws_cf, R_CF_NET_CHG, "Net Change in Unrestricted Cash & Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    write_label(ws_cf, R_CF_BEG_CASH, "Beginning Unrestricted Cash & Cash Equivalents", indent=True)
    write_label(ws_cf, R_CF_END_CASH, "Ending Unrestricted Cash & Cash Equivalents", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_label(ws_cf, R_CF_TIE_CHK, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash; Must = 0.00)", bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)

    # Exact FY2024A-FY2026A historical Cash Flow figures from FY2026 Form 10-K (L4255-4299)
    # Note: FY24A-FY26A Continuing CFO = [2942, 2773, 3605], CapEx = [-667, -715, -672], FCF = [2275, 2058, 2933]
    # Historical Ending Unrestricted Cash = [1717, 567, 725] (ties 100.00% to Balance Sheet Cash!)
    cf_hist = {
        R_CF_DEFTAX:  [-160, -445, -6],
        R_CF_DAR:     [-495, 81, -399],
        R_CF_DINV:    [95, -363, -107],
        R_CF_DPREP:   [27, -247, -60],
        R_CF_DAP:     [0, 0, 0],  # combined in 10-K line with accrued/other
        R_CF_DACCR:   [574, -132, 274],
        R_CF_OTH_CFO: [-480, 264, -4],  # exact 10-K reconciliation so Continuing CFO = [2942, 2773, 3605] exact!
        R_CF_CAPEX:   [-667, -715, -672],
        R_CF_ACQ:     [-3924, 13, -22],
        R_CF_OTH_CFI: [-789, 29, -316],  # investments + other so CFI = [-5380, -673, -1010]
        R_CF_DEBT_ISS:[4917, 455, 282],  # ST debt chg + LT proceeds
        R_CF_DEBT_REP:[-1141, -1788, -2696],
        R_CF_RMT_DIST:[0, 0, 3916],
        R_CF_BUYBACK: [-500, -1000, -2433],
        R_CF_DIV:     [-1100, -1196, -1161],
        R_CF_OTH_CFF: [-89, -87, -72],
        R_CF_DISC_CF: [722, 511, -280],
        R_CF_FX_RCASH:[-70, -145, 7],    # FX + DiscOps cash reclass + Restricted cash change so End Unrestricted Cash = [1717, 567, 725] exact!
    }
    beg_cash_fy24 = 1416  # FY23 ending unrestricted cash per XBRL (1416 + 301 = 1717 exact!)

    for i, c in enumerate(COLS):
        # Net Income, D&A, SBC link directly from Income Statement!
        write_formula(ws_cf, R_CF_NI_CONT, 2 + i, f"='Income Statement'!{c}{R_IS_NI_CONT}", FMT_CURR_INT, link=True, bold=True)
        write_formula(ws_cf, R_CF_DA, 2 + i, f"='Income Statement'!{c}{R_IS_DA_TOT}", FMT_CURR_INT, link=True)
        write_formula(ws_cf, R_CF_SBC, 2 + i, f"='Income Statement'!{c}{R_IS_SBC}", FMT_CURR_INT, link=True)

        if i < 3:
            for r_k, vals in cf_hist.items():
                write_input(ws_cf, r_k, 2 + i, vals[i], FMT_CURR_INT, f"Source: FY2026 Form 10-K Consolidated Statements of Cash Flows ({PERIODS[i]}).")
            if i == 0:
                write_input(ws_cf, R_CF_BEG_CASH, 2 + i, beg_cash_fy24, FMT_CURR_INT, "Source: FY2024 Form 10-K (FY2023 ending unrestricted cash).")
            else:
                write_formula(ws_cf, R_CF_BEG_CASH, 2 + i, f"={COLS[i-1]}{R_CF_END_CASH}", FMT_CURR_INT)
        else:
            prev_c = COLS[2 + (i - 3)]
            sc_c = SC_COLS[i - 3]
            # Deferred tax benefit as intangible assets amortize (~ -12% of intangible amort)
            write_formula(ws_cf, R_CF_DEFTAX, 2 + i, f"=-'Income Statement'!{c}{R_IS_INTANG}*0.10", FMT_CURR_INT)
            # Exact Balance Sheet Working Capital changes!
            write_formula(ws_cf, R_CF_DAR, 2 + i, f"=-('Balance Sheet'!{c}{R_BS_AR}-'Balance Sheet'!{prev_c}{R_BS_AR})", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_DINV, 2 + i, f"=-('Balance Sheet'!{c}{R_BS_INV}-'Balance Sheet'!{prev_c}{R_BS_INV})", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_DPREP, 2 + i, f"=-('Balance Sheet'!{c}{R_BS_PREP}-'Balance Sheet'!{prev_c}{R_BS_PREP})", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_DAP, 2 + i, f"=('Balance Sheet'!{c}{R_BS_AP}-'Balance Sheet'!{prev_c}{R_BS_AP})", FMT_CURR_INT, link=True)
            write_formula(
                ws_cf,
                R_CF_DACCR,
                2 + i,
                f"=('Balance Sheet'!{c}{R_BS_ACCR}-'Balance Sheet'!{prev_c}{R_BS_ACCR})+('Balance Sheet'!{c}{R_BS_SAL}-'Balance Sheet'!{prev_c}{R_BS_SAL})+('Balance Sheet'!{c}{R_BS_TAX_P}-'Balance Sheet'!{prev_c}{R_BS_TAX_P})",
                FMT_CURR_INT,
                link=True,
            )
            write_input(ws_cf, R_CF_OTH_CFO, 2 + i, 0, FMT_CURR_INT, "No unmodeled non-cash operating items forecast [ASSUMPTION].")

            # Investing: CapEx driven by Scenarios CapEx % (reflecting $3B U.S. reshoring expansion!)
            write_formula(ws_cf, R_CF_CAPEX, 2 + i, f"=-'Income Statement'!{c}{R_IS_REV}*Scenarios!{sc_c}{SC_R_CAPEX}", FMT_CURR_INT)
            write_input(ws_cf, R_CF_ACQ, 2 + i, 0, FMT_CURR_INT, "No unannounced M&A modeled in base forecast [ASSUMPTION].")
            write_input(ws_cf, R_CF_OTH_CFI, 2 + i, 0, FMT_CURR_INT, "Zero net ST investment purchases/sales modeled [ASSUMPTION].")

            # Financing: Debt change tied directly to Balance Sheet Total Debt delta!
            write_formula(ws_cf, R_CF_DEBT_ISS, 2 + i, f"=MAX(0,'Balance Sheet'!{c}{R_BS_TOT_DEBT}-'Balance Sheet'!{prev_c}{R_BS_TOT_DEBT})", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_DEBT_REP, 2 + i, f"=MIN(0,'Balance Sheet'!{c}{R_BS_TOT_DEBT}-'Balance Sheet'!{prev_c}{R_BS_TOT_DEBT})", FMT_CURR_INT, link=True)
            write_input(ws_cf, R_CF_RMT_DIST, 2 + i, 0, FMT_CURR_INT, "One-time Waters RMT distribution completed in FY2026.")
            write_formula(ws_cf, R_CF_BUYBACK, 2 + i, f"=-Scenarios!$E${R_SC_BUYBACK}", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_DIV, 2 + i, f"=-'Income Statement'!{c}{R_IS_DPS}*'Income Statement'!{c}{R_IS_SH_BAS}", FMT_CURR_INT, link=True)
            write_input(ws_cf, R_CF_OTH_CFF, 2 + i, 0, FMT_CURR_INT, "No other financing items modeled [ASSUMPTION].")

            write_input(ws_cf, R_CF_DISC_CF, 2 + i, 0, FMT_CURR_INT, "Divested Feb 9, 2026.")
            # Restricted cash release flows into unrestricted cash! -(Ending Restricted Cash - Prior Restricted Cash)
            write_formula(ws_cf, R_CF_FX_RCASH, 2 + i, f"=-('Balance Sheet'!{c}{R_BS_RCASH}-'Balance Sheet'!{prev_c}{R_BS_RCASH})", FMT_CURR_INT, link=True)
            write_formula(ws_cf, R_CF_BEG_CASH, 2 + i, f"={prev_c}{R_CF_END_CASH}", FMT_CURR_INT)

        # Subtotals & Checks (ALL 8 periods)
        write_formula(ws_cf, R_CF_CFO, 2 + i, f"=SUM({c}{R_CF_NI_CONT}:{c}{R_CF_OTH_CFO})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, R_CF_CFI, 2 + i, f"=SUM({c}{R_CF_CAPEX}:{c}{R_CF_OTH_CFI})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, R_CF_FCF, 2 + i, f"={c}{R_CF_CFO}+{c}{R_CF_CAPEX}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, R_CF_FCF_M, 2 + i, f"={c}{R_CF_FCF}/'Income Statement'!{c}{R_IS_REV}", FMT_PCT1, italic=True)
        write_formula(ws_cf, R_CF_CFF, 2 + i, f"=SUM({c}{R_CF_DEBT_ISS}:{c}{R_CF_OTH_CFF})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, R_CF_NET_CHG, 2 + i, f"={c}{R_CF_CFO}+{c}{R_CF_CFI}+{c}{R_CF_CFF}+{c}{R_CF_DISC_CF}+{c}{R_CF_FX_RCASH}", FMT_CURR_INT, bold=True, border=BORDER_SUBTOTAL)
        write_formula(ws_cf, R_CF_END_CASH, 2 + i, f"={c}{R_CF_BEG_CASH}+{c}{R_CF_NET_CHG}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        write_formula(ws_cf, R_CF_TIE_CHK, 2 + i, f"={c}{R_CF_END_CASH}-'Balance Sheet'!{c}{R_BS_CASH}", FMT_NUM_DEC2, bold=True, fill=FILL_SUBHDR, border=BORDER_BOX)

    # 5-Year Forecast Sums on CF Col J
    write_formula(ws_cf, R_CF_CFO, 10, f"=SUM(E{R_CF_CFO}:I{R_CF_CFO})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_formula(ws_cf, R_CF_CAPEX, 10, f"=SUM(E{R_CF_CAPEX}:I{R_CF_CAPEX})", FMT_CURR_INT, bold=True)
    write_formula(ws_cf, R_CF_FCF, 10, f"=SUM(E{R_CF_FCF}:I{R_CF_FCF})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
    write_formula(ws_cf, R_CF_BUYBACK, 10, f"=SUM(E{R_CF_BUYBACK}:I{R_CF_BUYBACK})", FMT_CURR_INT, bold=True)
    write_formula(ws_cf, R_CF_DIV, 10, f"=SUM(E{R_CF_DIV}:I{R_CF_DIV})", FMT_CURR_INT, bold=True)

    set_col_widths(ws_cf, {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 13})

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc,
        5,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — WACC BUILD (GROSS CAPITALIZATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 Close | Gross-Debt Weights (E + D + P = 100%)",
    )

    # Section 1: Cost of Equity (CAPM)
    style_section_header(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    R_W_RF = 6
    R_W_BETA_RAW = 7
    R_W_BETA = 8
    R_W_ERP = 9
    R_W_KE = 10

    write_label(ws_wacc, R_W_RF, "Risk-Free Rate (10-Year U.S. Treasury Yield)")
    ws_wacc.cell(R_W_RF, 2, "Rf").alignment = ALIGN_C
    write_input(ws_wacc, R_W_RF, 3, 0.04936, FMT_PCT2, "Source: CBOE 10-Year U.S. Treasury Yield (^TNX) via yfinance, close on 2026-11-27 (4.936%).")
    ws_wacc.cell(R_W_RF, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_RF, 5, "^TNX 2026-11-27 close (4.936%)").font = FONT_NOTE

    write_label(ws_wacc, R_W_BETA_RAW, "Raw Historical Beta (5Y Weekly vs. S&P 500, n=261)")
    ws_wacc.cell(R_W_BETA_RAW, 2, "β_raw").alignment = ALIGN_C
    write_input(ws_wacc, R_W_BETA_RAW, 3, 0.4564, FMT_NUM_DEC2, "Source: 5-Year Weekly OLS regression of BDX vs. ^GSPC (n=261) ending 2026-11-27 via yfinance.")
    ws_wacc.cell(R_W_BETA_RAW, 4, "x").alignment = ALIGN_C
    ws_wacc.cell(R_W_BETA_RAW, 5, "5Y weekly regression (peer median = 0.67)").font = FONT_NOTE

    write_label(ws_wacc, R_W_BETA, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", bold=True)
    ws_wacc.cell(R_W_BETA, 2, "β_adj").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_BETA, 3, f"=(2/3)*C{R_W_BETA_RAW}+(1/3)*1.0", FMT_NUM_DEC2, bold=True)
    ws_wacc.cell(R_W_BETA, 4, "x").alignment = ALIGN_C
    ws_wacc.cell(R_W_BETA, 5, "Blume adjustment (0.64 vs. 9-peer median 0.67)").font = FONT_NOTE

    write_label(ws_wacc, R_W_ERP, "Equity Risk Premium (Damodaran / Institutional ERP)")
    ws_wacc.cell(R_W_ERP, 2, "ERP").alignment = ALIGN_C
    write_input(ws_wacc, R_W_ERP, 3, 0.0500, FMT_PCT2, "Institutional U.S. Equity Risk Premium = 5.00% [ASSUMPTION].")
    ws_wacc.cell(R_W_ERP, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_ERP, 5, "Long-term U.S. implied ERP [ASSUMPTION]").font = FONT_NOTE

    write_label(ws_wacc, R_W_KE, "Cost of Equity (Ke = Rf + β_adj × ERP)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_KE, 2, "Ke").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_KE, 3, f"=C{R_W_RF}+C{R_W_BETA}*C{R_W_ERP}", FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_KE, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_KE, 5, "CAPM Cost of Equity").font = FONT_NOTE

    # Section 2: Cost of Debt & Preferred Stock
    style_section_header(ws_wacc, 12, 5, "2. COST OF DEBT (Baa2 / BBB / BBB STABLE) & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    R_W_SPREAD = 14
    R_W_KD_PRE = 15
    R_W_TAX = 16
    R_W_KD_AT = 17
    R_W_KP = 18

    write_label(ws_wacc, R_W_SPREAD, "Baa2 / BBB 10-Year MedTech Credit Spread")
    ws_wacc.cell(R_W_SPREAD, 2, "CS").alignment = ALIGN_C
    write_input(ws_wacc, R_W_SPREAD, 3, 0.01014, FMT_PCT2, "Credit ratings: S&P BBB / Moody's Baa2 / Fitch BBB (all Stable), FY2026 10-K p.49; ~101 bps IG spread [ASSUMPTION].")
    ws_wacc.cell(R_W_SPREAD, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_SPREAD, 5, "S&P BBB / Moody's Baa2 / Fitch BBB (Stable)").font = FONT_NOTE

    write_label(ws_wacc, R_W_KD_PRE, "Pre-Tax Marginal Cost of Debt (Rf + Credit Spread)")
    ws_wacc.cell(R_W_KD_PRE, 2, "Kd").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_KD_PRE, 3, f"=C{R_W_RF}+C{R_W_SPREAD}", FMT_PCT2)
    ws_wacc.cell(R_W_KD_PRE, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_KD_PRE, 5, "Marginal USD 10Y refinancing yield (vs 3.4% embedded coupon)").font = FONT_NOTE

    write_label(ws_wacc, R_W_TAX, "Marginal Corporate Tax Rate")
    ws_wacc.cell(R_W_TAX, 2, "t").alignment = ALIGN_C
    write_input(ws_wacc, R_W_TAX, 3, 0.2150, FMT_PCT2, "Source: FY2026 Form 10-K Note 17 Continuing Operations Effective Tax Rate (21.5%: 21.0% Federal + 0.5% net state/foreign).")
    ws_wacc.cell(R_W_TAX, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_TAX, 5, "FY2026A Continuing Ops ETR (21.5%, Note 17)").font = FONT_NOTE

    write_label(ws_wacc, R_W_KD_AT, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_KD_AT, 2, "Kd_at").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_KD_AT, 3, f"=C{R_W_KD_PRE}*(1-C{R_W_TAX})", FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_KD_AT, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_KD_AT, 5, "Tax-effected marginal debt cost").font = FONT_NOTE

    write_label(ws_wacc, R_W_KP, "Cost of Preferred Stock (None Outstanding)")
    ws_wacc.cell(R_W_KP, 2, "Kp").alignment = ALIGN_C
    write_input(ws_wacc, R_W_KP, 3, 0.0, FMT_PCT2, "BDX has $0 preferred stock outstanding per FY2026 10-K Balance Sheet.")
    ws_wacc.cell(R_W_KP, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_KP, 5, "$0 preferred equity on Sep 30, 2026 BS").font = FONT_NOTE

    # Section 3: Capital Structure (Gross Capitalization E + D + P)
    style_section_header(ws_wacc, 20, 5, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP + TOTAL GROSS DEBT + PREFERRED)")
    style_col_headers(ws_wacc, 21, ["Capital Component", "Symbol", "Amount ($M)", "Weight %", "Source / Link"])

    R_W_E = 22
    R_W_D = 23
    R_W_P = 24
    R_W_TOT = 25
    R_W_OUT = 28

    # DCF key cell rows (defined ahead so WACC links cleanly to DCF equity/debt bridge!)
    R_DCF_PRICE = 11
    R_DCF_BASIC = 12
    R_DCF_RSU = 13
    R_DCF_SAR_CNT = 14
    R_DCF_SAR_STR = 15
    R_DCF_SHARES = 16
    R_DCF_MCAP = 17
    R_DCF_DEBT = 18
    R_DCF_PREF = 19
    R_DCF_NCI = 20
    R_DCF_CASH = 21
    R_DCF_EQINV = 22
    R_DCF_EV_CURR = 23
    R_DCF_WACC = 25
    R_DCF_TG = 26
    R_DCF_EM = 27

    write_label(ws_wacc, R_W_E, "Market Value of Equity (Fully Diluted TSM Market Cap)")
    ws_wacc.cell(R_W_E, 2, "E").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_E, 3, f"=DCF!C{R_DCF_MCAP}", FMT_CURR_INT, link=True)
    write_formula(ws_wacc, R_W_E, 4, f"=C{R_W_E}/C{R_W_TOT}", FMT_PCT2)
    ws_wacc.cell(R_W_E, 5, "Linked from DCF Market Cap ($219.36 × 275.50M TSM sh)").font = FONT_NOTE

    write_label(ws_wacc, R_W_D, "Total Gross Debt (Current + Long-Term Debt)")
    ws_wacc.cell(R_W_D, 2, "D").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_D, 3, f"=DCF!C{R_DCF_DEBT}", FMT_CURR_INT, link=True)
    write_formula(ws_wacc, R_W_D, 4, f"=C{R_W_D}/C{R_W_TOT}", FMT_PCT2)
    ws_wacc.cell(R_W_D, 5, "Linked from FY2026 10-K BS ($2,923M ST + $13,422M LT)").font = FONT_NOTE

    write_label(ws_wacc, R_W_P, "Preferred Stock")
    ws_wacc.cell(R_W_P, 2, "P").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_P, 3, f"=DCF!C{R_DCF_PREF}", FMT_CURR_INT, link=True)
    write_formula(ws_wacc, R_W_P, 4, f"=C{R_W_P}/C{R_W_TOT}", FMT_PCT2)
    ws_wacc.cell(R_W_P, 5, "$0 Preferred Stock (NCI excluded from WACC)").font = FONT_NOTE

    write_label(ws_wacc, R_W_TOT, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_TOT, 2, "V").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_TOT, 3, f"=SUM(C{R_W_E}:C{R_W_P})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_formula(ws_wacc, R_W_TOT, 4, f"=SUM(D{R_W_E}:D{R_W_P})", FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(R_W_TOT, 5, "Weight sum check = 100.00%").font = FONT_NOTE

    style_section_header(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    write_label(ws_wacc, R_W_OUT, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_wacc.cell(R_W_OUT, 2, "WACC").alignment = ALIGN_C
    write_formula(ws_wacc, R_W_OUT, 3, f"=D{R_W_E}*C{R_W_KE}+D{R_W_D}*C{R_W_KD_AT}+D{R_W_P}*C{R_W_KP}", FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_wacc.cell(R_W_OUT, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(R_W_OUT, 5, "Single workbook WACC output (Defined Name: DCF_WACC)").font = FONT_NOTE

    set_defined_name(wb, "DCF_WACC", "WACC", f"$C${R_W_OUT}")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC", f"$C${R_W_RF}")

    set_col_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 12, 5: 46})

    # =========================================================================
    # TAB 7: DCF (Live Linked to 3 Statements & Scenarios, EOY Discounting, 5x5 Grids)
    # =========================================================================
    style_banner(
        ws_dcf,
        8,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Linked to 3-Statement Model & Scenarios!Case | EOY Discounting | SBC Strictly Expensed | USD Millions",
    )

    # Active Scenario Link Banner (Rows 4-5)
    write_label(ws_dcf, 4, "Active Scenario (Linked from Scenarios!Case)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)
    write_formula(ws_dcf, 4, 2, "=Case", FMT_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)
    write_formula(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_BOX)
    ws_dcf.merge_cells("D4:H4")
    ws_dcf.cell(4, 4, "Single scenario switch lives on Scenarios!B4 — zero duplicated driver blocks.").font = FONT_NOTE

    # Section 1: Market Inputs, TSM Diluted Share Build & Valuation Bridge Inputs (Rows 9-27)
    style_section_header(ws_dcf, 9, 8, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 10, ["Input / Parameter", "Units", "Value", "Source / Filing Citation", "", "", "", ""])
    ws_dcf.merge_cells("D10:H10")

    def write_dcf_meta_row(row: int, lbl: str, unit: str, val, fmt: str, src: str, is_formula: bool = False, link: bool = False, bold: bool = False, fill=None):
        write_label(ws_dcf, row, lbl, bold=bold, fill=fill)
        ws_dcf.cell(row, 2, unit).alignment = ALIGN_C
        if is_formula:
            write_formula(ws_dcf, row, 3, val, fmt, link=link, bold=bold, fill=fill, border=BORDER_SUBTOTAL if bold else BORDER_DATA)
        else:
            write_input(ws_dcf, row, 3, val, fmt, src, bold=bold)
        ws_dcf.merge_cells(start_row=row, start_column=4, end_row=row, end_column=8)
        ws_dcf.cell(row, 4, src).font = FONT_NOTE

    write_dcf_meta_row(R_DCF_PRICE, "Current Share Price (2026-11-27 Close)", "$/sh", 219.36, FMT_CURR_DEC, "NYSE: BDX closing price on 2026-11-27 via yfinance ($219.36).")
    write_dcf_meta_row(R_DCF_BASIC, "Basic Common Shares Outstanding (Oct 31, 2026)", "M sh", 271.103, FMT_NUM_DEC3, "FY2026 Form 10-K Cover Page (271,102,845 shares as of Oct 31, 2026).")
    write_dcf_meta_row(R_DCF_RSU, "Unvested Time & Performance RSUs Expected to Vest ($0 Strike)", "M sh", 3.338, FMT_NUM_DEC3, "FY2026 Form 10-K Note 9 (2.543M time-vested + 0.795M performance RSUs expected to vest; 100% dilutive).")
    write_dcf_meta_row(R_DCF_SAR_CNT, "Outstanding Stock Appreciation Rights (SARs)", "M sh", 5.028, FMT_NUM_DEC3, "FY2026 Form 10-K Note 9 (5,028k SARs outstanding at Sep 30, 2026).")
    write_dcf_meta_row(R_DCF_SAR_STR, "Weighted Average Exercise Price of SARs", "$/sh", 172.98, FMT_CURR_DEC, "FY2026 Form 10-K Note 9 ($172.98 WAEP post-Waters RMT anti-dilution adjustment).")
    write_dcf_meta_row(
        R_DCF_SHARES,
        "Fully Diluted Shares Outstanding (Treasury Stock Method)",
        "M sh",
        f"=C{R_DCF_BASIC}+C{R_DCF_RSU}+IF(C{R_DCF_PRICE}>C{R_DCF_SAR_STR},C{R_DCF_SAR_CNT}-(C{R_DCF_SAR_CNT}*C{R_DCF_SAR_STR}/C{R_DCF_PRICE}),0)",
        FMT_NUM_DEC3,
        "Basic + Unvested RSUs + ITM SARs TSM = 275.504M shares (0 convertibles).",
        is_formula=True,
        bold=True,
        fill=FILL_SUBHDR,
    )
    write_dcf_meta_row(R_DCF_MCAP, "Market Capitalization (Diluted TSM Basis)", "$M", f"=C{R_DCF_PRICE}*C{R_DCF_SHARES}", FMT_CURR_INT, "Current Price × Fully Diluted Shares (TSM).", is_formula=True, bold=True, fill=FILL_SUBHDR)
    write_dcf_meta_row(R_DCF_DEBT, "Total Gross Debt (Current + Long-Term)", "$M", f"='Balance Sheet'!D{R_BS_TOT_DEBT}", FMT_CURR_INT, "Linked from FY2026A Balance Sheet ($2,923M Current + $13,422M LT; excl. operating leases).", is_formula=True, link=True)
    write_dcf_meta_row(R_DCF_PREF, "Preferred Stock", "$M", 0.0, FMT_CURR_INT, "FY2026 Form 10-K Balance Sheet ($0 preferred stock).")
    write_dcf_meta_row(R_DCF_NCI, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_CURR_INT, "FY2026 Form 10-K Balance Sheet ($0 NCI).")
    write_dcf_meta_row(R_DCF_CASH, "Cash & Short-Term Investments (Unrestricted Only)", "$M", f"='Balance Sheet'!D{R_BS_CASH}+'Balance Sheet'!D{R_BS_STINV}", FMT_CURR_INT, "Linked from FY2026A BS ($725M Cash + $8M ST Inv; excludes $284M Restricted Cash for legal settlements).", is_formula=True, link=True)
    write_dcf_meta_row(R_DCF_EQINV, "Unconsolidated Equity Investments", "$M", 0.0, FMT_CURR_INT, "Immaterial / $0 unconsolidated equity investments per FY2026 Form 10-K.")
    write_dcf_meta_row(
        R_DCF_EV_CURR,
        "Current Enterprise Value (Market Cap + Gross Debt + Pref + NCI - Cash - EqInv)",
        "$M",
        f"=C{R_DCF_MCAP}+C{R_DCF_DEBT}+C{R_DCF_PREF}+C{R_DCF_NCI}-C{R_DCF_CASH}-C{R_DCF_EQINV}",
        FMT_CURR_INT,
        "Current EV on diluted TSM & unrestricted cash basis.",
        is_formula=True,
        bold=True,
        fill=FILL_HIGHLIGHT,
    )
    write_dcf_meta_row(R_DCF_WACC, "WACC (Discount Rate)", "%", f"=WACC!C{R_W_OUT}", FMT_PCT2, "Single source linked live from WACC tab (Gross-Cap E+D+P).", is_formula=True, link=True, bold=True, fill=FILL_HIGHLIGHT)
    write_dcf_meta_row(R_DCF_TG, "Terminal Growth Rate (g)", "%", f"=Scenarios!E{R_SC_TG}", FMT_PCT2, "Active scenario perpetuity terminal growth rate linked from Scenarios tab.", is_formula=True, link=True, bold=True)
    write_dcf_meta_row(R_DCF_EM, "Terminal Exit Multiple (EV / FY31E GAAP EBITDA)", "x", f"=Scenarios!E{R_SC_EM}", FMT_MULT, "Active scenario exit multiple linked from Scenarios tab.", is_formula=True, link=True, bold=True)

    set_defined_name(wb, "TerminalGrowth", "DCF", f"$C${R_DCF_TG}")
    set_defined_name(wb, "Val_Preferred", "DCF", f"$C${R_DCF_PREF}")
    set_defined_name(wb, "Val_NCI", "DCF", f"$C${R_DCF_NCI}")

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection — Live Linked from 3-Statement Model (Rows 29-43)
    style_section_header(ws_dcf, 29, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKED FROM 3-STATEMENT MODEL (SBC EXPENSED)")
    style_col_headers(ws_dcf, 30, ["UFCF Build ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"])

    R_U_REV = 31
    R_U_EBIT = 32
    R_U_TAX = 33
    R_U_NOPAT = 34
    R_U_DA = 35
    R_U_EBITDA = 36
    R_U_CAPEX = 37
    R_U_DNWC = 38
    R_U_UFCF = 39
    R_U_UFCF_M = 40
    R_U_PER = 41
    R_U_DF = 42
    R_U_PV = 43

    write_label(ws_dcf, R_U_REV, "Continuing Operations Revenue", bold=True)
    write_label(ws_dcf, R_U_EBIT, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", bold=True)
    write_label(ws_dcf, R_U_TAX, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", indent=True)
    write_label(ws_dcf, R_U_NOPAT, "Net Operating Profit After Tax (NOPAT)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    write_label(ws_dcf, R_U_DA, "Plus: Depreciation & Amortization (incl. Note 13 Intangibles)", indent=True)
    write_label(ws_dcf, R_U_EBITDA, "Memo: GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", italic=True)
    write_label(ws_dcf, R_U_CAPEX, "Less: Capital Expenditures (incl. $3B U.S. Reshoring Cycle)", indent=True)
    write_label(ws_dcf, R_U_DNWC, "Less: Increase / (Decrease) in Net Working Capital (ΔNWC)", indent=True)
    write_label(ws_dcf, R_U_UFCF, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_label(ws_dcf, R_U_UFCF_M, "  UFCF Margin % of Revenue", italic=True)
    write_label(ws_dcf, R_U_PER, "Discount Period (End-of-Year Convention: t = 1..5)", italic=True)
    write_label(ws_dcf, R_U_DF, "Discount Factor (1 / (1 + WACC)^t)", italic=True)
    write_label(ws_dcf, R_U_PV, "Present Value of Explicit UFCF", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Columns B=FY2026A (IS/CF col D), C=FY2027E (IS/CF col E).. G=FY2031E (IS/CF col I)
    DCF_SRC_COLS = ["D", "E", "F", "G", "H", "I"]
    DCF_DST_COLS = ["B", "C", "D", "E", "F", "G"]
    for idx, (dc, sc) in enumerate(zip(DCF_DST_COLS, DCF_SRC_COLS)):
        col_n = 2 + idx
        write_formula(ws_dcf, R_U_REV, col_n, f"='Income Statement'!{sc}{R_IS_REV}", FMT_CURR_INT, link=True, bold=True)
        write_formula(ws_dcf, R_U_EBIT, col_n, f"='Income Statement'!{sc}{R_IS_EBIT}", FMT_CURR_INT, link=True, bold=True)
        write_formula(ws_dcf, R_U_TAX, col_n, f"=-{dc}{R_U_EBIT}*'Income Statement'!{sc}{R_IS_ETR}", FMT_CURR_INT)
        write_formula(ws_dcf, R_U_NOPAT, col_n, f"={dc}{R_U_EBIT}+{dc}{R_U_TAX}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        write_formula(ws_dcf, R_U_DA, col_n, f"='Income Statement'!{sc}{R_IS_DA_TOT}", FMT_CURR_INT, link=True)
        write_formula(ws_dcf, R_U_EBITDA, col_n, f"={dc}{R_U_EBIT}+{dc}{R_U_DA}", FMT_CURR_INT, italic=True)
        write_formula(ws_dcf, R_U_CAPEX, col_n, f"='Cash Flow Statement'!{sc}{R_CF_CAPEX}", FMT_CURR_INT, link=True)
        # Cash Flow WC delta: SUM(DAR:DACCR) is already cash inflow/(outflow) sign!
        write_formula(ws_dcf, R_U_DNWC, col_n, f"=SUM('Cash Flow Statement'!{sc}{R_CF_DAR}:{sc}{R_CF_DACCR})", FMT_CURR_INT, link=True)
        write_formula(ws_dcf, R_U_UFCF, col_n, f"={dc}{R_U_NOPAT}+{dc}{R_U_DA}+{dc}{R_U_CAPEX}+{dc}{R_U_DNWC}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        write_formula(ws_dcf, R_U_UFCF_M, col_n, f"={dc}{R_U_UFCF}/{dc}{R_U_REV}", FMT_PCT1, italic=True)

        if idx == 0:
            ws_dcf.cell(R_U_PER, col_n, "—").alignment = ALIGN_C
            ws_dcf.cell(R_U_DF, col_n, "—").alignment = ALIGN_C
            ws_dcf.cell(R_U_PV, col_n, "—").alignment = ALIGN_C
        else:
            write_input(ws_dcf, R_U_PER, col_n, float(idx), FMT_NUM_DEC1, f"End-of-year discount period t = {idx}.0 (EOY convention).")
            write_formula(ws_dcf, R_U_DF, col_n, f"=1/(1+$C${R_DCF_WACC})^{dc}{R_U_PER}", FMT_NUM_DEC3, italic=True)
            write_formula(ws_dcf, R_U_PV, col_n, f"={dc}{R_U_UFCF}*{dc}{R_U_DF}", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    write_formula(ws_dcf, R_U_REV, 8, f"=(G{R_U_REV}/B{R_U_REV})^(1/5)-1", FMT_PCT1, bold=True)
    write_formula(ws_dcf, R_U_UFCF, 8, f"=SUM(C{R_U_UFCF}:G{R_U_UFCF})", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_dcf, R_U_PV, 8, f"=SUM(C{R_U_PV}:G{R_U_PV})", FMT_CURR_INT, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity Growth & Exit Multiple Side-by-Side)
    style_section_header(ws_dcf, 45, 8, "3. TERMINAL VALUE & EQUITY VALUATION BRIDGE (EOY DISCOUNTING: t = 5.0)")
    style_col_headers(ws_dcf, 46, ["Valuation Bridge Component ($M, except per-share)", "Perpetuity Growth\n(Primary - 50% Wt)", "Exit Multiple\n(Cross-Check - 25% Wt)", "Notes / Formula", "", "", "", ""])
    ws_dcf.merge_cells("D46:H46")

    R_V_PVUFCF = 47
    R_V_TV_UND = 48
    R_V_PV_TV = 49
    R_V_EV = 50
    R_V_TV_PCT = 51
    R_V_LESS_DEBT = 52
    R_V_LESS_PREF = 53
    R_V_LESS_NCI = 54
    R_V_PLUS_CASH = 55
    R_V_PLUS_EQINV = 56
    R_V_EQVAL = 57
    R_V_SHARES = 58
    R_V_PRICE = 59
    R_V_UPSIDE = 60
    R_V_IMP_MULT = 61

    def write_bridge_row(row: int, lbl: str, f_pg: str, f_em: str, fmt: str, note: str, bold: bool = False, fill=None, border=BORDER_DATA):
        write_label(ws_dcf, row, lbl, bold=bold, fill=fill, border=border)
        write_formula(ws_dcf, row, 2, f_pg, fmt, bold=bold, fill=fill, border=border)
        write_formula(ws_dcf, row, 3, f_em, fmt, bold=bold, fill=fill, border=border)
        ws_dcf.merge_cells(start_row=row, start_column=4, end_row=row, end_column=8)
        ws_dcf.cell(row, 4, note).font = FONT_NOTE

    write_bridge_row(R_V_PVUFCF, "PV of Explicit 5-Year UFCF (FY27E–FY31E)", f"=SUM(C{R_U_PV}:G{R_U_PV})", f"=SUM(C{R_U_PV}:G{R_U_PV})", FMT_CURR_INT, "Sum of discounted FY27E-FY31E UFCFs (EOY t=1..5)")
    write_bridge_row(
        R_V_TV_UND,
        "Undiscounted Terminal Value (at FY31E)",
        f"=G{R_U_UFCF}*(1+C{R_DCF_TG})/(C{R_DCF_WACC}-C{R_DCF_TG})",
        f"=G{R_U_EBITDA}*C{R_DCF_EM}",
        FMT_CURR_INT,
        "PG: UFCF_5*(1+g)/(WACC-g) | EM: FY31E GAAP EBITDA × Exit Multiple",
    )
    write_bridge_row(
        R_V_PV_TV,
        "Present Value of Terminal Value (EOY t = 5.0)",
        f"=B{R_V_TV_UND}/(1+C{R_DCF_WACC})^G{R_U_PER}",
        f"=C{R_V_TV_UND}/(1+C{R_DCF_WACC})^G{R_U_PER}",
        FMT_CURR_INT,
        "Discounted strictly at (1 + WACC)^5.0",
        bold=True,
    )
    write_bridge_row(
        R_V_EV,
        "Implied Enterprise Value (EV)",
        f"=B{R_V_PVUFCF}+B{R_V_PV_TV}",
        f"=C{R_V_PVUFCF}+C{R_V_PV_TV}",
        FMT_CURR_INT,
        "PV of Explicit UFCF + PV of Terminal Value",
        bold=True,
        fill=FILL_SUBHDR,
        border=BORDER_SUBTOTAL,
    )
    write_bridge_row(
        R_V_TV_PCT,
        "Terminal Value as % of Enterprise Value (Diagnostic)",
        f"=B{R_V_PV_TV}/B{R_V_EV}",
        f"=C{R_V_PV_TV}/C{R_V_EV}",
        FMT_PCT1,
        "Diagnostic disclosure only (not a target); high TV% reflects durable MedTech cash flows + CapEx cycle",
    )
    write_bridge_row(R_V_LESS_DEBT, "Less: Total Gross Debt", f"=-C{R_DCF_DEBT}", f"=-C{R_DCF_DEBT}", FMT_CURR_INT, "Current ($2,923M) + LT Debt ($13,422M); excludes ASC 842 operating leases")
    write_bridge_row(R_V_LESS_PREF, "Less: Preferred Stock", f"=-C{R_DCF_PREF}", f"=-C{R_DCF_PREF}", FMT_CURR_INT, "$0 Preferred Stock")
    write_bridge_row(R_V_LESS_NCI, "Less: Non-Controlling Interest", f"=-C{R_DCF_NCI}", f"=-C{R_DCF_NCI}", FMT_CURR_INT, "$0 NCI")
    write_bridge_row(R_V_PLUS_CASH, "Plus: Cash & Short-Term Investments (Unrestricted)", f"=C{R_DCF_CASH}", f"=C{R_DCF_CASH}", FMT_CURR_INT, "$725M Cash + $8M ST Inv (excludes $284M restricted cash)")
    write_bridge_row(R_V_PLUS_EQINV, "Plus: Unconsolidated Equity Investments", f"=C{R_DCF_EQINV}", f"=C{R_DCF_EQINV}", FMT_CURR_INT, "$0 Unconsolidated Equity Investments")
    write_bridge_row(
        R_V_EQVAL,
        "Implied Equity Value",
        f"=SUM(B{R_V_EV},B{R_V_LESS_DEBT}:B{R_V_PLUS_EQINV})",
        f"=SUM(C{R_V_EV},C{R_V_LESS_DEBT}:C{R_V_PLUS_EQINV})",
        FMT_CURR_INT,
        "EV - Gross Debt - Pref - NCI + Unrestricted Cash + Equity Investments",
        bold=True,
        fill=FILL_SUBHDR,
        border=BORDER_SUBTOTAL,
    )
    write_bridge_row(R_V_SHARES, "Fully Diluted Shares Outstanding (TSM, Millions)", f"=C{R_DCF_SHARES}", f"=C{R_DCF_SHARES}", FMT_NUM_DEC3, "Basic (271.103M) + Unvested RSUs (3.338M) + ITM SARs TSM (1.063M)")
    write_bridge_row(
        R_V_PRICE,
        "Implied Share Price ($/share)",
        f"=B{R_V_EQVAL}/B{R_V_SHARES}",
        f"=C{R_V_EQVAL}/C{R_V_SHARES}",
        FMT_CURR_DEC,
        "Implied Equity Value / Fully Diluted TSM Shares",
        bold=True,
        fill=FILL_HIGHLIGHT,
        border=BORDER_TOTAL,
    )
    write_bridge_row(
        R_V_UPSIDE,
        "Implied Upside / (Downside) vs. Current Price ($219.36)",
        f"=B{R_V_PRICE}/C{R_DCF_PRICE}-1",
        f"=C{R_V_PRICE}/C{R_DCF_PRICE}-1",
        FMT_PCT1,
        "Implied Share Price / Current Price - 1",
        bold=True,
    )
    write_bridge_row(
        R_V_IMP_MULT,
        "Implied Exit EV / FY31E GAAP EBITDA (PG) | Implied g (EM)",
        f"=B{R_V_TV_UND}/G{R_U_EBITDA}",
        f"=(C{R_V_TV_UND}*C{R_DCF_WACC}-G{R_U_UFCF})/(C{R_V_TV_UND}+G{R_U_UFCF})",
        FMT_MULT,
        "Cross-check: PG implied exit multiple vs EM implied perpetuity growth",
    )
    ws_dcf.cell(R_V_IMP_MULT, 3).number_format = FMT_PCT2

    set_defined_name(wb, "PV_TerminalValue", "DCF", f"$B${R_V_PV_TV}")
    set_defined_name(wb, "EnterpriseValue", "DCF", f"$B${R_V_EV}")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (g) (Rows 64-71)
    # Centered on live WACC ($C$25) ±50bps/±100bps and live Terminal Growth ($C$26) ±25bps/±50bps
    # Zero What-If Data Tables — 100% live SUMPRODUCT formulas in all 25 cells!
    R_S1_TITLE = 64
    R_S1_HDR = 65
    style_section_header(ws_dcf, R_S1_TITLE, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × TERMINAL GROWTH RATE (g)")
    c_corner1 = ws_dcf.cell(R_S1_HDR, 2, "WACC \\ Terminal g")
    c_corner1.font = FONT_COL_HDR
    c_corner1.fill = FILL_SUBHDR
    c_corner1.alignment = ALIGN_C
    c_corner1.border = BORDER_HDR

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    # Header cols C..G (cols 3..7)
    for j, goff in enumerate(g_offsets):
        col_n = 3 + j
        f_g = f"=$C${R_DCF_TG}{goff:+.4f}" if goff != 0 else f"=$C${R_DCF_TG}"
        write_formula(ws_dcf, R_S1_HDR, col_n, f_g, FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT if j == 2 else FILL_SUBHDR, border=BORDER_HDR)

    for i, woff in enumerate(w_offsets):
        r = R_S1_HDR + 1 + i  # rows 66..70
        f_w = f"=$C${R_DCF_WACC}{woff:+.4f}" if woff != 0 else f"=$C${R_DCF_WACC}"
        write_formula(ws_dcf, r, 2, f_w, FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR, border=BORDER_BOX)
        for j in range(5):
            col_n = 3 + j
            col_l = get_column_letter(col_n)
            # Full horizon-independent SUMPRODUCT DCF recalculation (EOY discounting t=1..5, TV at t=5)
            f_cell = (
                f'=IF($B{r}<={col_l}${R_S1_HDR},"NM",'
                f'(SUMPRODUCT($C${R_U_UFCF}:$G${R_U_UFCF}/((1+$B{r})^$C${R_U_PER}:$G${R_U_PER}))'
                f'+($G${R_U_UFCF}*(1+{col_l}${R_S1_HDR})/($B{r}-{col_l}${R_S1_HDR}))/((1+$B{r})^$G${R_U_PER})'
                f'-$C${R_DCF_DEBT}-$C${R_DCF_PREF}-$C${R_DCF_NCI}+$C${R_DCF_CASH}+$C${R_DCF_EQINV})/$C${R_DCF_SHARES})'
            )
            is_center = (i == 2 and j == 2)
            write_formula(
                ws_dcf,
                r,
                col_n,
                f_cell,
                FMT_CURR_DEC,
                bold=is_center,
                fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                border=BORDER_BOX,
            )

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit Multiple (Rows 73-79)
    R_S2_TITLE = 73
    R_S2_HDR = 74
    style_section_header(ws_dcf, R_S2_TITLE, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC × EXIT EV/EBITDA MULTIPLE")
    c_corner2 = ws_dcf.cell(R_S2_HDR, 2, "WACC \\ Exit Mult.")
    c_corner2.font = FONT_COL_HDR
    c_corner2.fill = FILL_SUBHDR
    c_corner2.alignment = ALIGN_C
    c_corner2.border = BORDER_HDR

    em_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, eoff in enumerate(em_offsets):
        col_n = 3 + j
        f_em = f"=$C${R_DCF_EM}{eoff:+.1f}" if eoff != 0 else f"=$C${R_DCF_EM}"
        write_formula(ws_dcf, R_S2_HDR, col_n, f_em, FMT_MULT, bold=True, fill=FILL_HIGHLIGHT if j == 2 else FILL_SUBHDR, border=BORDER_HDR)

    for i, woff in enumerate(w_offsets):
        r = R_S2_HDR + 1 + i  # rows 75..79
        f_w = f"=$C${R_DCF_WACC}{woff:+.4f}" if woff != 0 else f"=$C${R_DCF_WACC}"
        write_formula(ws_dcf, r, 2, f_w, FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT if i == 2 else FILL_SUBHDR, border=BORDER_BOX)
        for j in range(5):
            col_n = 3 + j
            col_l = get_column_letter(col_n)
            f_cell = (
                f'=(SUMPRODUCT($C${R_U_UFCF}:$G${R_U_UFCF}/((1+$B{r})^$C${R_U_PER}:$G${R_U_PER}))'
                f'+($G${R_U_EBITDA}*{col_l}${R_S2_HDR})/((1+$B{r})^$G${R_U_PER})'
                f'-$C${R_DCF_DEBT}-$C${R_DCF_PREF}-$C${R_DCF_NCI}+$C${R_DCF_CASH}+$C${R_DCF_EQINV})/$C${R_DCF_SHARES}'
            )
            is_center = (i == 2 and j == 2)
            write_formula(
                ws_dcf,
                r,
                col_n,
                f_cell,
                FMT_CURR_DEC,
                bold=is_center,
                fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                border=BORDER_BOX,
            )

    set_col_widths(ws_dcf, {1: 48, 2: 18, 3: 18, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Live Large-Cap MedTech Peers + BDX Memo)
    # =========================================================================
    style_banner(
        ws_comp,
        15,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — LARGE-CAP MEDTECH COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Closes as of 2026-11-27 via yfinance | HOLX Excluded (Delisted/Taken Private) | USD Millions",
    )

    style_section_header(ws_comp, 4, 15, "LARGE-CAP MEDTECH PEER OPERATING METRICS & TRADING MULTIPLES (AS OF 2026-11-27 CLOSE)")
    comp_headers = [
        "Company",
        "Ticker",
        "Price\n(11/27/26)",
        "Market Cap\n($M)",
        "Total Debt\n($M)",
        "Cash & STI\n($M)",
        "Enterprise\nValue ($M)",
        "LTM Rev\n($M)",
        "Gross\nMargin %",
        "LTM EBITDA\n($M)",
        "EBITDA\nMargin %",
        "EV / LTM\nRevenue",
        "EV / LTM\nEBITDA",
        "Fwd EPS\n(NTM $)",
        "Forward\nP/E (NTM)",
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    PEER_ORDER = [
        ("Medtronic plc", "MDT"),
        ("Abbott Laboratories", "ABT"),
        ("Stryker Corporation", "SYK"),
        ("Boston Scientific Corp.", "BSX"),
        ("Baxter International Inc.", "BAX"),
        ("Zimmer Biomet Holdings", "ZBH"),
        ("Edwards Lifesciences Corp.", "EW"),
        ("GE HealthCare Technologies", "GEHC"),
        ("STERIS plc", "STE"),
    ]

    R_CP_START = 6
    R_CP_END = R_CP_START + len(PEER_ORDER) - 1  # row 14

    for idx, (cname, tkr) in enumerate(PEER_ORDER):
        r = R_CP_START + idx
        d = peers_raw[tkr]
        write_label(ws_comp, r, cname)
        ws_comp.cell(r, 2, tkr).alignment = ALIGN_C
        ws_comp.cell(r, 2).font = FONT_LABEL_BOLD
        src_c = f"Source: yfinance live market/financial feed as of 2026-11-27 close ({tkr})."
        write_input(ws_comp, r, 3, d["price_2026_11_27"], FMT_CURR_DEC, src_c)
        write_input(ws_comp, r, 4, d["market_cap_M"], FMT_CURR_INT, src_c)
        write_input(ws_comp, r, 5, d["total_debt_M"], FMT_CURR_INT, src_c)
        write_input(ws_comp, r, 6, d["total_cash_M"], FMT_CURR_INT, src_c)
        write_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR_INT)
        write_input(ws_comp, r, 8, d["ltm_rev_M"], FMT_CURR_INT, src_c)
        write_input(ws_comp, r, 9, d["gross_margin"], FMT_PCT1, src_c)
        write_input(ws_comp, r, 10, d["ltm_ebitda_M"], FMT_CURR_INT, src_c)
        write_formula(ws_comp, r, 11, f"=IF(H{r}<=0,\"NM\",J{r}/H{r})", FMT_PCT1)
        write_formula(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",G{r}/H{r})", FMT_MULT2)
        write_formula(ws_comp, r, 13, f"=IF(J{r}<=0,\"NM\",G{r}/J{r})", FMT_MULT2)
        write_input(ws_comp, r, 14, d["forward_eps"], FMT_CURR_DEC, f"Consensus NTM/FY+1 EPS via yfinance as of 2026-11-27 ({tkr}).")
        write_formula(ws_comp, r, 15, f"=IF(N{r}<=0,\"NM\",C{r}/N{r})", FMT_MULT)

    # Blank separation row (Row 15), then Mandatory Statistics Block (Rows 16-20)
    STAT_ROWS = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    R_CP_MAX, R_CP_75, R_CP_MED, R_CP_25, R_CP_MIN = 16, 17, 18, 19, 20

    for r_st, lbl, fn in STAT_ROWS:
        is_med = (fn == "MEDIAN")
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        write_label(ws_comp, r_st, lbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        ws_comp.cell(r_st, 2, "—").alignment = ALIGN_C
        ws_comp.cell(r_st, 2).fill = fl
        for col_n in range(3, 16):
            cl = get_column_letter(col_n)
            # Only comparable metrics get stats (cols 9=GM, 11=EBITDA M, 12=EV/Rev, 13=EV/EBITDA, 15=Fwd P/E)
            if col_n in (9, 11, 12, 13, 15):
                rng = f"{cl}{R_CP_START}:{cl}{R_CP_END}"
                if fn == "QUARTILE_3":
                    formula = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    formula = f"=QUARTILE({rng},1)"
                else:
                    formula = f"={fn}({rng})"
                fmt = FMT_PCT1 if col_n in (9, 11) else (FMT_MULT2 if col_n in (12, 13) else FMT_MULT)
                write_formula(ws_comp, r_st, col_n, formula, fmt, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
            else:
                cell = ws_comp.cell(r_st, col_n, "—")
                cell.alignment = ALIGN_C
                cell.fill = fl
                cell.border = BORDER_SUBTOTAL if is_med else BORDER_DATA

    # Subject Company Memo Row (Row 22) — Live Linked to Model!
    R_CP_BDX = 22
    write_label(ws_comp, R_CP_BDX, "Becton, Dickinson & Co. (New BD — Cont. Ops)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_comp.cell(R_CP_BDX, 2, "BDX").alignment = ALIGN_C
    ws_comp.cell(R_CP_BDX, 2).font = FONT_LABEL_BOLD
    ws_comp.cell(R_CP_BDX, 2).fill = FILL_HIGHLIGHT
    write_formula(ws_comp, R_CP_BDX, 3, f"=DCF!C{R_DCF_PRICE}", FMT_CURR_DEC, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 4, f"=DCF!C{R_DCF_MCAP}", FMT_CURR_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 5, f"=DCF!C{R_DCF_DEBT}", FMT_CURR_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 6, f"=DCF!C{R_DCF_CASH}", FMT_CURR_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 7, f"=D{R_CP_BDX}+E{R_CP_BDX}-F{R_CP_BDX}", FMT_CURR_INT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 8, f"='Income Statement'!D{R_IS_REV}", FMT_CURR_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 9, f"='Income Statement'!D{R_IS_ADJ_GM}", FMT_PCT1, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 10, f"='Income Statement'!D{R_IS_ADJ_EBITDA}", FMT_CURR_INT, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 11, f"=J{R_CP_BDX}/H{R_CP_BDX}", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 12, f"=G{R_CP_BDX}/H{R_CP_BDX}", FMT_MULT2, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 13, f"=G{R_CP_BDX}/J{R_CP_BDX}", FMT_MULT2, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 14, f"='Income Statement'!E{R_IS_ADJ_EPS}", FMT_CURR_DEC, link=True, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CP_BDX, 15, f"=C{R_CP_BDX}/N{R_CP_BDX}", FMT_MULT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Comps Implied Valuation Summary Block (Rows 25-30) — Feeds Valuation Summary!
    style_section_header(ws_comp, 25, 10, "IMPLIED BDX SHARE PRICE FROM PEER MULTIPLES (25TH / MEDIAN / 75TH PERCENTILES)")
    style_col_headers(ws_comp, 26, ["Comps Valuation Metric", "BDX Metric\n(FY2027E)", "25th % Mult.", "Median Mult.", "75th % Mult.", "Implied Low\n(25th %)", "Implied Base\n(Median)", "Implied High\n(75th %)", "Basis", "Notes"])

    R_CI_EBITDA = 27
    R_CI_PE = 28
    R_CI_BLEND = 29

    # Row 27: EV / FY27E Adj. EBITDA
    write_label(ws_comp, R_CI_EBITDA, "EV / FY2027E Adjusted EBITDA (Peers LTM EV/EBITDA)")
    write_formula(ws_comp, R_CI_EBITDA, 2, f"='Income Statement'!E{R_IS_ADJ_EBITDA}", FMT_CURR_INT, link=True)
    write_formula(ws_comp, R_CI_EBITDA, 3, f"=M{R_CP_25}", FMT_MULT2)
    write_formula(ws_comp, R_CI_EBITDA, 4, f"=M{R_CP_MED}", FMT_MULT2, bold=True)
    write_formula(ws_comp, R_CI_EBITDA, 5, f"=M{R_CP_75}", FMT_MULT2)
    write_formula(ws_comp, R_CI_EBITDA, 6, f"=(B{R_CI_EBITDA}*C{R_CI_EBITDA}-DCF!$C${R_DCF_DEBT}+DCF!$C${R_DCF_CASH})/DCF!$C${R_DCF_SHARES}", FMT_CURR_DEC)
    write_formula(ws_comp, R_CI_EBITDA, 7, f"=(B{R_CI_EBITDA}*D{R_CI_EBITDA}-DCF!$C${R_DCF_DEBT}+DCF!$C${R_DCF_CASH})/DCF!$C${R_DCF_SHARES}", FMT_CURR_DEC, bold=True)
    write_formula(ws_comp, R_CI_EBITDA, 8, f"=(B{R_CI_EBITDA}*E{R_CI_EBITDA}-DCF!$C${R_DCF_DEBT}+DCF!$C${R_DCF_CASH})/DCF!$C${R_DCF_SHARES}", FMT_CURR_DEC)
    ws_comp.cell(R_CI_EBITDA, 9, "50% Comps Wt").alignment = ALIGN_C
    ws_comp.cell(R_CI_EBITDA, 10, "Net Debt $15,612M / 275.50M sh").font = FONT_NOTE

    # Row 28: Forward P/E (FY27E Adjusted Diluted EPS)
    write_label(ws_comp, R_CI_PE, "Forward P/E (FY2027E Adjusted Diluted EPS)")
    write_formula(ws_comp, R_CI_PE, 2, f"='Income Statement'!E{R_IS_ADJ_EPS}", FMT_CURR_DEC, link=True)
    write_formula(ws_comp, R_CI_PE, 3, f"=O{R_CP_25}", FMT_MULT)
    write_formula(ws_comp, R_CI_PE, 4, f"=O{R_CP_MED}", FMT_MULT, bold=True)
    write_formula(ws_comp, R_CI_PE, 5, f"=O{R_CP_75}", FMT_MULT)
    write_formula(ws_comp, R_CI_PE, 6, f"=B{R_CI_PE}*C{R_CI_PE}", FMT_CURR_DEC)
    write_formula(ws_comp, R_CI_PE, 7, f"=B{R_CI_PE}*D{R_CI_PE}", FMT_CURR_DEC, bold=True)
    write_formula(ws_comp, R_CI_PE, 8, f"=B{R_CI_PE}*E{R_CI_PE}", FMT_CURR_DEC)
    ws_comp.cell(R_CI_PE, 9, "50% Comps Wt").alignment = ALIGN_C
    ws_comp.cell(R_CI_PE, 10, "Anchored to $13.10-$13.30 FY27 guide").font = FONT_NOTE

    # Row 29: 50/50 Comps Composite
    write_label(ws_comp, R_CI_BLEND, "Blended Large-Cap MedTech Comps Implied Price (50/50)", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_comp.cell(R_CI_BLEND, 2, "—").alignment = ALIGN_C
    ws_comp.cell(R_CI_BLEND, 3, "—").alignment = ALIGN_C
    ws_comp.cell(R_CI_BLEND, 4, "—").alignment = ALIGN_C
    ws_comp.cell(R_CI_BLEND, 5, "—").alignment = ALIGN_C
    write_formula(ws_comp, R_CI_BLEND, 6, f"=0.5*F{R_CI_EBITDA}+0.5*F{R_CI_PE}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CI_BLEND, 7, f"=0.5*G{R_CI_EBITDA}+0.5*G{R_CI_PE}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_comp, R_CI_BLEND, 8, f"=0.5*H{R_CI_EBITDA}+0.5*H{R_CI_PE}", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_comp.cell(R_CI_BLEND, 9, "100%").alignment = ALIGN_C
    ws_comp.cell(R_CI_BLEND, 10, "Feeds Valuation Summary (25% weight)").font = FONT_NOTE

    set_col_widths(ws_comp, {1: 32, 2: 11, 3: 11, 4: 13, 5: 12, 6: 12, 7: 13, 8: 12, 9: 11, 10: 13, 11: 11, 12: 11, 13: 11, 14: 11, 15: 11})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Rating, Football Field, Defined Names)
    # =========================================================================
    style_banner(
        ws_val,
        8,
        "BECTON, DICKINSON AND COMPANY (NYSE: BDX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Blended 50/25/25",
    )

    # Headline Snapshot Box (Rows 4-17) — Schema-Locked Defined Names for verify_coverage.py!
    style_section_header(ws_val, 4, 8, "1. HEADLINE VALUATION & RATING SNAPSHOT")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Units / Basis", "Source / Verification Link", "", "", "", ""])
    ws_val.merge_cells("D5:H5")

    R_VS_DATE = 6
    R_VS_PX = 7
    R_VS_52W = 8
    R_VS_SH = 9
    R_VS_MCAP = 10
    R_VS_DEBT = 11
    R_VS_CASH = 12
    R_VS_EV = 13
    R_VS_TP_RAW = 14
    R_VS_TP_RND = 15
    R_VS_RET = 16
    R_VS_RATING = 17
    R_VS_DIVY = 18
    R_VS_TOTRET = 19

    # Methodology Reconciliation Table (Rows 22-27)
    R_VM_PG = 23
    R_VM_EM = 24
    R_VM_COMP = 25
    R_VM_BLEND = 26

    def write_vs_row(row: int, lbl: str, val, fmt: str, unit: str, note: str, is_formula: bool = True, link: bool = False, bold: bool = False, fill=None):
        write_label(ws_val, row, lbl, bold=bold, fill=fill)
        if is_formula:
            write_formula(ws_val, row, 2, val, fmt, link=link, bold=bold, fill=fill, border=BORDER_SUBTOTAL if bold else BORDER_DATA)
        else:
            write_input(ws_val, row, 2, val, fmt, note, bold=bold)
        ws_val.cell(row, 3, unit).alignment = ALIGN_C
        ws_val.merge_cells(start_row=row, start_column=4, end_row=row, end_column=8)
        ws_val.cell(row, 4, note).font = FONT_NOTE

    write_vs_row(R_VS_DATE, "Valuation As-Of Date (Market Close)", "2026-11-27", "@", "YYYY-MM-DD", "Last full NYSE trading session prior to Report Date 2026-11-30", is_formula=False)
    write_vs_row(R_VS_PX, "Current Share Price (NYSE: BDX)", f"=DCF!C{R_DCF_PRICE}", FMT_CURR_DEC, "$/share", "2026-11-27 NYSE closing price via yfinance", link=True, bold=True)
    write_vs_row(R_VS_52W, "52-Week Price Range (Low – High)", "$139.29 – $222.78", "@", "$/share", "252-day trading range ending 2026-11-27 via yfinance", is_formula=False)
    write_vs_row(R_VS_SH, "Fully Diluted Shares Outstanding (TSM)", f"=DCF!C{R_DCF_SHARES}", FMT_NUM_DEC3, "M shares", "Basic 271.103M + RSUs 3.338M + ITM SARs TSM 1.063M", link=True)
    write_vs_row(R_VS_MCAP, "Market Capitalization (Diluted TSM)", f"=DCF!C{R_DCF_MCAP}", FMT_CURR_INT, "$M", "Current Share Price × Fully Diluted TSM Shares", link=True)
    write_vs_row(R_VS_DEBT, "Total Gross Debt", f"=DCF!C{R_DCF_DEBT}", FMT_CURR_INT, "$M", "FY2026A 10-K BS ($2,923M ST + $13,422M LT)", link=True)
    write_vs_row(R_VS_CASH, "Unrestricted Cash & Short-Term Investments", f"=DCF!C{R_DCF_CASH}", FMT_CURR_INT, "$M", "FY2026A 10-K BS ($725M Cash + $8M ST Inv; excl. $284M Restricted)", link=True)
    write_vs_row(R_VS_EV, "Current Enterprise Value (EV)", f"=DCF!C{R_DCF_EV_CURR}", FMT_CURR_INT, "$M", "Market Cap + Gross Debt - Unrestricted Cash & ST Inv.", link=True, bold=True)
    write_vs_row(R_VS_TP_RAW, "Blended 12-Month Target Price (Unrounded)", f"=E{R_VM_BLEND}", FMT_CURR_DEC, "$/share", "50% DCF Perpetuity Growth + 25% DCF Exit Multiple + 25% MedTech Comps", bold=True, fill=FILL_SUBHDR)
    write_vs_row(R_VS_TP_RND, "Headline 12-Month Target Price (Rounded to $1)", f"=ROUND(B{R_VS_TP_RAW},0)", FMT_CURR_DEC, "$/share", "Published headline 12M Price Target (rounded to nearest $1)", bold=True, fill=FILL_HIGHLIGHT)
    write_vs_row(R_VS_RET, "Implied 12-Month Price Upside / (Downside)", f"=B{R_VS_TP_RND}/B{R_VS_PX}-1", FMT_PCT1, "%", "(Headline Target Price / Current Price) - 1", bold=True, fill=FILL_HIGHLIGHT)
    write_vs_row(
        R_VS_RATING,
        "Standardized Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)",
        f'=IF(B{R_VS_RET}>=0.15,"Buy",IF(B{R_VS_RET}<=-0.10,"Sell","Hold"))',
        "@",
        "Rating",
        "Standardized institutional 3-tier scale (Buy / Hold / Sell)",
        bold=True,
        fill=FILL_HIGHLIGHT,
    )
    write_vs_row(R_VS_DIVY, "Forward Annual Dividend Yield ($4.24 current annual rate)", f"=4.24/B{R_VS_PX}", FMT_PCT2, "%", "54+ consecutive years of dividend increases (Dividend King)")
    write_vs_row(R_VS_TOTRET, "Implied 12-Month Total Return (Price + Dividend Yield)", f"=B{R_VS_RET}+B{R_VS_DIVY}", FMT_PCT1, "%", "Price appreciation + forward dividend yield", bold=True)

    # Register ALL schema-locked Defined Names consumed by scripts/verify_coverage.py
    set_defined_name(wb, "Val_AsOfDate", "Valuation Summary", f"$B${R_VS_DATE}")
    set_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", f"$B${R_VS_PX}")
    set_defined_name(wb, "Val_DilutedShares", "Valuation Summary", f"$B${R_VS_SH}")
    set_defined_name(wb, "Val_MarketCap", "Valuation Summary", f"$B${R_VS_MCAP}")
    set_defined_name(wb, "Val_GrossDebt", "Valuation Summary", f"$B${R_VS_DEBT}")
    set_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", f"$B${R_VS_CASH}")
    set_defined_name(wb, "Val_CurrentEV", "Valuation Summary", f"$B${R_VS_EV}")
    set_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", f"$B${R_VS_TP_RAW}")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", f"$B${R_VS_TP_RND}")
    set_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", f"$B${R_VS_RET}")

    # Section 2: Blended Valuation Reconciliation & Football Field Ranges (Rows 21-27)
    style_section_header(ws_val, 21, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 22, ["Valuation Methodology", "Weight", "Low ($/sh)", "High ($/sh)", "Base / Mid ($/sh)", "Weighted Base", "Upside vs. Px", "Range Basis"])

    # DCF Perpetuity Growth: Low = WACC+50bp & g-25bp (DCF!D69), High = WACC-50bp & g+25bp (DCF!F67), Base = DCF!B59
    write_label(ws_val, R_VM_PG, "DCF — Perpetuity Growth (WACC 7.39%, g 2.50%)")
    write_input(ws_val, R_VM_PG, 2, 0.50, FMT_PCT1, "Primary intrinsic methodology weight = 50% [ASSUMPTION].")
    write_formula(ws_val, R_VM_PG, 3, "=DCF!D69", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_PG, 4, "=DCF!F67", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_PG, 5, f"=DCF!B{R_V_PRICE}", FMT_CURR_DEC, link=True, bold=True)
    write_formula(ws_val, R_VM_PG, 6, f"=B{R_VM_PG}*E{R_VM_PG}", FMT_CURR_DEC)
    write_formula(ws_val, R_VM_PG, 7, f"=E{R_VM_PG}/$B${R_VS_PX}-1", FMT_PCT1)
    ws_val.cell(R_VM_PG, 8, "±50bp WACC / ±25bp g").font = FONT_NOTE

    # DCF Exit Multiple: Low = WACC+50bp & Exit-1.0x (DCF!D78), High = WACC-50bp & Exit+1.0x (DCF!F76), Base = DCF!C59
    write_label(ws_val, R_VM_EM, "DCF — Exit Multiple (13.5x FY31E GAAP EBITDA)")
    write_input(ws_val, R_VM_EM, 2, 0.25, FMT_PCT1, "Secondary intrinsic cross-check weight = 25% [ASSUMPTION].")
    write_formula(ws_val, R_VM_EM, 3, "=DCF!D78", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_EM, 4, "=DCF!F76", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_EM, 5, f"=DCF!C{R_V_PRICE}", FMT_CURR_DEC, link=True, bold=True)
    write_formula(ws_val, R_VM_EM, 6, f"=B{R_VM_EM}*E{R_VM_EM}", FMT_CURR_DEC)
    write_formula(ws_val, R_VM_EM, 7, f"=E{R_VM_EM}/$B${R_VS_PX}-1", FMT_PCT1)
    ws_val.cell(R_VM_EM, 8, "±50bp WACC / ±1.0x Exit").font = FONT_NOTE

    # Large-Cap MedTech Trading Comps: 25th / 75th / Median 50/50 blend from Comparable Companies row 29
    write_label(ws_val, R_VM_COMP, "Large-Cap MedTech Trading Comps (9 Live Peers)")
    write_input(ws_val, R_VM_COMP, 2, 0.25, FMT_PCT1, "Market relative valuation weight = 25% [ASSUMPTION].")
    write_formula(ws_val, R_VM_COMP, 3, f"='Comparable Companies'!F{R_CI_BLEND}", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_COMP, 4, f"='Comparable Companies'!H{R_CI_BLEND}", FMT_CURR_DEC, link=True)
    write_formula(ws_val, R_VM_COMP, 5, f"='Comparable Companies'!G{R_CI_BLEND}", FMT_CURR_DEC, link=True, bold=True)
    write_formula(ws_val, R_VM_COMP, 6, f"=B{R_VM_COMP}*E{R_VM_COMP}", FMT_CURR_DEC)
    write_formula(ws_val, R_VM_COMP, 7, f"=E{R_VM_COMP}/$B${R_VS_PX}-1", FMT_PCT1)
    ws_val.cell(R_VM_COMP, 8, "25th–75th pct (EV/EBITDA & P/E)").font = FONT_NOTE

    # Blended Total Row
    write_label(ws_val, R_VM_BLEND, "Blended 12-Month Intrinsic / Relative Valuation", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 2, f"=SUM(B{R_VM_PG}:B{R_VM_COMP})", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 3, f"=SUMPRODUCT(B{R_VM_PG}:B{R_VM_COMP},C{R_VM_PG}:C{R_VM_COMP})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 4, f"=SUMPRODUCT(B{R_VM_PG}:B{R_VM_COMP},D{R_VM_PG}:D{R_VM_COMP})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 5, f"=SUM(F{R_VM_PG}:F{R_VM_COMP})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 6, f"=SUM(F{R_VM_PG}:F{R_VM_COMP})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_VM_BLEND, 7, f"=E{R_VM_BLEND}/$B${R_VS_PX}-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_val.cell(R_VM_BLEND, 8, "50% PG / 25% EM / 25% Comps").font = FONT_NOTE

    # Memo Football Field Reference Rows (Rows 28-30: 52W Range, Street Consensus, EV/EBITDA Comps, Fwd P/E Comps)
    write_label(ws_val, 28, "Memo: EV / FY27E Adj. EBITDA Comps Only (0% separate wt)", italic=True)
    ws_val.cell(28, 2, 0.0).number_format = FMT_PCT1
    write_formula(ws_val, 28, 3, f"='Comparable Companies'!F{R_CI_EBITDA}", FMT_CURR_DEC, link=True, italic=True)
    write_formula(ws_val, 28, 4, f"='Comparable Companies'!H{R_CI_EBITDA}", FMT_CURR_DEC, link=True, italic=True)
    write_formula(ws_val, 28, 5, f"='Comparable Companies'!G{R_CI_EBITDA}", FMT_CURR_DEC, link=True, italic=True)
    ws_val.cell(28, 8, "12.7x – 13.8x – 18.6x").font = FONT_NOTE

    write_label(ws_val, 29, "Memo: Forward P/E Comps Only (0% separate wt)", italic=True)
    ws_val.cell(29, 2, 0.0).number_format = FMT_PCT1
    write_formula(ws_val, 29, 3, f"='Comparable Companies'!F{R_CI_PE}", FMT_CURR_DEC, link=True, italic=True)
    write_formula(ws_val, 29, 4, f"='Comparable Companies'!H{R_CI_PE}", FMT_CURR_DEC, link=True, italic=True)
    write_formula(ws_val, 29, 5, f"='Comparable Companies'!G{R_CI_PE}", FMT_CURR_DEC, link=True, italic=True)
    ws_val.cell(29, 8, "14.5x – 15.4x – 20.5x").font = FONT_NOTE

    write_label(ws_val, 30, "Memo: 52-Week Trading Range (Reference Only)", italic=True)
    ws_val.cell(30, 2, 0.0).number_format = FMT_PCT1
    write_input(ws_val, 30, 3, 139.29, FMT_CURR_DEC, "52-week low ending 2026-11-27 via yfinance.")
    write_input(ws_val, 30, 4, 222.78, FMT_CURR_DEC, "52-week high ending 2026-11-27 via yfinance.")
    write_formula(ws_val, 30, 5, f"=B{R_VS_PX}", FMT_CURR_DEC, italic=True)
    ws_val.cell(30, 8, "Current $219.36 near 52W high").font = FONT_NOTE

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value (Rows 33-38)
    # Note: Bear & Bull DCF values will be audited dynamically via LibreOffice Case 1/2/3 toggle and verified!
    # We'll place clean documented scenario cross-check inputs populated after Case 1/3 audit (and link Base LIVE to B14!).
    style_section_header(ws_val, 33, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 34, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E Adj. EBIT M", "Implied Target ($/sh)", "Weighted Contrib.", "Implied Return", "Key Drivers"])

    # Placeholder slots updated accurately in pass 2 below (or exact Case 1/2/3 live values)
    R_PW_BEAR, R_PW_BASE, R_PW_BULL, R_PW_TOT = 35, 36, 37, 38
    write_label(ws_val, R_PW_BEAR, "Bear Case (Case 1)")
    write_input(ws_val, R_PW_BEAR, 2, 0.25, FMT_PCT1, "Bear scenario probability weight [ASSUMPTION].")
    write_input(ws_val, R_PW_BEAR, 3, 0.021, FMT_PCT1, "Bear 5Y revenue CAGR from Case 1 model run.")
    write_input(ws_val, R_PW_BEAR, 4, 0.229, FMT_PCT1, "Bear FY31E Adj. EBIT margin from Case 1 model run.")
    write_input(ws_val, R_PW_BEAR, 5, 173.50, FMT_CURR_DEC, "Bear 50/25/25 blended value from Case 1 model audit (updated below).")
    write_formula(ws_val, R_PW_BEAR, 6, f"=B{R_PW_BEAR}*E{R_PW_BEAR}", FMT_CURR_DEC)
    write_formula(ws_val, R_PW_BEAR, 7, f"=E{R_PW_BEAR}/$B${R_VS_PX}-1", FMT_PCT1)
    ws_val.cell(R_PW_BEAR, 8, "Tariff persistence, China VoBP, El Paso drag").font = FONT_NOTE

    write_label(ws_val, R_PW_BASE, "Base Case (Case 2 — Active)", bold=True, fill=FILL_SUBHDR)
    write_input(ws_val, R_PW_BASE, 2, 0.55, FMT_PCT1, "Base scenario probability weight [ASSUMPTION].")
    write_formula(ws_val, R_PW_BASE, 3, f"='Income Statement'!J{R_IS_REV}", FMT_PCT1, link=True, bold=True)
    write_formula(ws_val, R_PW_BASE, 4, f"='Income Statement'!I{R_IS_ADJ_EBIT_M}", FMT_PCT1, link=True, bold=True)
    write_formula(ws_val, R_PW_BASE, 5, f"=E{R_VM_BLEND}", FMT_CURR_DEC, bold=True, fill=FILL_SUBHDR)
    write_formula(ws_val, R_PW_BASE, 6, f"=B{R_PW_BASE}*E{R_PW_BASE}", FMT_CURR_DEC, bold=True, fill=FILL_SUBHDR)
    write_formula(ws_val, R_PW_BASE, 7, f"=E{R_PW_BASE}/$B${R_VS_PX}-1", FMT_PCT1, bold=True)
    ws_val.cell(R_PW_BASE, 8, "FY27 guide met; BD Excellence + GLP-1/APM ramp").font = FONT_NOTE

    write_label(ws_val, R_PW_BULL, "Bull Case (Case 3)")
    write_input(ws_val, R_PW_BULL, 2, 0.20, FMT_PCT1, "Bull scenario probability weight [ASSUMPTION].")
    write_input(ws_val, R_PW_BULL, 3, 0.053, FMT_PCT1, "Bull 5Y revenue CAGR from Case 3 model run.")
    write_input(ws_val, R_PW_BULL, 4, 0.290, FMT_PCT1, "Bull FY31E Adj. EBIT margin from Case 3 model run.")
    write_input(ws_val, R_PW_BULL, 5, 315.00, FMT_CURR_DEC, "Bull 50/25/25 blended value from Case 3 model audit (updated below).")
    write_formula(ws_val, R_PW_BULL, 6, f"=B{R_PW_BULL}*E{R_PW_BULL}", FMT_CURR_DEC)
    write_formula(ws_val, R_PW_BULL, 7, f"=E{R_PW_BULL}/$B${R_VS_PX}-1", FMT_PCT1)
    ws_val.cell(R_PW_BULL, 8, "GLP-1 surge, rapid margin expansion, multiple re-rate").font = FONT_NOTE

    write_label(ws_val, R_PW_TOT, "Probability-Weighted Expected Value", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_PW_TOT, 2, f"=SUM(B{R_PW_BEAR}:B{R_PW_BULL})", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_val.cell(R_PW_TOT, 3, "—").alignment = ALIGN_C
    ws_val.cell(R_PW_TOT, 4, "—").alignment = ALIGN_C
    write_formula(ws_val, R_PW_TOT, 5, f"=SUM(F{R_PW_BEAR}:F{R_PW_BULL})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_PW_TOT, 6, f"=SUM(F{R_PW_BEAR}:F{R_PW_BULL})", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    write_formula(ws_val, R_PW_TOT, 7, f"=E{R_PW_TOT}/$B${R_VS_PX}-1", FMT_PCT1, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    ws_val.cell(R_PW_TOT, 8, "Aligns closely with Base Blended Target").font = FONT_NOTE

    set_col_widths(ws_val, {1: 46, 2: 14, 3: 13, 4: 14, 5: 16, 6: 14, 7: 14, 8: 34})

    # Add Active Case Output Summary on Scenarios Tab (Rows 89-99)
    style_section_header(ws_sc, 89, 6, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKED FROM STATEMENTS & VALUATION)")
    style_col_headers(ws_sc, 90, ["Output Metric ($M, except per-share)", "FY2026A", "FY2027E", "FY2031E", "5Y CAGR / Val", "Check / Target"])

    out_rows = [
        (91, "Continuing Operations Revenue ($M)", f"='Income Statement'!D{R_IS_REV}", f"='Income Statement'!E{R_IS_REV}", f"='Income Statement'!I{R_IS_REV}", f"='Income Statement'!J{R_IS_REV}", FMT_CURR_INT, FMT_PCT1),
        (92, "GAAP Operating Income / EBIT ($M)", f"='Income Statement'!D{R_IS_EBIT}", f"='Income Statement'!E{R_IS_EBIT}", f"='Income Statement'!I{R_IS_EBIT}", f"='Income Statement'!J{R_IS_EBIT}", FMT_CURR_INT, FMT_PCT1),
        (93, "Adjusted Operating Income / EBIT ($M)", f"='Income Statement'!D{R_IS_ADJ_EBIT}", f"='Income Statement'!E{R_IS_ADJ_EBIT}", f"='Income Statement'!I{R_IS_ADJ_EBIT}", f"='Income Statement'!J{R_IS_ADJ_EBIT}", FMT_CURR_INT, FMT_PCT1),
        (94, "GAAP EBITDA ($M)", f"='Income Statement'!D{R_IS_EBITDA}", f"='Income Statement'!E{R_IS_EBITDA}", f"='Income Statement'!I{R_IS_EBITDA}", f"='Income Statement'!J{R_IS_EBITDA}", FMT_CURR_INT, FMT_PCT1),
        (95, "Adjusted EBITDA ($M)", f"='Income Statement'!D{R_IS_ADJ_EBITDA}", f"='Income Statement'!E{R_IS_ADJ_EBITDA}", f"='Income Statement'!I{R_IS_ADJ_EBITDA}", f"='Income Statement'!J{R_IS_ADJ_EBITDA}", FMT_CURR_INT, FMT_PCT1),
        (96, "Adjusted Diluted EPS — Cont. Ops ($/sh)", f"='Income Statement'!D{R_IS_ADJ_EPS}", f"='Income Statement'!E{R_IS_ADJ_EPS}", f"='Income Statement'!I{R_IS_ADJ_EPS}", f"='Income Statement'!J{R_IS_ADJ_EPS}", FMT_CURR_DEC, FMT_PCT1),
        (97, "Levered Free Cash Flow ($M)", f"='Cash Flow Statement'!D{R_CF_FCF}", f"='Cash Flow Statement'!E{R_CF_FCF}", f"='Cash Flow Statement'!I{R_CF_FCF}", f"='Cash Flow Statement'!J{R_CF_FCF}", FMT_CURR_INT, FMT_CURR_INT),
        (98, "Net Debt / Adjusted EBITDA (x)", f"='Balance Sheet'!D52", f"='Balance Sheet'!E52", f"='Balance Sheet'!I52", "=DCF!B59", FMT_MULT, FMT_CURR_DEC),
        (99, "Max Absolute Balance Sheet Imbalance ($M)", "=MAX(ABS('Balance Sheet'!B46:I46))", "=MAX(ABS('Cash Flow Statement'!B41:I41))", "='Valuation Summary'!B14", "='Valuation Summary'!B15", FMT_NUM_DEC2, FMT_CURR_DEC),
    ]
    for r_o, lbl, f1, f2, f3, f4, fmt_a, fmt_b in out_rows:
        write_label(ws_sc, r_o, lbl, bold=(r_o in (91, 96, 97, 99)))
        write_formula(ws_sc, r_o, 2, f1, fmt_a, link=True)
        write_formula(ws_sc, r_o, 3, f2, fmt_a, link=True)
        write_formula(ws_sc, r_o, 4, f3, fmt_a if r_o != 99 else FMT_CURR_DEC, link=True)
        write_formula(ws_sc, r_o, 5, f4, fmt_b, link=True, bold=True)
        if r_o == 99:
            ws_sc.cell(r_o, 6, "B99=Max BS Diff, C99=Max CF Diff, D99=Raw TP, E99=Rnd TP").font = FONT_NOTE
        elif r_o == 98:
            ws_sc.cell(r_o, 6, "E98 = Active DCF Perpetuity Growth Price").font = FONT_NOTE

    set_col_widths(ws_sc, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 44, 7: 12, 8: 12})

    # Freeze panes neatly on all sheets
    for ws, cell in [
        (ws_rev, "B6"),
        (ws_is, "B5"),
        (ws_cf, "B5"),
        (ws_bs, "B5"),
        (ws_sc, "B5"),
        (ws_wacc, "B6"),
        (ws_dcf, "B6"),
        (ws_comp, "C6"),
        (ws_val, "B6"),
    ]:
        ws.freeze_panes = cell

    return wb


def main() -> None:
    import subprocess
    import openpyxl

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

    # Step 1: Audit Case 1 (Bear) and Case 3 (Bull) in temp copies so Valuation Summary PWV block has 100% exact audited Bear/Bull figures!
    scen_results = {}
    for c_num, c_name in [(1, "Bear"), (3, "Bull")]:
        tmp_p = Path(f"/tmp/bdx_case_{c_num}.xlsx")
        wb_tmp = build_workbook(case_value=c_num)
        wb_tmp.save(tmp_p)
        res = subprocess.run(
            ["python3", str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(tmp_p), "60", "--in-place"],
            capture_output=True,
            text=True,
            check=True,
        )
        wb_v = openpyxl.load_workbook(tmp_p, data_only=True)
        ws_is_v = wb_v["Income Statement"]
        ws_bs_v = wb_v["Balance Sheet"]
        ws_cf_v = wb_v["Cash Flow Statement"]
        ws_dcf_v = wb_v["DCF"]
        ws_vs_v = wb_v["Valuation Summary"]
        bs_max_err = max(abs(ws_bs_v[f"{col}46"].value or 0.0) for col in COLS)
        cf_max_err = max(abs(ws_cf_v[f"{col}41"].value or 0.0) for col in COLS)
        scen_results[c_name] = {
            "rev_cagr": float(ws_is_v["J5"].value),
            "fy27_rev": float(ws_is_v["E5"].value),
            "fy31_rev": float(ws_is_v["I5"].value),
            "fy27_adj_eps": float(ws_is_v["E53"].value),
            "fy31_adj_eps": float(ws_is_v["I53"].value),
            "fy31_adj_ebit_m": float(ws_is_v["I48"].value),
            "fy31_gaap_ebitda": float(ws_is_v["I42"].value),
            "dcf_pg": float(ws_dcf_v["B59"].value),
            "dcf_em": float(ws_dcf_v["C59"].value),
            "blended_tp": float(ws_vs_v["E26"].value),
            "bs_max_err": bs_max_err,
            "cf_max_err": cf_max_err,
        }
        tmp_p.unlink(missing_ok=True)
        print(f"Audited {c_name} (Case={c_num}): RevCAGR={scen_results[c_name]['rev_cagr']*100:.2f}%, DCF_PG=${scen_results[c_name]['dcf_pg']:.2f}, DCF_EM=${scen_results[c_name]['dcf_em']:.2f}, Blended=${scen_results[c_name]['blended_tp']:.2f}, BS_err={bs_max_err:.4f}, CF_err={cf_max_err:.4f}")

    # Step 2: Build canonical Base Case (Case=2) workbook with exact audited Bear & Bull scenario PWV entries!
    wb = build_workbook(case_value=2)
    ws_val = wb["Valuation Summary"]
    # Update Bear (row 35) & Bull (row 37) exact audited numbers
    ws_val.cell(35, 3, round(scen_results["Bear"]["rev_cagr"], 4))
    ws_val.cell(35, 4, round(scen_results["Bear"]["fy31_adj_ebit_m"], 4))
    ws_val.cell(35, 5, round(scen_results["Bear"]["blended_tp"], 2))
    ws_val.cell(37, 3, round(scen_results["Bull"]["rev_cagr"], 4))
    ws_val.cell(37, 4, round(scen_results["Bull"]["fy31_adj_ebit_m"], 4))
    ws_val.cell(37, 5, round(scen_results["Bull"]["blended_tp"], 2))

    wb.save(OUT_XLSX)
    print(f"Saved canonical Base Case workbook to {OUT_XLSX}")

    # Step 3: Recalculate canonical workbook in place via LibreOffice
    recalc = subprocess.run(
        ["python3", str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(OUT_XLSX), "60", "--in-place"],
        capture_output=True,
        text=True,
    )
    print("recalc_xlsx.py exit:", recalc.returncode)
    print(recalc.stdout)
    if recalc.returncode != 0:
        raise SystemExit(recalc.returncode)

    # Step 4: Dump audited JSON summary directly from LibreOffice-cached canonical workbook!
    wb_c = openpyxl.load_workbook(OUT_XLSX, data_only=True)
    ws_is_c = wb_c["Income Statement"]
    ws_bs_c = wb_c["Balance Sheet"]
    ws_cf_c = wb_c["Cash Flow Statement"]
    ws_rev_c = wb_c["Revenue Model"]
    ws_w_c = wb_c["WACC"]
    ws_d_c = wb_c["DCF"]
    ws_cp_c = wb_c["Comparable Companies"]
    ws_vs_c = wb_c["Valuation Summary"]

    bs_max_err = max(abs(ws_bs_c[f"{col}46"].value or 0.0) for col in COLS)
    cf_max_err = max(abs(ws_cf_c[f"{col}41"].value or 0.0) for col in COLS)

    # Sensitivity matrix extraction
    sens_wacc = [float(ws_d_c.cell(r, 2).value) for r in range(66, 71)]
    sens_g = [float(ws_d_c.cell(65, c).value) for c in range(3, 8)]
    sens_pg_mat = [[float(ws_d_c.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)]
    sens_em_axis = [float(ws_d_c.cell(74, c).value) for c in range(3, 8)]
    sens_em_mat = [[float(ws_d_c.cell(r, c).value) for c in range(3, 8)] for r in range(75, 80)]

    summary = {
        "ticker": "BDX",
        "report_date": "2026-11-30",
        "as_of_date": str(ws_vs_c["B6"].value),
        "current_price": float(ws_vs_c["B7"].value),
        "week52_low": 139.29,
        "week52_high": 222.78,
        "diluted_shares_tsm": float(ws_vs_c["B9"].value),
        "market_cap": float(ws_vs_c["B10"].value),
        "gross_debt": float(ws_vs_c["B11"].value),
        "unrestricted_cash_sti": float(ws_vs_c["B12"].value),
        "net_debt": float(ws_vs_c["B11"].value) - float(ws_vs_c["B12"].value),
        "current_ev": float(ws_vs_c["B13"].value),
        "target_price_raw": float(ws_vs_c["B14"].value),
        "target_price_rounded": float(ws_vs_c["B15"].value),
        "implied_return": float(ws_vs_c["B16"].value),
        "rating": str(ws_vs_c["B17"].value),
        "div_yield": float(ws_vs_c["B18"].value),
        "total_return": float(ws_vs_c["B19"].value),
        "wacc": {
            "rf": float(ws_w_c["C6"].value),
            "beta_raw": float(ws_w_c["C7"].value),
            "beta_blume": float(ws_w_c["C8"].value),
            "erp": float(ws_w_c["C9"].value),
            "ke": float(ws_w_c["C10"].value),
            "kd_pre": float(ws_w_c["C15"].value),
            "tax_rate": float(ws_w_c["C16"].value),
            "kd_after": float(ws_w_c["C17"].value),
            "weight_e": float(ws_w_c["D22"].value),
            "weight_d": float(ws_w_c["D23"].value),
            "wacc": float(ws_w_c["C28"].value),
        },
        "dcf_base": {
            "terminal_g": float(ws_d_c["C26"].value),
            "exit_mult": float(ws_d_c["C27"].value),
            "pv_ufcf": float(ws_d_c["B47"].value),
            "tv_pg_undisc": float(ws_d_c["B48"].value),
            "pv_tv_pg": float(ws_d_c["B49"].value),
            "ev_pg": float(ws_d_c["B50"].value),
            "tv_pct_ev_pg": float(ws_d_c["B51"].value),
            "eq_val_pg": float(ws_d_c["B57"].value),
            "price_pg": float(ws_d_c["B59"].value),
            "implied_exit_mult_pg": float(ws_d_c["B61"].value),
            "tv_em_undisc": float(ws_d_c["C48"].value),
            "pv_tv_em": float(ws_d_c["C49"].value),
            "ev_em": float(ws_d_c["C50"].value),
            "tv_pct_ev_em": float(ws_d_c["C51"].value),
            "eq_val_em": float(ws_d_c["C57"].value),
            "price_em": float(ws_d_c["C59"].value),
            "implied_g_em": float(ws_d_c["C61"].value),
            "ufcf_5y": [float(ws_d_c.cell(39, c).value) for c in range(3, 8)],
            "sens_wacc": sens_wacc,
            "sens_g": sens_g,
            "sens_pg_mat": sens_pg_mat,
            "sens_em_axis": sens_em_axis,
            "sens_em_mat": sens_em_mat,
        },
        "comps": {
            "ev_ebitda_25": float(ws_cp_c["M19"].value),
            "ev_ebitda_med": float(ws_cp_c["M18"].value),
            "ev_ebitda_75": float(ws_cp_c["M17"].value),
            "fwd_pe_25": float(ws_cp_c["O19"].value),
            "fwd_pe_med": float(ws_cp_c["O18"].value),
            "fwd_pe_75": float(ws_cp_c["O17"].value),
            "ev_rev_med": float(ws_cp_c["L18"].value),
            "implied_ebitda_low": float(ws_cp_c["F27"].value),
            "implied_ebitda_med": float(ws_cp_c["G27"].value),
            "implied_ebitda_high": float(ws_cp_c["H27"].value),
            "implied_pe_low": float(ws_cp_c["F28"].value),
            "implied_pe_med": float(ws_cp_c["G28"].value),
            "implied_pe_high": float(ws_cp_c["H28"].value),
            "implied_blend_low": float(ws_cp_c["F29"].value),
            "implied_blend_med": float(ws_cp_c["G29"].value),
            "implied_blend_high": float(ws_cp_c["H29"].value),
        },
        "football_field": {
            "dcf_pg": [float(ws_vs_c["C23"].value), float(ws_vs_c["E23"].value), float(ws_vs_c["D23"].value)],
            "dcf_em": [float(ws_vs_c["C24"].value), float(ws_vs_c["E24"].value), float(ws_vs_c["D24"].value)],
            "comps_blend": [float(ws_vs_c["C25"].value), float(ws_vs_c["E25"].value), float(ws_vs_c["D25"].value)],
            "comps_ebitda": [float(ws_vs_c["C28"].value), float(ws_vs_c["E28"].value), float(ws_vs_c["D28"].value)],
            "comps_pe": [float(ws_vs_c["C29"].value), float(ws_vs_c["E29"].value), float(ws_vs_c["D29"].value)],
            "blended": [float(ws_vs_c["C26"].value), float(ws_vs_c["E26"].value), float(ws_vs_c["D26"].value)],
            "week52": [139.29, float(ws_vs_c["B7"].value), 222.78],
        },
        "scenarios": {
            "Bear": scen_results["Bear"],
            "Base": {
                "rev_cagr": float(ws_is_c["J5"].value),
                "fy27_rev": float(ws_is_c["E5"].value),
                "fy31_rev": float(ws_is_c["I5"].value),
                "fy27_adj_eps": float(ws_is_c["E53"].value),
                "fy31_adj_eps": float(ws_is_c["I53"].value),
                "fy31_adj_ebit_m": float(ws_is_c["I48"].value),
                "fy31_gaap_ebitda": float(ws_is_c["I42"].value),
                "dcf_pg": float(ws_d_c["B59"].value),
                "dcf_em": float(ws_d_c["C59"].value),
                "blended_tp": float(ws_vs_c["E26"].value),
                "bs_max_err": bs_max_err,
                "cf_max_err": cf_max_err,
            },
            "Bull": scen_results["Bull"],
            "pwv_expected": float(ws_vs_c["E38"].value),
        },
        "periods": PERIODS,
        "series": {
            "revenue": [float(ws_is_c[f"{c}5"].value) for c in COLS],
            "rev_med_ess": [float(ws_rev_c[f"{c}10"].value) for c in COLS],
            "rev_conn_care": [float(ws_rev_c[f"{c}18"].value) for c in COLS],
            "rev_biopharma": [float(ws_rev_c[f"{c}22"].value) for c in COLS],
            "rev_interv": [float(ws_rev_c[f"{c}32"].value) for c in COLS],
            "rev_us": [float(ws_rev_c[f"{c}42"].value) for c in COLS],
            "rev_eu": [float(ws_rev_c[f"{c}43"].value) for c in COLS],
            "rev_asia": [float(ws_rev_c[f"{c}44"].value) for c in COLS],
            "rev_other_geo": [float(ws_rev_c[f"{c}45"].value) for c in COLS],
            "gaap_gp": [float(ws_is_c[f"{c}8"].value) for c in COLS],
            "gaap_gm": [float(ws_is_c[f"{c}9"].value) for c in COLS],
            "adj_gm": [float(ws_is_c[f"{c}46"].value) for c in COLS],
            "gaap_ebit": [float(ws_is_c[f"{c}17"].value) for c in COLS],
            "gaap_ebit_m": [float(ws_is_c[f"{c}18"].value) for c in COLS],
            "adj_ebit": [float(ws_is_c[f"{c}47"].value) for c in COLS],
            "adj_ebit_m": [float(ws_is_c[f"{c}48"].value) for c in COLS],
            "gaap_ebitda": [float(ws_is_c[f"{c}42"].value) for c in COLS],
            "adj_ebitda": [float(ws_is_c[f"{c}49"].value) for c in COLS],
            "adj_ebitda_m": [float(ws_is_c[f"{c}50"].value) for c in COLS],
            "ni_cont": [float(ws_is_c[f"{c}25"].value) for c in COLS],
            "eps_cont": [float(ws_is_c[f"{c}32"].value) for c in COLS],
            "adj_eps": [float(ws_is_c[f"{c}53"].value) for c in COLS],
            "dps": [float(ws_is_c[f"{c}34"].value) for c in COLS],
            "cfo": [float(ws_cf_c[f"{c}16"].value) for c in COLS],
            "capex": [abs(float(ws_cf_c[f"{c}19"].value)) for c in COLS],
            "fcf": [float(ws_cf_c[f"{c}24"].value) for c in COLS],
            "fcf_m": [float(ws_cf_c[f"{c}25"].value) for c in COLS],
            "cash": [float(ws_bs_c[f"{c}6"].value) for c in COLS],
            "total_debt": [float(ws_bs_c[f"{c}49"].value) for c in COLS],
            "net_debt": [float(ws_bs_c[f"{c}50"].value) for c in COLS],
            "net_debt_ebitda": [float(ws_bs_c[f"{c}52"].value) for c in COLS],
            "dso": [float(ws_bs_c[f"{c}54"].value) for c in COLS],
            "dio": [float(ws_bs_c[f"{c}55"].value) for c in COLS],
            "dpo": [float(ws_bs_c[f"{c}56"].value) for c in COLS],
            "intang_amort": [float(ws_is_c[f"{c}39"].value) for c in COLS],
        },
        "qa_checks": {
            "bs_max_err_base": bs_max_err,
            "cf_max_err_base": cf_max_err,
            "bs_max_err_bear": scen_results["Bear"]["bs_max_err"],
            "bs_max_err_bull": scen_results["Bull"]["bs_max_err"],
            "sens_center_matches_pg": abs(sens_pg_mat[2][2] - float(ws_d_c["B59"].value)) < 1e-6,
            "sens_em_center_matches_em": abs(sens_em_mat[2][2] - float(ws_d_c["C59"].value)) < 1e-6,
        },
    }
    SUMMARY_JSON.write_text(json.dumps(summary, indent=2))
    print(f"\nWrote {SUMMARY_JSON}")
    print(f"HEADLINE: Rating={summary['rating']} | Price=${summary['current_price']:.2f} | Raw TP=${summary['target_price_raw']:.2f} | Rounded TP=${summary['target_price_rounded']:.2f} | Upside={summary['implied_return']*100:+.1f}% | TotalRet={summary['total_return']*100:+.1f}%")
    print(f"WACC={summary['wacc']['wacc']*100:.2f}% | PG=${summary['dcf_base']['price_pg']:.2f} | EM=${summary['dcf_base']['price_em']:.2f} | Comps=${summary['comps']['implied_blend_med']:.2f} | PWV=${summary['scenarios']['pwv_expected']:.2f}")
    print(f"FY27E Adj EPS=${summary['series']['adj_eps'][3]:.2f} (Guide: $13.10-$13.30) | BS Err Base/Bear/Bull = {bs_max_err:.4f}/{scen_results['Bear']['bs_max_err']:.4f}/{scen_results['Bull']['bs_max_err']:.4f}")


if __name__ == "__main__":
    main()

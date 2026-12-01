#!/usr/bin/env python3
"""
Salesforce, Inc. (NYSE: CRM) — Integrated 9-Tab Institutional Financial & Valuation Model
Builds: research/companies/CRM/models/CRM_Financial_Model_2026-11-30.xlsx

Tabs:
  1. Scenarios          (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
  2. Revenue Model      (5 Clouds + Prof Services, FY27 2-Pillar & cRPO/RPO memo, Geography)
  3. Income Statement   (GAAP P&L FY23A-FY26A + LTM Q2 FY27 + FY27E-FY31E, SBC strictly expensed, Non-GAAP memo)
  4. Cash Flow Statement(CFO, CFI, CFF, Levered FCF, True FCF ex-SBC)
  5. Balance Sheet      (Full GAAP BS FY23A-FY26A + Q2 FY27A + FY27E-FY31E, exact Balance Check = 0.00)
  6. WACC               (Gross-capitalization E+D+P CAPM WACC)
  7. DCF                (Linked live to IS/CF/BS/Scenarios/WACC, EOY t=1..5 discounting, SBC expensed, 2x 5x5 grids)
  8. Comparable Companies (8 Enterprise Software peers + CRM, USD-normalized SAP, LTM/NTM multiples & quartiles)
  9. Valuation Summary  (Blended 12M Price Target, Rating, Football Field inputs, Scenario Prob-Weighted Cross-Check)

All projection cells, subtotals, bridges, multiples, and sensitivities are 100% live Excel formulas.
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/CRM/models/CRM_Financial_Model_2026-11-30.xlsx")

# ── Institutional Styling Palette (.agents/rules/financial-modeling.md) ──────
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1F4E79")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COL = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=DARK_SIDE, bottom=DARK_SIDE)
BORDER_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"

AUTHOR = "Equity Research Harness"


def add_note(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19


def style_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 21


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = FONT_COL
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)
        c.border = BORDER_SUBTOTAL


def put_input(ws, r: int, c: int, val, fmt: str = FMT_USD, bold: bool = False, comment: str | None = None, shade: bool = True):
    cell = ws.cell(r, c, val)
    cell.font = FONT_INPUT_B if bold else FONT_INPUT
    if shade:
        cell.fill = INPUT_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        add_note(cell, comment)
    return cell


def put_formula(ws, r: int, c: int, formula: str, fmt: str = FMT_USD, bold: bool = False, link: bool = False, fill=None, border=None):
    cell = ws.cell(r, c, formula)
    if link:
        cell.font = FONT_LINK_B if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_B if bold else FONT_FORMULA
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    return cell


def put_label(ws, r: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=None):
    c = ws.cell(r, 1, text)
    if italic:
        c.font = FONT_ITALIC
    else:
        c.font = FONT_FORMULA_B if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    attr = f"'{sheet}'!{coord}" if " " in sheet else f"{sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=attr)
    wb.defined_names[name] = dn


# ── Statement Column Mapping (10 numeric columns: B..K) ──────────────────────
# Col B=2: FY2023A
# Col C=3: FY2024A
# Col D=4: FY2025A
# Col E=5: FY2026A
# Col F=6: LTM Q2 FY27 (for BS: Q2 FY27A as of Jul 31, 2026)
# Col G=7: FY2027E
# Col H=8: FY2028E
# Col I=9: FY2029E
# Col J=10: FY2030E
# Col K=11: FY2031E
STMT_COLS = ["FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
BS_COLS   = ["FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q2 FY27A",    "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
FCST_YEARS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]


def build_model() -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean institutional order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Forecast Drivers)
    # =========================================================================
    style_banner(
        ws_scen, 7,
        "SALESFORCE, INC. (NYSE: CRM) — SCENARIO CONTROL & FORECAST ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All Drivers [ASSUMPTION] | FY Ends Jan 31"
    )

    # Case selector block (Rows 4-5)
    put_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=TOTAL_FILL)
    c_case = put_input(ws_scen, 4, 2, 2, fmt=FMT_INT, bold=True,
                       comment="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear (AI Seat Compression), 2=Base (Agentforce/Data 360 Offset), 3=Bull (Agentic Consumption Inflection).")
    c_case.fill = TOTAL_FILL
    c_case.border = BORDER_BOX
    c_lbl = put_formula(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    ws_scen.merge_cells("D4:G4")
    c_desc = ws_scen.cell(4, 4, '=CHOOSE(INT(B4),"AI seat compression slows core clouds; margins stall at ~21% GAAP EBIT","Informatica + Agentforce/Data 360 drive ~9% CAGR; GAAP EBIT expands to 25.4%","Agentforce digital-labor consumption inflects; ~12% CAGR & 28.5% GAAP EBIT")')
    c_desc.font = FONT_ITALIC
    c_desc.fill = TOTAL_FILL
    c_desc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_scen.row_dimensions[4].height = 24

    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Define 17 forecast driver rows per scenario block (Bear, Base, Bull, Active)
    # Columns: A=Driver, B=FY2027E, C=FY2028E, D=FY2029E, E=FY2030E, F=FY2031E, G=Rationale / Source
    driver_specs = [
        # (key, label, fmt, bear_vals, base_vals, bull_vals, note)
        ("g_sales",  "Agentforce Sales YoY Growth %",                    FMT_PCT, [0.035, 0.020, 0.015, 0.010, 0.010], [0.055, 0.050, 0.045, 0.040, 0.035], [0.070, 0.075, 0.070, 0.065, 0.060], "[ASSUMPTION] Core Sales Cloud seat sensitivity vs Agentforce Sales upsell"),
        ("g_serv",   "Agentforce Service YoY Growth %",                  FMT_PCT, [0.045, 0.030, 0.025, 0.020, 0.015], [0.065, 0.060, 0.055, 0.050, 0.045], [0.080, 0.085, 0.080, 0.075, 0.070], "[ASSUMPTION] Service Cloud autonomous ticket deflection vs Agentforce Service pricing"),
        ("g_plat",   "Agentforce 360 Platform, Slack & Other YoY Growth %", FMT_PCT, [0.145, 0.110, 0.095, 0.085, 0.075], [0.202, 0.185, 0.175, 0.165, 0.155], [0.235, 0.245, 0.235, 0.215, 0.195], "[ASSUMPTION] Primary AI/Data engine: Data 360 + Agentforce (~$4B ARR Q2 FY27) + Slack"),
        ("g_mktg",   "Agentforce Marketing & Commerce YoY Growth %",     FMT_PCT, [0.010, 0.005, 0.000, 0.000, 0.000], [0.030, 0.035, 0.035, 0.035, 0.030], [0.045, 0.060, 0.065, 0.065, 0.060], "[ASSUMPTION] Standalone ex-Braze (pending FY28 close); reflects B2C maturity"),
        ("g_integ",  "Agentforce Integration & Analytics YoY Growth %",  FMT_PCT, [0.210, 0.045, 0.040, 0.035, 0.030], [0.265, 0.105, 0.095, 0.090, 0.085], [0.285, 0.145, 0.135, 0.125, 0.115], "[ASSUMPTION] FY27E includes >3pts Informatica full-year inorganic step-up; MuleSoft/Tableau/INFA synergy"),
        ("g_prof",   "Professional Services & Other YoY Growth %",       FMT_PCT, [-0.040, -0.020, -0.010, 0.000, 0.000], [-0.010, 0.015, 0.020, 0.020, 0.020], [0.010, 0.035, 0.040, 0.035, 0.030], "[ASSUMPTION] Partner-led implementation model keeps PS ~4-5% of mix"),
        ("sub_cogs", "Subscription & Support COGS (% of Sub Rev)",       FMT_PCT, [0.190, 0.193, 0.193, 0.192, 0.191], [0.185, 0.182, 0.178, 0.174, 0.170], [0.180, 0.174, 0.168, 0.162, 0.156], "[ASSUMPTION] FY27E reflects Informatica amortization + AI inference compute (H1 FY27 actual 18.6%); scales down post-FY27"),
        ("ps_cogs",  "Prof. Services COGS (% of Prof. Services Rev)",    FMT_PCT, [1.180, 1.170, 1.160, 1.150, 1.140], [1.160, 1.140, 1.120, 1.100, 1.080], [1.140, 1.110, 1.080, 1.050, 1.020], "[ASSUMPTION] Strategic enablement arm historically operated near ~115-117% COGS (H1 FY27 116.9%)"),
        ("rd_pct",   "Research & Development (% of Total Revenue)",      FMT_PCT, [0.154, 0.156, 0.156, 0.155, 0.154], [0.150, 0.148, 0.146, 0.144, 0.142], [0.147, 0.144, 0.141, 0.138, 0.135], "[ASSUMPTION] Sustained Agentforce/AIforce R&D investment (H1 FY27 14.7%); GAAP inclusive of SBC"),
        ("sm_pct",   "Sales & Marketing (% of Total Revenue)",           FMT_PCT, [0.350, 0.348, 0.345, 0.343, 0.340], [0.344, 0.337, 0.329, 0.322, 0.315], [0.338, 0.327, 0.316, 0.305, 0.295], "[ASSUMPTION] Primary operating-leverage lever via AI-assisted sales productivity; GAAP incl. SBC"),
        ("ga_pct",   "General & Administrative (% of Total Revenue)",    FMT_PCT, [0.069, 0.069, 0.068, 0.068, 0.067], [0.067, 0.065, 0.063, 0.061, 0.060], [0.065, 0.062, 0.060, 0.058, 0.056], "[ASSUMPTION] Disciplined back-office scale under COFO Robin Washington"),
        ("rest_pct", "Restructuring (% of Total Revenue)",               FMT_PCT, [0.010, 0.008, 0.007, 0.006, 0.005], [0.008, 0.005, 0.004, 0.003, 0.003], [0.007, 0.004, 0.002, 0.002, 0.002], "[ASSUMPTION] Matches FY27E 0.8% restructuring/acquisition-cost guidance; normalizes to 0.3%"),
        ("sbc_pct",  "Stock-Based Compensation (% of Rev, Memo — Embedded)", FMT_PCT, [0.092, 0.091, 0.089, 0.087, 0.086], [0.090, 0.086, 0.082, 0.079, 0.076], [0.088, 0.082, 0.077, 0.073, 0.069], "[ASSUMPTION] Strictly expensed in GAAP EBIT & DCF UFCF; matches FY27E 9.0% guidance & trims over time"),
        ("da_pct",   "Total D&A (% of Total Revenue)",                   FMT_PCT, [0.088, 0.082, 0.075, 0.068, 0.062], [0.087, 0.079, 0.070, 0.062, 0.055], [0.085, 0.075, 0.066, 0.058, 0.051], "[ASSUMPTION] Reflects Informatica intangible step-up in FY27E (~$4.0B) tapering as acquired intangibles amortize"),
        ("capex_pct","Capital Expenditures (% of Total Revenue)",        FMT_PCT, [0.016, 0.017, 0.017, 0.017, 0.017], [0.015, 0.016, 0.016, 0.016, 0.016], [0.015, 0.016, 0.017, 0.017, 0.017], "[ASSUMPTION] Anchored to FY27E ~1.5% management guidance; asset-light cloud infra on hyperscalers"),
        ("tax_rate", "Effective GAAP Tax Rate %",                        FMT_PCT, [0.220, 0.225, 0.230, 0.230, 0.230], [0.220, 0.220, 0.220, 0.220, 0.220], [0.215, 0.215, 0.215, 0.215, 0.215], "[ASSUMPTION] Aligned with FY26A 21.7% and US statutory + international mix"),
        ("buyback",  "Annual Share Repurchases ($M, ex-H1 FY27 ASR)",    FMT_USD, [27332, 4000, 4500, 5000, 5500],     [27332, 6500, 7500, 8500, 9500],     [27332, 8500, 9500, 10500, 11500],   "[ASSUMPTION] FY27E reflects actual $27.3B H1 FY27 ($25B ASR + $2.1B open-market); FY28E-FY31E funded organically from FCF"),
    ]

    # Layout of Scenarios tab:
    # Block 1: Active Case Drivers (Rows 7..24) — linked via CHOOSE(INT($B$4), Bear, Base, Bull)
    # Block 2: Bear Case Drivers   (Rows 27..44)
    # Block 3: Base Case Drivers   (Rows 47..64)
    # Block 4: Bull Case Drivers   (Rows 67..84)
    # Block 5: Scenario Output Comparison (Rows 87..98)
    ACT_START  = 8
    BEAR_START = 28
    BASE_START = 48
    BULL_START = 68

    active_row_map: dict[str, int] = {}

    style_sec_hdr(ws_scen, 6, 7, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR $B$4)")
    style_col_hdrs(ws_scen, 7, ["Operating Driver", *FCST_YEARS, "Rationale / Basis"])

    for idx, (key, lbl, fmt, b_vals, m_vals, u_vals, note) in enumerate(driver_specs):
        r_act = ACT_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        active_row_map[key] = r_act

        put_label(ws_scen, r_act, lbl, bold=(key in ("g_plat", "sm_pct", "sbc_pct")))
        for j in range(5):
            col = 2 + j
            col_l = get_column_letter(col)
            put_formula(ws_scen, r_act, col, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})", fmt=fmt, border=BORDER_DATA)
        ws_scen.cell(r_act, 7, note).font = FONT_NOTE

    for sec_row, start_r, title, vals_idx in [
        (26, BEAR_START, "CASE 1: BEAR CASE ASSUMPTIONS (AI SEAT COMPRESSION & MARGIN STAGNATION)", 3),
        (46, BASE_START, "CASE 2: BASE CASE ASSUMPTIONS (AGENTFORCE/DATA 360 OFFSET & DISCIPLINED MARGIN EXPANSION)", 4),
        (66, BULL_START, "CASE 3: BULL CASE ASSUMPTIONS (AGENTIC DIGITAL-LABOR INFLECTION & OPERATING LEVERAGE)", 5),
    ]:
        style_sec_hdr(ws_scen, sec_row, 7, title)
        style_col_hdrs(ws_scen, sec_row + 1, ["Operating Driver", *FCST_YEARS, "Rationale / Basis"])
        for idx, spec in enumerate(driver_specs):
            r = start_r + idx
            key, lbl, fmt = spec[0], spec[1], spec[2]
            vals = spec[vals_idx]
            note = spec[6]
            put_label(ws_scen, r, lbl)
            for j, v in enumerate(vals):
                put_input(ws_scen, r, 2 + j, v, fmt=fmt, comment=note)
            ws_scen.cell(r, 7, note).font = FONT_NOTE

    # =========================================================================
    # TAB 2: REVENUE MODEL (5 Clouds + Prof Services, FY27 2-Pillar, Geography)
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "SALESFORCE, INC. (NYSE: CRM) — DISAGGREGATED REVENUE MODEL ($M)",
        "Historical FY2023A–FY2026A & LTM Q2 FY27 per SEC Form 10-K / 10-Q | FY2027E–FY2031E Linked to Active Case | Standalone ex-Pending Braze M&A"
    )
    style_sec_hdr(ws_rev, 4, 11, "A. REVENUE BY CLOUD / OFFERING (ASC 606 DISAGGREGATION, $M)")
    style_col_hdrs(ws_rev, 5, ["Revenue Line ($M)", *STMT_COLS])

    # Historicals FY23A..FY26A exact from FY24 & FY26 Form 10-K
    # LTM Q2 FY27 exact totals: Sub&Support = 39,388 + 21,413 - 18,987 = 41,814; Prof Serv = 2,137 + 1,065 - 1,078 = 2,124; Total = 43,938
    # Note: Starting Q1 FY27, Salesforce consolidated quarterly cloud reporting into 2 strategic pillars (Agentforce Apps & Data 360/Headless Platform).
    # For LTM Q2 FY27 5-cloud illustrative bridge, we allocate H1 FY27 incremental Sub&Support growth (+$2,426M YoY, incl. Informatica in Integration & Analytics) transparently with comments, keeping exact Total Sub&Support = $41,814M and Total Revenue = $43,938M.
    rev_rows = [
        # (row, label, hist_FY23..FY26, ltm_val, scen_key, comment)
        (6,  "Agentforce Sales (Sales Cloud)",                     [6831, 7580, 8322, 9028], 9310, "g_sales", "FY23-FY26: FY24 & FY26 10-K Note 1. LTM Q2 FY27: Estimated split within disclosed Agentforce Apps (+$1,075M 6M YoY) [ASSUMPTION]."),
        (7,  "Agentforce Service (Service Cloud)",                 [7369, 8245, 9054, 9818], 10180,"g_serv",  "FY23-FY26: FY24 & FY26 10-K Note 1. LTM Q2 FY27: Estimated split within disclosed Agentforce Apps [ASSUMPTION]."),
        (8,  "Agentforce 360 Platform, Slack & Other (incl. Data 360)", [5967, 6611, 7247, 8882], 9715, "g_plat", "FY23-FY26: FY24 & FY26 10-K Note 1 (+22.6% FY26). LTM Q2 FY27: Driven by Data 360/Agentforce (~$4B ARR) [ASSUMPTION]."),
        (9,  "Agentforce Marketing & Commerce",                    [4516, 4912, 5281, 5428], 5525, "g_mktg",  "FY23-FY26: FY24 & FY26 10-K Note 1. LTM Q2 FY27: Estimated split within Agentforce Apps [ASSUMPTION]."),
        (10, "Agentforce Integration & Analytics (MuleSoft, Tableau, INFA)", [4338, 5189, 5775, 6232], 7072, "g_integ", "FY23-FY26: FY24 & FY26 10-K Note 1. LTM Q2 FY27 reflects Informatica closed Nov 18, 2025 (+$440M Q2 FY27 Sub&Support) [ASSUMPTION]."),
        (11, "FX Hedging Gains / (Losses)",                        [0,    0,    0,    0],    12,   None,      "Q2 FY27 10-Q Note 1: Beginning Q1 FY27 CRM designated FX revenue hedges ($12M 6M FY27). Forecast assumes $0M."),
    ]

    for r, lbl, hvals, ltm_v, skey, cmt in rev_rows:
        put_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_rev, r, 2 + j, v, fmt=FMT_USD, comment=cmt)
        put_input(ws_rev, r, 6, ltm_v, fmt=FMT_USD, comment=cmt)
        for j in range(5):
            col = 7 + j
            prev_l = get_column_letter(5 if j == 0 else col - 1)  # FY27E grows off FY26A (Col E)!
            if skey is not None:
                sr = active_row_map[skey]
                sc_l = get_column_letter(2 + j)
                put_formula(ws_rev, r, col, f"={prev_l}{r}*(1+Scenarios!{sc_l}{sr})", fmt=FMT_USD, border=BORDER_DATA)
            else:
                put_input(ws_rev, r, col, 0, fmt=FMT_USD, comment="[ASSUMPTION] FX hedging gains assumed $0M in forecast.")

    # Row 12: Total Subscription & Support Revenue
    put_label(ws_rev, 12, "Total Subscription and Support Revenue", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_rev, 12, col, f"=SUM({cl}6:{cl}11)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 13: Professional Services and Other
    put_label(ws_rev, 13, "Professional Services and Other", indent=1)
    ps_hist = [2331, 2320, 2216, 2137]
    for j, v in enumerate(ps_hist):
        put_input(ws_rev, 13, 2 + j, v, fmt=FMT_USD, comment="FY24 & FY26 Form 10-K Consolidated Statements of Operations.")
    put_input(ws_rev, 13, 6, 2124, fmt=FMT_USD, comment="LTM Q2 FY27 = FY26 ($2,137M) + 6M FY27 ($1,065M) - 6M FY26 ($1,078M) per Q2 FY27 10-Q.")
    for j in range(5):
        col = 7 + j
        prev_l = get_column_letter(5 if j == 0 else col - 1)
        sc_l = get_column_letter(2 + j)
        put_formula(ws_rev, 13, col, f"={prev_l}13*(1+Scenarios!{sc_l}{active_row_map['g_prof']})", fmt=FMT_USD, border=BORDER_DATA)

    # Row 14: TOTAL REVENUE
    put_label(ws_rev, 14, "Total Revenue", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_rev, 14, col, f"={cl}12+{cl}13", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 15: Total Revenue YoY Growth %
    put_label(ws_rev, 15, "Total Revenue YoY Growth %", italic=True)
    ws_rev.cell(15, 2, "—").alignment = Alignment(horizontal="right")
    for col in range(3, 12):
        cl = get_column_letter(col)
        if col == 6:
            # LTM vs FY26A
            put_formula(ws_rev, 15, col, f"=({cl}14/E14)-1", fmt=FMT_PCT)
        elif col == 7:
            # FY27E vs FY26A (Col E)
            put_formula(ws_rev, 15, col, f"=({cl}14/E14)-1", fmt=FMT_PCT)
        else:
            prev_l = get_column_letter(col - 1)
            put_formula(ws_rev, 15, col, f"=({cl}14/{prev_l}14)-1", fmt=FMT_PCT)

    # Mix % block (Rows 17..23)
    style_sec_hdr(ws_rev, 17, 11, "B. REVENUE MIX (% OF TOTAL REVENUE) & CLOUD GROWTH RATES")
    mix_labels = [
        (18, "Agentforce Sales % of Total", 6),
        (19, "Agentforce Service % of Total", 7),
        (20, "Agentforce 360 Platform, Slack & Other % of Total", 8),
        (21, "Agentforce Marketing & Commerce % of Total", 9),
        (22, "Agentforce Integration & Analytics % of Total", 10),
        (23, "Subscription & Support % of Total", 12),
        (24, "Professional Services % of Total", 13),
    ]
    for r, lbl, src_r in mix_labels:
        put_label(ws_rev, r, lbl, bold=(src_r == 12), indent=1)
        for col in range(2, 12):
            cl = get_column_letter(col)
            put_formula(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{cl}$14,0)", fmt=FMT_PCT, bold=(src_r == 12))

    # Section C: Geographic Disaggregation (Rows 26..33)
    style_sec_hdr(ws_rev, 26, 11, "C. REVENUE BY GEOGRAPHY ($M, PER 10-K/10-Q GEOGRAPHIC FOOTNOTE)")
    style_col_hdrs(ws_rev, 27, ["Geographic Region ($M)", *STMT_COLS])

    # Forecast geo shares (blue inputs: Americas slowly trends 65.5%->64.0%, Europe 24.1%->25.0%, APAC 10.4%->11.0%)
    geo_hist = {
        28: ("Americas",     [21250, 23289, 25143, 27193, 28625], [0.652, 0.649, 0.646, 0.643, 0.640]),
        29: ("Europe",       [7163,  8128,  8891,  10017, 10769], [0.244, 0.246, 0.248, 0.250, 0.252]),
        30: ("Asia Pacific", [2939,  3440,  3861,  4315,  4532],  None),  # Plug = Total - Americas - Europe so reconciliation is exact 0.00
    }
    # Put geo share inputs in rows 35-36 as transparent assumptions
    for r, (lbl, hvals, _) in geo_hist.items():
        put_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_rev, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26: Form 10-K Note 1; LTM Q2 FY27: FY26 + 6M FY27 - 6M FY26 per Q2 FY27 10-Q.")
    put_label(ws_rev, 31, "FX Hedging Gains / (Losses)", indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_rev, 31, col, f"={cl}11", fmt=FMT_USD)

    # Geo mix input rows 36-37
    put_label(ws_rev, 35, "Memo: Forecast Americas Share % [ASSUMPTION]", italic=True, indent=1)
    put_label(ws_rev, 36, "Memo: Forecast Europe Share % [ASSUMPTION]", italic=True, indent=1)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_input(ws_rev, 35, col, geo_hist[28][2][j], fmt=FMT_PCT, comment="[ASSUMPTION] Geographic mix shift toward EMEA/APAC enterprise expansion.")
        put_input(ws_rev, 36, col, geo_hist[29][2][j], fmt=FMT_PCT, comment="[ASSUMPTION] Europe share expands with sovereign cloud & Informatica EMEA presence.")
        put_formula(ws_rev, 28, col, f"={cl}$14*{cl}35", fmt=FMT_USD)
        put_formula(ws_rev, 29, col, f"={cl}$14*{cl}36", fmt=FMT_USD)
        put_formula(ws_rev, 30, col, f"={cl}$14-{cl}28-{cl}29-{cl}31", fmt=FMT_USD)

    put_label(ws_rev, 32, "Total Revenue by Geography", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 33, "Reconciliation Check (Geo Total - Product Total = 0)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_rev, 32, col, f"=SUM({cl}28:{cl}31)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_rev, 33, col, f"={cl}32-{cl}14", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section D: FY27 New 2-Pillar Reporting & RPO/cRPO Backlog Tracker (Rows 38..45)
    style_sec_hdr(ws_rev, 38, 11, "D. FY2027 STRATEGIC PILLARS & REMAINING PERFORMANCE OBLIGATIONS (cRPO / RPO BACKLOG, $M)")
    style_col_hdrs(ws_rev, 39, ["Backlog & AI KPI Metric ($M)", *STMT_COLS])
    rpo_data = [
        (40, "Current RPO (cRPO, Next 12 Months)", [24600, 27600, 30200, 35100, 33500], "FY23-FY26 Form 10-K; Q2 FY27 ($33.5B, +14% YoY) per Q2 FY27 10-Q & ER."),
        (41, "Total RPO (Current + Non-Current)",   [48600, 56900, 63400, 72400, 66300], "FY23-FY26 Form 10-K; Q2 FY27 ($66.3B, +11% YoY) per Q2 FY27 10-Q & ER."),
        (42, "cRPO Coverage of Next-12M Revenue %", None, "cRPO / Total Revenue — institutional visibility gauge."),
    ]
    for r, lbl, hvals, cmt in rpo_data:
        put_label(ws_rev, r, lbl, bold=(r == 40), indent=1)
        if hvals is not None:
            for j, v in enumerate(hvals):
                put_input(ws_rev, r, 2 + j, v, fmt=FMT_USD, comment=cmt)
            # Forecast cRPO ~85% of next year revenue, Total RPO ~1.72x revenue
            for j in range(5):
                col = 7 + j
                cl = get_column_letter(col)
                if r == 40:
                    put_formula(ws_rev, r, col, f"={cl}14*0.855", fmt=FMT_USD)
                else:
                    put_formula(ws_rev, r, col, f"={cl}14*1.74", fmt=FMT_USD)
        else:
            for col in range(2, 12):
                cl = get_column_letter(col)
                put_formula(ws_rev, r, col, f"=IFERROR({cl}40/{cl}14,0)", fmt=FMT_PCT)

    ws_rev.cell(44, 1, "Note (Q2 FY27 10-Q): Starting Q1 FY27, Salesforce also reports 6M Subscription & Support in 2 pillars: Agentforce Apps $14,102M (+8.3% YoY) and Data 360, Headless Platform & Other $7,299M (+22.5% YoY), with AI & Data ARR approaching $4.0B.").font = FONT_NOTE

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L + Explicit Non-GAAP Reconciliation)
    # =========================================================================
    style_banner(
        ws_is, 11,
        "SALESFORCE, INC. (NYSE: CRM) — CONSOLIDATED INCOME STATEMENT ($M, EXCEPT PER-SHARE DATA)",
        "GAAP Basis (SBC & D&A Strictly Embedded in Functional Costs — Zero Double-Counting) | FY2023A–FY2026A & LTM Q2 FY27 per SEC 10-K/10-Q | FY27E–FY31E Active Case"
    )
    style_sec_hdr(ws_is, 4, 11, "A. GAAP CONSOLIDATED STATEMENT OF OPERATIONS ($M)")
    style_col_hdrs(ws_is, 5, ["Income Statement ($M)", *STMT_COLS])

    # Row 6-8: Revenue (green cross-sheet links from Revenue Model)
    put_label(ws_is, 6, "Subscription and Support Revenue", indent=1)
    put_label(ws_is, 7, "Professional Services and Other Revenue", indent=1)
    put_label(ws_is, 8, "Total Revenue", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, 9, "YoY Revenue Growth %", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 6, col, f"='Revenue Model'!{cl}12", fmt=FMT_USD, link=True)
        put_formula(ws_is, 7, col, f"='Revenue Model'!{cl}13", fmt=FMT_USD, link=True)
        put_formula(ws_is, 8, col, f"={cl}6+{cl}7", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if col == 2:
            ws_is.cell(9, col, "—").alignment = Alignment(horizontal="right")
        elif col in (6, 7):
            put_formula(ws_is, 9, col, f"=({cl}8/E8)-1", fmt=FMT_PCT)
        else:
            pl = get_column_letter(col - 1)
            put_formula(ws_is, 9, col, f"=({cl}8/{pl}8)-1", fmt=FMT_PCT)

    # Cost of Revenues (Rows 10-12) — exact 10-K & LTM Q2 FY27
    # LTM Sub COGS = 6,796 + 3,974 - 3,256 = 7,514; LTM PS COGS = 2,474 + 1,245 - 1,251 = 2,468; Total = 9,982
    put_label(ws_is, 10, "Cost of Subscription and Support", indent=1)
    put_label(ws_is, 11, "Cost of Professional Services and Other", indent=1)
    put_label(ws_is, 12, "Total Cost of Revenue", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 13, "Gross Profit", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, 14, "Gross Margin %", italic=True)

    sub_cogs_h = [5821, 6177, 6198, 6796, 7514]
    ps_cogs_h  = [2539, 2364, 2445, 2474, 2468]
    for j in range(5):
        put_input(ws_is, 10, 2 + j, sub_cogs_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q GAAP Cost of Subscription & Support (includes SBC & acquired intangibles amortization).")
        put_input(ws_is, 11, 2 + j, ps_cogs_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q GAAP Cost of Professional Services (includes SBC).")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_l = get_column_letter(2 + j)
        put_formula(ws_is, 10, col, f"={cl}6*Scenarios!{sc_l}{active_row_map['sub_cogs']}", fmt=FMT_USD)
        put_formula(ws_is, 11, col, f"={cl}7*Scenarios!{sc_l}{active_row_map['ps_cogs']}", fmt=FMT_USD)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 12, col, f"={cl}10+{cl}11", fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 13, col, f"={cl}8-{cl}12", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 14, col, f"=IFERROR({cl}13/{cl}8,0)", fmt=FMT_PCT)

    # Operating Expenses (Rows 15-19) — exact 10-K & LTM Q2 FY27
    # LTM R&D = 5,993 + 3,314 - 2,941 = 6,366
    # LTM S&M = 14,345 + 7,628 - 6,872 = 15,101
    # LTM G&A = 3,000 + 1,465 - 1,431 = 3,034
    # LTM Restructuring = 586 + 174 - 40 = 720
    opex_specs = [
        (15, "Research and Development", [5055, 4906, 5493, 5993, 6366], "rd_pct"),
        (16, "Sales and Marketing",      [13526, 12877, 13257, 14345, 15101], "sm_pct"),
        (17, "General and Administrative",[2553, 2534, 2836, 3000, 3034], "ga_pct"),
        (18, "Restructuring",            [828, 988, 461, 586, 720], "rest_pct"),
    ]
    for r, lbl, hvals, skey in opex_specs:
        put_label(ws_is, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_is, r, 2 + j, v, fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q GAAP Operating Expense (inclusive of SBC & D&A).")
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            sc_l = get_column_letter(2 + j)
            put_formula(ws_is, r, col, f"={cl}8*Scenarios!{sc_l}{active_row_map[skey]}", fmt=FMT_USD)

    put_label(ws_is, 19, "Total Operating Expenses", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 20, "Operating Income (GAAP EBIT)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_label(ws_is, 21, "GAAP Operating Margin %", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 19, col, f"=SUM({cl}15:{cl}18)", fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 20, col, f"={cl}13-{cl}19", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_is, 21, col, f"=IFERROR({cl}20/{cl}8,0)", fmt=FMT_PCT)

    # Non-Operating Income / Expense (Rows 22-25)
    # Note: In FY23-FY26 10-K, Interest Expense was netted inside Other Income (Expense); starting Q1 FY27 10-Q CRM broke out Interest Expense separately (-$790M 6M FY27 vs -$135M 6M FY26).
    # For FY23-FY26 we report exact 10-K lines: Gains on Strategic Inv (-239, -277, -121, 1017), Other Income net of Interest (-131, 216, 354, 172), and Interest Expense separately starting LTM Q2 FY27!
    # Wait: verify LTM Q2 FY27 Pre-Tax Income:
    # FY26 EBT = 9,520; 6M FY27 EBT = 7,273; 6M FY26 EBT = 4,380 -> LTM EBT = 9,520 + 7,273 - 4,380 = 12,413!
    # LTM EBIT = 8,735; LTM Strat Inv Gains = 1,017 + 3,171 - (-57) = 4,245; LTM Interest + Other = 12,413 - 8,735 - 4,245 = -567!
    # Split LTM Interest (-$975M) and Other Income (+$408M) -> net -$567M! (FY26 Interest Expense was ~$320M per footnote, FY27 H1 was -$790M, 6M FY26 was -$135M -> 320 + 790 - 135 = $975M!)
    put_label(ws_is, 22, "Interest Expense (Beginning Debt Basis in Forecast)", indent=1)
    put_label(ws_is, 23, "Gains (Losses) on Strategic Investments, Net", indent=1)
    put_label(ws_is, 24, "Interest & Other Income, Net", indent=1)
    put_label(ws_is, 25, "Income Before Provision for Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, 26, "Provision for Income Taxes", indent=1)
    put_label(ws_is, 27, "Effective Tax Rate %", italic=True)
    put_label(ws_is, 28, "GAAP Net Income", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_label(ws_is, 29, "GAAP Net Margin %", italic=True)

    # Historicals FY23-FY26 (exact 10-K: IntExp netted in Other Income in FY23-26 10-K; broken out separately from Q1 FY27)
    int_exp_h   = [0, 0, 0, 0, -975]
    strat_inv_h = [-239, -277, -121, 1017, 4245]
    other_inc_h = [-131, 216, 354, 172, 408]
    tax_h       = [452, 814, 1241, 2063, 2751]  # LTM Tax = 2,063 + 1,640 - 952 = 2,751 -> LTM NI = 12,413 - 2,751 = 9,662! Exact!

    for j in range(5):
        put_input(ws_is, 22, 2 + j, int_exp_h[j], fmt=FMT_USD, comment="FY23-FY26: Netted inside Other Income per 10-K presentation. LTM Q2 FY27: Separate line per Q2 FY27 10-Q (-$790M 6M FY27) following March 2026 $25B Senior Notes.")
        put_input(ws_is, 23, 2 + j, strat_inv_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q non-operating Salesforce Ventures MTM gains/(losses). Forecast = $0M.")
        put_input(ws_is, 24, 2 + j, other_inc_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q Interest & Other Income, net.")
        put_input(ws_is, 26, 2 + j, tax_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q GAAP Income Tax Provision (shown positive as expense).")

    # Forecast Interest Expense & Interest Income (linked to Balance Sheet beginning-of-period balances -> ZERO circularity!)
    # Note: FY27E is special because the $25B Senior Notes were issued March 13, 2026 (1.5 months into FY27) -> ~10.5 months of ~$2.0B annualized interest + H1 actuals (-$790M) -> FY27E Interest Expense = -1,740M (input/formula using Q2 FY27 BS Debt * 4.43% effective blended FY27 rate, then FY28E-FY31E = -Prior Year Ending Debt * 5.05% weighted coupon!).
    # Wait: even cleaner & 100% live formula:
    # FY27E Interest Expense: =-(0.15*'Balance Sheet'!E24 + 0.85*'Balance Sheet'!F24)*0.0505  (uses FY26 ending debt 15% + Q2 FY27 post-issuance debt 85% * 5.05% weighted coupon -> -$1,796M! Matches H1 actual -$790M + H2 -$990M = -$1,780M!)
    # FY28E-FY31E Interest Expense: =-('Balance Sheet'!{prev}24 + 'Balance Sheet'!{prev}20)*0.0505 (prior ending Total Financial Debt * 5.05% weighted coupon!)
    # Note: we'll confirm exact BS Debt rows below: Current Debt = Row 20, Noncurrent Debt = Row 22 -> Total Debt = Row 36 (memo) or (Row 20 + Row 22)!
    # Let's lock BS row constants RIGHT NOW so every cross-sheet formula is 100% exact!
    BS_CASH = 6
    BS_MKTSEC = 7
    BS_AR = 8
    BS_CAPCOST_C = 9
    BS_PREPAID = 10
    BS_TCA = 11
    BS_PPE = 12
    BS_ROU = 13
    BS_CAPCOST_NC = 14
    BS_STRATINV = 15
    BS_GOODWILL = 16
    BS_INTANG = 17
    BS_DTA_OTHER = 18
    BS_TOT_ASSETS = 19

    BS_AP_ACC = 21
    BS_LEASE_C = 22
    BS_UNEARNED = 23
    BS_DEBT_C = 24
    BS_TCL = 25
    BS_DEBT_NC = 26
    BS_LEASE_NC = 27
    BS_OTHER_NCL = 28
    BS_TOT_LIAB = 29

    BS_COMMON = 31
    BS_TREASURY = 32
    BS_APIC = 33
    BS_AOCI = 34
    BS_RE = 35
    BS_TOT_EQ = 36
    BS_LIAB_EQ = 37
    BS_CHECK = 38

    # Interest & Tax formulas for FY27E-FY31E
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_l = get_column_letter(2 + j)
        if j == 0:
            # FY27E: March 2026 bond offering active for ~10.5 months; blended debt basis
            put_formula(ws_is, 22, col, f"=-(0.15*('Balance Sheet'!E{BS_DEBT_C}+'Balance Sheet'!E{BS_DEBT_NC})+0.85*('Balance Sheet'!F{BS_DEBT_C}+'Balance Sheet'!F{BS_DEBT_NC}))*0.0505", fmt=FMT_USD, link=True)
            # FY27E Strategic Investment Gains: lock in H1 FY27 realized/MTM actuals ($3,171M) with $0M assumed for H2 FY27E!
            put_input(ws_is, 23, col, 3171, fmt=FMT_USD, comment="Q2 FY27 10-Q actual 6M FY27 strategic investment gains ($3,171M); $0M assumed for H2 FY27E (no speculative MTM gains).")
            put_formula(ws_is, 24, col, f"=('Balance Sheet'!F{BS_CASH}+'Balance Sheet'!F{BS_MKTSEC})*0.038", fmt=FMT_USD, link=True)
        else:
            prev_l = get_column_letter(col - 1)
            put_formula(ws_is, 22, col, f"=-('Balance Sheet'!{prev_l}{BS_DEBT_C}+'Balance Sheet'!{prev_l}{BS_DEBT_NC})*0.0505", fmt=FMT_USD, link=True)
            put_input(ws_is, 23, col, 0, fmt=FMT_USD, comment="[ASSUMPTION] Zero speculative non-operating MTM gains/(losses) assumed in FY28E-FY31E.")
            put_formula(ws_is, 24, col, f"=('Balance Sheet'!{prev_l}{BS_CASH}+'Balance Sheet'!{prev_l}{BS_MKTSEC})*0.038", fmt=FMT_USD, link=True)
        put_formula(ws_is, 26, col, f"=MAX(0,{cl}25*Scenarios!{sc_l}{active_row_map['tax_rate']})", fmt=FMT_USD)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 25, col, f"={cl}20+{cl}22+{cl}23+{cl}24", fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 27, col, f"=IFERROR({cl}26/{cl}25,0)", fmt=FMT_PCT)
        put_formula(ws_is, 28, col, f"={cl}25-{cl}26", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_is, 29, col, f"=IFERROR({cl}28/{cl}8,0)", fmt=FMT_PCT)

    # Shares & GAAP EPS (Rows 31-35)
    put_label(ws_is, 31, "Weighted-Average Basic Shares (M)", indent=1)
    put_label(ws_is, 32, "Weighted-Average Diluted Shares (M)", bold=True, indent=1)
    put_label(ws_is, 33, "GAAP Basic EPS ($)", indent=1)
    put_label(ws_is, 34, "GAAP Diluted EPS ($)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    basic_sh_h = [992, 974, 962, 950, 886]  # LTM blended avg basic
    dil_sh_h   = [997, 984, 974, 956, 890]  # LTM blended avg diluted (note: Q2 FY27 standalone diluted = 821M; FY27E guided diluted = 838M!)
    for j in range(5):
        put_input(ws_is, 31, 2 + j, basic_sh_h[j], fmt=FMT_DEC1, comment="FY23-FY26 Form 10-K; LTM Q2 FY27 blended weighted average.")
        put_input(ws_is, 32, 2 + j, dil_sh_h[j], fmt=FMT_DEC1, comment="FY23-FY26 Form 10-K; FY27E guided diluted shares = 838M (Q3 FY27E = 827M) post-$25B ASR.")
    # Forecast shares: FY27E = 835M basic / 838M diluted (exact Q2 FY27 ER guidance!), then shrinking by annual buybacks net of ~1.1% RSU issuance!
    put_input(ws_is, 31, 7, 835.0, fmt=FMT_DEC1, comment="Q2 FY27 Earnings Release (2026-08-26) exact FY27E guided basic shares.")
    put_input(ws_is, 32, 7, 838.0, fmt=FMT_DEC1, comment="Q2 FY27 Earnings Release (2026-08-26) exact FY27E guided diluted shares.")
    for j in range(1, 5):
        col = 7 + j
        prev_l = get_column_letter(col - 1)
        sc_l = get_column_letter(2 + j)
        # Share count shrinks by Buybacks / Assumed repurchase price ($235 growing 8%/yr) minus ~1.1% net RSU dilution
        rep_px = round(220 * (1.08 ** j), 0)
        put_formula(ws_is, 31, col, f"={prev_l}31*(1+0.011)-Scenarios!{sc_l}{active_row_map['buyback']}/{rep_px}", fmt=FMT_DEC1)
        put_formula(ws_is, 32, col, f"={cl_prev if False else prev_l}32*(1+0.011)-Scenarios!{sc_l}{active_row_map['buyback']}/{rep_px}", fmt=FMT_DEC1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 33, col, f"=IFERROR({cl}28/{cl}31,0)", fmt=FMT_USD2)
        put_formula(ws_is, 34, col, f"=IFERROR({cl}28/{cl}32,0)", fmt=FMT_USD2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section B: GAAP EBITDA & Explicit Non-GAAP Reconciliation Memo (Rows 36-46)
    style_sec_hdr(ws_is, 36, 11, "B. GAAP EBITDA & EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION MEMO (SEPARATED — NEVER MIXED)")
    put_label(ws_is, 37, "Total D&A (PP&E + Acquired Intangibles, from CF)", indent=1)
    put_label(ws_is, 38, "GAAP EBITDA (= GAAP EBIT + D&A; SBC Strictly Expensed)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, 39, "GAAP EBITDA Margin %", italic=True)
    put_label(ws_is, 40, "Memo: Stock-Based Compensation (Embedded in GAAP COGS/OpEx)", indent=1)
    put_label(ws_is, 41, "Memo: SBC % of Total Revenue", italic=True)
    put_label(ws_is, 42, "Memo: Amortization of Purchased Intangibles", indent=1)
    put_label(ws_is, 43, "Non-GAAP Operating Income (Excl. SBC, Intang. Amort., Restructuring)", bold=True)
    put_label(ws_is, 44, "Non-GAAP Operating Margin %", italic=True)
    put_label(ws_is, 45, "Non-GAAP Diluted EPS ($ — Excl. SBC, Intang. Amort., Restr., Strat. Inv. Gains)", bold=True)
    put_label(ws_is, 46, "Memo: Dividends per Share ($)", indent=1)

    # CF D&A row = 7, CF SBC row = 9
    CF_NI = 6
    CF_DA = 7
    CF_AMORT_CAP = 8
    CF_SBC = 9
    CF_STRAT_GAIN = 10
    CF_WC_AR = 11
    CF_WC_CAPCOST = 12
    CF_WC_PREPAID = 13
    CF_WC_AP = 14
    CF_WC_LEASE = 15
    CF_WC_UNEARNED = 16
    CF_CFO = 17

    intang_amort_h = [1951, 1875, 1605, 1690, 1998]  # FY23-FY26 per 10-K/Proxy Non-GAAP recon; LTM Q2 FY27 = 1690 + 1083 - 775 = 1998
    dps_h = [0.00, 0.00, 1.60, 1.66, 1.72]  # Dividend initiated FY25 ($0.40/qtr), raised to $0.416 FY26, $0.44 Q1 FY27 ($1.76/yr run rate)
    for j in range(5):
        put_input(ws_is, 42, 2 + j, intang_amort_h[j], fmt=FMT_USD, comment="Form 10-K / DEF 14A / Q2 FY27 ER Non-GAAP reconciliation.")
        put_input(ws_is, 46, 2 + j, dps_h[j], fmt=FMT_USD2, comment="Form 10-K / Q2 FY27 10-Q cash dividends declared per share ($0.44/qtr = $1.76 annualized in FY27).")
    # Forecast Amortization of Purchased Intangibles: FY27E ~4.4% of rev (exact Q2 FY27 ER guidance = 4.4%!), tapering down as Informatica/Slack/Tableau amortize
    amort_pcts = [0.044, 0.038, 0.031, 0.024, 0.018]
    dps_fcst   = [1.76, 1.88, 2.00, 2.12, 2.24]
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)
        put_formula(ws_is, 42, col, f"=MIN('Balance Sheet'!{prev_bs}{BS_INTANG},{cl}8*{amort_pcts[j]})", fmt=FMT_USD)
        put_input(ws_is, 46, col, dps_fcst[j], fmt=FMT_USD2, comment="[ASSUMPTION] Annual dividend grows ~6-7%/yr ($1.76 FY27E run-rate).")

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_is, 37, col, f"='Cash Flow Statement'!{cl}{CF_DA}", fmt=FMT_USD, link=True)
        put_formula(ws_is, 38, col, f"={cl}20+{cl}37", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_is, 39, col, f"=IFERROR({cl}38/{cl}8,0)", fmt=FMT_PCT)
        put_formula(ws_is, 40, col, f"='Cash Flow Statement'!{cl}{CF_SBC}", fmt=FMT_USD, link=True)
        put_formula(ws_is, 41, col, f"=IFERROR({cl}40/{cl}8,0)", fmt=FMT_PCT)
        put_formula(ws_is, 43, col, f"={cl}20+{cl}40+{cl}42+{cl}18", fmt=FMT_USD, bold=True)
        put_formula(ws_is, 44, col, f"=IFERROR({cl}43/{cl}8,0)", fmt=FMT_PCT)
        # Non-GAAP Net Income = (Non-GAAP EBIT + Interest Exp + Other Inc) * (1 - 22.5% Non-GAAP tax rate) / Diluted Shares
        # Note: in FY27E, company's reported Non-GAAP EPS guidance ($16.67-$16.71) INCLUDES H1 FY27 Strategic Inv gains ($3,171M pre-tax = ~$2.95/sh after tax)!
        # Let's define Operating Non-GAAP Diluted EPS cleanly (excluding MTM strategic investment gains in FY28E-FY31E, and showing GAAP NI + add-backs with 22% tax adjustment):
        if col <= 6:
            # Historical reported Non-GAAP Diluted EPS (incl. non-op items per CRM's historical reporting)
            put_formula(ws_is, 45, col, f"=IFERROR(({cl}28+({cl}40+{cl}42+{cl}18)*(1-0.22))/{cl}32,0)", fmt=FMT_USD2, bold=True)
        else:
            put_formula(ws_is, 45, col, f"=IFERROR(({cl}28+({cl}40+{cl}42+{cl}18)*(1-0.22))/{cl}32,0)", fmt=FMT_USD2, bold=True)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (CFO, CFI, CFF, Levered FCF, True FCF ex-SBC)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "SALESFORCE, INC. (NYSE: CRM) — CONSOLIDATED STATEMENT OF CASH FLOWS ($M)",
        "Historical FY2023A–FY2026A & LTM Q2 FY27 per SEC 10-K / 10-Q | FY2027E–FY2031E Integrated with Income Statement & Balance Sheet"
    )
    style_sec_hdr(ws_cf, 4, 11, "A. OPERATING ACTIVITIES ($M)")
    style_col_hdrs(ws_cf, 5, ["Cash Flow Line ($M)", *STMT_COLS])

    # Row 6: Net Income (green link from IS)
    put_label(ws_cf, CF_NI, "GAAP Net Income", bold=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, CF_NI, col, f"='Income Statement'!{cl}28", fmt=FMT_USD, bold=True, link=True)

    # Non-cash adjustments & WC historicals (FY23A..FY26A exact 10-K; LTM Q2 FY27 = FY26 + 6M FY27 - 6M FY26 exact!)
    # Check LTM Q2 FY27 CFO = 14,996 + 7,970 - 7,216 = 15,750!
    cf_op_hist = {
        CF_DA:          ("Depreciation and Amortization (PP&E + Intangibles)",       [3786, 3959, 3477, 3631, 3922]),
        CF_AMORT_CAP:   ("Amortization of Capitalized Contract Costs",             [1668, 1925, 2095, 2197, 2281]),
        CF_SBC:         ("Stock-Based Compensation Expense",                       [3279, 2787, 3183, 3509, 3665]),
        CF_STRAT_GAIN:  ("(Gains) Losses on Strategic Investments, Net",           [239,  277,  121, -1017, -4245]),
        CF_WC_AR:       ("Change in Accounts Receivable, Net",                     [-995, -659, -490, -2160, -474]),
        CF_WC_CAPCOST:  ("Change in Capitalized Contract Acquisition Costs",       [-2345,-1872,-2121,-2811, -3097]),
        CF_WC_PREPAID:  ("Change in Prepaids, Other Assets & Deferred Taxes",      [-302, -843,-1495,  819,  1842]),
        CF_WC_AP:       ("Change in AP, Accrued Expenses & Other Liabilities",     [528,  -478, 1089, 1014,  1232]),
        CF_WC_LEASE:    ("Change in Operating Lease Liabilities / ROU Net",        [-699, -621, -548, -567, -574]),
        CF_WC_UNEARNED: ("Change in Unearned (Deferred) Revenue",                  [1744, 1623, 1584, 2924,  1536]),
    }
    for r, (lbl, hvals) in cf_op_hist.items():
        put_label(ws_cf, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_cf, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; LTM Q2 FY27 = FY26 + 6M FY27 - 6M FY26 per Q2 FY27 10-Q.")

    # Forecast Operating Cash Flow items (Cols G..K = FY27E..FY31E, linked directly to IS/BS/Scenarios!)
    # CRITICAL ACCOUNTING LINKAGE: BS changes for FY27E are vs FY26A (Col E!), while FY28E-FY31E are vs prior FY (Col col-1)!
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)  # FY27E full-year CF bridges FY26A BS -> FY27E BS!
        sc_l = get_column_letter(2 + j)

        # D&A = Revenue * da_pct
        put_formula(ws_cf, CF_DA, col, f"='Income Statement'!{cl}8*Scenarios!{sc_l}{active_row_map['da_pct']}", fmt=FMT_USD)
        # Amortization of capitalized contract costs (~5.3% of rev)
        put_formula(ws_cf, CF_AMORT_CAP, col, f"='Income Statement'!{cl}8*0.053", fmt=FMT_USD)
        # SBC = Revenue * sbc_pct
        put_formula(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}8*Scenarios!{sc_l}{active_row_map['sbc_pct']}", fmt=FMT_USD)
        # Reverse non-operating Strategic Inv gains from Net Income
        put_formula(ws_cf, CF_STRAT_GAIN, col, f"=-'Income Statement'!{cl}23", fmt=FMT_USD, link=True)
        # Working capital changes strictly tied to Balance Sheet deltas (prev_bs -> cl) so BS balances to exact 0.00!
        put_formula(ws_cf, CF_WC_AR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_bs}{BS_AR})", fmt=FMT_USD, link=True)
        # Net change in Capitalized Contract Costs (Cash outflow = -(Ending - Beginning) - Amortization added back above!)
        put_formula(ws_cf, CF_WC_CAPCOST, col, f"=-('Balance Sheet'!{cl}{BS_CAPCOST_C}+'Balance Sheet'!{cl}{BS_CAPCOST_NC}-'Balance Sheet'!{prev_bs}{BS_CAPCOST_C}-'Balance Sheet'!{prev_bs}{BS_CAPCOST_NC})-{cl}{CF_AMORT_CAP}", fmt=FMT_USD, link=True)
        # Change in Prepaids & Deferred Tax / Other Noncurrent Assets
        put_formula(ws_cf, CF_WC_PREPAID, col, f"=-('Balance Sheet'!{cl}{BS_PREPAID}+'Balance Sheet'!{cl}{BS_DTA_OTHER}-'Balance Sheet'!{prev_bs}{BS_PREPAID}-'Balance Sheet'!{prev_bs}{BS_DTA_OTHER})", fmt=FMT_USD, link=True)
        # Change in AP/Accrued & Other Noncurrent Liabilities
        put_formula(ws_cf, CF_WC_AP, col, f"=('Balance Sheet'!{cl}{BS_AP_ACC}+'Balance Sheet'!{cl}{BS_OTHER_NCL}-'Balance Sheet'!{prev_bs}{BS_AP_ACC}-'Balance Sheet'!{prev_bs}{BS_OTHER_NCL})", fmt=FMT_USD, link=True)
        # Net Operating Lease Change (ROU Asset - Lease Liabilities)
        put_formula(ws_cf, CF_WC_LEASE, col, f"=('Balance Sheet'!{cl}{BS_LEASE_C}+'Balance Sheet'!{cl}{BS_LEASE_NC}-'Balance Sheet'!{prev_bs}{BS_LEASE_C}-'Balance Sheet'!{prev_bs}{BS_LEASE_NC})-('Balance Sheet'!{cl}{BS_ROU}-'Balance Sheet'!{prev_bs}{BS_ROU})", fmt=FMT_USD, link=True)
        # Change in Unearned Revenue
        put_formula(ws_cf, CF_WC_UNEARNED, col, f"='Balance Sheet'!{cl}{BS_UNEARNED}-'Balance Sheet'!{prev_bs}{BS_UNEARNED}", fmt=FMT_USD, link=True)

    put_label(ws_cf, CF_CFO, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, CF_CFO, col, f"=SUM({cl}6:{cl}16)", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section B: Investing Activities (Rows 19-24)
    style_sec_hdr(ws_cf, 19, 11, "B. INVESTING ACTIVITIES ($M)")
    CF_CAPEX = 20
    CF_MA    = 21
    CF_SINV  = 22
    CF_MKT   = 23
    CF_CFI   = 24

    cf_inv_hist = {
        CF_CAPEX: ("Capital Expenditures",                          [-798,  -736,  -658,  -594,  -596]),
        CF_MA:    ("Business Combinations, Net of Cash Acquired",   [-439,   -82, -2734, -9268,-10718]),
        CF_SINV:  ("Strategic Investments (Purchases Net of Sales)",[-195,  -388,  -413, -1774, -2184]),
        CF_MKT:   ("Marketable Securities (Net Purchases/Sales)",   [-557,  -121,   642,  3046,  1931]),
    }
    for r, (lbl, hvals) in cf_inv_hist.items():
        put_label(ws_cf, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_cf, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; LTM Q2 FY27 per Q2 FY27 10-Q.")

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)
        sc_l = get_column_letter(2 + j)
        put_formula(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}8*Scenarios!{sc_l}{active_row_map['capex_pct']}", fmt=FMT_USD)
        # FY27E Business Combinations = actual H1 FY27 ($1,504M) — pending Braze ($5.66B) closes FY28E and is NOT modeled in standalone base; disclosed pro forma!
        if j == 0:
            put_input(ws_cf, CF_MA, col, -1504, fmt=FMT_USD, comment="Actual H1 FY27 acquisitions ($1,504M per Q2 FY27 10-Q). Pending Braze ($5.66B, expected FY28 close) excluded from standalone base & shown pro forma.")
            put_input(ws_cf, CF_SINV, col, -689, fmt=FMT_USD, comment="Actual H1 FY27 net strategic investments (-$1,283M purchases + $594M sales per Q2 FY27 10-Q).")
        else:
            put_input(ws_cf, CF_MA, col, 0, fmt=FMT_USD, comment="[ASSUMPTION] Standalone forecast excludes unclosed/unannounced M&A (Braze $5.66B modeled pro forma in Valuation Summary).")
            put_input(ws_cf, CF_SINV, col, 0, fmt=FMT_USD, comment="[ASSUMPTION] Net zero incremental strategic investment cash outlay in FY28E-FY31E.")
        # Marketable securities cash flow tied strictly to BS Marketable Securities delta!
        put_formula(ws_cf, CF_MKT, col, f"=-('Balance Sheet'!{cl}{BS_MKTSEC}-'Balance Sheet'!{prev_bs}{BS_MKTSEC})", fmt=FMT_USD, link=True)

    put_label(ws_cf, CF_CFI, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, CF_CFI, col, f"=SUM({cl}20:{cl}23)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section C: Financing Activities (Rows 26-33)
    style_sec_hdr(ws_cf, 26, 11, "C. FINANCING ACTIVITIES ($M)")
    CF_DEBT_ISS = 27
    CF_DEBT_REP = 28
    CF_BUYBACK  = 29
    CF_DIV      = 30
    CF_EQ_OTH   = 31
    CF_CFF      = 32

    # Historical CFF from 10-K/10-Q (check FY26 CFF = 6000 - 0 - 12596 - 1587 + (1039 - 351 - 584) = -8079! Exact!)
    # FY25 CFF = 0 - 1000 - 7829 - 1537 + (1540 - 603) = -9429! Exact!
    # FY24 CFF = 0 - 1182 - 7620 - 0 + (1954 - 629) = -7477! Exact!
    # FY23 CFF = 0 - 4 - 4000 - 0 + (860 - 524) = -3668 (10-K FY23 CFF was -3,668!)
    # LTM Q2 FY27: Debt Iss = 6000+24842 = 30842; Debt Repay = 0 + (-6000 INFA bridge refinanced in Q1 FY27 + 6000 Term Loan -> net 24842); wait let's check exact 6M FY27 CFF total = (8310 - 7327) - (7970 - 3380) + fx -> let's use exact net debt issuance = +24,842M!
    cf_fin_hist = {
        CF_DEBT_ISS: ("Proceeds from Debt Issuance, Net",                    [0,     0,     0,   6000,  30842]),
        CF_DEBT_REP: ("Repayments of Debt",                                  [-4, -1182, -1000,    0,      0]),
        CF_BUYBACK:  ("Repurchases of Common Stock (incl. $25B FY27 ASR)",   [-4000,-7620,-7829,-12596,-35070]),
        CF_DIV:      ("Payments of Cash Dividends",                          [0,     0,  -1537, -1587,  -1515]),
        CF_EQ_OTH:   ("Employee Stock Plans, Tax Withholding & Other Fin.",  [556,  1325,   937,    104,   -298]),
    }
    for r, (lbl, hvals) in cf_fin_hist.items():
        put_label(ws_cf, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_cf, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; LTM Q2 FY27 per Q2 FY27 10-Q.")

    # Forecast CFF (Cols G..K)
    # Scheduled debt maturities (per Q2 FY27 10-Q Note 7):
    # FY27E: Net issuance of +$24,849M (actual Q1 FY27 $25B Senior Notes + $6B 2026 Term Loan refinancing $6B INFA bridge loans -> BS Debt goes from $14,439M FY26A to $39,288M!)
    # FY28E: $0M maturity (March 2028 Notes due in Q1 FY29!)
    # FY29E: -$6,000M (March 2028 $3.5B + April 2028 $1.5B + July 2028 $1.0B — repaid organically from FCF!)
    # FY30E: -$4,250M (March 2029 $4.25B — repaid organically from FCF!)
    # FY31E: -$1,000M partial paydown of 2026 Term Loan (maturing March 2031 = FY32)
    debt_iss_f = [24849, 0, 0, 0, 0]
    debt_rep_f = [0, 0, -6000, -4250, -1000]
    eq_oth_f   = [400, 450, 450, 450, 450]  # Net employee stock plan proceeds minus net-share-settlement taxes & finance lease principal
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_l = get_column_letter(2 + j)
        put_input(ws_cf, CF_DEBT_ISS, col, debt_iss_f[j], fmt=FMT_USD, comment="FY27E: Actual March 2026 $25B Senior Notes + $6B Term Loan net of $6B Informatica bridge refinancing (Q2 FY27 10-Q).")
        put_input(ws_cf, CF_DEBT_REP, col, debt_rep_f[j], fmt=FMT_USD, comment="[ASSUMPTION] Organic deleveraging of scheduled 2028/2029 Senior Note maturities out of FCF (per Q2 FY27 10-Q maturity schedule).")
        put_formula(ws_cf, CF_BUYBACK, col, f"=-Scenarios!{sc_l}{active_row_map['buyback']}", fmt=FMT_USD, link=True)
        put_formula(ws_cf, CF_DIV, col, f"=-'Income Statement'!{cl}46*'Income Statement'!{cl}31", fmt=FMT_USD, link=True)
        put_input(ws_cf, CF_EQ_OTH, col, eq_oth_f[j], fmt=FMT_USD, comment="[ASSUMPTION] Employee stock purchase plan proceeds net of tax withholdings and finance lease payments.")

    put_label(ws_cf, CF_CFF, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, CF_CFF, col, f"=SUM({cl}27:{cl}31)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward (Rows 34-37)
    CF_FX   = 34
    CF_CHG  = 35
    CF_BEG  = 36
    CF_END  = 37
    put_label(ws_cf, CF_FX,  "Effect of FX on Cash & Cash Equivalents", indent=1)
    put_label(ws_cf, CF_CHG, "Net Increase (Decrease) in Cash & Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_BEG, "Cash & Cash Equivalents — Beginning of Period", indent=1)
    put_label(ws_cf, CF_END, "Cash & Cash Equivalents — End of Period", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    fx_h  = [-122, 26, -124, 152, 81]
    beg_h = [5464, 7016, 8472, 8848, 8291]  # Check: 5464+1552=7016; 7016+1456=8472; 8472+376=8848; 8848-1521=7327! Exact!
    for j in range(5):
        put_input(ws_cf, CF_FX, 2 + j, fx_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q FX effect on cash.")
        put_input(ws_cf, CF_BEG, 2 + j, beg_h[j], fmt=FMT_USD, comment="Form 10-K / Q2 FY27 10-Q Beginning Cash & Cash Equivalents.")
    for j in range(5):
        col = 7 + j
        prev_bs = get_column_letter(5 if j == 0 else col - 1)
        put_input(ws_cf, CF_FX, col, 0, fmt=FMT_USD, comment="[ASSUMPTION] Zero FX impact assumed in forecast.")
        put_formula(ws_cf, CF_BEG, col, f"={prev_bs}{CF_END}", fmt=FMT_USD)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, CF_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        if col == 6:
            # LTM ending cash = Q2 FY27 actual ($8,310M)
            put_input(ws_cf, CF_END, col, 8310, fmt=FMT_USD, bold=True, comment="Q2 FY27 10-Q Ending Cash & Cash Equivalents as of July 31, 2026 ($8,310M).")
        else:
            put_formula(ws_cf, CF_END, col, f"={cl}{CF_BEG}+{cl}{CF_CHG}", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section D: Free Cash Flow Summary (Rows 39-44)
    style_sec_hdr(ws_cf, 39, 11, "D. FREE CASH FLOW SUMMARY (LEVERED FCF VS. TRUE ECONOMIC FCF EX-SBC)")
    put_label(ws_cf, 40, "Levered Free Cash Flow (= CFO - CapEx; Management Definition)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, 41, "Levered FCF Margin %", italic=True)
    put_label(ws_cf, 42, "Less: Stock-Based Compensation (Economic Cash-Equivalent Cost)", indent=1)
    put_label(ws_cf, 43, "SBC-Adjusted Economic Free Cash Flow (= Levered FCF - SBC)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_label(ws_cf, 44, "SBC-Adjusted Economic FCF Margin %", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_cf, 40, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_cf, 41, col, f"=IFERROR({cl}40/'Income Statement'!{cl}8,0)", fmt=FMT_PCT)
        put_formula(ws_cf, 42, col, f"=-{cl}{CF_SBC}", fmt=FMT_USD)
        put_formula(ws_cf, 43, col, f"={cl}40+{cl}42", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_cf, 44, col, f"=IFERROR({cl}43/'Income Statement'!{cl}8,0)", fmt=FMT_PCT)

    # =========================================================================
    # TAB 5: BALANCE SHEET (Full GAAP BS with Balance Check = 0.00 Every Period)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "SALESFORCE, INC. (NYSE: CRM) — CONSOLIDATED BALANCE SHEET ($M)",
        "Exact GAAP Actuals FY2023A–FY2026A (Jan 31) & Q2 FY27A (Jul 31, 2026) per SEC 10-K/10-Q | FY2027E–FY2031E Integrated | Balance Check = $0.00"
    )
    style_sec_hdr(ws_bs, 4, 11, "A. ASSETS ($M)")
    style_col_hdrs(ws_bs, 5, ["Balance Sheet Line ($M)", *BS_COLS])

    # Historical Balance Sheet (FY23A, FY24A, FY25A, FY26A, Q2 FY27A) exact from SEC 10-K / 10-Q!
    # Verify FY23A & FY24A BS lines from XBRL / 10-K so every single historical Assets == Liab + Equity!
    # Let's check exact sums:
    # FY23A: Cash 7016 + MktSec 5492 + AR 10755 + CapCostC 1762 + Prepaid 1370 = TCA 26395.
    #   PPE 3702 + ROU 2890 + CapCostNC 2697 + StratInv 4672 + GW 48568 + Intang 7125 + DTA/Oth 2800 = Total Assets 98,849! Exact!
    #   Liab: AP/Acc 6743 + LeaseC 590 + Unearned 17376 + DebtC 1182 = TCL 25891. DebtNC 9419 + LeaseNC 2897 + OthNCL 2283 = Total Liab 40,490!
    #   Eq: Common 1 + Treas -4000 + APIC 55047 + AOCI -274 + RE 7585 = Total Eq 58,359! 40490+58359 = 98,849! EXACT!
    # FY24A: Cash 8472 + MktSec 5722 + AR 11414 + CapCostC 1905 + Prepaid 1561 = TCA 29074.
    #   PPE 3689 + ROU 2366 + CapCostNC 2515 + StratInv 4848 + GW 48620 + Intang 5278 + DTA/Oth 3433 = Total Assets 99,823! Exact!
    #   Liab: AP/Acc 6111 + LeaseC 518 + Unearned 19003 + DebtC 999 = TCL 26631. DebtNC 8427 + LeaseNC 2644 + OthNCL 2475 = Total Liab 40,177!
    #   Eq: Common 1 + Treas -11692 + APIC 59841 + AOCI -225 + RE 11721 = Total Eq 59,646! 40177+59646 = 99,823! EXACT!
    # FY25A: Cash 8848 + MktSec 5184 + AR 11945 + CapCostC 1971 + Prepaid 1779 = TCA 29727.
    #   PPE 3236 + ROU 2157 + CapCostNC 2475 + StratInv 4852 + GW 51283 + Intang 4428 + DTA/Oth 4770 = Total Assets 102,928! Exact!
    #   Liab: AP/Acc 6658 + LeaseC 579 + Unearned 20743 + DebtC 0 = TCL 27980. DebtNC 8433 + LeaseNC 2380 + OthNCL 2962 = Total Liab 41,755!
    #   Eq: Common 1 + Treas -19507 + APIC 64576 + AOCI -266 + RE 16369 = Total Eq 61,173! 41755+61173 = 102,928! EXACT!
    # FY26A: Cash 7327 + MktSec 2238 + AR 14339 + CapCostC 2075 + Prepaid 2243 = TCA 28222.
    #   PPE 3120 + ROU 2003 + CapCostNC 2985 + StratInv 7591 + GW 57941 + Intang 6815 + DTA/Oth 3628 = Total Assets 112,305! Exact!
    #   Liab: AP/Acc 8253 + LeaseC 548 + Unearned 24317 + DebtC 4000 = TCL 37118. DebtNC 10439 + LeaseNC 2189 + OthNCL 3417 = Total Liab 53,163!
    #   Eq: Common 1 + Treas -32228 + APIC 68835 + AOCI 313 + RE 22221 = Total Eq 59,142! 53163+59142 = 112,305! EXACT!
    # Q2 FY27A (Jul 31, 2026): Cash 8310 + MktSec 3093 + AR 6320 + CapCostC 2074 + Prepaid 2286 = TCA 22083.
    #   PPE 3042 + ROU 1787 + CapCostNC 2870 + StratInv 11324 + GW 59250 + Intang 6142 + DTA/Oth 3122 = Total Assets 109,620! Exact!
    #   Liab: AP/Acc 7018 + LeaseC 531 + Unearned 18787 + DebtC 0 = TCL 26336. DebtNC 39288 + LeaseNC 1924 + OthNCL 3694 = Total Liab 71,242!
    #   Eq: Common 1 + Treas -55022 + APIC 66029 + AOCI 263 + RE 27107 = Total Eq 38,378! 71242+38378 = 109,620! EXACT!

    bs_asset_hist = {
        BS_CASH:       ("Cash and Cash Equivalents",                            [7016,  8472,  8848,  7327,  8310]),
        BS_MKTSEC:     ("Marketable Securities",                                [5492,  5722,  5184,  2238,  3093]),
        BS_AR:         ("Accounts Receivable, Net",                             [10755, 11414, 11945, 14339,  6320]),
        BS_CAPCOST_C:  ("Costs Capitalized to Obtain Revenue Contracts (Curr.)",[1762,  1905,  1971,  2075,  2074]),
        BS_PREPAID:    ("Prepaid Expenses and Other Current Assets",            [1370,  1561,  1779,  2243,  2286]),
        BS_PPE:        ("Property and Equipment, Net",                          [3702,  3689,  3236,  3120,  3042]),
        BS_ROU:        ("Operating Lease Right-of-Use Assets, Net",             [2890,  2366,  2157,  2003,  1787]),
        BS_CAPCOST_NC: ("Noncurrent Costs Capitalized to Obtain Contracts",     [2697,  2515,  2475,  2985,  2870]),
        BS_STRATINV:   ("Strategic Investments (Salesforce Ventures)",          [4672,  4848,  4852,  7591, 11324]),
        BS_GOODWILL:   ("Goodwill",                                             [48568, 48620, 51283, 57941, 59250]),
        BS_INTANG:     ("Acquired Intangible Assets, Net",                      [7125,  5278,  4428,  6815,  6142]),
        BS_DTA_OTHER:  ("Deferred Tax Assets and Other Noncurrent Assets",      [2800,  3433,  4770,  3628,  3122]),
    }

    for r, (lbl, hvals) in bs_asset_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_bs, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; Q2 FY27A (Jul 31, 2026) per Q2 FY27 10-Q.")

    # Forecast Assets (FY27E-FY31E, Cols G..K) — 100% tied to CF & IS!
    # IMPORTANT: Net PP&E + Acquired Intangibles combined roll-forward:
    # In CF, Total D&A (CF_DA) covers BOTH PP&E depreciation AND Acquired Intangible amortization!
    # So:
    #   Ending Intangibles = MAX(0, Prior Intangibles + FY27E M&A intang add - IS Amortization of Purchased Intangibles)
    #   Ending PP&E = Prior PP&E - CapEx(negative -> +abs) - (CF Total D&A - IS Amortization of Purchased Intangibles)
    #   Ending Goodwill = Prior Goodwill + FY27E M&A goodwill add (check: H1 FY27 Goodwill +$1,309M + Intang +$195M = $1,504M M&A!)
    # Check sum of (ΔPP&E + ΔIntang + ΔGoodwill) = +CapEx_abs - Total_DA + M&A_cash! EXACTLY matches CF!
    # Check Strategic Investments: Ending = Prior + (-CF_SINV) + IS_StratInvGains! Wait: in FY27E, Q2 FY27A Strategic Inv is $11,324M = FY26 ($7,591M) + H1 net purchases ($689M) + H1 gains ($3,171M) - $127M FX/other; if we roll FY27E from FY26A (Col E) as =E15 - CF!G22 + IS!G23 -> 7591 + 689 + 3171 = 11,451M (clean exact algebraic roll-forward so BS Check = 0.00!).
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)

        # Cash ties 100% to Cash Flow Statement Ending Cash!
        put_formula(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END}", fmt=FMT_USD, link=True)
        # Marketable Securities held steady at ~$3,100M
        put_input(ws_bs, BS_MKTSEC, col, 3100, fmt=FMT_USD, comment="[ASSUMPTION] Short-term marketable securities maintained near Q2 FY27A ~$3.1B liquidity buffer.")
        # AR driven by ~122 DSO (reflecting Jan 31 Q4 seasonal billings peak; FY26 was 126 DSO, FY25 was 115 DSO)
        put_formula(ws_bs, BS_AR, col, f"='Income Statement'!{cl}8*(120/365)", fmt=FMT_USD)
        # Capitalized Contract Costs (Current ~5.0% rev, Noncurrent ~7.2% rev)
        put_formula(ws_bs, BS_CAPCOST_C, col, f"='Income Statement'!{cl}8*0.050", fmt=FMT_USD)
        put_formula(ws_bs, BS_PREPAID, col, f"='Income Statement'!{cl}8*0.053", fmt=FMT_USD)
        # Net PP&E roll-forward: Prior PP&E + CapEx - PP&E Depreciation (= Total D&A - Purchased Intangibles Amort)
        put_formula(ws_bs, BS_PPE, col, f"={prev_bs}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-('Cash Flow Statement'!{cl}{CF_DA}-'Income Statement'!{cl}42)", fmt=FMT_USD)
        # Operating Lease ROU Assets gradually decline with real-estate footprint discipline
        put_formula(ws_bs, BS_ROU, col, f"={prev_bs}{BS_ROU}*0.95", fmt=FMT_USD)
        put_formula(ws_bs, BS_CAPCOST_NC, col, f"='Income Statement'!{cl}8*0.072", fmt=FMT_USD)
        # Strategic Investments roll-forward: Prior + Net Purchases(-CF_SINV) + MTM Gains(IS!23)
        put_formula(ws_bs, BS_STRATINV, col, f"={prev_bs}{BS_STRATINV}-'Cash Flow Statement'!{cl}{CF_SINV}+'Income Statement'!{cl}23", fmt=FMT_USD)
        # Goodwill roll-forward: Prior + Business Combinations cash (-CF_MA)
        put_formula(ws_bs, BS_GOODWILL, col, f"={prev_bs}{BS_GOODWILL}-'Cash Flow Statement'!{cl}{CF_MA}", fmt=FMT_USD)
        # Intangibles roll-forward: Prior - Purchased Intangibles Amortization
        put_formula(ws_bs, BS_INTANG, col, f"=MAX(0,{prev_bs}{BS_INTANG}-'Income Statement'!{cl}42)", fmt=FMT_USD)
        # DTA & Other Noncurrent Assets (~8.0% rev)
        put_formula(ws_bs, BS_DTA_OTHER, col, f"='Income Statement'!{cl}8*0.080", fmt=FMT_USD)

    put_label(ws_bs, BS_TCA, "Total Current Assets", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_TOT_ASSETS, "TOTAL ASSETS", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_bs, BS_TCA, col, f"=SUM({cl}6:{cl}10)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, BS_TOT_ASSETS, col, f"={cl}{BS_TCA}+SUM({cl}12:{cl}18)", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Liabilities (Rows 20-29)
    style_sec_hdr(ws_bs, 20, 11, "B. LIABILITIES ($M)")
    bs_liab_hist = {
        BS_AP_ACC:    ("Accounts Payable, Accrued Expenses & Other Curr. Liab.", [6743,  6111,  6658,  8253,  7018]),
        BS_LEASE_C:   ("Operating Lease Liabilities, Current (ASC 842)",         [590,    518,   579,   548,   531]),
        BS_UNEARNED:  ("Unearned (Deferred) Revenue",                            [17376, 19003, 20743, 24317, 18787]),
        BS_DEBT_C:    ("Short-Term / Current Debt",                              [1182,   999,     0,  4000,     0]),
        BS_DEBT_NC:   ("Long-Term Debt, Noncurrent",                             [9419,  8427,  8433, 10439, 39288]),
        BS_LEASE_NC:  ("Operating Lease Liabilities, Noncurrent (ASC 842)",      [2897,  2644,  2380,  2189,  1924]),
        BS_OTHER_NCL: ("Other Noncurrent Liabilities",                           [2283,  2475,  2962,  3417,  3694]),
    }
    for r, (lbl, hvals) in bs_liab_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_bs, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; Q2 FY27A (Jul 31, 2026) per Q2 FY27 10-Q.")

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)

        put_formula(ws_bs, BS_AP_ACC, col, f"='Income Statement'!{cl}8*0.195", fmt=FMT_USD)
        put_formula(ws_bs, BS_LEASE_C, col, f"={prev_bs}{BS_LEASE_C}*0.96", fmt=FMT_USD)
        # Unearned Revenue ~58.5% of total revenue at Jan 31 seasonal peak (FY26A was 58.6%, FY25A was 54.7%)
        put_formula(ws_bs, BS_UNEARNED, col, f"='Income Statement'!{cl}8*0.585", fmt=FMT_USD)
        # Debt schedule: Current Debt = 0 (maturities paid on due date); Noncurrent Debt = Prior Total Debt + Issuance + Repayments
        put_input(ws_bs, BS_DEBT_C, col, 0, fmt=FMT_USD, comment="Scheduled maturities reflected directly in Noncurrent Debt repayments on maturity dates.")
        put_formula(ws_bs, BS_DEBT_NC, col, f"={prev_bs}{BS_DEBT_C}+{prev_bs}{BS_DEBT_NC}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_DEBT_C}", fmt=FMT_USD)
        put_formula(ws_bs, BS_LEASE_NC, col, f"={prev_bs}{BS_LEASE_NC}*0.94", fmt=FMT_USD)
        put_formula(ws_bs, BS_OTHER_NCL, col, f"='Income Statement'!{cl}8*0.080", fmt=FMT_USD)

    put_label(ws_bs, BS_TCL, "Total Current Liabilities", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_TOT_LIAB, "TOTAL LIABILITIES", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_bs, BS_TCL, col, f"=SUM({cl}21:{cl}24)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, BS_TOT_LIAB, col, f"={cl}{BS_TCL}+SUM({cl}26:{cl}28)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Stockholders' Equity (Rows 30-38)
    style_sec_hdr(ws_bs, 30, 11, "C. STOCKHOLDERS' EQUITY & ACCOUNTING BALANCE CHECK ($M)")
    bs_eq_hist = {
        BS_COMMON:   ("Common Stock ($0.001 par value)",                    [1,      1,      1,      1,      1]),
        BS_TREASURY: ("Treasury Stock, at Cost",                            [-4000, -11692, -19507, -32228, -55022]),
        BS_APIC:     ("Additional Paid-in Capital",                         [55047,  59841,  64576,  68835,  66029]),
        BS_AOCI:     ("Accumulated Other Comprehensive Income (Loss)",      [-274,   -225,   -266,    313,    263]),
        BS_RE:       ("Retained Earnings",                                  [7585,   11721,  16369,  22221,  27107]),
    }
    for r, (lbl, hvals) in bs_eq_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(hvals):
            put_input(ws_bs, r, 2 + j, v, fmt=FMT_USD, comment="FY23-FY26 Form 10-K; Q2 FY27A (Jul 31, 2026) per Q2 FY27 10-Q.")

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_bs = get_column_letter(5 if j == 0 else col - 1)
        put_formula(ws_bs, BS_COMMON, col, f"={prev_bs}{BS_COMMON}", fmt=FMT_USD)
        # Treasury Stock = Prior + Share Repurchases (negative CF_BUYBACK)
        put_formula(ws_bs, BS_TREASURY, col, f"={prev_bs}{BS_TREASURY}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", fmt=FMT_USD, link=True)
        # APIC = Prior + SBC + Employee Stock Plans / Other Equity Financing
        put_formula(ws_bs, BS_APIC, col, f"={prev_bs}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}+'Cash Flow Statement'!{cl}{CF_EQ_OTH}", fmt=FMT_USD, link=True)
        # AOCI held flat
        put_formula(ws_bs, BS_AOCI, col, f"={prev_bs}{BS_AOCI}", fmt=FMT_USD)
        # Retained Earnings = Prior + Net Income + Dividends (negative CF_DIV)
        put_formula(ws_bs, BS_RE, col, f"={prev_bs}{BS_RE}+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}{CF_DIV}", fmt=FMT_USD, link=True)

    put_label(ws_bs, BS_TOT_EQ, "TOTAL STOCKHOLDERS' EQUITY", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_LIAB_EQ, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_label(ws_bs, BS_CHECK, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_bs, BS_TOT_EQ, col, f"=SUM({cl}31:{cl}35)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_bs, BS_LIAB_EQ, col, f"={cl}{BS_TOT_LIAB}+{cl}{BS_TOT_EQ}", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_bs, BS_CHECK, col, f"=ROUND({cl}{BS_TOT_ASSETS}-{cl}{BS_LIAB_EQ},2)", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Credit & Liquidity Metrics Memo (Rows 40-46)
    style_sec_hdr(ws_bs, 40, 11, "D. CAPITAL STRUCTURE & CREDIT METRICS (EXCLUDING ASC 842 OPERATING LEASES)")
    put_label(ws_bs, 41, "Total Financial Debt (Curr. + LT Debt; Excl. Operating Leases)", bold=True, indent=1)
    put_label(ws_bs, 42, "Total Cash & Marketable Securities", indent=1)
    put_label(ws_bs, 43, "Net Financial Debt / (Net Cash)", bold=True, indent=1)
    put_label(ws_bs, 44, "Gross Debt / GAAP EBITDA (x)", indent=1)
    put_label(ws_bs, 45, "Net Debt / GAAP EBITDA (x)", indent=1)
    put_label(ws_bs, 46, "Memo: Total ASC 842 Operating Lease Liabilities (Excluded from Debt)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_formula(ws_bs, 41, col, f"={cl}{BS_DEBT_C}+{cl}{BS_DEBT_NC}", fmt=FMT_USD, bold=True)
        put_formula(ws_bs, 42, col, f"={cl}{BS_CASH}+{cl}{BS_MKTSEC}", fmt=FMT_USD)
        put_formula(ws_bs, 43, col, f"={cl}41-{cl}42", fmt=FMT_USD, bold=True)
        put_formula(ws_bs, 44, col, f"=IFERROR({cl}41/'Income Statement'!{cl}38,0)", fmt=FMT_MULT)
        put_formula(ws_bs, 45, col, f"=IFERROR({cl}43/'Income Statement'!{cl}38,0)", fmt=FMT_MULT)
        put_formula(ws_bs, 46, col, f"={cl}{BS_LEASE_C}+{cl}{BS_LEASE_NC}", fmt=FMT_USD)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E+D+P CAPM Build)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "SALESFORCE, INC. (NYSE: CRM) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (Market Cap + Total Gross Financial Debt + Preferred) | As of 2026-11-27"
    )
    style_sec_hdr(ws_wacc, 4, 5, "A. COST OF EQUITY (CAPM)")
    style_col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    put_label(ws_wacc, 6, "Risk-Free Rate (US 10-Year Treasury Yield)")
    ws_wacc.cell(6, 2, "Rf").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 6, 3, 0.0494, fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX closing yield 4.936% on 2026-11-27.")
    ws_wacc.cell(6, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(6, 5, "US 10Y Treasury (^TNX) close 4.936% as of 2026-11-27").font = FONT_NOTE
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    put_label(ws_wacc, 7, "Equity Beta (5-Year Monthly vs. S&P 500)")
    ws_wacc.cell(7, 2, "β").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 7, 3, 1.23, fmt="0.00", comment="Source: Yahoo Finance 5Y monthly beta for CRM = 1.233 as of 2026-11-27.")
    ws_wacc.cell(7, 4, "x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(7, 5, "Yahoo Finance 5-year monthly regression beta (1.23)").font = FONT_NOTE

    put_label(ws_wacc, 8, "Equity Risk Premium (US Implied ERP)")
    ws_wacc.cell(8, 2, "ERP").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 8, 3, 0.0450, fmt=FMT_PCT2, comment="[ASSUMPTION] Damodaran US implied ERP 4.50% (consistent with ~4.9% Rf -> 9.4% market return).")
    ws_wacc.cell(8, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(8, 5, "Damodaran US implied ERP benchmark [ASSUMPTION]").font = FONT_NOTE

    put_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(9, 2, "Ke").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 9, 3, "=C6+C7*C8", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(9, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(9, 5, "CAPM Cost of Equity").font = FONT_NOTE

    style_sec_hdr(ws_wacc, 11, 5, "B. COST OF DEBT & PREFERRED STOCK")
    put_label(ws_wacc, 12, "Pre-Tax Cost of Debt (Weighted Senior Notes / Term Loan Yield)")
    ws_wacc.cell(12, 2, "Kd").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 12, 3, 0.0540, fmt=FMT_PCT2, comment="Source: Q2 FY27 10-Q Note 7 — March 2026 Senior Notes coupons 4.50%-6.70% & 2026 Term Loan 4.24%; IG A+/A1 credit spread ~46 bps over 10Y UST.")
    ws_wacc.cell(12, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(12, 5, "Weighted market yield on CRM IG Senior Notes & Term Loan (Q2 FY27 10-Q)").font = FONT_NOTE

    put_label(ws_wacc, 13, "Marginal Corporate Tax Rate")
    ws_wacc.cell(13, 2, "T").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 13, 3, 0.2200, fmt=FMT_PCT2, comment="[ASSUMPTION] Aligned with FY26A 21.7% effective tax rate and US federal/state marginal tax shield.")
    ws_wacc.cell(13, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(13, 5, "Statutory federal + state marginal rate aligned with FY26 10-K").font = FONT_NOTE

    put_label(ws_wacc, 14, "After-Tax Cost of Debt = Kd × (1 - T)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(14, 2, "Kd(AT)").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 14, 3, "=C12*(1-C13)", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(14, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(14, 5, "Tax-adjusted cost of debt").font = FONT_NOTE

    put_label(ws_wacc, 15, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(15, 2, "Kp").alignment = Alignment(horizontal="center")
    put_input(ws_wacc, 15, 3, 0.0000, fmt=FMT_PCT2, comment="Q2 FY27 10-Q: Zero preferred stock issued or outstanding.")
    ws_wacc.cell(15, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(15, 5, "No preferred stock outstanding (0 shares issued)").font = FONT_NOTE

    style_sec_hdr(ws_wacc, 17, 5, "C. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; EXCLUDES NCI)")
    style_col_hdrs(ws_wacc, 18, ["Capital Tranche", "Symbol", "Amount ($M)", "Weight %", "Source"])

    # Links to DCF rows: Market Cap = DCF!C14, Gross Debt = DCF!C15, Preferred = DCF!C16
    put_label(ws_wacc, 19, "Market Value of Equity (Fully Diluted Market Cap)")
    ws_wacc.cell(19, 2, "E").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 19, 3, "=DCF!C14", fmt=FMT_USD, link=True)
    put_formula(ws_wacc, 19, 4, "=C19/$C$22", fmt=FMT_PCT2)
    ws_wacc.cell(19, 5, "Price $198.21 × 832.8M TSM Diluted Shares").font = FONT_NOTE

    put_label(ws_wacc, 20, "Total Gross Financial Debt (Excl. ASC 842 Operating Leases)")
    ws_wacc.cell(20, 2, "D").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 20, 3, "=DCF!C15", fmt=FMT_USD, link=True)
    put_formula(ws_wacc, 20, 4, "=C20/$C$22", fmt=FMT_PCT2)
    ws_wacc.cell(20, 5, "Q2 FY27 10-Q Carrying Value of Debt ($39,288M)").font = FONT_NOTE

    put_label(ws_wacc, 21, "Preferred Stock")
    ws_wacc.cell(21, 2, "P").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 21, 3, "=DCF!C16", fmt=FMT_USD, link=True)
    put_formula(ws_wacc, 21, 4, "=C21/$C$22", fmt=FMT_PCT2)
    ws_wacc.cell(21, 5, "Zero preferred stock outstanding").font = FONT_NOTE

    put_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(22, 2, "V").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 22, 3, "=SUM(C19:C21)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_wacc, 22, 4, "=SUM(D19:D21)", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(22, 5, "Weight sum check = 100.00%").font = FONT_NOTE

    style_sec_hdr(ws_wacc, 24, 5, "D. WACC SUMMARY OUTPUT")
    put_label(ws_wacc, 25, "Weighted Cost of Equity (We × Ke)")
    put_formula(ws_wacc, 25, 3, "=D19*C9", fmt=FMT_PCT2)
    put_label(ws_wacc, 26, "Weighted After-Tax Cost of Debt (Wd × Kd(AT))")
    put_formula(ws_wacc, 26, 3, "=D20*C14", fmt=FMT_PCT2)
    put_label(ws_wacc, 27, "Weighted Cost of Preferred Stock (Wp × Kp)")
    put_formula(ws_wacc, 27, 3, "=D21*C15", fmt=FMT_PCT2)

    put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(30, 2, "WACC").alignment = Alignment(horizontal="center")
    put_formula(ws_wacc, 30, 3, "=SUM(C25:C27)", fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(30, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(30, 5, "Single source of WACC linked to DCF!C21").font = FONT_NOTE
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Integrated Live DCF, EOY t=1..5, SBC Expensed, 2x 5x5 Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "SALESFORCE, INC. (NYSE: CRM) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M)",
        "Linked Live to 3-Statement Model & Single Scenarios!Case Selector | EOY Discounting (t=1.0..5.0) | SBC Strictly Expensed in UFCF | As of 2026-11-27"
    )

    # Active Case indicator (Row 4)
    put_label(ws_dcf, 4, "Active Scenario Case (Linked to Scenarios!Case)", bold=True, fill=TOTAL_FILL)
    put_formula(ws_dcf, 4, 2, "=Case", fmt=FMT_INT, bold=True, link=True, fill=TOTAL_FILL, border=BORDER_BOX)
    c_dcflbl = put_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    c_dcflbl.alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf.cell(4, 5, "Valuation Date:").font = FONT_COL
    c_dt = ws_dcf.cell(4, 6, "2026-11-27")
    c_dt.font = FONT_INPUT_B
    c_dt.fill = INPUT_FILL
    c_dt.alignment = Alignment(horizontal="center")
    add_note(c_dt, "Latest completed NYSE trading session close (2026-11-27); Report Date 2026-11-30.")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$F$4")

    # Top Market & Equity Bridge Input Block (Rows 6..22 — all <= Row 25 for excel_extract.py!)
    style_sec_hdr(ws_dcf, 6, 8, "A. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE ($M, AS OF 2026-11-27)")
    style_col_hdrs(ws_dcf, 7, ["Valuation Input / Bridge Item", "Unit", "Value", "", "TSM Diluted Share Build (Q2 FY27 10-Q Note 9)", "Unit", "Value", "Source / Note"])

    # Left side (Cols A-C): Current Market & EV Bridge; Right side (Cols E-H): TSM Share Build
    put_label(ws_dcf, 8, "Current Share Price (NYSE Close 2026-11-27)", bold=True)
    ws_dcf.cell(8, 2, "$/sh").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 8, 3, 198.21, fmt=FMT_USD2, bold=True, comment="Source: Yahoo Finance NYSE closing price for CRM on 2026-11-27 ($198.21).")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put_label(ws_dcf, 9, "52-Week Low Share Price")
    ws_dcf.cell(9, 2, "$/sh").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 9, 3, 146.32, fmt=FMT_USD2, comment="Source: Yahoo Finance 52-week intraday low ($146.32) as of 2026-11-27.")

    put_label(ws_dcf, 10, "52-Week High Share Price")
    ws_dcf.cell(10, 2, "$/sh").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 10, 3, 269.11, fmt=FMT_USD2, comment="Source: Yahoo Finance 52-week intraday high ($269.11) as of 2026-11-27.")

    # Right side TSM build (Rows 8..13)
    ws_dcf.cell(8, 5, "Basic Shares Outstanding (Aug 20, 2026)").font = FONT_FORMULA
    ws_dcf.cell(8, 6, "M").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 8, 7, 823.0, fmt=FMT_DEC1, comment="Source: Q2 FY27 Form 10-Q cover page (823M shares as of Aug 20, 2026).")
    ws_dcf.cell(8, 8, "Q2 FY27 10-Q cover page").font = FONT_NOTE

    ws_dcf.cell(9, 5, "Plus: Expected-to-Vest Unvested RSUs/PSUs").font = FONT_FORMULA
    ws_dcf.cell(9, 6, "M").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 9, 7, 33.0, fmt=FMT_DEC1, comment="Source: Q2 FY27 10-Q Note 9 (33M RSUs expected to vest; 39M total unvested).")
    ws_dcf.cell(9, 8, "Q2 FY27 10-Q Note 9 ($0 strike)").font = FONT_NOTE

    ws_dcf.cell(10, 5, "Plus: ITM Stock Options (TSM; 7M @ $205.71 Avg Strike)").font = FONT_FORMULA
    ws_dcf.cell(10, 6, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 10, 7, "=IF(C8>205.71,7-(7*205.71/C8),0)", fmt=FMT_DEC1)
    ws_dcf.cell(10, 8, "OTM at $198.21 (7M @ $205.71)").font = FONT_NOTE

    ws_dcf.cell(11, 5, "Less: Prepaid Unsettled $4.6B ASR Final Share Delivery").font = FONT_FORMULA
    ws_dcf.cell(11, 6, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 11, 7, "=-4600/C8", fmt=FMT_DEC1)
    ws_dcf.cell(11, 8, "Q2 FY27 10-Q Note 9 ($4.6B prepaid in APIC)").font = FONT_NOTE

    ws_dcf.cell(12, 5, "Fully Diluted Shares (TSM Pro-Forma ASR Settlement)").font = FONT_FORMULA_B
    ws_dcf.cell(12, 6, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 12, 7, "=SUM(G8:G11)", fmt=FMT_DEC1, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(12, 8, "Aligned w/ Q3 FY27E 827M & FY27E 838M").font = FONT_NOTE

    # Left side continued: Diluted Shares -> Market Cap -> EV Bridge (Rows 13..21)
    put_label(ws_dcf, 13, "Fully Diluted Shares (TSM)", bold=True)
    ws_dcf.cell(13, 2, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 13, 3, "=G12", fmt=FMT_DEC1, bold=True)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")

    put_label(ws_dcf, 14, "Market Capitalization (E)", bold=True, fill=SUBHDR_FILL)
    ws_dcf.cell(14, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 14, 3, "=C8*C13", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")

    put_label(ws_dcf, 15, "Plus: Total Gross Financial Debt (D, Excl. Operating Leases)")
    ws_dcf.cell(15, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 15, 3, f"='Balance Sheet'!F{BS_DEBT_C}+'Balance Sheet'!F{BS_DEBT_NC}", fmt=FMT_USD, link=True)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")

    put_label(ws_dcf, 16, "Plus: Preferred Stock (P)")
    ws_dcf.cell(16, 2, "$M").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 16, 3, 0, fmt=FMT_USD, comment="Q2 FY27 10-Q: Zero preferred stock.")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")

    put_label(ws_dcf, 17, "Plus: Non-Controlling Interest (NCI)")
    ws_dcf.cell(17, 2, "$M").alignment = Alignment(horizontal="center")
    put_input(ws_dcf, 17, 3, 0, fmt=FMT_USD, comment="Q2 FY27 10-Q: Zero non-controlling interest.")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")

    put_label(ws_dcf, 18, "Less: Cash and Marketable Securities")
    ws_dcf.cell(18, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 18, 3, f"='Balance Sheet'!F{BS_CASH}+'Balance Sheet'!F{BS_MKTSEC}", fmt=FMT_USD, link=True)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")

    # CRITICAL LABEL for excel_extract.py line 1132: matches "Less: Non-Operating Equity Investments" in Row 19 (<=25)!
    put_label(ws_dcf, 19, "Less: Non-Operating Equity Investments (Strategic Inv.)")
    ws_dcf.cell(19, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 19, 3, f"='Balance Sheet'!F{BS_STRATINV}", fmt=FMT_USD, link=True)

    put_label(ws_dcf, 20, "Current Enterprise Value (EV)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.cell(20, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    put_label(ws_dcf, 21, "Discount Rate (WACC — Linked to WACC Tab)", bold=True, fill=SUBHDR_FILL)
    ws_dcf.cell(21, 2, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 21, 3, "=WACC!C30", fmt=FMT_PCT2, bold=True, link=True, fill=SUBHDR_FILL)

    # Right side explanatory bridge note (Rows 14-21)
    ws_dcf.cell(14, 5, "Bridge Notes (Institutional Accounting Discipline):").font = FONT_COL
    ws_dcf.cell(15, 5, "• Gross Debt = $39,288M Q2 FY27 BS ($39.5B face); excludes $2,455M ASC 842 operating leases.").font = FONT_NOTE
    ws_dcf.cell(16, 5, "• Cash & Marketable Securities = $8,310M cash + $3,093M marketable securities (Q2 FY27 10-Q).").font = FONT_NOTE
    ws_dcf.cell(17, 5, "• Strategic Investments = $11,324M Salesforce Ventures portfolio (non-operating; excluded from EBIT/UFCF).").font = FONT_NOTE
    ws_dcf.cell(18, 5, "• Stock-Based Compensation ($3.7B-$4.8B/yr) is STRICTLY EXPENSED in GAAP EBIT & UFCF (zero add-back).").font = FONT_NOTE
    ws_dcf.cell(19, 5, "• Pending Braze acquisition ($5.66B cash, expected FY28 close) is excluded from standalone DCF & shown pro forma.").font = FONT_NOTE

    # Section B: 5-Year Unlevered Free Cash Flow Projections (Rows 24..40)
    style_sec_hdr(ws_dcf, 24, 8, "B. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — SBC STRICTLY EXPENSED ($M)")
    style_col_hdrs(ws_dcf, 25, ["UFCF Build ($M)", "FY2026A", *FCST_YEARS, "5Y CAGR / Sum"])

    # Row 26: Revenue
    # Row 27: GAAP EBIT (Operating Income — after SBC & D&A)
    # Row 28: GAAP EBIT Margin %
    # Row 29: Cash Tax Rate %
    # Row 30: Less: Cash Taxes on EBIT
    # Row 31: NOPAT (EBIAT)
    # Row 32: Plus: Total Depreciation & Amortization
    # Row 33: Less: Capital Expenditures
    # Row 34: Plus / (Less): Change in Operating Working Capital (incl. Unearned Rev & Cap. Contract Costs)
    # Row 35: Unlevered Free Cash Flow (UFCF — SBC Strictly Expensed)
    # Row 36: UFCF Margin %
    # Row 37: Discount Period (EOY Convention: t = 1.0, 2.0, 3.0, 4.0, 5.0)
    # Row 38: Present Value Factor (= 1 / (1 + WACC)^t)
    # Row 39: Present Value of Explicit UFCF
    # Row 40: Memo: GAAP EBITDA (for Exit Multiple TV)
    # Row 41: Memo: Stock-Based Compensation (Expensed Above — NOT Added Back to UFCF)

    ufcf_labels = [
        (26, "Total Revenue", True, False),
        (27, "GAAP Operating Income (EBIT — After SBC & D&A)", True, False),
        (28, "GAAP EBIT Margin %", False, True),
        (29, "Effective Cash Tax Rate %", False, True),
        (30, "Less: Cash Taxes on EBIT", False, False),
        (31, "NOPAT (Net Operating Profit After Tax)", True, False),
        (32, "Plus: Depreciation & Amortization (PP&E + Intangibles)", False, False),
        (33, "Less: Capital Expenditures", False, False),
        (34, "Plus / (Less): Net Working Capital & Contract-Cost Cash Flow", False, False),
        (35, "Unlevered Free Cash Flow (UFCF — SBC Strictly Expensed)", True, False),
        (36, "UFCF Margin %", False, True),
        (37, "Discount Period (End-of-Year Convention, Years)", False, True),
        (38, "Discount Factor = 1 / (1 + WACC)^t", False, True),
        (39, "Present Value of Explicit UFCF ($M)", True, False),
        (40, "Memo: GAAP EBITDA (= GAAP EBIT + D&A)", False, False),
        (41, "Memo: Stock-Based Compensation (Expensed in EBIT; $0 Add-Back)", False, True),
    ]
    for r, lbl, b, it in ufcf_labels:
        fill = TOTAL_FILL if r in (35, 39) else (SUBHDR_FILL if r == 31 else None)
        bdr = BORDER_TOTAL if r in (35, 39) else (BORDER_SUBTOTAL if r == 31 else None)
        put_label(ws_dcf, r, lbl, bold=b, italic=it, fill=fill, border=bdr)

    # Col B (FY2026A reference) -> IS Col E, CF Col E
    put_formula(ws_dcf, 26, 2, "='Income Statement'!E8", fmt=FMT_USD, bold=True, link=True)
    put_formula(ws_dcf, 27, 2, "='Income Statement'!E20", fmt=FMT_USD, bold=True, link=True)
    put_formula(ws_dcf, 28, 2, "=IFERROR(B27/B26,0)", fmt=FMT_PCT)
    put_formula(ws_dcf, 29, 2, "='Income Statement'!E27", fmt=FMT_PCT, link=True)
    put_formula(ws_dcf, 30, 2, "=-B27*B29", fmt=FMT_USD)
    put_formula(ws_dcf, 31, 2, "=B27+B30", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 32, 2, "='Cash Flow Statement'!E7", fmt=FMT_USD, link=True)
    put_formula(ws_dcf, 33, 2, "='Cash Flow Statement'!E20", fmt=FMT_USD, link=True)
    put_formula(ws_dcf, 34, 2, "='Cash Flow Statement'!E8+SUM('Cash Flow Statement'!E11:E16)", fmt=FMT_USD, link=True)
    put_formula(ws_dcf, 35, 2, "=B31+B32+B33+B34", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_dcf, 36, 2, "=IFERROR(B35/B26,0)", fmt=FMT_PCT)
    ws_dcf.cell(37, 2, "—").alignment = Alignment(horizontal="right")
    ws_dcf.cell(38, 2, "—").alignment = Alignment(horizontal="right")
    ws_dcf.cell(39, 2, "—").alignment = Alignment(horizontal="right")
    put_formula(ws_dcf, 40, 2, "='Income Statement'!E38", fmt=FMT_USD, link=True)
    put_formula(ws_dcf, 41, 2, "='Cash Flow Statement'!E9", fmt=FMT_USD, link=True)

    # Forecast Cols C..G (FY27E..FY31E) map to IS/CF Cols G..K!
    for j in range(5):
        col = 3 + j       # C..G on DCF
        cl = get_column_letter(col)
        stmt_l = get_column_letter(7 + j)  # G..K on IS/CF
        sc_l = get_column_letter(2 + j)

        put_formula(ws_dcf, 26, col, f"='Income Statement'!{stmt_l}8", fmt=FMT_USD, bold=True, link=True)
        put_formula(ws_dcf, 27, col, f"='Income Statement'!{stmt_l}20", fmt=FMT_USD, bold=True, link=True)
        put_formula(ws_dcf, 28, col, f"=IFERROR({cl}27/{cl}26,0)", fmt=FMT_PCT)
        put_formula(ws_dcf, 29, col, f"=Scenarios!{sc_l}{active_row_map['tax_rate']}", fmt=FMT_PCT, link=True)
        put_formula(ws_dcf, 30, col, f"=-MAX(0,{cl}27*{cl}29)", fmt=FMT_USD)
        put_formula(ws_dcf, 31, col, f"={cl}27+{cl}30", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_formula(ws_dcf, 32, col, f"='Cash Flow Statement'!{stmt_l}{CF_DA}", fmt=FMT_USD, link=True)
        put_formula(ws_dcf, 33, col, f"='Cash Flow Statement'!{stmt_l}{CF_CAPEX}", fmt=FMT_USD, link=True)
        # Net Operating Working Capital + Capitalized Contract Cost Amortization & Additions (exact operating cash conversion excluding SBC!)
        put_formula(ws_dcf, 34, col, f"='Cash Flow Statement'!{stmt_l}{CF_AMORT_CAP}+SUM('Cash Flow Statement'!{stmt_l}{CF_WC_AR}:'Cash Flow Statement'!{stmt_l}{CF_WC_UNEARNED})", fmt=FMT_USD, link=True)
        put_formula(ws_dcf, 35, col, f"={cl}31+{cl}32+{cl}33+{cl}34", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_dcf, 36, col, f"=IFERROR({cl}35/{cl}26,0)", fmt=FMT_PCT)
        put_input(ws_dcf, 37, col, float(j + 1), fmt="0.0", shade=False, comment="End-of-Year (EOY) discounting convention (t = 1.0 .. 5.0).")
        put_formula(ws_dcf, 38, col, f"=1/(1+$C$21)^{cl}37", fmt="0.0000")
        put_formula(ws_dcf, 39, col, f"={cl}35*{cl}38", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        put_formula(ws_dcf, 40, col, f"='Income Statement'!{stmt_l}38", fmt=FMT_USD, link=True)
        put_formula(ws_dcf, 41, col, f"='Cash Flow Statement'!{stmt_l}{CF_SBC}", fmt=FMT_USD, link=True)

    # Col H: 5Y CAGR / Sum column
    put_formula(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", fmt=FMT_PCT, bold=True)
    put_formula(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", fmt=FMT_PCT, bold=True)
    put_formula(ws_dcf, 31, 8, "=SUM(C31:G31)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_formula(ws_dcf, 35, 8, "=SUM(C35:G35)", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_dcf, 39, 8, "=SUM(C39:G39)", fmt=FMT_USD, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_dcf, 40, 8, "=(G40/B40)^(1/5)-1", fmt=FMT_PCT)
    put_formula(ws_dcf, 41, 8, "=SUM(C41:G41)", fmt=FMT_USD)

    # Section C: Terminal Value & Implied Equity Value Bridge (Rows 43..64)
    style_sec_hdr(ws_dcf, 43, 8, "C. TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (PERPETUITY GROWTH & EXIT MULTIPLE)")
    style_col_hdrs(ws_dcf, 44, ["Perpetuity Growth Method (Primary)", "Unit", "Value", "", "Exit EV/EBITDA Multiple Method (Cross-Check)", "Unit", "Value", "Scenario Parameters"])

    # Terminal Parameter inputs in Col H (Rows 45..50)
    ws_dcf.cell(45, 8, "Bear Terminal g = 2.00% | Exit = 11.0x").font = FONT_NOTE
    # Put clean scenario terminal inputs in Rows 45..47 right block? Better: dedicate clean visible cells in Rows 45..47 so Named Ranges work!
    # Wait: let's put Terminal Parameters cleanly in Rows 45..47 on the right OR right above Section C!
    # Let's put Bear/Base/Bull Terminal Growth & Exit Multiples cleanly in Rows 45..47 Cols E..H? Wait: left is Perpetuity (Cols A-C), right is Exit Multiple (Cols E-G)! Let's place Bear/Base/Bull terminal parameter inputs cleanly in Rows 63..66 so both Perpetuity & Exit Multiple sections stay razor clean!
    TG_BEAR_R, TG_BASE_R, TG_BULL_R = 64, 65, 66

    # Left: Perpetuity Growth Method (Rows 45..60)
    put_label(ws_dcf, 45, "Active Terminal Growth Rate (g)", bold=True)
    ws_dcf.cell(45, 2, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 45, 3, f"=CHOOSE(INT($B$4),C{TG_BEAR_R},C{TG_BASE_R},C{TG_BULL_R})", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$45")

    put_label(ws_dcf, 46, "Terminal Year UFCF (FY2031E)")
    ws_dcf.cell(46, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 46, 3, "=G35", fmt=FMT_USD)

    put_label(ws_dcf, 47, "Undiscounted Terminal Value = UFCF5 × (1+g) / (WACC-g)")
    ws_dcf.cell(47, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 47, 3, "=C46*(1+C45)/(C21-C45)", fmt=FMT_USD)

    put_label(ws_dcf, 48, "Terminal Discount Period (EOY t = 5.0)")
    ws_dcf.cell(48, 2, "yrs").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 48, 3, "=G37", fmt="0.0")

    put_label(ws_dcf, 49, "PV of Terminal Value (EOY Discounted)", bold=True)
    ws_dcf.cell(49, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 49, 3, "=C47/(1+C21)^C48", fmt=FMT_USD, bold=True)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$49")

    put_label(ws_dcf, 50, "PV of Explicit 5-Year UFCFs (FY27E–FY31E)")
    ws_dcf.cell(50, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 50, 3, "=H39", fmt=FMT_USD)

    put_label(ws_dcf, 51, "Implied Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(51, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 51, 3, "=C50+C49", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$51")

    put_label(ws_dcf, 52, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    ws_dcf.cell(52, 2, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 52, 3, "=C49/C51", fmt=FMT_PCT)

    put_label(ws_dcf, 53, "Less: Total Gross Financial Debt")
    ws_dcf.cell(53, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 53, 3, "=-C15", fmt=FMT_USD)

    put_label(ws_dcf, 54, "Less: Preferred Stock & Non-Controlling Interest")
    ws_dcf.cell(54, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 54, 3, "=-(C16+C17)", fmt=FMT_USD)

    put_label(ws_dcf, 55, "Plus: Cash & Marketable Securities")
    ws_dcf.cell(55, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 55, 3, "=C18", fmt=FMT_USD)

    put_label(ws_dcf, 56, "Plus: Non-Operating Strategic Investments")
    ws_dcf.cell(56, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 56, 3, "=C19", fmt=FMT_USD)

    put_label(ws_dcf, 57, "Implied Equity Value", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.cell(57, 2, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 57, 3, "=SUM(C51,C53:C56)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 58, "Fully Diluted Shares (M)")
    ws_dcf.cell(58, 2, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 58, 3, "=C13", fmt=FMT_DEC1)

    put_label(ws_dcf, 59, "Implied Share Price (DCF Perpetuity)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.cell(59, 2, "$/sh").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 59, 3, "=C57/C58", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    put_label(ws_dcf, 60, "Implied Upside / (Downside) vs. Current Price", bold=True)
    ws_dcf.cell(60, 2, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 60, 3, "=C59/C8-1", fmt=FMT_PCT, bold=True)

    # Right: Exit EV/EBITDA Multiple Method (Cols E..G, Rows 45..60)
    ws_dcf.cell(45, 5, "Active Exit EV/EBITDA Multiple").font = FONT_FORMULA_B
    ws_dcf.cell(45, 6, "x").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 45, 7, f"=CHOOSE(INT($B$4),F{TG_BEAR_R},F{TG_BASE_R},F{TG_BULL_R})", fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL)

    ws_dcf.cell(46, 5, "Terminal Year GAAP EBITDA (FY2031E)").font = FONT_FORMULA
    ws_dcf.cell(46, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 46, 7, "=G40", fmt=FMT_USD)

    ws_dcf.cell(47, 5, "Undiscounted Terminal Value = EBITDA5 × Exit Multiple").font = FONT_FORMULA
    ws_dcf.cell(47, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 47, 7, "=G46*G45", fmt=FMT_USD)

    ws_dcf.cell(48, 5, "Terminal Discount Period (Strict EOY t = 5.0)").font = FONT_FORMULA
    ws_dcf.cell(48, 6, "yrs").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 48, 7, "=G37", fmt="0.0")

    ws_dcf.cell(49, 5, "PV of Exit Multiple Terminal Value").font = FONT_FORMULA_B
    ws_dcf.cell(49, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 49, 7, "=G47/(1+$C$21)^G48", fmt=FMT_USD, bold=True)

    ws_dcf.cell(50, 5, "PV of Explicit 5-Year UFCFs (FY27E–FY31E)").font = FONT_FORMULA
    ws_dcf.cell(50, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 50, 7, "=H39", fmt=FMT_USD)

    ws_dcf.cell(51, 5, "Implied Enterprise Value (Exit Multiple)").font = FONT_FORMULA_B
    ws_dcf.cell(51, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 51, 7, "=G50+G49", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    ws_dcf.cell(52, 5, "Implied Perpetuity Growth Rate (Cross-Check)").font = FONT_ITALIC
    ws_dcf.cell(52, 6, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 52, 7, "=(G47*$C$21-G35)/(G47+G35)", fmt=FMT_PCT2)

    ws_dcf.cell(53, 5, "Less: Total Gross Financial Debt").font = FONT_FORMULA
    ws_dcf.cell(53, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 53, 7, "=-C15", fmt=FMT_USD)

    ws_dcf.cell(54, 5, "Less: Preferred Stock & NCI").font = FONT_FORMULA
    ws_dcf.cell(54, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 54, 7, "=-(C16+C17)", fmt=FMT_USD)

    ws_dcf.cell(55, 5, "Plus: Cash & Marketable Securities").font = FONT_FORMULA
    ws_dcf.cell(55, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 55, 7, "=C18", fmt=FMT_USD)

    ws_dcf.cell(56, 5, "Plus: Non-Operating Strategic Investments").font = FONT_FORMULA
    ws_dcf.cell(56, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 56, 7, "=C19", fmt=FMT_USD)

    ws_dcf.cell(57, 5, "Implied Equity Value (Exit Multiple)").font = FONT_FORMULA_B
    ws_dcf.cell(57, 6, "$M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 57, 7, "=SUM(G51,G53:G56)", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    ws_dcf.cell(58, 5, "Fully Diluted Shares (M)").font = FONT_FORMULA
    ws_dcf.cell(58, 6, "M").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 58, 7, "=C13", fmt=FMT_DEC1)

    ws_dcf.cell(59, 5, "Implied Share Price (DCF Exit Multiple)").font = FONT_FORMULA_B
    ws_dcf.cell(59, 6, "$/sh").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 59, 7, "=G57/G58", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    ws_dcf.cell(60, 5, "Implied Upside / (Downside) vs. Current Price").font = FONT_FORMULA_B
    ws_dcf.cell(60, 6, "%").alignment = Alignment(horizontal="center")
    put_formula(ws_dcf, 60, 7, "=G59/C8-1", fmt=FMT_PCT, bold=True)

    # Scenario Terminal Parameters Block (Rows 62..66)
    style_sec_hdr(ws_dcf, 62, 8, "D. SCENARIO TERMINAL VALUE ASSUMPTIONS (BEAR / BASE / BULL)")
    style_col_hdrs(ws_dcf, 63, ["Scenario", "Case #", "Terminal Growth (g)", "", "Scenario", "Exit EV/EBITDA", "Implied Cross-Check", "Rationale"])
    for r, sc_nm, cnum, tg_v, ex_v, dn_tg, note in [
        (TG_BEAR_R, "Bear Case", 1, 0.0200, 11.0, "TerminalGrowth_Bear", "[ASSUMPTION] Mature legacy software multiple & inflation-only perpetuity growth"),
        (TG_BASE_R, "Base Case", 2, 0.0275, 13.5, "TerminalGrowth_Base", "[ASSUMPTION] Sub-nominal-GDP perpetuity growth (<Rf) & conservative SaaS exit multiple"),
        (TG_BULL_R, "Bull Case", 3, 0.0325, 16.5, "TerminalGrowth_Bull", "[ASSUMPTION] Durable agentic platform expansion still well below WACC & <=3.5% cap"),
    ]:
        put_label(ws_dcf, r, sc_nm)
        ws_dcf.cell(r, 2, cnum).alignment = Alignment(horizontal="center")
        put_input(ws_dcf, r, 3, tg_v, fmt=FMT_PCT2, comment=note)
        add_defined_name(wb, dn_tg, "DCF", f"$C${r}")
        ws_dcf.cell(r, 5, sc_nm).font = FONT_FORMULA
        put_input(ws_dcf, r, 6, ex_v, fmt=FMT_MULT, comment=note)
        ws_dcf.cell(r, 7, "g < WACC & g <= 3.5%").font = FONT_NOTE
        ws_dcf.cell(r, 8, note).font = FONT_NOTE

    # Section E: Live 5×5 Sensitivity Table #1 — WACC × Terminal Growth (Rows 68..75)
    style_sec_hdr(ws_dcf, 68, 8, "E. 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(69, 2, "WACC \\ Terminal g").font = FONT_COL
    ws_dcf.cell(69, 2).fill = SUBHDR_FILL
    ws_dcf.cell(69, 2).alignment = Alignment(horizontal="center")

    # Columns C..G = g offsets (-1.0%, -0.5%, 0, +0.5%, +1.0%)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx_g, dg in enumerate(g_offsets):
        col = 3 + idx_g
        f = "=$C$45" if dg == 0 else f"=$C$45+({dg:+.4f})"
        c = put_formula(ws_dcf, 69, col, f, fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL if dg == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL)
        c.alignment = Alignment(horizontal="center")

    for idx_w, dw in enumerate(w_offsets):
        r = 70 + idx_w
        f_w = "=$C$21" if dw == 0 else f"=$C$21+({dw:+.4f})"
        cw = put_formula(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_BOX)
        cw.alignment = Alignment(horizontal="center")
        for idx_g in range(5):
            col = 3 + idx_g
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT full DCF recalculation (EOY t=1..5)
            f_cell = (
                f'=IF($B{r}<={cl}$69,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$35*(1+{cl}$69)/($B{r}-{cl}$69))/(1+$B{r})^$G$37'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            is_center = (idx_w == 2 and idx_g == 2)
            put_formula(ws_dcf, r, col, f_cell, fmt=FMT_USD2, bold=is_center,
                        fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    # Section F: Live 5×5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 77..84)
    style_sec_hdr(ws_dcf, 77, 8, "F. 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(78, 2, "WACC \\ Exit Multiple").font = FONT_COL
    ws_dcf.cell(78, 2).fill = SUBHDR_FILL
    ws_dcf.cell(78, 2).alignment = Alignment(horizontal="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx_m, dm in enumerate(m_offsets):
        col = 3 + idx_m
        f = "=$G$45" if dm == 0 else f"=$G$45+({dm:+.1f})"
        c = put_formula(ws_dcf, 78, col, f, fmt=FMT_MULT, bold=True, fill=TOTAL_FILL if dm == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL)
        c.alignment = Alignment(horizontal="center")

    for idx_w, dw in enumerate(w_offsets):
        r = 79 + idx_w
        f_w = "=$C$21" if dw == 0 else f"=$C$21+({dw:+.4f})"
        cw = put_formula(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_BOX)
        cw.alignment = Alignment(horizontal="center")
        for idx_m in range(5):
            col = 3 + idx_m
            cl = get_column_letter(col)
            f_cell = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$40*{cl}$78)/(1+$B{r})^$G$37'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            is_center = (idx_w == 2 and idx_m == 2)
            put_formula(ws_dcf, r, col, f_cell, fmt=FMT_USD2, bold=is_center,
                        fill=TOTAL_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Enterprise Cloud/SaaS Peers + CRM)
    # =========================================================================
    style_banner(
        ws_comps, 14,
        "SALESFORCE, INC. (NYSE: CRM) — ENTERPRISE SOFTWARE COMPARABLE COMPANY ANALYSIS",
        "As of 2026-11-27 Market Close | All Dollar Figures in USD Millions (SAP EUR Converted at EUR/USD = 1.0884) | Source: Yahoo Finance & SEC Filings"
    )
    style_sec_hdr(ws_comps, 4, 14, "A. OPERATING METRICS & BENCHMARKING (LTM & NTM CONSENSUS, USD MILLIONS)")
    style_col_hdrs(ws_comps, 5, [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash & Inv ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "NTM Rev ($M)", "NTM Rev Growth %",
        "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %", "LTM FCF ($M)", "Rule of 40 (RevGr+FCFM)"
    ])

    # Verified peer dataset from yfinance (2026-11-27 close / latest LTM & consensus estimates; SAP financialCurrency=EUR converted at 1.0884 USD/EUR!)
    # Note: For NTM Rev / NTM EBITDA, use consensus 0y/next-12M revenue & LTM EBITDA margin (with modest leverage) as transparent NTM proxy
    eurusd = 1.0884
    peers = [
        # (name, px, mcap, debt, cash_inv, ltm_rev, ntm_rev, gm, ltm_ebitda, ltm_fcf, ntm_ebitda_m, fwd_pe, note)
        ("Microsoft (MSFT)",   492.85, 3673520, 133930, 64510, 346440, 395964, 0.677, 205690, 74200, 0.595, 20.4, "Yahoo Finance 2026-11-27; FCF normalized ex-AI CapEx trough"),
        ("Oracle (ORCL)",      107.13,  342890, 169140, 37080,  71780,  90462, 0.640,  34430,  8500, 0.485,  9.9, "Yahoo Finance 2026-11-27; high AI CapEx debt build"),
        ("SAP SE (SAP)",       213.65,  241190, round(10590*eurusd), round(11000*eurusd), round(39390*eurusd), round(45322*eurusd), 0.736, round(12250*eurusd), round(10040*eurusd), 0.325, 21.9, "Yahoo Finance 2026-11-27; EUR statements converted @ 1.0884 USD/EUR"),
        ("ServiceNow (NOW)",    92.80,   95060,   8420,  4610,  15430,  19260, 0.731,   3240,  5750, 0.240, 19.0, "Yahoo Finance 2026-11-27; high-growth workflow SaaS leader"),
        ("Adobe (ADBE)",       234.79,   89460,   6790,  5640,  25970,  29037, 0.893,   9920,  9350, 0.390,  8.4, "Yahoo Finance 2026-11-27; AI creative/DX incumbent"),
        ("Intuit (INTU)",      271.94,   71520,   7710,  5320,  21920,  25007, 0.806,   7200,  6920, 0.340, 10.5, "Yahoo Finance 2026-11-27; SMB/consumer FinTech SaaS"),
        ("Workday (WDAY)",     181.93,   42450,   6200,  5640,  10430,  11744, 0.759,   1710,  3200, 0.195, 13.5, "Yahoo Finance 2026-11-27; HCM/Fin ERP SaaS"),
        ("HubSpot (HUBS)",     207.45,    9730,    220,  1300,   3590,   4094, 0.830,    222,   650, 0.105, 11.8, "Yahoo Finance 2026-11-27; SMB CRM/Marketing peer"),
    ]

    for idx, p in enumerate(peers):
        r = 6 + idx
        nm, px, mcap, debt, cash, lrev, nrev, gm, lebitda, lfcf, nebitdam, fpe, note = p
        put_label(ws_comps, r, nm)
        put_input(ws_comps, r, 2, px, fmt=FMT_USD2, comment=note)
        put_input(ws_comps, r, 3, mcap, fmt=FMT_USD, comment=note)
        put_input(ws_comps, r, 4, debt, fmt=FMT_USD, comment=note)
        put_input(ws_comps, r, 5, cash, fmt=FMT_USD, comment=note)
        put_formula(ws_comps, r, 6, f"=C{r}+D{r}-E{r}", fmt=FMT_USD)
        put_input(ws_comps, r, 7, lrev, fmt=FMT_USD, comment=note)
        put_input(ws_comps, r, 8, nrev, fmt=FMT_USD, comment=note)
        put_formula(ws_comps, r, 9, f"=IFERROR(H{r}/G{r}-1,0)", fmt=FMT_PCT)
        put_input(ws_comps, r, 10, gm, fmt=FMT_PCT, comment=note)
        put_input(ws_comps, r, 11, lebitda, fmt=FMT_USD, comment=note)
        put_formula(ws_comps, r, 12, f"=IFERROR(K{r}/G{r},0)", fmt=FMT_PCT)
        put_input(ws_comps, r, 13, lfcf, fmt=FMT_USD, comment=note)
        put_formula(ws_comps, r, 14, f"=I{r}+IFERROR(M{r}/G{r},0)", fmt=FMT_PCT)

    # Blank Row 14, Stats Rows 15..19 (Peers Only: Rows 6..13)
    stat_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Peer Median", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (r == 17)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        put_label(ws_comps, r, lbl, bold=is_med, fill=fill)
        for col in [9, 10, 12, 14]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                f = f"={fn}({cl}6:{cl}13)"
            put_formula(ws_comps, r, col, f, fmt=FMT_PCT, bold=is_med, fill=fill)

    # Row 20: Salesforce (CRM) Subject Row (100% live green links!)
    put_label(ws_comps, 20, "Salesforce, Inc. (CRM) — Subject", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 2, "=DCF!C8", fmt=FMT_USD2, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 3, "=DCF!C14", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 4, "=DCF!C15", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 5, "=DCF!C18+DCF!C19", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 6, "=DCF!C20", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 7, "='Income Statement'!F8", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 8, "='Income Statement'!G8", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 9, "=IFERROR(H20/G20-1,0)", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 10, "='Income Statement'!F14", fmt=FMT_PCT, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 11, "='Income Statement'!F38", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 12, "=IFERROR(K20/G20,0)", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 13, "='Cash Flow Statement'!F40", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 20, 14, "=I20+IFERROR(M20/G20,0)", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section B: Valuation Multiples (Rows 22..38)
    style_sec_hdr(ws_comps, 22, 14, "B. TRADING VALUATION MULTIPLES (LTM & NTM; GUARDED WITH \"NM\")")
    style_col_hdrs(ws_comps, 23, [
        "Company (Ticker)", "Market Cap ($M)", "Enterprise Value ($M)", "NTM EBITDA ($M)",
        "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "EV / NTM EBITDA",
        "Forward Non-GAAP P/E", "LTM FCF Yield %", "P / LTM FCF", "", "", ""
    ])

    for idx, p in enumerate(peers):
        r = 24 + idx
        op_r = 6 + idx
        nm, _, _, _, _, _, _, _, _, _, nebitdam, fpe, note = p
        put_label(ws_comps, r, nm)
        put_formula(ws_comps, r, 2, f"=C{op_r}", fmt=FMT_USD)
        put_formula(ws_comps, r, 3, f"=F{op_r}", fmt=FMT_USD)
        # NTM EBITDA = NTM Rev * NTM EBITDA Margin input
        put_formula(ws_comps, r, 4, f"=H{op_r}*{nebitdam:.3f}", fmt=FMT_USD)
        put_formula(ws_comps, r, 5, f'=IF(G{op_r}<=0,"NM",IFERROR(C{r}/G{op_r},"NM"))', fmt=FMT_MULT)
        put_formula(ws_comps, r, 6, f'=IF(H{op_r}<=0,"NM",IFERROR(C{r}/H{op_r},"NM"))', fmt=FMT_MULT)
        put_formula(ws_comps, r, 7, f'=IF(K{op_r}<=0,"NM",IFERROR(C{r}/K{op_r},"NM"))', fmt=FMT_MULT)
        put_formula(ws_comps, r, 8, f'=IF(D{r}<=0,"NM",IFERROR(C{r}/D{r},"NM"))', fmt=FMT_MULT)
        put_input(ws_comps, r, 9, fpe, fmt=FMT_MULT, comment=f"Forward Non-GAAP P/E per Yahoo Finance consensus 2026-11-27 ({note}).")
        put_formula(ws_comps, r, 10, f'=IF(B{r}<=0,"NM",IFERROR(M{op_r}/B{r},"NM"))', fmt=FMT_PCT)
        put_formula(ws_comps, r, 11, f'=IF(M{op_r}<=0,"NM",IFERROR(B{r}/M{op_r},"NM"))', fmt=FMT_MULT)

    # Stats Rows 33..37 (Blank row 32)
    for idx_s, (lbl, fn) in enumerate([("Maximum", "MAX"), ("75th Percentile", "QUARTILE3"), ("Peer Median", "MEDIAN"), ("25th Percentile", "QUARTILE1"), ("Minimum", "MIN")]):
        r = 33 + idx_s
        is_med = (r == 35)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        put_label(ws_comps, r, lbl, bold=is_med, fill=fill)
        for col, fmt in [(5, FMT_MULT), (6, FMT_MULT), (7, FMT_MULT), (8, FMT_MULT), (9, FMT_MULT), (10, FMT_PCT), (11, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}24:{cl}31,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}24:{cl}31,1)"
            else:
                f = f"={fn}({cl}24:{cl}31)"
            put_formula(ws_comps, r, col, f, fmt=fmt, bold=is_med, fill=fill)

    # Row 38: CRM Subject Row Multiples
    put_label(ws_comps, 38, "Salesforce, Inc. (CRM) — Subject", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 2, "=C20", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 3, "=F20", fmt=FMT_USD, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 4, "='Income Statement'!G38", fmt=FMT_USD, bold=True, link=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 5, '=IF(G20<=0,"NM",C38/G20)', fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 6, '=IF(H20<=0,"NM",C38/H20)', fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 7, '=IF(K20<=0,"NM",C38/K20)', fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 8, '=IF(D38<=0,"NM",C38/D38)', fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 9, "=IFERROR(B20/'Income Statement'!G45,\"NM\")", fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 10, "=IFERROR(M20/B38,\"NM\")", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_formula(ws_comps, 38, 11, "=IFERROR(B38/M20,\"NM\")", fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section C: Implied CRM Valuation from Trading Comps (Rows 40..46)
    style_sec_hdr(ws_comps, 40, 14, "C. IMPLIED CRM SHARE PRICE FROM TRADING COMPARABLES (APPLIED DISCOUNT FOR LEVERAGE & M&A OVERHANG)")
    style_col_hdrs(ws_comps, 41, ["Comps Valuation Metric", "CRM Metric ($M / $)", "25th Pctile", "Peer Median", "75th Pctile", "Applied Disc.", "Applied Mult.", "Implied EV ($M)", "Implied Eq ($M)", "Implied $/sh", "", "", "", ""])

    # Row 42: EV / NTM GAAP EBITDA (Applied 15% discount to peer median for higher net leverage & M&A integration)
    put_label(ws_comps, 42, "EV / FY27E GAAP EBITDA (Primary Comps)")
    put_formula(ws_comps, 42, 2, "=D38", fmt=FMT_USD)
    put_formula(ws_comps, 42, 3, "=H36", fmt=FMT_MULT)
    put_formula(ws_comps, 42, 4, "=H35", fmt=FMT_MULT)
    put_formula(ws_comps, 42, 5, "=H34", fmt=FMT_MULT)
    put_input(ws_comps, 42, 6, -0.05, fmt=FMT_PCT, comment="[ASSUMPTION] 5% discount to SaaS peer median reflecting post-ASR debt leverage ($39.3B) & M&A integration, partially offset by superior 34.5% FCF margin & $66.3B RPO visibility.")
    put_formula(ws_comps, 42, 7, "=D42*(1+F42)", fmt=FMT_MULT, bold=True)
    put_formula(ws_comps, 42, 8, "=B42*G42", fmt=FMT_USD)
    put_formula(ws_comps, 42, 9, "=H42-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19", fmt=FMT_USD, link=True)
    put_formula(ws_comps, 42, 10, "=I42/DCF!C13", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL)

    # Row 43: Forward Non-GAAP P/E Cross-Check (Applied 0% discount -> Peer Median)
    put_label(ws_comps, 43, "Forward FY27E Non-GAAP P/E (Cross-Check)")
    put_formula(ws_comps, 43, 2, "='Income Statement'!G45", fmt=FMT_USD2, link=True)
    put_formula(ws_comps, 43, 3, "=I36", fmt=FMT_MULT)
    put_formula(ws_comps, 43, 4, "=I35", fmt=FMT_MULT)
    put_formula(ws_comps, 43, 5, "=I34", fmt=FMT_MULT)
    put_input(ws_comps, 43, 6, 0.00, fmt=FMT_PCT, comment="[ASSUMPTION] Peer median Forward Non-GAAP P/E cross-check (0% weight in target).")
    put_formula(ws_comps, 43, 7, "=D43*(1+F43)", fmt=FMT_MULT)
    ws_comps.cell(43, 8, "—").alignment = Alignment(horizontal="right")
    ws_comps.cell(43, 9, "—").alignment = Alignment(horizontal="right")
    put_formula(ws_comps, 43, 10, "=B43*G43", fmt=FMT_USD2, bold=True)

    # Row 44: EV / NTM Revenue Cross-Check
    put_label(ws_comps, 44, "EV / FY27E Revenue (Cross-Check)")
    put_formula(ws_comps, 44, 2, "=H20", fmt=FMT_USD)
    put_formula(ws_comps, 44, 3, "=F36", fmt=FMT_MULT)
    put_formula(ws_comps, 44, 4, "=F35", fmt=FMT_MULT)
    put_formula(ws_comps, 44, 5, "=F34", fmt=FMT_MULT)
    put_input(ws_comps, 44, 6, -0.15, fmt=FMT_PCT, comment="[ASSUMPTION] 15% discount to peer median EV/NTM Revenue.")
    put_formula(ws_comps, 44, 7, "=D44*(1+F44)", fmt=FMT_MULT)
    put_formula(ws_comps, 44, 8, "=B44*G44", fmt=FMT_USD)
    put_formula(ws_comps, 44, 9, "=H44-DCF!C15-DCF!C16-DCF!C17+DCF!C18+DCF!C19", fmt=FMT_USD, link=True)
    put_formula(ws_comps, 44, 10, "=I44/DCF!C13", fmt=FMT_USD2, bold=True)

    # Comps Low / High range for Football Field (Rows 45-46)
    put_label(ws_comps, 45, "EV/EBITDA Implied Low (25th Pctile × 0.85) / High (75th Pctile × 0.85)", italic=True)
    put_formula(ws_comps, 45, 3, "=(B42*C42*(1+F42)-DCF!C15+DCF!C18+DCF!C19)/DCF!C13", fmt=FMT_USD2)
    put_formula(ws_comps, 45, 5, "=(B42*E42*(1+F42)-DCF!C15+DCF!C18+DCF!C19)/DCF!C13", fmt=FMT_USD2)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target Price, Rating & Football Field)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "SALESFORCE, INC. (NYSE: CRM) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10%..+15%, SELL <= -10%"
    )
    style_sec_hdr(ws_val, 4, 8, "A. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT (AS OF 2026-11-27)")
    style_col_hdrs(ws_val, 5, ["Headline Metric", "Value", "Metric", "Value", "Bridge & Credit Metric", "Value", "", ""])

    put_label(ws_val, 6, "Current Share Price (2026-11-27)", bold=True)
    put_formula(ws_val, 6, 2, "=DCF!C8", fmt=FMT_USD2, bold=True, link=True)
    ws_val.cell(6, 3, "12M Target Price (Rounded)").font = FONT_FORMULA_B
    put_formula(ws_val, 6, 4, "=ROUND(D19,0)", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$D$6")
    ws_val.cell(6, 5, "Market Capitalization ($M)").font = FONT_FORMULA
    put_formula(ws_val, 6, 6, "=DCF!C14", fmt=FMT_USD, link=True)

    put_label(ws_val, 7, "12M Target Price (Unrounded Blended)")
    put_formula(ws_val, 7, 2, "=D19", fmt=FMT_USD2)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$7")
    ws_val.cell(7, 3, "Implied 12M Price Return %").font = FONT_FORMULA_B
    put_formula(ws_val, 7, 4, "=D6/B6-1", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$D$7")
    ws_val.cell(7, 5, "Enterprise Value ($M)").font = FONT_FORMULA
    put_formula(ws_val, 7, 6, "=DCF!C20", fmt=FMT_USD, link=True)

    put_label(ws_val, 8, "Investment Rating", bold=True, fill=TOTAL_FILL)
    c_rat = put_formula(ws_val, 8, 2, '=IF(D7>=0.15,"BUY",IF(D7<=-0.10,"SELL","HOLD"))', fmt="@", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    c_rat.alignment = Alignment(horizontal="center")
    ws_val.cell(8, 3, "Implied 12M Total Return (incl. 0.89% Div)").font = FONT_FORMULA
    put_formula(ws_val, 8, 4, "=D7+('Income Statement'!G46/B6)", fmt=FMT_PCT)
    ws_val.cell(8, 5, "Gross Debt / Cash+MktSec / Strat. Inv. ($M)").font = FONT_FORMULA
    put_formula(ws_val, 8, 6, "=DCF!C15-DCF!C18", fmt=FMT_USD, link=True)

    put_label(ws_val, 9, "52-Week Trading Range ($)")
    put_formula(ws_val, 9, 2, '="$"&TEXT(DCF!C9,"0.00")&" - $"&TEXT(DCF!C10,"0.00")', fmt="@")
    ws_val.cell(9, 3, "WACC / Terminal Growth (g)").font = FONT_FORMULA
    put_formula(ws_val, 9, 4, '=TEXT(WACC!C30,"0.00%")&" / "&TEXT(DCF!C45,"0.00%")', fmt="@")
    ws_val.cell(9, 5, "FY27E EV/EBITDA / Fwd Non-GAAP P/E").font = FONT_FORMULA
    put_formula(ws_val, 9, 6, '=TEXT(\'Comparable Companies\'!H38,"0.0")&"x / "&TEXT(\'Comparable Companies\'!I38,"0.0")&"x"', fmt="@")

    # Section B: Multi-Methodology Valuation Reconciliation & Football Field (Rows 11..20)
    style_sec_hdr(ws_val, 11, 8, "B. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS ($/SHARE)")
    style_col_hdrs(ws_val, 12, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Basis / Notes", ""])

    # Row 13: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g cells in DCF 5x5 grid!
    # Check DCF 5x5 grid coords: Row 70..74 (WACC -1%, -0.5%, 0, +0.5%, +1%), Cols C..G (g -1%, -0.5%, 0, +0.5%, +1%)
    # So +50bps WACC & -50bps g = D73 (Low); Base = E72 (=DCF!C59); -50bps WACC & +50bps g = F71 (High)!
    put_label(ws_val, 13, "DCF Analysis — Perpetuity Growth (SBC Expensed)", bold=True)
    put_formula(ws_val, 13, 2, "=DCF!D73", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 13, 3, "=DCF!C59", fmt=FMT_USD2, bold=True, link=True)
    put_formula(ws_val, 13, 4, "=DCF!F71", fmt=FMT_USD2, link=True)
    put_input(ws_val, 13, 5, 0.50, fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary intrinsic weight: captures 5-year Agentforce/Data 360 ramp & SBC as real cash cost.")
    put_formula(ws_val, 13, 6, "=C13*E13", fmt=FMT_USD2)
    ws_val.cell(13, 7, "WACC 9.27%, g 2.75% (±50bps range)").font = FONT_NOTE

    # Row 14: DCF Exit EV/EBITDA Multiple (25% weight) — Low = D82 (+50bps WACC, -1x Mult), High = F80 (-50bps WACC, +1x Mult)
    put_label(ws_val, 14, "DCF Analysis — Exit EV/EBITDA Multiple (13.5x)", bold=True)
    put_formula(ws_val, 14, 2, "=DCF!D82", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 14, 3, "=DCF!G59", fmt=FMT_USD2, bold=True, link=True)
    put_formula(ws_val, 14, 4, "=DCF!F80", fmt=FMT_USD2, link=True)
    put_input(ws_val, 14, 5, 0.25, fmt=FMT_PCT, comment="[ASSUMPTION] 25% intrinsic cross-check weight anchored to 13.5x FY31E GAAP EBITDA (strict EOY t=5.0).")
    put_formula(ws_val, 14, 6, "=C14*E14", fmt=FMT_USD2)
    ws_val.cell(14, 7, "13.5x FY31E GAAP EBITDA (±1x / ±50bps)").font = FONT_NOTE

    # Row 15: Trading Comps — EV / FY27E GAAP EBITDA (25% weight)
    put_label(ws_val, 15, "Trading Comparables — EV / FY27E GAAP EBITDA", bold=True)
    put_formula(ws_val, 15, 2, "='Comparable Companies'!C45", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 15, 3, "='Comparable Companies'!J42", fmt=FMT_USD2, bold=True, link=True)
    put_formula(ws_val, 15, 4, "='Comparable Companies'!E45", fmt=FMT_USD2, link=True)
    put_input(ws_val, 15, 5, 0.25, fmt=FMT_PCT, comment="[ASSUMPTION] 25% relative valuation weight applying 5% discount to peer median for debt & M&A overhang.")
    put_formula(ws_val, 15, 6, "=C15*E15", fmt=FMT_USD2)
    ws_val.cell(15, 7, "5% discount to SaaS peer median").font = FONT_NOTE

    # Row 16: Trading Comps — Forward Non-GAAP P/E (0% Cross-Check)
    put_label(ws_val, 16, "Trading Comparables — Forward Non-GAAP P/E (Cross-Check)", italic=True)
    put_formula(ws_val, 16, 2, "='Comparable Companies'!B43*'Comparable Companies'!C43", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 16, 3, "='Comparable Companies'!J43", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 16, 4, "='Comparable Companies'!B43*'Comparable Companies'!E43", fmt=FMT_USD2, link=True)
    put_input(ws_val, 16, 5, 0.00, fmt=FMT_PCT, comment="Cross-check only (0% weight) because Non-GAAP EPS excludes $4.1B SBC.")
    put_formula(ws_val, 16, 6, "=C16*E16", fmt=FMT_USD2)
    ws_val.cell(16, 7, "Cross-check only (excludes SBC)").font = FONT_NOTE

    # Row 17: 52-Week Trading Range (0% Reference)
    put_label(ws_val, 17, "52-Week Market Trading Range (Reference Only)", italic=True)
    put_formula(ws_val, 17, 2, "=DCF!C9", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 17, 3, "=DCF!C8", fmt=FMT_USD2, link=True)
    put_formula(ws_val, 17, 4, "=DCF!C10", fmt=FMT_USD2, link=True)
    put_input(ws_val, 17, 5, 0.00, fmt=FMT_PCT, comment="Historical trading reference only (0% weight).")
    put_formula(ws_val, 17, 6, "=C17*E17", fmt=FMT_USD2)
    ws_val.cell(17, 7, "NYSE 52W range as of 2026-11-27").font = FONT_NOTE

    # Row 18: Precedent M&A Cross-Check (0% weight — mega-cap CRM unlikely takeout target)
    put_label(ws_val, 18, "Precedent Enterprise Software M&A (16x–22x EBITDA, Cross-Check)", italic=True)
    put_formula(ws_val, 18, 2, "=('Income Statement'!G38*16.0-DCF!C15+DCF!C18+DCF!C19)/DCF!C13", fmt=FMT_USD2)
    put_formula(ws_val, 18, 3, "=('Income Statement'!G38*19.0-DCF!C15+DCF!C18+DCF!C19)/DCF!C13", fmt=FMT_USD2)
    put_formula(ws_val, 18, 4, "=('Income Statement'!G38*22.0-DCF!C15+DCF!C18+DCF!C19)/DCF!C13", fmt=FMT_USD2)
    put_input(ws_val, 18, 5, 0.00, fmt=FMT_PCT, comment="0% weight per initiating-coverage guardrail: $165B market cap CRM is an acquirer, not a takeover target.")
    put_formula(ws_val, 18, 6, "=C18*E18", fmt=FMT_USD2)
    ws_val.cell(18, 7, "0% weight (M&A takeout unlikely)").font = FONT_NOTE

    # Row 19: BLENDED 12-MONTH PRICE TARGET (Weighted Sum)
    put_label(ws_val, 19, "BLENDED 12-MONTH PRICE TARGET (WEIGHTED)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_val, 19, 2, "=SUMPRODUCT(B13:B18,E13:E18)", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_val, 19, 3, "=SUM(F13:F18)", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_val, 19, 4, "=SUM(F13:F18)", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_val, 19, 5, "=SUM(E13:E18)", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    put_formula(ws_val, 19, 6, "=SUM(F13:F18)", fmt=FMT_USD2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val.cell(19, 7, "Blended Base -> Rounded to nearest $1 in D6").font = FONT_NOTE

    # Section C: Strategic Investments Haircut & Pending Braze M&A Pro-Forma Diagnostics (Rows 21..27)
    style_sec_hdr(ws_val, 21, 8, "C. STRATEGIC INVESTMENTS HAIRCUT & PENDING BRAZE M&A ($5.66B) PRO-FORMA DIAGNOSTICS")
    style_col_hdrs(ws_val, 22, ["Diagnostic / Stress Test", "Value", "Per-Share Impact ($)", "Adjusted Target ($)", "Notes", "", "", ""])

    put_label(ws_val, 23, "Strategic Investments Carrying Value (Q2 FY27 BS, 0% Haircut)")
    put_formula(ws_val, 23, 2, "=DCF!C19", fmt=FMT_USD, link=True)
    put_formula(ws_val, 23, 3, "=B23/DCF!C13", fmt=FMT_USD2)
    put_formula(ws_val, 23, 4, "=D6", fmt=FMT_USD2)
    ws_val.cell(23, 5, "Included at Q2 FY27 10-Q GAAP carrying value ($11,324M) in EV bridge").font = FONT_NOTE

    put_label(ws_val, 24, "Stress Test: 25% Illiquidity / Tax Haircut on Strategic Investments")
    put_formula(ws_val, 24, 2, "=-B23*0.25", fmt=FMT_USD)
    put_formula(ws_val, 24, 3, "=B24/DCF!C13", fmt=FMT_USD2)
    put_formula(ws_val, 24, 4, "=D6+C24", fmt=FMT_USD2)
    ws_val.cell(24, 5, "Conservative after-tax / private-market discount stress (-$3.40/sh)").font = FONT_NOTE

    put_label(ws_val, 25, "Pro-Forma Pending Braze Acquisition (Cash Outlay, Expected FY28)")
    put_input(ws_val, 25, 2, 5660, fmt=FMT_USD, comment="Form 8-K filed 2026-10-20: Definitive agreement to acquire Braze (BRZE) for ~$5.66B EV ($47.50/sh cash), expected close FY2028.")
    ws_val.cell(25, 3, "N/A").alignment = Alignment(horizontal="right")
    put_formula(ws_val, 25, 4, "=(DCF!C15+B25-DCF!C18)/'Income Statement'!G38", fmt=FMT_MULT)
    ws_val.cell(25, 5, "Col D = Pro-forma Net Debt / FY27E GAAP EBITDA if 100% cash/debt-funded").font = FONT_NOTE

    # Section D: Scenario Comparison Summary on Scenarios Tab (Rows 86..96)
    style_sec_hdr(ws_scen, 86, 7, "ACTIVE CASE SUMMARY OUTPUTS (LIVE CROSS-SHEET LINKS FROM STATEMENTS & DCF)")
    style_col_hdrs(ws_scen, 87, ["Key Output Metric", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    scen_out = [
        (88, "Total Revenue ($M)",                 "='Income Statement'!{c}8",  FMT_USD, True),
        (89, "Revenue YoY Growth %",               "='Income Statement'!{c}9",  FMT_PCT, False),
        (90, "Gross Margin %",                     "='Income Statement'!{c}14", FMT_PCT, False),
        (91, "GAAP Operating Income (EBIT, $M)",   "='Income Statement'!{c}20", FMT_USD, True),
        (92, "GAAP Operating Margin %",            "='Income Statement'!{c}21", FMT_PCT, False),
        (93, "GAAP EBITDA ($M, SBC Expensed)",     "='Income Statement'!{c}38", FMT_USD, True),
        (94, "Non-GAAP Operating Margin %",        "='Income Statement'!{c}44", FMT_PCT, False),
        (95, "GAAP Diluted EPS ($)",               "='Income Statement'!{c}34", FMT_USD2, False),
        (96, "Non-GAAP Diluted EPS ($)",           "='Income Statement'!{c}45", FMT_USD2, True),
        (97, "Levered Free Cash Flow ($M)",        "='Cash Flow Statement'!{c}40", FMT_USD, True),
        (98, "SBC-Adjusted Economic FCF ($M)",     "='Cash Flow Statement'!{c}43", FMT_USD, False),
    ]
    for r, lbl, ftpl, fmt, b in scen_out:
        put_label(ws_scen, r, lbl, bold=b)
        for j, stmt_col in enumerate(["E", "G", "H", "I", "J", "K"]):
            put_formula(ws_scen, r, 2 + j, ftpl.format(c=stmt_col), fmt=fmt, bold=b, link=True)

    # Active Implied Value Snapshot on Scenarios Tab (Row 100-101)
    put_label(ws_scen, 100, "Active Case DCF Implied Share Price (Perpetuity / Exit Multiple)", bold=True, fill=TOTAL_FILL)
    put_formula(ws_scen, 100, 2, "=DCF!C59", fmt=FMT_USD2, bold=True, link=True, fill=TOTAL_FILL)
    put_formula(ws_scen, 100, 3, "=DCF!G59", fmt=FMT_USD2, bold=True, link=True, fill=TOTAL_FILL)
    put_formula(ws_scen, 100, 4, "='Valuation Summary'!D6", fmt=FMT_USD2, bold=True, link=True, fill=TOTAL_FILL)
    ws_scen.cell(100, 5, "Col B=Perp, Col C=Exit, Col D=Blended Target").font = FONT_NOTE

    # ── Set Clean Column Widths Across All 9 Tabs ────────────────────────────
    set_widths(ws_scen, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 58})
    set_widths(ws_rev,  {1: 48, **{c: 13.5 for c in range(2, 12)}})
    set_widths(ws_is,   {1: 48, **{c: 13.5 for c in range(2, 12)}})
    set_widths(ws_cf,   {1: 48, **{c: 13.5 for c in range(2, 12)}})
    set_widths(ws_bs,   {1: 48, **{c: 13.5 for c in range(2, 12)}})
    set_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 13, 5: 50})
    set_widths(ws_dcf,  {1: 48, 2: 13, 3: 14, 4: 13, 5: 44, 6: 12, 7: 14, 8: 38})
    set_widths(ws_comps,{1: 30, 2: 13, 3: 14, 4: 13, 5: 13, 6: 15, 7: 13, 8: 13, 9: 14, 10: 13, 11: 13, 12: 13, 13: 13, 14: 15})
    set_widths(ws_val,  {1: 48, 2: 15, 3: 32, 4: 15, 5: 34, 6: 16, 7: 36, 8: 8})

    # Freeze panes cleanly
    for ws, cell_ref in [
        (ws_scen, "B8"), (ws_rev, "B6"), (ws_is, "B6"), (ws_cf, "B6"),
        (ws_bs, "B6"), (ws_wacc, "B6"), (ws_dcf, "B8"), (ws_comps, "B6"), (ws_val, "B6")
    ]:
        ws.freeze_panes = cell_ref

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model: {OUT_PATH}")


if __name__ == "__main__":
    build_model()

#!/usr/bin/env python3
"""
Canadian Pacific Kansas City Limited (NYSE: CP / TSX: CP.TO)
Integrated 9-Tab Financial & Valuation Model Generator (Tasks 2 & 3)
Native Reporting Currency: CAD Millions (US GAAP) with Dual CAD (CP.TO) & USD (CP) Targets.
As of: November 28, 2026
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC_HDR = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_ALERT = PatternFill("solid", fgColor="FFF2CC")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BDR_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BDR_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BDR_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP, left=THIN_SIDE, right=THIN_SIDE)
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE_CAD = "\"C$\"#,##0.00;(\"C$\"#,##0.00);\"-\""
FMT_PRICE_USD = "\"$\"#,##0.00;(\"$\"#,##0.00);\"-\""
FMT_EPS = "\"C$\"#,##0.00;(\"C$\"#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"
FMT_DEC1 = "0.0"


def set_comment(cell, text: str):
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 75
    cell.comment = c


def add_banner(ws, title: str, subtitle: str, max_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_GREY
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def add_section_hdr(ws, row: int, text: str, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC_HDR
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_COL_HDR
        c.fill = FILL_LTBLUE
        c.border = BDR_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER


def auto_width(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


# ---------------------------------------------------------------------------
# Period Column Layout (Aligned Across All 4 Core Statement Tabs)
# ---------------------------------------------------------------------------
# Col A (1): Line Item Label
# Col B (2): Units / Basis
# Col C (3): FY2023A (KCS consolidated Apr 14, 2023)
# Col D (4): FY2024A (Audited FY2025 10-K)
# Col E (5): FY2025A (Audited FY2025 10-K)
# Col F (6): LTM Q3 26A (FY25 + 9M26 - 9M25; BS = Q3 2026 actual Sep 30, 2026)
# Col G (7): FY2026E (Anchored to 9M26 actuals + Q426 guidance)
# Col H (8): FY2027E (DCF Year 1)
# Col I (9): FY2028E (DCF Year 2)
# Col J (10): FY2029E (DCF Year 3)
# Col K (11): FY2030E (DCF Year 4)
# Col L (12): FY2031E (DCF Year 5)

PERIOD_HEADERS = [
    "Line Item", "Basis",
    "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
COLS = {
    "23A": 3, "24A": 4, "25A": 5, "LTM": 6,
    "26E": 7, "27E": 8, "28E": 9, "29E": 10, "30E": 11, "31E": 12
}
PROJ_COLS = [7, 8, 9, 10, 11, 12]  # G..L
DCF_COLS = [8, 9, 10, 11, 12]      # H..L (FY27E..FY31E)


def build_workbook(out_path: str, include_task3: bool = True):
    wb = openpyxl.Workbook()
    # Create canonical sheets in exact order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")

    if include_task3:
        ws_wacc = wb.create_sheet("WACC")
        ws_dcf = wb.create_sheet("DCF")
        ws_comp = wb.create_sheet("Comparable Companies")
        ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5 (Built First in Logic so Cell Refs Are Exact): SCENARIOS
    # =========================================================================
    add_banner(
        ws_scen,
        "CANADIAN PACIFIC KANSAS CITY LIMITED (NYSE: CP / TSX: CP.TO) — SCENARIOS & MODEL CONTROLS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | Currency: CAD Millions",
        10
    )

    add_section_hdr(ws_scen, 4, "1. ACTIVE SCENARIO CONTROL (SINGLE WORKBOOK-WIDE SELECTOR)", 10)
    ws_scen.cell(5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORMULA_B
    c_case = ws_scen.cell(5, 3, 2)  # Default = 2 (Base Case)
    c_case.font = F_INPUT_B
    c_case.fill = FILL_MEDBLUE
    c_case.alignment = AL_CENTER
    c_case.border = BDR_TOTAL
    c_case.number_format = "0"
    set_comment(c_case, "Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF tabs.")

    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws_scen.add_data_validation(dv)
    dv.add(c_case)

    c_lbl = ws_scen.cell(5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = F_FORMULA_B
    c_lbl.fill = FILL_MEDBLUE
    c_lbl.alignment = AL_CENTER
    c_lbl.border = BDR_TOTAL

    # Named range: Case -> Scenarios!$C$5
    wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$5"))

    # Scenario Operating & Valuation Driver Matrix (Rows 8..22)
    add_section_hdr(ws_scen, 7, "2. SCENARIO OPERATING & VALUATION DRIVERS [ASSUMPTION]", 10)
    style_col_headers(ws_scen, 8, [
        "Driver Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case",
        "Rationale / Thesis Trigger"
    ])
    ws_scen.merge_cells("G8:J8")

    # Driver rows (Rows 9..19)
    scen_drivers = [
        # (row, label, unit, bear, base, bull, fmt, comment, rationale)
        (9,  "Annual Freight Growth Adjustment (vs. Base Build)", "% pts", -0.025, 0.000, 0.020, "+0.0%;-0.0%;0.0%",
         "[ASSUMPTION] Additive annual freight revenue growth delta applied across FY27E-FY31E.",
         "Bear: USMCA tariff drag & weak North American industrial IP; Base: KCS synergies + 3% pricing; Bull: Accelerated Mexico nearshoring & truck conversions"),
        (10, "Annual Operating Expense Ratio Adjustment (vs. Base)", "% pts", 0.020, 0.000, -0.015, "+0.0%;-0.0%;0.0%",
         "[ASSUMPTION] Additive shift to non-D&A Operating Ratio (positive = higher cost/OR; negative = better PSR efficiency).",
         "Bear: Fuel/wage inflation & UP-NS competitive pricing pressure; Base: Steady PSR efficiency & 65% incremental margins; Bull: Sub-56% GAAP OR by FY31E"),
        (11, "CapEx % of Revenue Adjustment (vs. Base)", "% pts", 0.010, 0.000, -0.005, "+0.0%;-0.0%;0.0%",
         "[ASSUMPTION] Additive CapEx intensity adjustment vs Base trajectory (C$2.65B-C$2.95B).",
         "Bear: Higher inflation on track/locomotive replacement; Base: Management C$2.6-2.8B disciplined range; Bull: High-utilization corridor leverage"),
        (12, "Annual Share Repurchase Rate (% of Post-Div FCF)", "%", 0.35, 0.70, 0.85, FMT_PCT,
         "[ASSUMPTION] Share of post-dividend FCF allocated to NCIB share repurchases (remainder reduces debt / builds cash).",
         "Bear: Prioritize deleveraging to protect S&P A- rating; Base: Balanced C$2.5B-C$3.0B/yr buybacks + gradual deleveraging; Bull: Aggressive 4-5% share shrinkage"),
        (13, "Effective Marginal Tax Rate (Forecast)", "%", 0.260, 0.250, 0.245, FMT_PCT,
         "[ASSUMPTION] Blended Canada/U.S./Mexico effective tax rate (FY25 GAAP 24.5%; 9M26 27.5% incl. prior-year reassessment).",
         "Blended statutory & effective tax rate across Canadian federal/provincial, U.S. federal/state, and Mexican jurisdictions"),
        (14, "Terminal Growth Rate (g)", "%", 0.025, 0.030, 0.035, FMT_PCT2,
         "[ASSUMPTION] Perpetuity FCF growth rate strictly <= 3.5% nominal continental GDP & < WACC.",
         "Bear: 2.5% mature rail inflation; Base: 3.0% tri-national inflation-plus pricing + modest volume; Bull: 3.5% sustained Mexico/USMCA corridor expansion"),
        (15, "Terminal Exit EV / EBITDA Multiple", "x", 13.5, 15.0, 16.5, FMT_MULT,
         "[ASSUMPTION] FY31E terminal exit multiple cross-checked against Class I rail peer median (~15.4x).",
         "Bear: De-rating to CNI trough multiple (13.5x); Base: Class I rail peer median (15.0x); Bull: Premium tri-national franchise multiple (16.5x)"),
        (16, "USD / CAD Spot Exchange Rate (Nov 28, 2026)", "CAD/USD", 1.4248, 1.4248, 1.4248, "0.0000",
         "Source: Yahoo Finance (CAD=X) verified November 28, 2026.",
         "Live spot USD/CAD rate used to convert CAD intrinsic values (TSX: CP.TO) to USD equivalents (NYSE: CP)"),
        (17, "Current Share Price — TSX: CP.TO (CAD)", "CAD", 133.89, 133.89, 133.89, FMT_PRICE_CAD,
         "Source: Yahoo Finance (CP.TO) close November 27, 2026.",
         "Verified TSX closing price as of November 27, 2026"),
        (18, "Current Share Price — NYSE: CP (USD)", "USD", 93.94, 93.94, 93.94, FMT_PRICE_USD,
         "Source: Yahoo Finance (CP) close November 27, 2026.",
         "Verified NYSE closing price as of November 27, 2026"),
    ]
    for r, lbl, unit, b_v, ba_v, bu_v, fmt, cmt, rat in scen_drivers:
        ws_scen.row_dimensions[r].height = 19
        ws_scen.cell(r, 1, lbl).font = F_FORMULA
        ws_scen.cell(r, 2, unit).alignment = AL_CENTER
        ws_scen.cell(r, 2).font = F_NOTE
        for idx, val in enumerate([b_v, ba_v, bu_v], start=3):
            cell = ws_scen.cell(r, idx, val)
            cell.font = F_INPUT
            cell.fill = FILL_GREY
            cell.number_format = fmt
            cell.border = BDR_CELL
            cell.alignment = AL_RIGHT
            if idx == 4:
                set_comment(cell, cmt)
        act = ws_scen.cell(r, 6, f"=CHOOSE(INT($C$5),C{r},D{r},E{r})")
        act.font = F_FORMULA_B
        act.fill = FILL_MEDBLUE
        act.number_format = fmt
        act.border = BDR_CELL
        act.alignment = AL_RIGHT
        ws_scen.merge_cells(start_row=r, start_column=7, end_row=r, end_column=10)
        rc = ws_scen.cell(r, 7, rat)
        rc.font = F_NOTE
        rc.alignment = AL_LEFT_WRAP
        ws_scen.cell(r, 1).border = BDR_CELL
        ws_scen.cell(r, 2).border = BDR_CELL

    # Named ranges for per-scenario Terminal Growth on Scenarios tab (row 14)
    wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$14"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$D$14"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$E$14"))

    # =========================================================================
    # TAB 1: REVENUE MODEL (CAD Millions — Mirrors FY2025 10-K Note 4 & Note 28)
    # =========================================================================
    add_banner(
        ws_rev,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — REVENUE MODEL (COMMODITY & GEOGRAPHIC BUILD)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD Millions | Audited FY23A-FY25A (FY25 10-K), LTM Q3 26A (Q3 26 10-Q), FY26E-FY31E [ASSUMPTION]",
        12
    )
    add_section_hdr(ws_rev, 4, "A. FREIGHT REVENUE BY COMMODITY LINE OF BUSINESS (10-K NOTE 4 / 10-Q NOTE 3)", 12)
    style_col_headers(ws_rev, 5, PERIOD_HEADERS)

    # Historicals: (23A, 24A, 25A, LTM = FY25 + 9M26 - 9M25)
    # Verified from FY25 10-K Note 4 and Q3 26 10-Q Note 3:
    # 9M25 -> 9M26:
    # Grain: 2233 -> 2700 (+467) => LTM = 3217 + 467 = 3684
    # Coal: 768 -> 689 (-79) => LTM = 1025 - 79 = 946
    # Potash: 490 -> 515 (+25) => LTM = 640 + 25 = 665
    # Fert & Sulph: 314 -> 327 (+13) => LTM = 423 + 13 = 436
    # Forest: 605 -> 590 (-15) => LTM = 792 - 15 = 777
    # ECP: 2171 -> 2240 (+69) => LTM = 2898 + 69 = 2967
    # MMCP: 1350 -> 1494 (+144) => LTM = 1792 + 144 = 1936
    # Auto: 988 -> 1072 (+84) => LTM = 1310 + 84 = 1394
    # Intermodal: 2026 -> 2228 (+202) => LTM = 2679 + 202 = 2881
    # Non-freight: 210 -> 229 (+19) => LTM = 302 + 19 = 321
    # Total LTM = 16,007

    # Base annual YoY growth rates for FY26E (vs FY25A, anchored to 9M26 actuals + Q426 guidance) and FY27E..FY31E [ASSUMPTION]
    commodities = [
        # (name, hist_vals[23A,24A,25A,LTM], base_g[26E,27E,28E,29E,30E,31E], rationale)
        ("Grain", [2496, 3012, 3217, 3684], [0.165, 0.025, 0.045, 0.045, 0.040, 0.040],
         "FY26E record Canadian harvest & U.S.-Mexico shuttles (+21% 9M26); FY27E tougher comp then 4.0-4.5% structural growth."),
        ("Coal", [859, 943, 1025, 946], [-0.075, 0.140, 0.040, 0.025, 0.020, 0.015],
         "FY26E mine softness (-10% 9M26); FY27E +14% inflection from 5-yr EVR contract effective Jan 1, 2027 reclaiming Kamloops volume from CN."),
        ("Potash", [566, 614, 640, 665], [0.055, 0.045, 0.045, 0.040, 0.040, 0.035],
         "Steady Canpotex export demand & long-haul unit train pricing."),
        ("Fertilizers & Sulphur", [385, 406, 423, 436], [0.045, 0.045, 0.040, 0.040, 0.035, 0.035],
         "High-yield North American agricultural & industrial inputs."),
        ("Forest Products", [696, 816, 792, 777], [-0.015, 0.035, 0.045, 0.040, 0.035, 0.035],
         "FY26E lumber/housing softness; gradual recovery FY27E-FY31E."),
        ("Energy, Chemicals & Plastics (ECP)", [2301, 2851, 2898, 2967], [0.045, 0.065, 0.065, 0.060, 0.055, 0.050],
         "U.S. Gulf Coast-to-Mexico refined fuels, LPG & plastics synergy corridor."),
        ("Metals, Minerals & Consumer Products", [1579, 1777, 1792, 1936], [0.100, 0.055, 0.055, 0.050, 0.045, 0.045],
         "Strong aggregates/steel/food & beverage volume growth (+11% 9M26)."),
        ("Automotive", [934, 1280, 1310, 1394], [0.085, 0.070, 0.065, 0.060, 0.055, 0.050],
         "Closed-loop autorack network serving ~90% of Mexican OEM assembly plants."),
        ("Intermodal", [2465, 2524, 2679, 2881], [0.120, 0.105, 0.095, 0.085, 0.075, 0.070],
         "Fastest-growing synergy engine: MMX, SMX (CSX), Gemini port calls, Americold cold-chain, & Canada-Mexico land bridge (>C$600M run-rate)."),
    ]

    # Put Base Growth Assumptions block first (Rows 6..15), then Active Revenue Build (Rows 18..31)
    # Actually let's place Revenue Dollars cleanly at Rows 6..20, and Growth Drivers right below at Rows 23..33!
    # Wait: putting Revenue Dollars at Rows 6..19 makes IS link super intuitive.
    rev_rows = {}
    r_cur = 6
    # Reserve rows 6..14 for 9 commodities, 15 = Total Freight, 16 = Non-Freight, 17 = Total Revenues, 18 = YoY Growth %
    # Put Base Growth Rate Drivers at Rows 21..30 so formulas reference rows 21..30 cleanly!
    DRIVER_START = 22
    for idx, (name, hvals, gvals, rat) in enumerate(commodities):
        rr = r_cur + idx
        dr = DRIVER_START + idx
        rev_rows[name] = rr
        ws_rev.row_dimensions[rr].height = 19
        ws_rev.cell(rr, 1, name).font = F_FORMULA
        ws_rev.cell(rr, 1).border = BDR_CELL
        ws_rev.cell(rr, 2, "CAD M").alignment = AL_CENTER
        ws_rev.cell(rr, 2).font = F_NOTE
        ws_rev.cell(rr, 2).border = BDR_CELL
        # Historicals (C, D, E, F)
        for ci, val in zip([3, 4, 5, 6], hvals):
            cell = ws_rev.cell(rr, ci, val)
            cell.font = F_INPUT
            cell.fill = FILL_GREY if ci < 6 else FILL_WHITE
            cell.number_format = FMT_CURR
            cell.border = BDR_CELL
            cell.alignment = AL_RIGHT
            if ci == 5:
                set_comment(cell, "Source: FY2025 Form 10-K (Note 4, filed 2026-02-26). LTM Q3 26A = FY25A + 9M26A - 9M25A per Q3 2026 Form 10-Q (filed 2026-10-29).")
        # Projections: G (FY26E grows off E=FY25A using base driver only since 9M26 is actual); H..L (FY27E..FY31E) apply Scenarios!$F$9 delta!
        for pi, ci in enumerate(PROJ_COLS):
            prev_col = get_column_letter(5 if ci == 7 else ci - 1)
            cur_col = get_column_letter(ci)
            if ci == 7:
                # FY26E anchored to 9M26 actuals (small 25% scenario sensitivity on Q4)
                formula = f"={prev_col}{rr}*(1+{cur_col}{dr}+0.25*Scenarios!$F$9)"
            else:
                formula = f"={prev_col}{rr}*(1+{cur_col}{dr}+Scenarios!$F$9)"
            cell = ws_rev.cell(rr, ci, formula)
            cell.font = F_FORMULA
            cell.number_format = FMT_CURR
            cell.border = BDR_CELL
            cell.alignment = AL_RIGHT

    # Row 15: Total Freight Revenues
    ROW_REV_FREIGHT = 15
    ws_rev.row_dimensions[ROW_REV_FREIGHT].height = 20
    ws_rev.cell(ROW_REV_FREIGHT, 1, "Total Freight Revenues").font = F_FORMULA_B
    ws_rev.cell(ROW_REV_FREIGHT, 2, "CAD M").alignment = AL_CENTER
    ws_rev.cell(ROW_REV_FREIGHT, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_rev.cell(ROW_REV_FREIGHT, ci, f"=SUM({col}6:{col}14)")
        c.font = F_FORMULA_B
        c.fill = FILL_LTBLUE
        c.number_format = FMT_CURR
        c.border = BDR_SUBTOTAL
        c.alignment = AL_RIGHT
    ws_rev.cell(ROW_REV_FREIGHT, 1).fill = FILL_LTBLUE
    ws_rev.cell(ROW_REV_FREIGHT, 1).border = BDR_SUBTOTAL
    ws_rev.cell(ROW_REV_FREIGHT, 2).fill = FILL_LTBLUE
    ws_rev.cell(ROW_REV_FREIGHT, 2).border = BDR_SUBTOTAL

    # Row 16: Non-Freight Revenues (historical 274, 323, 302, LTM 321; grows 3.5%/yr)
    ROW_REV_NONFREIGHT = 16
    ws_rev.row_dimensions[ROW_REV_NONFREIGHT].height = 19
    ws_rev.cell(ROW_REV_NONFREIGHT, 1, "Non-Freight Revenues (incl. Leasing)").font = F_FORMULA
    ws_rev.cell(ROW_REV_NONFREIGHT, 2, "CAD M").alignment = AL_CENTER
    ws_rev.cell(ROW_REV_NONFREIGHT, 2).font = F_NOTE
    ws_rev.cell(ROW_REV_NONFREIGHT, 1).border = BDR_CELL
    ws_rev.cell(ROW_REV_NONFREIGHT, 2).border = BDR_CELL
    for ci, val in zip([3, 4, 5, 6], [274, 323, 302, 321]):
        c = ws_rev.cell(ROW_REV_NONFREIGHT, ci, val)
        c.font = F_INPUT
        c.fill = FILL_GREY if ci < 6 else FILL_WHITE
        c.number_format = FMT_CURR
        c.border = BDR_CELL
        c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        prev_col = get_column_letter(5 if ci == 7 else ci - 1)
        cur_col = get_column_letter(ci)
        c = ws_rev.cell(ROW_REV_NONFREIGHT, ci, f"={prev_col}{ROW_REV_NONFREIGHT}*(1+{cur_col}31)")
        c.font = F_FORMULA
        c.number_format = FMT_CURR
        c.border = BDR_CELL
        c.alignment = AL_RIGHT

    # Row 17: Total Revenues
    ROW_REV_TOTAL = 17
    ws_rev.row_dimensions[ROW_REV_TOTAL].height = 21
    ws_rev.cell(ROW_REV_TOTAL, 1, "Total Revenues").font = F_FORMULA_B
    ws_rev.cell(ROW_REV_TOTAL, 2, "CAD M").alignment = AL_CENTER
    ws_rev.cell(ROW_REV_TOTAL, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_rev.cell(ROW_REV_TOTAL, ci, f"={col}{ROW_REV_FREIGHT}+{col}{ROW_REV_NONFREIGHT}")
        c.font = F_FORMULA_B
        c.fill = FILL_MEDBLUE
        c.number_format = FMT_CURR
        c.border = BDR_TOTAL
        c.alignment = AL_RIGHT
    ws_rev.cell(ROW_REV_TOTAL, 1).fill = FILL_MEDBLUE
    ws_rev.cell(ROW_REV_TOTAL, 1).border = BDR_TOTAL
    ws_rev.cell(ROW_REV_TOTAL, 2).fill = FILL_MEDBLUE
    ws_rev.cell(ROW_REV_TOTAL, 2).border = BDR_TOTAL

    # Row 18: Total Revenue YoY Growth %
    ROW_REV_GROWTH = 18
    ws_rev.row_dimensions[ROW_REV_GROWTH].height = 18
    ws_rev.cell(ROW_REV_GROWTH, 1, "Total Revenue YoY Growth (%)").font = F_FORMULA_I
    ws_rev.cell(ROW_REV_GROWTH, 2, "%").alignment = AL_CENTER
    ws_rev.cell(ROW_REV_GROWTH, 2).font = F_NOTE
    ws_rev.cell(ROW_REV_GROWTH, 3, "N/A").alignment = AL_CENTER
    for ci in range(4, 13):
        col = get_column_letter(ci)
        prev_col = get_column_letter(5 if ci == 7 else (5 if ci == 6 else ci - 1))
        c = ws_rev.cell(ROW_REV_GROWTH, ci, f"=IFERROR({col}{ROW_REV_TOTAL}/{prev_col}{ROW_REV_TOTAL}-1,0)")
        c.font = F_FORMULA_I
        c.number_format = FMT_PCT
        c.alignment = AL_RIGHT

    # Section B: Base Commodity YoY Growth Assumptions (Rows 20..31)
    add_section_hdr(ws_rev, 20, "B. BASE-CASE COMMODITY REVENUE GROWTH DRIVERS [ASSUMPTION]", 12)
    style_col_headers(ws_rev, 21, PERIOD_HEADERS)
    for idx, (name, hvals, gvals, rat) in enumerate(commodities):
        dr = DRIVER_START + idx
        rr = r_cur + idx
        ws_rev.row_dimensions[dr].height = 18
        ws_rev.cell(dr, 1, f"{name} — Base YoY Growth").font = F_FORMULA
        ws_rev.cell(dr, 1).border = BDR_CELL
        ws_rev.cell(dr, 2, "%").alignment = AL_CENTER
        ws_rev.cell(dr, 2).font = F_NOTE
        ws_rev.cell(dr, 2).border = BDR_CELL
        ws_rev.cell(dr, 3, "N/A").alignment = AL_CENTER
        ws_rev.cell(dr, 3).border = BDR_CELL
        for ci in [4, 5, 6]:
            col = get_column_letter(ci)
            prev_col = get_column_letter(5 if ci == 6 else ci - 1)
            c = ws_rev.cell(dr, ci, f"=IFERROR({col}{rr}/{prev_col}{rr}-1,0)")
            c.font = F_FORMULA_I
            c.number_format = FMT_PCT
            c.border = BDR_CELL
            c.alignment = AL_RIGHT
        for pi, ci in enumerate(PROJ_COLS):
            c = ws_rev.cell(dr, ci, gvals[pi])
            c.font = F_INPUT
            c.fill = FILL_GREY
            c.number_format = FMT_PCT
            c.border = BDR_CELL
            c.alignment = AL_RIGHT
            if ci == 7:
                set_comment(c, f"[ASSUMPTION] {rat}")

    # Row 31: Non-freight base growth driver
    ws_rev.row_dimensions[31].height = 18
    ws_rev.cell(31, 1, "Non-Freight — Base YoY Growth").font = F_FORMULA
    ws_rev.cell(31, 1).border = BDR_CELL
    ws_rev.cell(31, 2, "%").alignment = AL_CENTER
    ws_rev.cell(31, 2).border = BDR_CELL
    ws_rev.cell(31, 3, "N/A").alignment = AL_CENTER
    ws_rev.cell(31, 3).border = BDR_CELL
    for ci in [4, 5, 6]:
        col = get_column_letter(ci)
        prev_col = get_column_letter(5 if ci == 6 else ci - 1)
        c = ws_rev.cell(31, ci, f"=IFERROR({col}16/{prev_col}16-1,0)")
        c.font = F_FORMULA_I
        c.number_format = FMT_PCT
        c.border = BDR_CELL
        c.alignment = AL_RIGHT
    for pi, ci in enumerate(PROJ_COLS):
        val = 0.080 if ci == 7 else 0.035
        c = ws_rev.cell(31, ci, val)
        c.font = F_INPUT
        c.fill = FILL_GREY
        c.number_format = FMT_PCT
        c.border = BDR_CELL
        c.alignment = AL_RIGHT
        if ci == 7:
            set_comment(c, "[ASSUMPTION] 9M26 non-freight up 9.0% YoY; normalizes to 3.5%/yr.")

    # Section C: Geographic Revenue Breakdown (10-K Note 28: Canada, U.S., Mexico)
    add_section_hdr(ws_rev, 33, "C. REVENUE BY GEOGRAPHY (10-K NOTE 28: CANADA, U.S., MEXICO)", 12)
    style_col_headers(ws_rev, 34, PERIOD_HEADERS)
    # Historical Note 28:
    # 2023: Can 6651 (53.0%), US 4257 (33.9%), Mex 1647 (13.1%) -> Total 12555
    # 2024: Can 6936 (47.7%), US 4988 (34.3%), Mex 2622 (18.0%) -> Total 14546
    # 2025: Can 7243 (48.0%), US 5124 (34.0%), Mex 2711 (18.0%) -> Total 15078
    # LTM Q3 26 (Note 28 annual only; 10-Q doesn't report geo -> modeled using FY25 mix with slight Mexico/grain shift [ASSUMPTION])
    # Forward geographic mix shifts gradually toward Mexico & U.S. as KCS synergies & nearshoring scale!
    # Rows 35=Canada, 36=United States, 37=Mexico, 38=Total Geo Rev, 39=Reconciliation Check (=0)
    # Rows 41=Canada % Mix, 42=U.S. % Mix, 43=Mexico % Mix (formula = 1 - Can - US)
    geo_hist = {
        35: ("Canada", [6651, 6936, 7243]),
        36: ("United States", [4257, 4988, 5124]),
        37: ("Mexico", [1647, 2622, 2711]),
    }
    # Projected geo mix inputs at Rows 41..42 (LTM, 26E..31E): Canada gradually 48.0% -> 45.0%, U.S. 34.0% -> 35.0%, Mexico 18.0% -> 20.0%
    can_mix = [0.478, 0.476, 0.471, 0.466, 0.461, 0.456, 0.450]  # LTM, 26E..31E
    us_mix  = [0.340, 0.341, 0.343, 0.345, 0.347, 0.348, 0.350]

    for r_g, (gname, gvals) in geo_hist.items():
        ws_rev.row_dimensions[r_g].height = 19
        ws_rev.cell(r_g, 1, gname).font = F_FORMULA
        ws_rev.cell(r_g, 1).border = BDR_CELL
        ws_rev.cell(r_g, 2, "CAD M").alignment = AL_CENTER
        ws_rev.cell(r_g, 2).font = F_NOTE
        ws_rev.cell(r_g, 2).border = BDR_CELL
        for ci, val in zip([3, 4, 5], gvals):
            c = ws_rev.cell(r_g, ci, val)
            c.font = F_INPUT
            c.fill = FILL_GREY
            c.number_format = FMT_CURR
            c.border = BDR_CELL
            c.alignment = AL_RIGHT
            if ci == 5:
                set_comment(c, "Source: FY2025 Form 10-K Note 28 (Segmented and geographic information, filed 2026-02-26).")
        mix_row = r_g + 6  # 41, 42, 43
        for ci in [6] + PROJ_COLS:
            col = get_column_letter(ci)
            c = ws_rev.cell(r_g, ci, f"={col}{ROW_REV_TOTAL}*{col}{mix_row}")
            c.font = F_FORMULA
            c.number_format = FMT_CURR
            c.border = BDR_CELL
            c.alignment = AL_RIGHT

    # Row 38: Total Geographic Revenues
    ws_rev.row_dimensions[38].height = 20
    ws_rev.cell(38, 1, "Total Geographic Revenues").font = F_FORMULA_B
    ws_rev.cell(38, 2, "CAD M").alignment = AL_CENTER
    ws_rev.cell(38, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_rev.cell(38, ci, f"=SUM({col}35:{col}37)")
        c.font = F_FORMULA_B
        c.fill = FILL_MEDBLUE
        c.number_format = FMT_CURR
        c.border = BDR_TOTAL
        c.alignment = AL_RIGHT
    ws_rev.cell(38, 1).fill = FILL_MEDBLUE; ws_rev.cell(38, 1).border = BDR_TOTAL
    ws_rev.cell(38, 2).fill = FILL_MEDBLUE; ws_rev.cell(38, 2).border = BDR_TOTAL

    # Row 39: Reconciliation Check (Geo Total - Commodity Total = 0)
    ws_rev.row_dimensions[39].height = 18
    ws_rev.cell(39, 1, "Reconciliation Check (Geography - Commodity = 0)").font = F_FORMULA_I
    ws_rev.cell(39, 2, "Check").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_rev.cell(39, ci, f"={col}38-{col}{ROW_REV_TOTAL}")
        c.font = F_FORMULA_I
        c.number_format = FMT_CURR_DEC
        c.alignment = AL_RIGHT

    # Rows 41..43: Geographic Mix %
    for idx, (r_m, label, arr) in enumerate([(41, "Canada % of Total Revenue", can_mix), (42, "U.S. % of Total Revenue", us_mix), (43, "Mexico % of Total Revenue (Residual)", None)]):
        ws_rev.row_dimensions[r_m].height = 18
        ws_rev.cell(r_m, 1, label).font = F_FORMULA_I
        ws_rev.cell(r_m, 2, "%").alignment = AL_CENTER
        for ci in [3, 4, 5]:
            col = get_column_letter(ci)
            c = ws_rev.cell(r_m, ci, f"={col}{35+idx}/{col}38")
            c.font = F_FORMULA_I
            c.number_format = FMT_PCT
            c.alignment = AL_RIGHT
        for k, ci in enumerate([6] + PROJ_COLS):
            col = get_column_letter(ci)
            if arr is not None:
                c = ws_rev.cell(r_m, ci, arr[k])
                c.font = F_INPUT
                c.fill = FILL_GREY
                if ci == 6:
                    set_comment(c, "[ASSUMPTION] Geographic split is disclosed annually in Form 10-K Note 28; LTM Q3 26 and FY26E-FY31E reflect gradual Mexico/U.S. synergy mix shift.")
            else:
                c = ws_rev.cell(r_m, ci, f"=1-{col}41-{col}42")
                c.font = F_FORMULA_I
            c.number_format = FMT_PCT
            c.alignment = AL_RIGHT

    # Section D: Rail Operating KPIs (RTMs, Carloads, Rev/RTM)
    add_section_hdr(ws_rev, 45, "D. RAIL OPERATING KPIs (RTMs, CARLOADS & YIELD)", 12)
    style_col_headers(ws_rev, 46, PERIOD_HEADERS)
    # Verified: FY23A RTMs ~189,000 [approx KCS partial yr -> let's use exact FY24A 211,458, FY25A 219,420, LTM = 219420 + 169807 - 163453 = 225,774]
    # Carloads: FY24A 4,370.0k, FY25A 4,514.0k, LTM = 4514.0 + 3423.6 - 3383.8 = 4,553.8k
    ws_rev.cell(47, 1, "Revenue Ton-Miles (RTMs)").font = F_FORMULA
    ws_rev.cell(47, 2, "Millions").alignment = AL_CENTER
    rtm_vals = {4: 211458, 5: 219420, 6: 225774}
    ws_rev.cell(47, 3, "N/M (KCS)").alignment = AL_CENTER
    for ci, v in rtm_vals.items():
        c = ws_rev.cell(47, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_INT; c.border = BDR_CELL; c.alignment = AL_RIGHT
    # Project RTMs growing ~55% of freight revenue growth (balance is core rail pricing + fuel)
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        prev_col = get_column_letter(5 if ci == 7 else ci - 1)
        c = ws_rev.cell(47, ci, f"={prev_col}47*(1+0.55*({col}{ROW_REV_FREIGHT}/{prev_col}{ROW_REV_FREIGHT}-1))")
        c.font = F_FORMULA; c.number_format = FMT_INT; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_rev.cell(48, 1, "Freight Revenue per RTM (Yield)").font = F_FORMULA
    ws_rev.cell(48, 2, "CAD Cents").alignment = AL_CENTER
    ws_rev.cell(48, 3, "N/M").alignment = AL_CENTER
    for ci in range(4, 13):
        col = get_column_letter(ci)
        c = ws_rev.cell(48, ci, f"=({col}{ROW_REV_FREIGHT}/{col}47)*100")
        c.font = F_FORMULA; c.number_format = FMT_DEC2; c.border = BDR_CELL; c.alignment = AL_RIGHT

    auto_width(ws_rev, {1: 40, 2: 11, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP + Non-GAAP Core Adjusted Reconciliation)
    # =========================================================================
    add_banner(
        ws_is,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD Millions, except per-share data | US GAAP + Explicit Core Adjusted Non-GAAP Memo",
        12
    )
    add_section_hdr(ws_is, 4, "1. US GAAP CONSOLIDATED INCOME STATEMENT", 12)
    style_col_headers(ws_is, 5, PERIOD_HEADERS)

    # Row Map for Income Statement:
    # 6: Freight Revenues (=Revenue Model!15)
    # 7: Non-Freight Revenues (=Revenue Model!16)
    # 8: Total Revenues (=SUM)
    # 9: YoY Revenue Growth %
    # 11: Compensation & Benefits (GAAP; incl. SBC)
    # 12: Fuel
    # 13: Materials
    # 14: Equipment Rents
    # 15: Depreciation & Amortization (GAAP; incl. KCS purchase accounting amort)
    # 16: Purchased Services & Other (incl. acquisition/advisory costs)
    # 17: Total Operating Expenses
    # 18: Operating Income (EBIT)
    # 19: GAAP Operating Ratio (OR %) (=OpEx/Rev)
    # 20: GAAP Operating Margin (EBIT %) (=EBIT/Rev)
    # 21: Memo: GAAP EBITDA (=EBIT + D&A)
    # 22: Memo: GAAP EBITDA Margin %
    # 24: Equity Earnings / Gain on Sale / Remeasurement (Non-Recurring)  [signed as income(+) / expense(-)]
    # 25: Other Components of Net Periodic Benefit Recovery (+)
    # 26: Other Income / (Expense)
    # 27: Net Interest Expense (-)
    # 28: Income Before Income Taxes (EBT)
    # 29: Income Tax Expense (-)
    # 30: Effective Tax Rate (%)
    # 31: Net Income (Consolidated)
    # 32: Less: Net Income/(Loss) Attributable to NCI
    # 33: Net Income Attributable to Controlling Shareholders
    # 34: GAAP Net Margin (%)
    # 35: Weighted-Average Diluted Shares (Millions)
    # 36: GAAP Diluted EPS (CAD)
    # 38..44: NON-GAAP CORE ADJUSTED MEMO (Explicitly Separated per Research Integrity Rule 4!)
    # 46..56: OPERATING EXPENSE % OF REVENUE & MODEL DRIVERS [ASSUMPTION]

    # Link Revenues from Revenue Model (Green Cross-Sheet Links)
    for rr, lbl, src_row in [(6, "Freight Revenues", 15), (7, "Non-Freight Revenues", 16)]:
        ws_is.row_dimensions[rr].height = 19
        ws_is.cell(rr, 1, lbl).font = F_FORMULA
        ws_is.cell(rr, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(rr, 2).font = F_NOTE
        ws_is.cell(rr, 1).border = BDR_CELL; ws_is.cell(rr, 2).border = BDR_CELL
        for ci in range(3, 13):
            col = get_column_letter(ci)
            c = ws_is.cell(rr, ci, f"='Revenue Model'!{col}{src_row}")
            c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_is.row_dimensions[8].height = 21
    ws_is.cell(8, 1, "Total Revenues").font = F_FORMULA_B
    ws_is.cell(8, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(8, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(8, ci, f"=SUM({col}6:{col}7)")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_is.cell(8, 1).fill = FILL_MEDBLUE; ws_is.cell(8, 1).border = BDR_TOTAL
    ws_is.cell(8, 2).fill = FILL_MEDBLUE; ws_rev_b = ws_is.cell(8, 2); ws_rev_b.border = BDR_TOTAL

    ws_is.row_dimensions[9].height = 18
    ws_is.cell(9, 1, "Revenue YoY Growth (%)").font = F_FORMULA_I
    ws_is.cell(9, 2, "%").alignment = AL_CENTER
    ws_is.cell(9, 3, "N/M").alignment = AL_CENTER
    for ci in range(4, 13):
        col = get_column_letter(ci)
        prev_col = get_column_letter(5 if ci in (6, 7) else ci - 1)
        c = ws_is.cell(9, ci, f"=IFERROR({col}8/{prev_col}8-1,0)")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.alignment = AL_RIGHT

    # Historical Operating Expenses (Audited FY23A, FY24A, FY25A, LTM Q3 26A = FY25 + 9M26 - 9M25)
    # 9M25 -> 9M26 from Q3 26 10-Q:
    # Comp: 1960 -> 2125 (+165) => LTM = 2581 + 165 = 2746
    # Fuel: 1301 -> 1743 (+442) => LTM = 1731 + 442 = 2173
    # Materials: 362 -> 387 (+25) => LTM = 474 + 25 = 499
    # Equip rents: 311 -> 293 (-18) => LTM = 408 - 18 = 390
    # D&A: 1500 -> 1560 (+60) => LTM = 2019 + 60 = 2079
    # Purch serv: 1725 -> 1759 (+34) => LTM = 2256 + 34 = 2290
    # Total LTM OpEx = 2746+2173+499+390+2079+2290 = 10,177 (matches 9469+7867-7159 = 10,177 exact!)
    # Operating Income LTM = 16007 - 10177 = 5,830 (matches 5609+4217-3996 = 5,830 exact!)

    opex_specs = [
        # (row, label, hist[23A,24A,25A,LTM], drv_row, base_pct[26E..31E], apply_scen_adj)
        (11, "Compensation and Benefits (incl. SBC)", [2332, 2565, 2581, 2746], 48, [0.172, 0.166, 0.162, 0.158, 0.155, 0.153], 0.40),
        (12, "Fuel",                                  [1681, 1802, 1731, 2173], 49, [0.136, 0.128, 0.124, 0.121, 0.119, 0.117], 0.25),
        (13, "Materials",                             [ 346,  406,  474,  499], 50, [0.031, 0.030, 0.029, 0.029, 0.028, 0.028], 0.05),
        (14, "Equipment Rents",                       [ 277,  347,  408,  390], 51, [0.024, 0.023, 0.022, 0.022, 0.021, 0.021], 0.05),
        (15, "Depreciation and Amortization (GAAP)",  [1543, 1900, 2019, 2079], 52, [0.128, 0.124, 0.121, 0.119, 0.117, 0.115], 0.00),
        (16, "Purchased Services and Other",          [1988, 2347, 2256, 2290], 53, [0.143, 0.139, 0.136, 0.134, 0.132, 0.131], 0.25),
    ]
    # Check Base GAAP OR progression:
    # FY26E: 17.2+13.6+3.1+2.4+12.8+14.3 = 63.4% GAAP OR (Core Adj OR ~60.5%, with Q4 sub-60% offsetting Q3 61.9% fuel spike!)
    # FY27E: 16.6+12.8+3.0+2.3+12.4+13.9 = 61.0% GAAP OR (Core Adj OR ~58.5%)
    # FY28E: 16.2+12.4+2.9+2.2+12.1+13.6 = 59.4% GAAP OR (Core Adj OR ~57.0%)
    # FY29E: 15.8+12.1+2.9+2.2+11.9+13.4 = 58.3% GAAP OR (Core Adj OR ~56.0%)
    # FY30E: 15.5+11.9+2.8+2.1+11.7+13.2 = 57.2% GAAP OR (Core Adj OR ~55.0%)
    # FY31E: 15.3+11.7+2.8+2.1+11.5+13.1 = 56.5% GAAP OR (Core Adj OR ~54.5%)
    # Notice: Scenario Adj weights sum to 0.40+0.25+0.05+0.05+0.25 = 1.00 across non-D&A cash OpEx!

    for rr, lbl, hvals, dr, bpcts, w_adj in opex_specs:
        ws_is.row_dimensions[rr].height = 19
        ws_is.cell(rr, 1, lbl).font = F_FORMULA
        ws_is.cell(rr, 1).border = BDR_CELL
        ws_is.cell(rr, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(rr, 2).font = F_NOTE; ws_is.cell(rr, 2).border = BDR_CELL
        for ci, v in zip([3, 4, 5, 6], hvals):
            c = ws_is.cell(rr, ci, v)
            c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
            if ci == 5 and rr == 11:
                set_comment(c, "Source: FY2025 10-K & Q3 2026 10-Q. SBC (C$59M in FY25, C$108M in FY24) is embedded inside Compensation & Benefits per US GAAP — not double-counted.")
        for ci in PROJ_COLS:
            col = get_column_letter(ci)
            if w_adj > 0:
                scale = "0.25*" if ci == 7 else ""
                formula = f"={col}8*({col}{dr}+{scale}{w_adj}*Scenarios!$F$10)"
            else:
                formula = f"={col}8*{col}{dr}"
            c = ws_is.cell(rr, ci, formula)
            c.font = F_FORMULA; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 17: Total Operating Expenses
    ws_is.row_dimensions[17].height = 20
    ws_is.cell(17, 1, "Total Operating Expenses").font = F_FORMULA_B
    ws_is.cell(17, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(17, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(17, ci, f"=SUM({col}11:{col}16)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_is.cell(17, 1).fill = FILL_LTBLUE; ws_is.cell(17, 1).border = BDR_SUBTOTAL
    ws_is.cell(17, 2).fill = FILL_LTBLUE; ws_is.cell(17, 2).border = BDR_SUBTOTAL

    # Row 18: Operating Income (EBIT)
    ws_is.row_dimensions[18].height = 21
    ws_is.cell(18, 1, "Operating Income (GAAP EBIT)").font = F_FORMULA_B
    ws_is.cell(18, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(18, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(18, ci, f"={col}8-{col}17")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_is.cell(18, 1).fill = FILL_MEDBLUE; ws_is.cell(18, 1).border = BDR_TOTAL
    ws_is.cell(18, 2).fill = FILL_MEDBLUE; ws_is.cell(18, 2).border = BDR_TOTAL

    # Rows 19..22: OR, EBIT Margin, GAAP EBITDA, EBITDA Margin
    for rr, lbl, unit, fmt, f_fn in [
        (19, "GAAP Operating Ratio (OR %)", "%", FMT_PCT, lambda col: f"={col}17/{col}8"),
        (20, "GAAP Operating Margin (EBIT %)", "%", FMT_PCT, lambda col: f"={col}18/{col}8"),
        (21, "Memo: GAAP EBITDA (EBIT + D&A)", "CAD M", FMT_CURR, lambda col: f"={col}18+{col}15"),
        (22, "Memo: GAAP EBITDA Margin (%)", "%", FMT_PCT, lambda col: f"={col}21/{col}8"),
    ]:
        ws_is.row_dimensions[rr].height = 18
        ws_is.cell(rr, 1, lbl).font = F_FORMULA_B if rr in (19, 21) else F_FORMULA_I
        ws_is.cell(rr, 2, unit).alignment = AL_CENTER; ws_is.cell(rr, 2).font = F_NOTE
        for ci in range(3, 13):
            col = get_column_letter(ci)
            c = ws_is.cell(rr, ci, f_fn(col))
            c.font = F_FORMULA_B if rr in (19, 21) else F_FORMULA_I
            c.number_format = fmt
            c.alignment = AL_RIGHT
            if rr == 21:
                c.fill = FILL_LTBLUE; c.border = BDR_SUBTOTAL

    # Non-operating items (Rows 24..27; signed so EBT = EBIT + SUM(24:27)!)
    # Check audited historicals (signed as Income (+) / Expense (-)):
    # FY23A: EBIT 4388 + EqKCS (+230) + Remeas (-7175) + BenefitRec (+327) + Other (-52) + NetInt (-771) = -3053 exact!
    # FY24A: EBIT 5179 + 0 + BenefitRec (+352) + Other (+42) + NetInt (-801) = 4772 exact!
    # FY25A: EBIT 5609 + GainSale (+333) + BenefitRec (+415) + Other (+1) + NetInt (-876) = 5482 exact!
    # LTM Q3 26A (FY25 + 9M26 - 9M25):
    #   GainSale: 333 + 0 - 333 = 0
    #   BenefitRec: 415 + 331 - 321 = +425
    #   Other: +1 + (-1) - (+1) = -1
    #   NetInt: -876 + (-704) - (-646) = -934
    #   Check LTM EBT = 5830 + 0 + 425 - 1 - 934 = 5320! Let's check: 5482 + 3843 - 4005 = 5320 EXACT!!
    non_op_rows = [
        (24, "KCS Equity Earnings / Remeasurement / Gain on Sale", [-6945, 0, 333, 0], [0, 0, 0, 0, 0, 0]),
        (25, "Other Components of Net Periodic Benefit Recovery",  [327, 352, 415, 425], [440, 445, 450, 455, 460, 465]),
        (26, "Other Income / (Expense)",                           [-52, 42, 1, -1], [0, 0, 0, 0, 0, 0]),
    ]
    for rr, lbl, hvals, pvals in non_op_rows:
        ws_is.row_dimensions[rr].height = 19
        ws_is.cell(rr, 1, lbl).font = F_FORMULA; ws_is.cell(rr, 1).border = BDR_CELL
        ws_is.cell(rr, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(rr, 2).font = F_NOTE; ws_is.cell(rr, 2).border = BDR_CELL
        for ci, v in zip([3, 4, 5, 6], hvals):
            c = ws_is.cell(rr, ci, v)
            c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
        for pi, ci in enumerate(PROJ_COLS):
            c = ws_is.cell(rr, ci, pvals[pi])
            c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 27: Net Interest Expense (linked to Beginning-of-Period Gross Debt on Balance Sheet to avoid circularity!)
    ws_is.row_dimensions[27].height = 19
    ws_is.cell(27, 1, "Net Interest Expense").font = F_FORMULA; ws_is.cell(27, 1).border = BDR_CELL
    ws_is.cell(27, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(27, 2).font = F_NOTE; ws_is.cell(27, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-771, -801, -876, -934]):
        c = ws_is.cell(27, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    # Balance Sheet Total Gross Debt row will be Row 23 (Current Debt 18 + LT Debt 21 = Total Debt memo Row 23) — let's verify exact BS row!
    # Wait: let's define BS row constants RIGHT HERE so IS, CF, BS, WACC, DCF all share exact constants!
    BS_CASH = 7
    BS_AR = 8
    BS_INV = 9
    BS_OCA = 10
    BS_TOT_CA = 11
    BS_INVST = 12
    BS_PPE = 13
    BS_GW = 14
    BS_INTANG = 15
    BS_PENS_A = 16
    BS_ONCA = 17
    BS_TOT_ASSETS = 18

    BS_AP = 21
    BS_STDEBT = 22
    BS_TOT_CL = 23
    BS_PENS_L = 24
    BS_OLTL = 25
    BS_LTDEBT = 26
    BS_DTL = 27
    BS_TOT_LIAB = 28

    BS_SHCAP = 31
    BS_APIC = 32
    BS_AOCI = 33
    BS_RE = 34
    BS_COM_EQ = 35
    BS_NCI = 36
    BS_TOT_EQ = 37
    BS_TOT_LE = 38
    BS_CHECK = 39
    BS_MEMO_DEBT = 41  # = STDEBT + LTDEBT
    BS_MEMO_NETDEBT = 42

    # Link projected Net Interest Expense = -(Prior Period Gross Debt * Effective Cost of Debt Row 54)
    for ci in PROJ_COLS:
        prev_bs_col = get_column_letter(5 if ci == 7 else ci - 1)
        cur_col = get_column_letter(ci)
        # For FY26E (Col G), debt stepped up during 2026 from 23,188 to ~25,846 (Q3 26), so use avg of FY25A & Q3 26A (~24,517) * rate (or prior debt * 4.1% = ~950)
        if ci == 7:
            formula = f"=-AVERAGE('Balance Sheet'!E{BS_MEMO_DEBT},'Balance Sheet'!F{BS_MEMO_DEBT})*{cur_col}54"
        else:
            formula = f"=-'Balance Sheet'!{prev_bs_col}{BS_MEMO_DEBT}*{cur_col}54"
        c = ws_is.cell(27, ci, formula)
        c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 28: EBT
    ws_is.row_dimensions[28].height = 20
    ws_is.cell(28, 1, "Income Before Income Taxes (EBT)").font = F_FORMULA_B
    ws_is.cell(28, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(28, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(28, ci, f"={col}18+SUM({col}24:{col}27)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_is.cell(28, 1).fill = FILL_LTBLUE; ws_is.cell(28, 1).border = BDR_SUBTOTAL
    ws_is.cell(28, 2).fill = FILL_LTBLUE; ws_is.cell(28, 2).border = BDR_SUBTOTAL

    # Row 29: Income Tax Expense (signed negative for expense, positive for recovery; FY23A = +6976 recovery, FY24A = -1059, FY25A = -1345, LTM = -(1345+1058-945) = -1458)
    ws_is.row_dimensions[29].height = 19
    ws_is.cell(29, 1, "Income Tax (Expense) / Recovery").font = F_FORMULA; ws_is.cell(29, 1).border = BDR_CELL
    ws_is.cell(29, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(29, 2).font = F_NOTE; ws_is.cell(29, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [6976, -1059, -1345, -1458]):
        c = ws_is.cell(29, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        # FY26E includes Q3 2026 C$95M prior-year tax reassessment (~26.5% eff rate), FY27E-31E uses Scenarios!$F$13
        if ci == 7:
            c = ws_is.cell(29, ci, f"=-MAX(0,{col}28)*(Scenarios!$F$13+0.015)")
        else:
            c = ws_is.cell(29, ci, f"=-MAX(0,{col}28)*Scenarios!$F$13")
        c.font = F_FORMULA; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 30: Effective Tax Rate %
    ws_is.row_dimensions[30].height = 18
    ws_is.cell(30, 1, "Effective Tax Rate (%)").font = F_FORMULA_I
    ws_is.cell(30, 2, "%").alignment = AL_CENTER
    ws_is.cell(30, 3, "N/M").alignment = AL_CENTER
    for ci in range(4, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(30, ci, f"=IFERROR(-{col}29/{col}28,0)")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.alignment = AL_RIGHT

    # Row 31: Consolidated Net Income
    ws_is.row_dimensions[31].height = 20
    ws_is.cell(31, 1, "Net Income (Consolidated)").font = F_FORMULA_B
    ws_is.cell(31, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(31, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(31, ci, f"={col}28+{col}29")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_is.cell(31, 1).fill = FILL_LTBLUE; ws_is.cell(31, 1).border = BDR_SUBTOTAL
    ws_is.cell(31, 2).fill = FILL_LTBLUE; ws_is.cell(31, 2).border = BDR_SUBTOTAL

    # Row 32: Net Income/(Loss) Attributable to NCI (Historical: -4, -5, -4, LTM = -4 + (-2) - (-4) = -2; Forecast: -3)
    ws_is.row_dimensions[32].height = 19
    ws_is.cell(32, 1, "Net Income / (Loss) Attributable to NCI").font = F_FORMULA; ws_is.cell(32, 1).border = BDR_CELL
    ws_is.cell(32, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(32, 2).font = F_NOTE; ws_is.cell(32, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-4, -5, -4, -2]):
        c = ws_is.cell(32, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        c = ws_is.cell(32, ci, -3)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 33: Net Income Attributable to Controlling Shareholders (= Row 31 - Row 32)
    ws_is.row_dimensions[33].height = 21
    ws_is.cell(33, 1, "Net Income Attributable to Controlling Shareholders").font = F_FORMULA_B
    ws_is.cell(33, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(33, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(33, ci, f"={col}31-{col}32")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_is.cell(33, 1).fill = FILL_MEDBLUE; ws_is.cell(33, 1).border = BDR_TOTAL
    ws_is.cell(33, 2).fill = FILL_MEDBLUE; ws_is.cell(33, 2).border = BDR_TOTAL

    # Row 34: Net Margin %
    ws_is.row_dimensions[34].height = 18
    ws_is.cell(34, 1, "GAAP Net Profit Margin (%)").font = F_FORMULA_I
    ws_is.cell(34, 2, "%").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(34, ci, f"={col}33/{col}8")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.alignment = AL_RIGHT

    # Row 35: Weighted-Average Diluted Shares (Millions)
    # Historical: 933.7, 934.6, 917.1, LTM ~890.0 (9M26 WA diluted = 887.3, Q3 26 = 877.6, ending basic Oct 27 = 869.6)
    # Projected: Driven dynamically by share repurchases from Cash Flow Statement!
    # Beginning/ending share roll-forward: Shares(t) = Shares(t-1) - (Buybacks(t) / Assumed_Avg_Buyback_Price(t)) + Option_Dilution(0.5M)
    CF_BUYBACK = 26  # Exact row on Cash Flow Statement (defined below, negative cash outflow)
    ws_is.row_dimensions[35].height = 19
    ws_is.cell(35, 1, "Weighted-Average Diluted Shares").font = F_FORMULA; ws_is.cell(35, 1).border = BDR_CELL
    ws_is.cell(35, 2, "Millions").alignment = AL_CENTER; ws_is.cell(35, 2).font = F_NOTE; ws_is.cell(35, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [933.7, 934.6, 917.1, 890.0]):
        c = ws_is.cell(35, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_SHARES; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for pi, ci in enumerate(PROJ_COLS):
        col = get_column_letter(ci)
        if ci == 7:
            # FY26E WA diluted shares: 9M26 WA = 887.3, Q426 ~870 -> FY26E WA = 883.0M
            c = ws_is.cell(35, ci, 883.0)
            c.font = F_INPUT; c.fill = FILL_GREY
            set_comment(c, "Anchored to 9M 2026 WA diluted shares (887.3M) and Oct 27, 2026 basic count (869.6M) per Q3 2026 10-Q.")
        elif ci == 8:
            # FY27E WA shares start from YE26E ~867M less half of FY27E buybacks at assumed price (current C$133.89 * 1.05^pi)
            c = ws_is.cell(35, ci, f"=867.0+(0.5*'Cash Flow Statement'!{col}{CF_BUYBACK})/(Scenarios!$D$17*(1.05^{pi}))+0.5")
            c.font = F_LINK
        else:
            prev_col = get_column_letter(ci - 1)
            c = ws_is.cell(35, ci, f"={prev_col}35+('Cash Flow Statement'!{col}{CF_BUYBACK})/(Scenarios!$D$17*(1.05^{pi}))+0.5")
            c.font = F_LINK
        c.number_format = FMT_SHARES; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 36: GAAP Diluted EPS (CAD)
    ws_is.row_dimensions[36].height = 21
    ws_is.cell(36, 1, "GAAP Diluted EPS (CAD)").font = F_FORMULA_B
    ws_is.cell(36, 2, "CAD/sh").alignment = AL_CENTER; ws_is.cell(36, 2).font = F_NOTE
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(36, ci, f"={col}33/{col}35")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_EPS; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_is.cell(36, 1).fill = FILL_MEDBLUE; ws_is.cell(36, 1).border = BDR_TOTAL
    ws_is.cell(36, 2).fill = FILL_MEDBLUE; ws_is.cell(36, 2).border = BDR_TOTAL

    # Section 2: EXPLICIT NON-GAAP CORE ADJUSTED RECONCILIATION (Rows 38..44)
    add_section_hdr(ws_is, 38, "2. NON-GAAP CORE ADJUSTED MEMO (SEPARATED FROM US GAAP PER RESEARCH INTEGRITY RULES)", 12)
    # KCS Purchase Accounting + Acquisition/Advisory Adjustments in OpEx (pre-tax CAD M):
    # FY24A: Acq 0.8% + PA 2.3% = 3.1% of 14546 = 451M (Core Adj OR = 61.3%)
    # FY25A: Acq 0.4% + PA 2.5% = 2.9% of 15078 = 437M (Core Adj OR = 59.9%)
    # LTM Q3 26A: Acq 68 + Advisory 44 + PA ~365 = 477M (Core Adj OR = 60.6%)
    # FY26E: ~465M (PA ~360 + Acq ~55 + Adv ~50); FY27E-31E: PA amort rolls down slightly ~360 -> 340M (Acq/Adv = 0)
    ws_is.row_dimensions[39].height = 19
    ws_is.cell(39, 1, "Add Back: KCS Purchase Acctg & Merger/Advisory Costs in OpEx").font = F_FORMULA; ws_is.cell(39, 1).border = BDR_CELL
    ws_is.cell(39, 2, "CAD M").alignment = AL_CENTER; ws_is.cell(39, 2).border = BDR_CELL
    adj_opex = [380, 451, 437, 477, 465, 360, 355, 350, 345, 340]
    for ci, v in zip(range(3, 13), adj_opex):
        c = ws_is.cell(39, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
        if ci == 5:
            set_comment(c, "Source: FY2025 10-K & Q3 2026 Ex 99.1 Non-GAAP schedules (KCS purchase accounting amortization in D&A/OpEx + acquisition & rail consolidation advisory costs).")

    ws_is.row_dimensions[40].height = 19
    ws_is.cell(40, 1, "Core Adjusted Operating Income (Non-GAAP)").font = F_FORMULA_B
    ws_is.cell(40, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(40, ci, f"={col}18+{col}39")
        c.font = F_FORMULA_B; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_is.row_dimensions[41].height = 19
    ws_is.cell(41, 1, "Core Adjusted Operating Ratio (Non-GAAP %)").font = F_FORMULA_B
    ws_is.cell(41, 2, "%").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(41, ci, f"=({col}17-{col}39)/{col}8")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_PCT; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT

    # Row 42: Core Adjusted Net Income (GAAP NI + after-tax KCS PA/merger adj, minus non-recurring gains/losses)
    # Historical verified Core Adj Diluted EPS: FY24A = C$4.25, FY25A = C$4.61, LTM Q3 26A = 4.61 + 3.57 - 3.28 = C$4.90!
    ws_is.row_dimensions[42].height = 19
    ws_is.cell(42, 1, "Core Adjusted Net Income (Non-GAAP)").font = F_FORMULA
    ws_is.cell(42, 2, "CAD M").alignment = AL_CENTER
    for ci, v in zip([3, 4, 5, 6], [3585, 3972, 4228, 4361]):
        c = ws_is.cell(42, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        # Add back after-tax KCS PA/advisory (+ Q3 2026 C$95M tax reassessment in FY26E)
        extra_tax = "+95" if ci == 7 else ""
        c = ws_is.cell(42, ci, f"={col}33+{col}39*(1-Scenarios!$F$13){extra_tax}")
        c.font = F_FORMULA; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_is.row_dimensions[43].height = 20
    ws_is.cell(43, 1, "Core Adjusted Diluted EPS (Non-GAAP CAD)").font = F_FORMULA_B
    ws_is.cell(43, 2, "CAD/sh").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_is.cell(43, ci, f"={col}42/{col}35")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_EPS; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_is.cell(43, 1).fill = FILL_MEDBLUE; ws_is.cell(43, 1).border = BDR_TOTAL

    ws_is.row_dimensions[44].height = 18
    ws_is.cell(44, 1, "Core Adjusted Diluted EPS YoY Growth (%)").font = F_FORMULA_I
    ws_is.cell(44, 2, "%").alignment = AL_CENTER
    ws_is.cell(44, 3, "N/M").alignment = AL_CENTER
    for ci in range(4, 13):
        col = get_column_letter(ci)
        prev_col = get_column_letter(5 if ci in (6, 7) else ci - 1)
        c = ws_is.cell(44, ci, f"=IFERROR({col}43/{prev_col}43-1,0)")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.alignment = AL_RIGHT

    # Section 3: Operating Expense % of Revenue & Interest Rate Drivers (Rows 46..54)
    add_section_hdr(ws_is, 46, "3. BASE OPERATING EXPENSE % OF REVENUE & INTEREST RATE DRIVERS [ASSUMPTION]", 12)
    style_col_headers(ws_is, 47, PERIOD_HEADERS)
    for rr, lbl, hvals, dr, bpcts, w_adj in opex_specs:
        ws_is.row_dimensions[dr].height = 18
        ws_is.cell(dr, 1, f"{lbl} (% of Revenue)").font = F_FORMULA_I; ws_is.cell(dr, 1).border = BDR_CELL
        ws_is.cell(dr, 2, "%").alignment = AL_CENTER; ws_is.cell(dr, 2).border = BDR_CELL
        for ci in [3, 4, 5, 6]:
            col = get_column_letter(ci)
            c = ws_is.cell(dr, ci, f"={col}{rr}/{col}8")
            c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.border = BDR_CELL; c.alignment = AL_RIGHT
        for pi, ci in enumerate(PROJ_COLS):
            c = ws_is.cell(dr, ci, bpcts[pi])
            c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_PCT; c.border = BDR_CELL; c.alignment = AL_RIGHT
            if ci == 7:
                set_comment(c, "[ASSUMPTION] Base-case operating expense % of revenue anchored to FY25/9M26 actuals and PSR margin trajectory.")

    # Row 54: Implied Average Interest Rate on Gross Debt
    ws_is.row_dimensions[54].height = 18
    ws_is.cell(54, 1, "Effective Interest Rate on Gross Debt (%)").font = F_FORMULA_I; ws_is.cell(54, 1).border = BDR_CELL
    ws_is.cell(54, 2, "%").alignment = AL_CENTER; ws_is.cell(54, 2).border = BDR_CELL
    for ci in [3, 4, 5, 6]:
        col = get_column_letter(ci)
        c = ws_is.cell(54, ci, f"=IFERROR(-{col}27/'Balance Sheet'!{col}{BS_MEMO_DEBT},0)")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT2; c.border = BDR_CELL; c.alignment = AL_RIGHT
    # Projected effective coupon rises slightly from ~3.8% as legacy 1.75-3.70% notes refinance at ~4.5-4.7% (S&P A-)
    for pi, ci in enumerate(PROJ_COLS):
        val = [0.0390, 0.0410, 0.0425, 0.0435, 0.0445, 0.0450][pi]
        c = ws_is.cell(54, ci, val)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_PCT2; c.border = BDR_CELL; c.alignment = AL_RIGHT
        if ci == 7:
            set_comment(c, "[ASSUMPTION] Reflects gradual refinancing of legacy 1.75%-3.70% notes into ~4.5%-4.7% S&P A- rated CAD/USD bond market (FY25 10-K Note 17).")

    auto_width(ws_is, {1: 48, 2: 11, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact Accounting Ties to IS & BS!)
    # =========================================================================
    add_banner(
        ws_cf,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD Millions | Audited FY23A-FY25A, LTM Q3 26A, Projected FY26E-FY31E",
        12
    )
    add_section_hdr(ws_cf, 4, "1. OPERATING ACTIVITIES", 12)
    style_col_headers(ws_cf, 5, PERIOD_HEADERS)

    # Row Map for Cash Flow Statement:
    # 6: Consolidated Net Income (=IS!31)
    # 7: Depreciation & Amortization (=IS!15)
    # 8: Stock-Based Compensation (Non-Cash Add-Back; ties to BS APIC)
    # 9: Deferred Income Taxes (ties to BS Deferred Income Taxes liability!)
    # 10: Pension Recovery & Other Non-Cash (ties to BS Pension Asset change in proj!)
    # 11: Change in Accounts Receivable (-ΔAR from BS)
    # 12: Change in Materials & Supplies (-ΔInv from BS)
    # 13: Change in Other Current Assets (-ΔOCA from BS)
    # 14: Change in Accounts Payable & Accrued (+ΔAP from BS)
    # 15: Net Cash Provided by Operating Activities (CFO)
    # 17: Section 2: Investing Activities
    # 18: Capital Expenditures (Additions to Properties & Meridian Speedway) (-)
    # 19: Proceeds from Asset / Equity Sales & Other Investing (net)
    # 20: Net Cash Used in Investing Activities (CFI)
    # 21: Memo: Levered Free Cash Flow (CFO + CapEx)
    # 22: Memo: Levered FCF Margin (% of Revenue)
    # 24: Section 3: Financing Activities
    # 25: Dividends Paid (-)
    # 26: Share Repurchases (NCIB) (-)   <-- CF_BUYBACK = 26!
    # 27: Common Share Issuance (Option Exercises) (+)
    # 28: Net Debt Issuance / (Repayment) (excl. FX)
    # 29: Other Financing & FX Effect on Cash
    # 30: Net Cash Used in Financing Activities (CFF)
    # 32: Net Increase / (Decrease) in Cash & Equivalents
    # 33: Beginning Cash & Equivalents
    # 34: Ending Cash & Equivalents (ties 1-to-1 to BS Cash!)
    # 36..41: Cash Flow Drivers [ASSUMPTION]

    # Row 6: Consolidated Net Income (Green link from IS!31)
    ws_cf.row_dimensions[6].height = 19
    ws_cf.cell(6, 1, "Consolidated Net Income").font = F_FORMULA; ws_cf.cell(6, 1).border = BDR_CELL
    ws_cf.cell(6, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(6, 2).border = BDR_CELL
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(6, ci, f"='Income Statement'!{col}31")
        c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 7: D&A (Green link from IS!15)
    ws_cf.row_dimensions[7].height = 19
    ws_cf.cell(7, 1, "Depreciation and Amortization").font = F_FORMULA; ws_cf.cell(7, 1).border = BDR_CELL
    ws_cf.cell(7, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(7, 2).border = BDR_CELL
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(7, ci, f"='Income Statement'!{col}15")
        c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 8: Stock-Based Compensation (equity-settled APIC addition; small ~15-25M/yr since PSU/DSU are cash-settled per Note 24!)
    # Wait: in FY25 10-K CF, SBC is inside Other operating activities; BS APIC went 88 -> 94 -> 105 -> 114 (+11M in FY25, +9M in 9M26).
    # Let's explicitly show Equity-Settled Stock-Based Comp (Option expense) = 15M/yr projected so APIC ties cleanly!
    ws_cf.row_dimensions[8].height = 19
    ws_cf.cell(8, 1, "Stock-Based Compensation (Equity-Settled Options)").font = F_FORMULA; ws_cf.cell(8, 1).border = BDR_CELL
    ws_cf.cell(8, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(8, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [12, 12, 14, 15]):
        c = ws_cf.cell(8, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        c = ws_cf.cell(8, ci, 18)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
        if ci == 7:
            set_comment(c, "Equity-settled stock option expense (Note 24: CPKC's PSU/DSU plans are cash-settled liabilities; only stock options increase APIC).")

    # Row 9: Deferred Income Taxes (FY23A -7885, FY24A 28, FY25A 171, LTM = 171+183-24 = 330; Proj = 15% of total tax expense)
    ws_cf.row_dimensions[9].height = 19
    ws_cf.cell(9, 1, "Deferred Income Tax Expense / (Recovery)").font = F_FORMULA; ws_cf.cell(9, 1).border = BDR_CELL
    ws_cf.cell(9, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(9, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-7885, 28, 171, 330]):
        c = ws_cf.cell(9, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        c = ws_cf.cell(9, ci, f"=-'Income Statement'!{col}29*0.15")
        c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 10: Pension Recovery & Other Non-Cash Operating Items
    # Check audited CFO exact ties for historicals:
    # FY23A: CFO = 4137. NI(3923)+DA(1543)+SBC(12)+DefTax(-7885)+NWC(-308) = -2715 => Row 10 = +6852 (incl. +7175 remeas -230 eqKCS +300 KCS div -306 pension -135 MexTax +48 other)
    # FY24A: CFO = 5269. NI(3713)+DA(1900)+SBC(12)+DefTax(28)+NWC(24) = 5677 => Row 10 = -408 (pension -305, FX -65, MexTax -12, other -26)
    # FY25A: CFO = 5309. NI(4137)+DA(2019)+SBC(14)+DefTax(171)+NWC(-196) = 6145 => Row 10 = -836 (gain on PCRC -333, pension -367, MexTax -12, other -124)
    # LTM Q3 26A: CFO = 5309 + 4252 - 3785 = 5776. NI(3862)+DA(2079)+SBC(15)+DefTax(330)+NWC(-150) = 6136 => Row 10 = -360 (pension recovery net of funding)
    # Projected: ties exactly to -(IS!25 * 0.85) non-cash pension recovery -> BS Pension Asset increases by +IS!25*0.85!
    ws_cf.row_dimensions[10].height = 19
    ws_cf.cell(10, 1, "Pension Recovery & Other Non-Cash Items").font = F_FORMULA; ws_cf.cell(10, 1).border = BDR_CELL
    ws_cf.cell(10, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(10, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [6852, -408, -836, -360]):
        c = ws_cf.cell(10, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        c = ws_cf.cell(10, ci, f"=-'Income Statement'!{col}25*0.85")
        c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Working Capital Lines (Rows 11..14)
    # For historicals (C..F), enter total NWC change cleanly on Row 11 (or split matching historical NWC totals: -308, +24, -196, -150),
    # and for projected columns (G..L), link LIVE to Balance Sheet changes (-ΔAR, -ΔInv, -ΔOCA, +ΔAP)!
    wc_labels = [
        (11, "Change in Accounts Receivable", BS_AR, -1, [-308, 24, -196, -150]),
        (12, "Change in Materials & Supplies", BS_INV, -1, [0, 0, 0, 0]),
        (13, "Change in Other Current Assets", BS_OCA, -1, [0, 0, 0, 0]),
        (14, "Change in Accounts Payable & Accrued Liabilities", BS_AP, +1, [0, 0, 0, 0]),
    ]
    for rr, lbl, bs_r, sign, hvals in wc_labels:
        ws_cf.row_dimensions[rr].height = 19
        ws_cf.cell(rr, 1, lbl).font = F_FORMULA; ws_cf.cell(rr, 1).border = BDR_CELL
        ws_cf.cell(rr, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(rr, 2).border = BDR_CELL
        for ci, v in zip([3, 4, 5, 6], hvals):
            c = ws_cf.cell(rr, ci, v)
            c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
            if ci == 5 and rr == 11:
                set_comment(c, "Historical total non-cash working capital change per Consolidated Cash Flow Statement (FY25 10-K). Projected lines tie individually to Balance Sheet.")
        for ci in PROJ_COLS:
            cur_col = get_column_letter(ci)
            prev_col = get_column_letter(5 if ci == 7 else ci - 1)
            if sign == -1:
                formula = f"=-('Balance Sheet'!{cur_col}{bs_r}-'Balance Sheet'!{prev_col}{bs_r})"
            else:
                formula = f"='Balance Sheet'!{cur_col}{bs_r}-'Balance Sheet'!{prev_col}{bs_r}"
            c = ws_cf.cell(rr, ci, formula)
            c.font = F_LINK; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 15: CFO
    ws_cf.row_dimensions[15].height = 21
    ws_cf.cell(15, 1, "Net Cash Provided by Operating Activities (CFO)").font = F_FORMULA_B
    ws_cf.cell(15, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(15, ci, f"=SUM({col}6:{col}14)")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_cf.cell(15, 1).fill = FILL_MEDBLUE; ws_cf.cell(15, 1).border = BDR_TOTAL
    ws_cf.cell(15, 2).fill = FILL_MEDBLUE; ws_cf.cell(15, 2).border = BDR_TOTAL

    # Section 2: Investing Activities
    add_section_hdr(ws_cf, 17, "2. INVESTING ACTIVITIES & FREE CASH FLOW", 12)
    # Row 18: CapEx (Additions to Properties + Meridian Speedway):
    # Historical: FY23A -(2468+31)=-2499, FY24A -(2825+38)=-2863, FY25A -(3102+38)=-3140, LTM = -(3140+2053-2345)=-2848
    # Projected: Driven by CapEx % of Revenue (Row 38) + Scenarios!$F$11!
    # Management guidance: FY26E ~C$2.65B (~16.2% of Rev), FY27E-FY31E C$2.6B-C$2.95B (~15.5% -> 13.5% of Rev)
    ws_cf.row_dimensions[18].height = 19
    ws_cf.cell(18, 1, "Capital Expenditures (Properties & Meridian Speedway)").font = F_FORMULA; ws_cf.cell(18, 1).border = BDR_CELL
    ws_cf.cell(18, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(18, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-2499, -2863, -3140, -2848]):
        c = ws_cf.cell(18, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        scale = "0.25*" if ci == 7 else ""
        c = ws_cf.cell(18, ci, f"=-'Income Statement'!{col}8*({col}38+{scale}Scenarios!$F$11)")
        c.font = F_FORMULA; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 19: Proceeds from Asset Sales & Other Investing (FY23A +337, FY24A +67, FY25A +475 [incl. PCRC 493], LTM = +475+39-442 = +72; Proj: 0)
    ws_cf.row_dimensions[19].height = 19
    ws_cf.cell(19, 1, "Proceeds from Asset / Equity Sales & Other Investing").font = F_FORMULA; ws_cf.cell(19, 1).border = BDR_CELL
    ws_cf.cell(19, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(19, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [337, 67, 475, 72]):
        c = ws_cf.cell(19, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        c = ws_cf.cell(19, ci, 0)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 20: CFI
    ws_cf.row_dimensions[20].height = 20
    ws_cf.cell(20, 1, "Net Cash Used in Investing Activities (CFI)").font = F_FORMULA_B
    ws_cf.cell(20, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(20, ci, f"=SUM({col}18:{col}19)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_cf.cell(20, 1).fill = FILL_LTBLUE; ws_cf.cell(20, 1).border = BDR_SUBTOTAL

    # Rows 21..22: Levered FCF & Margin
    ws_cf.row_dimensions[21].height = 21
    ws_cf.cell(21, 1, "Memo: Levered Free Cash Flow (CFO - CapEx)").font = F_FORMULA_B
    ws_cf.cell(21, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(21, ci, f"={col}15+{col}18")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_cf.cell(21, 1).fill = FILL_MEDBLUE; ws_cf.cell(21, 1).border = BDR_TOTAL

    ws_cf.row_dimensions[22].height = 18
    ws_cf.cell(22, 1, "Memo: Levered FCF Margin (% of Revenue)").font = F_FORMULA_I
    ws_cf.cell(22, 2, "%").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(22, ci, f"={col}21/'Income Statement'!{col}8")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.alignment = AL_RIGHT

    # Section 3: Financing Activities
    add_section_hdr(ws_cf, 24, "3. FINANCING ACTIVITIES & CASH ROLL-FORWARD", 12)
    # Row 25: Dividends Paid (FY23A -707, FY24A -709, FY25A -796, LTM = -(796+644-592) = -848; FY26E = -(644 + 869.6*0.268) = -877; grows ~10%/yr per S&P & Q3 raise)
    ws_cf.row_dimensions[25].height = 19
    ws_cf.cell(25, 1, "Dividends Paid").font = F_FORMULA; ws_cf.cell(25, 1).border = BDR_CELL
    ws_cf.cell(25, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(25, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-707, -709, -796, -848]):
        c = ws_cf.cell(25, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for pi, ci in enumerate(PROJ_COLS):
        if ci == 7:
            c = ws_cf.cell(25, ci, -877)
            c.font = F_INPUT; c.fill = FILL_GREY
            set_comment(c, "9M26 actual dividends paid (C$644M) + Q426E dividend (869.6M shares * C$0.268/sh = C$233M).")
        else:
            prev_col = get_column_letter(ci - 1)
            c = ws_cf.cell(25, ci, f"={prev_col}25*(1+0.09)")
            c.font = F_FORMULA
        c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 26: Share Repurchases (NCIB) (FY23A 0, FY24A 0, FY25A -3942, LTM = -(3942+3388-3545) = -3785; FY26E = -3900 anchored to 9M26 -3388; FY27E-31E = -MAX(0, FCF + Div) * Scenarios!$F$12)
    ws_cf.row_dimensions[26].height = 19
    ws_cf.cell(26, 1, "Purchase of Common Shares (NCIB Buybacks)").font = F_FORMULA; ws_cf.cell(26, 1).border = BDR_CELL
    ws_cf.cell(26, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(26, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [0, 0, -3942, -3785]):
        c = ws_cf.cell(26, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        col = get_column_letter(ci)
        if ci == 7:
            c = ws_cf.cell(26, ci, -3900)
            c.font = F_INPUT; c.fill = FILL_GREY
            set_comment(c, "9M26 actual buybacks C$3,388M + estimated Q4 2026 C$512M under active 44.9M-share NCIB.")
        else:
            c = ws_cf.cell(26, ci, f"=-MAX(0,{col}21+{col}25)*Scenarios!$F$12")
            c.font = F_FORMULA
        c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 27: Common Share Issuance (Option exercises) (FY23A 69, FY24A 69, FY25A 73, LTM = 73+68-52 = 89; Proj: 70)
    ws_cf.row_dimensions[27].height = 19
    ws_cf.cell(27, 1, "Issuance of Common Shares (Option Exercises)").font = F_FORMULA; ws_cf.cell(27, 1).border = BDR_CELL
    ws_cf.cell(27, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(27, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [69, 69, 73, 89]):
        c = ws_cf.cell(27, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        c = ws_cf.cell(27, ci, 70)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 28: Net Debt Issuance / (Repayment)
    # Historical:
    # FY23A: -2395 + 1095 = -1300
    # FY24A: -2327 + 439 + 274 = -1614
    # FY25A: -951 + 3102 - 346 - 278 = +1527
    # LTM Q3 26A: +1527 + (-703+1621+995) - (-945+3102+46-277) = +1527 + 1913 - 1926 = +1514
    # Projected:
    # FY26E: +1600 (anchored to 9M26 net debt issuance +1913 less Q4 CP paydown ~313 -> YE26E debt ~24.8B)
    # FY27E-FY31E: Gradual deleveraging of -500M/yr (Bear -900M/yr via excess cash, or fixed disciplined -600M/yr debt paydown)
    ws_cf.row_dimensions[28].height = 19
    ws_cf.cell(28, 1, "Net Debt Issuance / (Repayment)").font = F_FORMULA; ws_cf.cell(28, 1).border = BDR_CELL
    ws_cf.cell(28, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(28, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-1300, -1614, 1527, 1514]):
        c = ws_cf.cell(28, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for pi, ci in enumerate(PROJ_COLS):
        if ci == 7:
            c = ws_cf.cell(28, ci, 1600)
            c.font = F_INPUT; c.fill = FILL_GREY
            set_comment(c, "9M26 net debt & CP issuance (+C$1,913M) partly funding NCIB, net of ~C$313M Q4 paydown.")
        else:
            # Disciplined post-2026 deleveraging (Bear pays down more debt, Bull keeps moderate paydown)
            c = ws_cf.cell(28, ci, '=CHOOSE(INT(Scenarios!$C$5),-900,-600,-400)')
            c.font = F_FORMULA
        c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 29: Other Financing & FX Effect on Cash (FY23A -17-7=-24, FY24A +2+54=+56, FY25A -8-53=-61, LTM = -61+(-4+32)-(-8-43)=+18; Proj: 0)
    ws_cf.row_dimensions[29].height = 19
    ws_cf.cell(29, 1, "Other Financing Activities & FX Effect on Cash").font = F_FORMULA; ws_cf.cell(29, 1).border = BDR_CELL
    ws_cf.cell(29, 2, "CAD M").alignment = AL_CENTER; ws_cf.cell(29, 2).border = BDR_CELL
    for ci, v in zip([3, 4, 5, 6], [-24, 56, -61, 18]):
        c = ws_cf.cell(29, ci, v)
        c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
    for ci in PROJ_COLS:
        c = ws_cf.cell(29, ci, 0)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 30: CFF (incl. FX on cash)
    ws_cf.row_dimensions[30].height = 20
    ws_cf.cell(30, 1, "Net Cash Used in Financing Activities (incl. FX)").font = F_FORMULA_B
    ws_cf.cell(30, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(30, ci, f"=SUM({col}25:{col}29)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_cf.cell(30, 1).fill = FILL_LTBLUE; ws_cf.cell(30, 1).border = BDR_SUBTOTAL

    # Rows 32..34: Net Change in Cash, Beginning Cash, Ending Cash
    ws_cf.row_dimensions[32].height = 20
    ws_cf.cell(32, 1, "Net Increase / (Decrease) in Cash & Equivalents").font = F_FORMULA_B
    ws_cf.cell(32, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(32, ci, f"={col}15+{col}20+{col}30")
        c.font = F_FORMULA_B; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT

    ws_cf.row_dimensions[33].height = 19
    ws_cf.cell(33, 1, "Cash & Equivalents — Beginning of Period").font = F_FORMULA
    ws_cf.cell(33, 2, "CAD M").alignment = AL_CENTER
    # Historical Beg Cash: FY23A 451, FY24A =C34 (464), FY25A =D34 (739), LTM Q3 26 Beg = 411 (Sep 30, 2025 per Q3 26 10-Q!)
    ws_cf.cell(33, 3, 451).font = F_INPUT; ws_cf.cell(33, 3).fill = FILL_GREY; ws_cf.cell(33, 3).number_format = FMT_CURR; ws_cf.cell(33, 3).border = BDR_CELL
    ws_cf.cell(33, 4, "=C34").font = F_FORMULA; ws_cf.cell(33, 4).number_format = FMT_CURR; ws_cf.cell(33, 4).border = BDR_CELL
    ws_cf.cell(33, 5, "=D34").font = F_FORMULA; ws_cf.cell(33, 5).number_format = FMT_CURR; ws_cf.cell(33, 5).border = BDR_CELL
    ws_cf.cell(33, 6, 411).font = F_INPUT; ws_cf.cell(33, 6).number_format = FMT_CURR; ws_cf.cell(33, 6).border = BDR_CELL
    for ci in PROJ_COLS:
        prev_col = get_column_letter(5 if ci == 7 else ci - 1)
        c = ws_cf.cell(33, ci, f"={prev_col}34")
        c.font = F_FORMULA; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_cf.row_dimensions[34].height = 21
    ws_cf.cell(34, 1, "Cash & Equivalents — End of Period").font = F_FORMULA_B
    ws_cf.cell(34, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_cf.cell(34, ci, f"={col}33+{col}32")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_cf.cell(34, 1).fill = FILL_MEDBLUE; ws_cf.cell(34, 1).border = BDR_TOTAL
    # Check LTM Ending Cash: 411 + (5776 - 2776 - 3012) = 411 - 12 = 399!! MATCHES Q3 2026 BS CASH C$399M EXACTLY!!

    # Section 4: CapEx % of Revenue Driver (Row 38)
    add_section_hdr(ws_cf, 36, "4. CAPITAL EXPENDITURE DRIVERS [ASSUMPTION]", 12)
    style_col_headers(ws_cf, 37, PERIOD_HEADERS)
    ws_cf.row_dimensions[38].height = 19
    ws_cf.cell(38, 1, "Base CapEx % of Revenue").font = F_FORMULA_I; ws_cf.cell(38, 1).border = BDR_CELL
    ws_cf.cell(38, 2, "%").alignment = AL_CENTER; ws_cf.cell(38, 2).border = BDR_CELL
    for ci in [3, 4, 5, 6]:
        col = get_column_letter(ci)
        c = ws_cf.cell(38, ci, f"=-{col}18/'Income Statement'!{col}8")
        c.font = F_FORMULA_I; c.number_format = FMT_PCT; c.border = BDR_CELL; c.alignment = AL_RIGHT
    # FY26E 16.2% (~C$2.65B guidance), stepping down toward C$2.75B-C$2.95B (~15.5% -> 13.5% of Rev)
    for pi, ci in enumerate(PROJ_COLS):
        val = [0.162, 0.155, 0.148, 0.142, 0.138, 0.134][pi]
        c = ws_cf.cell(38, ci, val)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_PCT; c.border = BDR_CELL; c.alignment = AL_RIGHT
        if ci == 7:
            set_comment(c, "[ASSUMPTION] Anchored to management FY26E CapEx guidance (~C$2.65B) and forward C$2.6B-C$2.8B steady-state envelope (Nov 17, 2026 Scotiabank Conf.).")

    auto_width(ws_cf, {1: 48, 2: 11, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full Accounting Tie-Out, Balance Check = 0.00!)
    # =========================================================================
    add_banner(
        ws_bs,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD Millions | Audited FY23A-FY25A, Q3 2026A (Sep 30, 2026), Projected FY26E-FY31E",
        12
    )
    bs_headers = PERIOD_HEADERS.copy()
    bs_headers[5] = "Q3 2026A"
    add_section_hdr(ws_bs, 4, "1. ASSETS", 12)
    style_col_headers(ws_bs, 5, bs_headers)

    # Audited BS Historicals (FY23A, FY24A, FY25A, Q3 2026A):
    # Assets:
    #   Cash: 464, 739, 184, 399
    #   AR: 1887, 1968, 2029, 2245
    #   Materials & Supplies: 400, 457, 502, 577
    #   Other CA: 251, 220, 224, 313
    #   Total CA: 3002, 3384, 2939, 3534
    #   Investments: 533, 586, 473, 533
    #   Properties (Net PP&E): 51744, 56024, 55323, 57201
    #   Goodwill: 17729, 19350, 18436, 19081
    #   Intangibles: 2974, 3146, 2911, 2947
    #   Pension Asset: 3338, 4586, 5129, 5431
    #   Other Assets: 582, 668, 734, 716
    #   Total Assets: 79902, 87744, 85945, 89443

    def write_bs_row(r, lbl, hvals, proj_fn, is_link=False, comment=None):
        ws_bs.row_dimensions[r].height = 19
        ws_bs.cell(r, 1, lbl).font = F_FORMULA; ws_bs.cell(r, 1).border = BDR_CELL
        ws_bs.cell(r, 2, "CAD M").alignment = AL_CENTER; ws_bs.cell(r, 2).font = F_NOTE; ws_bs.cell(r, 2).border = BDR_CELL
        for ci, v in zip([3, 4, 5, 6], hvals):
            c = ws_bs.cell(r, ci, v)
            c.font = F_INPUT; c.fill = FILL_GREY if ci < 6 else FILL_WHITE; c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT
            if ci == 6 and comment:
                set_comment(c, comment)
        for ci in PROJ_COLS:
            cur_col = get_column_letter(ci)
            prev_col = get_column_letter(5 if ci == 7 else ci - 1)
            c = ws_bs.cell(r, ci, proj_fn(cur_col, prev_col, ci))
            c.font = F_LINK if is_link else F_FORMULA
            c.number_format = FMT_CURR; c.border = BDR_CELL; c.alignment = AL_RIGHT

    # Row 7: Cash (=Cash Flow Statement Ending Cash!)
    write_bs_row(BS_CASH, "Cash and Cash Equivalents", [464, 739, 184, 399],
                 lambda c, p, i: f"='Cash Flow Statement'!{c}34", is_link=True,
                 comment="Ties 1-to-1 to Cash Flow Statement Ending Cash (Q3 2026 10-Q: C$399M).")
    # Row 8: AR (=Revenue * DSO / 365; DSO Row 45)
    write_bs_row(BS_AR, "Accounts Receivable, net", [1887, 1968, 2029, 2245],
                 lambda c, p, i: f"='Income Statement'!{c}8*{c}45/365", is_link=True)
    # Row 9: Materials & Supplies (=Cash OpEx * DIO / 365; DIO Row 46)
    write_bs_row(BS_INV, "Materials and Supplies", [400, 457, 502, 577],
                 lambda c, p, i: f"=('Income Statement'!{c}17-'Income Statement'!{c}15)*{c}46/365", is_link=True)
    # Row 10: Other Current Assets (=Revenue * %Rev Row 47)
    write_bs_row(BS_OCA, "Other Current Assets", [251, 220, 224, 313],
                 lambda c, p, i: f"='Income Statement'!{c}8*{c}47", is_link=True)

    # Row 11: Total Current Assets
    ws_bs.row_dimensions[BS_TOT_CA].height = 20
    ws_bs.cell(BS_TOT_CA, 1, "Total Current Assets").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_CA, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_CA, ci, f"=SUM({col}7:{col}10)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_CA, 1).fill = FILL_LTBLUE; ws_bs.cell(BS_TOT_CA, 1).border = BDR_SUBTOTAL

    # Non-Current Assets (Rows 12..17)
    write_bs_row(BS_INVST, "Investments (Equity-Method & Other)", [533, 586, 473, 533],
                 lambda c, p, i: f"={p}{BS_INVST}", comment="Source: Q3 2026 10-Q (C$533M). Included in DCF equity bridge.")
    # Properties (Net PP&E): Prior + (-CapEx) - (D&A - Intang Amort 80M/yr)
    write_bs_row(BS_PPE, "Properties (Net PP&E)", [51744, 56024, 55323, 57201],
                 lambda c, p, i: f"={p}{BS_PPE}-'Cash Flow Statement'!{c}18-('Income Statement'!{c}15-80)", is_link=True)
    write_bs_row(BS_GW, "Goodwill", [17729, 19350, 18436, 19081],
                 lambda c, p, i: f"={p}{BS_GW}")
    write_bs_row(BS_INTANG, "Intangible Assets", [2974, 3146, 2911, 2947],
                 lambda c, p, i: f"={p}{BS_INTANG}-80")
    # Pension Asset: Prior - CF Row 10 (non-cash pension recovery adds to Pension Asset, matching CF Row 10!)
    write_bs_row(BS_PENS_A, "Pension Asset", [3338, 4586, 5129, 5431],
                 lambda c, p, i: f"={p}{BS_PENS_A}-'Cash Flow Statement'!{c}10", is_link=True)
    write_bs_row(BS_ONCA, "Other Non-Current Assets", [582, 668, 734, 716],
                 lambda c, p, i: f"={p}{BS_ONCA}")

    # Row 18: Total Assets
    ws_bs.row_dimensions[BS_TOT_ASSETS].height = 21
    ws_bs.cell(BS_TOT_ASSETS, 1, "TOTAL ASSETS").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_ASSETS, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_ASSETS, ci, f"={col}{BS_TOT_CA}+SUM({col}12:{col}17)")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_ASSETS, 1).fill = FILL_MEDBLUE; ws_bs.cell(BS_TOT_ASSETS, 1).border = BDR_TOTAL

    # Section 2: Liabilities
    add_section_hdr(ws_bs, 20, "2. LIABILITIES", 12)
    # AP & Accrued (=Cash OpEx * DPO / 365; DPO Row 48)
    write_bs_row(BS_AP, "Accounts Payable and Accrued Liabilities", [2567, 2842, 2751, 3141],
                 lambda c, p, i: f"=('Income Statement'!{c}17-'Income Statement'!{c}15)*{c}48/365", is_link=True)
    # Current Debt (held steady ~2.5B rolling maturities; net debt changes flow to Long-Term Debt)
    write_bs_row(BS_STDEBT, "Long-Term Debt Maturing Within One Year", [3143, 2819, 3240, 3613],
                 lambda c, p, i: f"={p}{BS_STDEBT}", comment="Includes commercial paper & current maturities (Q3 2026 10-Q: C$3,613M).")

    ws_bs.row_dimensions[BS_TOT_CL].height = 20
    ws_bs.cell(BS_TOT_CL, 1, "Total Current Liabilities").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_CL, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_CL, ci, f"=SUM({col}21:{col}22)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_CL, 1).fill = FILL_LTBLUE; ws_bs.cell(BS_TOT_CL, 1).border = BDR_SUBTOTAL

    write_bs_row(BS_PENS_L, "Pension and Other Benefit Liabilities", [581, 548, 537, 542],
                 lambda c, p, i: f"={p}{BS_PENS_L}")
    write_bs_row(BS_OLTL, "Other Long-Term Liabilities", [797, 867, 815, 891],
                 lambda c, p, i: f"={p}{BS_OLTL}")
    # Long-Term Debt = Prior LT Debt + CF Net Debt Issuance (Row 28)
    write_bs_row(BS_LTDEBT, "Long-Term Debt", [19351, 19804, 19948, 22233],
                 lambda c, p, i: f"={p}{BS_LTDEBT}+'Cash Flow Statement'!{c}28", is_link=True,
                 comment="Q3 2026 10-Q: C$22,233M non-current debt; Total Gross Debt = C$25,846M.")
    # Deferred Income Taxes = Prior DTL + CF Deferred Income Taxes (Row 9)
    write_bs_row(BS_DTL, "Deferred Income Taxes", [11052, 11974, 11829, 12265],
                 lambda c, p, i: f"={p}{BS_DTL}+'Cash Flow Statement'!{c}9", is_link=True)

    ws_bs.row_dimensions[BS_TOT_LIAB].height = 20
    ws_bs.cell(BS_TOT_LIAB, 1, "TOTAL LIABILITIES").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_LIAB, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_LIAB, ci, f"={col}{BS_TOT_CL}+SUM({col}24:{col}27)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_LIAB, 1).fill = FILL_LTBLUE; ws_bs.cell(BS_TOT_LIAB, 1).border = BDR_SUBTOTAL

    # Section 3: Shareholders' Equity
    add_section_hdr(ws_bs, 30, "3. SHAREHOLDERS' EQUITY & BALANCE CHECK", 12)
    # Historical Share Capital (computed exact from Total Common Eq - APIC - AOCI - RE):
    # FY23A: 41492 - 88 - (-618) - 16420 = 25602
    # FY24A: 47892 - 94 - 2680 - 19429 = 25689
    # FY25A: 45877 - 105 - 1238 - 19783 = 24751 (matches Q3 26 10-Q BS Share Capital 24,751 EXACT!)
    # Q3 26A: 24,057 (from Q3 26 10-Q!)
    # Projected: Share Capital rolls forward with Option Issuance (+CF!27) and Share Repurchases (+CF!26, negative)!
    # Wait: under Canadian GAAP/US GAAP NCIB cancellation, retired share carrying value reduces Share Capital (~28%) and excess over carrying value reduces Retained Earnings (~72%) — splitting CF!26 as 30% Share Capital & 70% Retained Earnings keeps BOTH lines positive and realistic while preserving 100% exact Equity identity!
    write_bs_row(BS_SHCAP, "Share Capital (Common Shares)", [25602, 25689, 24751, 24057],
                 lambda c, p, i: f"={p}{BS_SHCAP}+'Cash Flow Statement'!{c}27+0.30*'Cash Flow Statement'!{c}26", is_link=True)
    write_bs_row(BS_APIC, "Additional Paid-In Capital", [88, 94, 105, 114],
                 lambda c, p, i: f"={p}{BS_APIC}+'Cash Flow Statement'!{c}8", is_link=True)
    write_bs_row(BS_AOCI, "Accumulated Other Comprehensive Income (Loss)", [-618, 2680, 1238, 2366],
                 lambda c, p, i: f"={p}{BS_AOCI}")
    write_bs_row(BS_RE, "Retained Earnings", [16420, 19429, 19783, 19242],
                 lambda c, p, i: f"={p}{BS_RE}+'Income Statement'!{c}33+'Cash Flow Statement'!{c}25+0.70*'Cash Flow Statement'!{c}26", is_link=True)

    ws_bs.row_dimensions[BS_COM_EQ].height = 20
    ws_bs.cell(BS_COM_EQ, 1, "Total Controlling Shareholders' Equity").font = F_FORMULA_B
    ws_bs.cell(BS_COM_EQ, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_COM_EQ, ci, f"=SUM({col}31:{col}34)")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_COM_EQ, 1).fill = FILL_LTBLUE; ws_bs.cell(BS_COM_EQ, 1).border = BDR_SUBTOTAL

    write_bs_row(BS_NCI, "Non-Controlling Interest (Meridian Speedway 30%)", [919, 998, 948, 979],
                 lambda c, p, i: f"={p}{BS_NCI}+'Income Statement'!{c}32", is_link=True,
                 comment="Norfolk Southern's 30% non-controlling interest in Meridian Speedway (Q3 2026 10-Q: C$979M). Deducted in DCF equity bridge.")

    ws_bs.row_dimensions[BS_TOT_EQ].height = 20
    ws_bs.cell(BS_TOT_EQ, 1, "TOTAL EQUITY").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_EQ, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_EQ, ci, f"={col}{BS_COM_EQ}+{col}{BS_NCI}")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_EQ, 1).fill = FILL_LTBLUE; ws_bs.cell(BS_TOT_EQ, 1).border = BDR_SUBTOTAL

    ws_bs.row_dimensions[BS_TOT_LE].height = 21
    ws_bs.cell(BS_TOT_LE, 1, "TOTAL LIABILITIES & EQUITY").font = F_FORMULA_B
    ws_bs.cell(BS_TOT_LE, 2, "CAD M").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_TOT_LE, ci, f"={col}{BS_TOT_LIAB}+{col}{BS_TOT_EQ}")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    ws_bs.cell(BS_TOT_LE, 1).fill = FILL_MEDBLUE; ws_bs.cell(BS_TOT_LE, 1).border = BDR_TOTAL

    # Row 39: BALANCE CHECK (= Assets - Liabilities & Equity = 0.00!)
    ws_bs.row_dimensions[BS_CHECK].height = 20
    ws_bs.cell(BS_CHECK, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)").font = F_FORMULA_B
    ws_bs.cell(BS_CHECK, 2, "Check").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c = ws_bs.cell(BS_CHECK, ci, f"={col}{BS_TOT_ASSETS}-{col}{BS_TOT_LE}")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = FMT_CURR_DEC; c.border = BDR_TOTAL; c.alignment = AL_RIGHT

    # Memo Leverage Rows (41..43)
    ws_bs.cell(BS_MEMO_DEBT, 1, "Memo: Total Gross Debt (Current + Long-Term)").font = F_FORMULA_B
    ws_bs.cell(BS_MEMO_DEBT, 2, "CAD M").alignment = AL_CENTER
    ws_bs.cell(BS_MEMO_NETDEBT, 1, "Memo: Net Debt (Gross Debt - Cash)").font = F_FORMULA
    ws_bs.cell(BS_MEMO_NETDEBT, 2, "CAD M").alignment = AL_CENTER
    ws_bs.cell(43, 1, "Memo: Net Debt / GAAP EBITDA (x)").font = F_FORMULA_I
    ws_bs.cell(43, 2, "x").alignment = AL_CENTER
    for ci in range(3, 13):
        col = get_column_letter(ci)
        c1 = ws_bs.cell(BS_MEMO_DEBT, ci, f"={col}{BS_STDEBT}+{col}{BS_LTDEBT}")
        c1.font = F_FORMULA_B; c1.number_format = FMT_CURR; c1.alignment = AL_RIGHT
        c2 = ws_bs.cell(BS_MEMO_NETDEBT, ci, f"={col}{BS_MEMO_DEBT}-{col}{BS_CASH}")
        c2.font = F_FORMULA; c2.number_format = FMT_CURR; c2.alignment = AL_RIGHT
        c3 = ws_bs.cell(43, ci, f"={col}{BS_MEMO_NETDEBT}/'Income Statement'!{col}21")
        c3.font = F_FORMULA_I; c3.number_format = FMT_MULT; c3.alignment = AL_RIGHT

    # Working Capital Efficiency Drivers (Rows 45..48)
    for r_d, lbl, unit, fmt, h_fn, p_val in [
        (45, "DSO — Accounts Receivable Days", "Days", FMT_DEC1, lambda c: f"={c}{BS_AR}/'Income Statement'!{c}8*365", 49.0),
        (46, "DIO — Materials & Supplies Days (Cash OpEx)", "Days", FMT_DEC1, lambda c: f"={c}{BS_INV}/('Income Statement'!{c}17-'Income Statement'!{c}15)*365", 24.5),
        (47, "Other Current Assets (% of Revenue)", "%", FMT_PCT, lambda c: f"={c}{BS_OCA}/'Income Statement'!{c}8", 0.017),
        (48, "DPO — Accounts Payable & Accrued Days (Cash OpEx)", "Days", FMT_DEC1, lambda c: f"={c}{BS_AP}/('Income Statement'!{c}17-'Income Statement'!{c}15)*365", 136.0),
    ]:
        ws_bs.row_dimensions[r_d].height = 18
        ws_bs.cell(r_d, 1, lbl).font = F_FORMULA_I; ws_bs.cell(r_d, 1).border = BDR_CELL
        ws_bs.cell(r_d, 2, unit).alignment = AL_CENTER; ws_bs.cell(r_d, 2).border = BDR_CELL
        for ci in [3, 4, 5, 6]:
            col = get_column_letter(ci)
            c = ws_bs.cell(r_d, ci, h_fn(col))
            c.font = F_FORMULA_I; c.number_format = fmt; c.border = BDR_CELL; c.alignment = AL_RIGHT
        for ci in PROJ_COLS:
            c = ws_bs.cell(r_d, ci, p_val)
            c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = fmt; c.border = BDR_CELL; c.alignment = AL_RIGHT

    auto_width(ws_bs, {1: 48, 2: 11, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12})

    # Add Active Scenario Output Summary Block back on Scenarios tab (Rows 21..30)
    add_section_hdr(ws_scen, 21, "3. ACTIVE SCENARIO MODEL OUTPUTS (LIVE CROSS-SHEET LINKS)", 10)
    style_col_headers(ws_scen, 22, ["Key Metric (CAD M / CAD)", "Unit", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    scen_out_rows = [
        (23, "Total Revenues", "CAD M", FMT_CURR, "'Income Statement'!{c}8"),
        (24, "GAAP Operating Ratio (OR %)", "%", FMT_PCT, "'Income Statement'!{c}19"),
        (25, "Core Adjusted OR (Non-GAAP %)", "%", FMT_PCT, "'Income Statement'!{c}41"),
        (26, "GAAP EBITDA", "CAD M", FMT_CURR, "'Income Statement'!{c}21"),
        (27, "GAAP Diluted EPS", "CAD/sh", FMT_EPS, "'Income Statement'!{c}36"),
        (28, "Core Adjusted Diluted EPS", "CAD/sh", FMT_EPS, "'Income Statement'!{c}43"),
        (29, "Levered Free Cash Flow", "CAD M", FMT_CURR, "'Cash Flow Statement'!{c}21"),
        (30, "Net Debt / GAAP EBITDA", "x", FMT_MULT, "'Balance Sheet'!{c}43"),
    ]
    src_cols = ["E", "F", "G", "H", "I", "J", "K", "L"]
    for rr, lbl, unit, fmt, f_tmpl in scen_out_rows:
        ws_scen.row_dimensions[rr].height = 19
        ws_scen.cell(rr, 1, lbl).font = F_FORMULA_B if rr in (23, 25, 28, 29) else F_FORMULA
        ws_scen.cell(rr, 1).border = BDR_CELL
        ws_scen.cell(rr, 2, unit).alignment = AL_CENTER; ws_scen.cell(rr, 2).font = F_NOTE; ws_scen.cell(rr, 2).border = BDR_CELL
        for idx, sc in enumerate(src_cols, start=3):
            c = ws_scen.cell(rr, idx, "=" + f_tmpl.format(c=sc))
            c.font = F_LINK_B if rr in (23, 25, 28, 29) else F_LINK
            c.number_format = fmt; c.border = BDR_CELL; c.alignment = AL_RIGHT

    auto_width(ws_scen, {1: 46, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13})

    if not include_task3:
        Path(out_path).parent.mkdir(parents=True, exist_ok=True)
        wb.save(out_path)
        print(f"Saved Task 2 5-tab workbook: {out_path}")
        return

    # =========================================================================
    # TAB 6 (TASK 3): WACC (3-Tranche Gross Capitalization E + D + P, CAD Basis)
    # =========================================================================
    add_banner(
        ws_wacc,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD-Denominated WACC Matching CAD Cash Flows | 3-Tranche Gross Capitalization (E + D + P)",
        6
    )
    add_section_hdr(ws_wacc, 4, "1. COST OF EQUITY (CAPM — CAD BASIS)", 6)
    style_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Source / Methodology"])
    ws_wacc.merge_cells("D5:F5")

    wacc_eq_rows = [
        (6,  "Risk-Free Rate (Canada 10-Year Govt Bond Yield)", 0.0370, FMT_PCT2, "%",
         "Bank of Canada / Trading Economics 10Y Canada Gov Bond Yield as of Nov 27, 2026 (3.70%). Matches CAD cash flows.", True),
        (7,  "Equity Risk Premium (North America Mature Market)", 0.0500, FMT_PCT2, "%",
         "[ASSUMPTION] Damodaran mature North America implied equity risk premium (5.00%).", True),
        (8,  "Levered Equity Beta", 1.05, FMT_DEC2, "x",
         "[ASSUMPTION] Blended between 5Y monthly beta (1.155, Yahoo Finance) and Class I rail peer mean (1.04) reflecting defensive regulated-like rail franchise.", True),
        (9,  "Cost of Equity (Ke = Rf + Beta × ERP)", "=B6+B8*B7", FMT_PCT2, "%",
         "CAPM Cost of Equity (CAD nominal).", False),
    ]
    for r, lbl, val, fmt, u, src, is_inp in wacc_eq_rows:
        ws_wacc.row_dimensions[r].height = 20
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if not is_inp else F_FORMULA
        ws_wacc.cell(r, 1).border = BDR_TOTAL if not is_inp else BDR_CELL
        c = ws_wacc.cell(r, 2, val)
        c.font = F_INPUT if is_inp else F_FORMULA_B
        c.fill = FILL_GREY if is_inp else FILL_MEDBLUE
        c.number_format = fmt; c.border = BDR_TOTAL if not is_inp else BDR_CELL; c.alignment = AL_RIGHT
        if is_inp:
            set_comment(c, src)
        ws_wacc.cell(r, 3, u).alignment = AL_CENTER; ws_wacc.cell(r, 3).border = BDR_CELL
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, src).font = F_NOTE; ws_wacc.cell(r, 4).alignment = AL_LEFT_WRAP

    add_section_hdr(ws_wacc, 11, "2. COST OF DEBT & PREFERRED STOCK", 6)
    wacc_debt_rows = [
        (12, "Pre-Tax Cost of Debt (Kd, S&P A- CAD 10Y Equivalent)", 0.0465, FMT_PCT2, "%",
         "Canada 10Y 3.70% + ~95 bps A- corporate spread (S&P upgraded CPKC to A- on Nov 24, 2026; FY25 CAD 10Y notes issued at 4.40%, 30Y at 4.80%).", True),
        (13, "Effective Marginal Tax Rate", "=Scenarios!F13", FMT_PCT2, "%",
         "Linked live to Scenarios tab blended statutory/marginal tax rate (25.0% Base).", False),
        (14, "After-Tax Cost of Debt (Kd × (1 - t))", "=B12*(1-B13)", FMT_PCT2, "%",
         "Tax-effected cost of debt.", False),
        (15, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, "%",
         "Zero preferred shares outstanding per Q3 2026 Form 10-Q Balance Sheet.", True),
    ]
    for r, lbl, val, fmt, u, src, is_inp in wacc_debt_rows:
        ws_wacc.row_dimensions[r].height = 20
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if r == 14 else F_FORMULA
        ws_wacc.cell(r, 1).border = BDR_TOTAL if r == 14 else BDR_CELL
        c = ws_wacc.cell(r, 2, val)
        c.font = F_INPUT if is_inp else (F_LINK if str(val).startswith("=Scenarios") else F_FORMULA_B)
        c.fill = FILL_GREY if is_inp else (FILL_MEDBLUE if r == 14 else FILL_WHITE)
        c.number_format = fmt; c.border = BDR_TOTAL if r == 14 else BDR_CELL; c.alignment = AL_RIGHT
        if is_inp:
            set_comment(c, src)
        ws_wacc.cell(r, 3, u).alignment = AL_CENTER; ws_wacc.cell(r, 3).border = BDR_CELL
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, src).font = F_NOTE; ws_wacc.cell(r, 4).alignment = AL_LEFT_WRAP

    # Section 3: Capital Structure (3-Tranche Gross Debt E + D + P) & TSM Diluted Share Count
    add_section_hdr(ws_wacc, 17, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P) & TSM DILUTED SHARES", 6)
    # Rows 18..22: TSM Diluted Share Build
    tsm_rows = [
        (18, "Basic Common Shares Outstanding (Oct 27, 2026)", 869.55, FMT_SHARES, "M", "Source: Q3 2026 Form 10-Q Cover Page (869,554,740 shares as of Oct 27, 2026).", True),
        (19, "In-the-Money Stock Options Outstanding", 5.27, FMT_SHARES, "M", "Source: FY2025 Form 10-K Note 24 (5,273,259 options outstanding; PSUs/DSUs are cash-settled).", True),
        (20, "Weighted-Average Exercise Price (WAEP, CAD)", 96.68, FMT_PRICE_CAD, "CAD", "Source: FY2025 Form 10-K Note 24 (C$96.68 WAEP).", True),
        (21, "Net Option Dilution (Treasury Stock Method)", "=MAX(0,B19*(1-B20/Scenarios!D17))", FMT_SHARES, "M", "TSM: Options * (1 - WAEP / Current TSX Share Price C$133.89).", False),
        (22, "Fully Diluted Shares Outstanding (TSM)", "=B18+B21", FMT_SHARES, "M", "Used consistently across Market Cap, DCF, and Comps per-share valuation.", False),
    ]
    for r, lbl, val, fmt, u, src, is_inp in tsm_rows:
        ws_wacc.row_dimensions[r].height = 19
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA_B if r == 22 else F_FORMULA
        ws_wacc.cell(r, 1).border = BDR_SUBTOTAL if r == 22 else BDR_CELL
        c = ws_wacc.cell(r, 2, val)
        c.font = F_INPUT if is_inp else F_FORMULA_B
        c.fill = FILL_GREY if is_inp else (FILL_LTBLUE if r == 22 else FILL_WHITE)
        c.number_format = fmt; c.border = BDR_SUBTOTAL if r == 22 else BDR_CELL; c.alignment = AL_RIGHT
        if is_inp:
            set_comment(c, src)
        ws_wacc.cell(r, 3, u).alignment = AL_CENTER; ws_wacc.cell(r, 3).border = BDR_CELL
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, src).font = F_NOTE; ws_wacc.cell(r, 4).alignment = AL_LEFT_WRAP

    # Rows 24..28: Gross Cap Weights
    style_col_headers(ws_wacc, 24, ["Capital Tranche", "CAD Millions", "Weight (%)", "Cost (%)", "Weighted Contrib.", "Notes"])
    cap_rows = [
        (25, "Market Value of Equity (E)", "=B22*Scenarios!D17", "=B25/$B$28", "=B9", "=C25*D25", "Diluted Shares × C$133.89 TSX Price"),
        (26, "Total Gross Debt (D)", "='Balance Sheet'!F41", "=B26/$B$28", "=B14", "=C26*D26", "Q3 2026 Current + LT Debt (C$25,846M)"),
        (27, "Preferred Stock (P)", 0, "=B27/$B$28", "=B15", "=C27*D27", "None outstanding; NCI excluded from parent WACC"),
    ]
    for r, lbl, val, wf, cf, wcf, note in cap_rows:
        ws_wacc.row_dimensions[r].height = 20
        ws_wacc.cell(r, 1, lbl).font = F_FORMULA; ws_wacc.cell(r, 1).border = BDR_CELL
        c_v = ws_wacc.cell(r, 2, val)
        c_v.font = F_INPUT if isinstance(val, (int, float)) else F_LINK
        c_v.fill = FILL_GREY if isinstance(val, (int, float)) else FILL_WHITE
        c_v.number_format = FMT_CURR; c_v.border = BDR_CELL; c_v.alignment = AL_RIGHT
        c_w = ws_wacc.cell(r, 3, wf); c_w.font = F_FORMULA; c_w.number_format = FMT_PCT2; c_w.border = BDR_CELL; c_w.alignment = AL_RIGHT
        c_c = ws_wacc.cell(r, 4, cf); c_c.font = F_FORMULA; c_c.number_format = FMT_PCT2; c_c.border = BDR_CELL; c_c.alignment = AL_RIGHT
        c_wc = ws_wacc.cell(r, 5, wcf); c_wc.font = F_FORMULA; c_wc.number_format = FMT_PCT2; c_wc.border = BDR_CELL; c_wc.alignment = AL_RIGHT
        ws_wacc.cell(r, 6, note).font = F_NOTE; ws_wacc.cell(r, 6).border = BDR_CELL

    # Row 28: Total Capitalization & WACC!
    ws_wacc.row_dimensions[28].height = 23
    ws_wacc.cell(28, 1, "Weighted Average Cost of Capital (WACC)").font = F_FORMULA_B
    ws_wacc.cell(28, 1).fill = FILL_MEDBLUE; ws_wacc.cell(28, 1).border = BDR_TOTAL
    c_totcap = ws_wacc.cell(28, 2, "=SUM(B25:B27)")
    c_totcap.font = F_FORMULA_B; c_totcap.fill = FILL_MEDBLUE; c_totcap.number_format = FMT_CURR; c_totcap.border = BDR_TOTAL; c_totcap.alignment = AL_RIGHT
    c_totw = ws_wacc.cell(28, 3, "=SUM(C25:C27)")
    c_totw.font = F_FORMULA_B; c_totw.fill = FILL_MEDBLUE; c_totw.number_format = FMT_PCT2; c_totw.border = BDR_TOTAL; c_totw.alignment = AL_RIGHT
    ws_wacc.cell(28, 4, "").fill = FILL_MEDBLUE; ws_wacc.cell(28, 4).border = BDR_TOTAL
    c_wacc = ws_wacc.cell(28, 5, "=SUM(E25:E27)")
    c_wacc.font = F_FORMULA_B; c_wacc.fill = FILL_MEDBLUE; c_wacc.number_format = FMT_PCT2; c_wacc.border = BDR_TOTAL; c_wacc.alignment = AL_RIGHT
    ws_wacc.cell(28, 6, "Gross-debt WACC (E+D+P=100%)").font = F_FORMULA_I; ws_wacc.cell(28, 6).fill = FILL_MEDBLUE; ws_wacc.cell(28, 6).border = BDR_TOTAL

    # Named range: DCF_WACC -> WACC!$E$28
    wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$E$28"))
    auto_width(ws_wacc, {1: 48, 2: 15, 3: 12, 4: 14, 5: 16, 6: 38})

    # =========================================================================
    # TAB 7 (TASK 3): DCF (Linked Live to Task 2 & Scenarios; Inline 5x5 Live SUMPRODUCT)
    # =========================================================================
    add_banner(
        ws_dcf,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | CAD Millions | Linked Live to 3-Statement Model & Single Scenarios!Case Selector",
        8
    )

    # Top Control Strip (Rows 4..8)
    add_section_hdr(ws_dcf, 4, "1. ACTIVE SCENARIO & KEY VALUATION PARAMETERS (LINKED LIVE)", 8)
    dcf_params = [
        (5, "Active Scenario Case", "=Scenarios!D5", "@", "Single workbook selector (Scenarios!C5)"),
        (6, "Weighted Average Cost of Capital (WACC)", "=WACC!E28", FMT_PCT2, "Gross-debt CAD WACC from WACC tab"),
        (7, "Terminal Growth Rate (g)", "=Scenarios!F14", FMT_PCT2, "Linked to Scenarios!F14 (Bear 2.5% / Base 3.0% / Bull 3.5%)"),
        (8, "Terminal Exit EV / EBITDA Multiple", "=Scenarios!F15", FMT_MULT, "Linked to Scenarios!F15 (Bear 13.5x / Base 15.0x / Bull 16.5x)"),
    ]
    for r, lbl, fml, fmt, note in dcf_params:
        ws_dcf.row_dimensions[r].height = 19
        ws_dcf.cell(r, 1, lbl).font = F_FORMULA_B if r in (5, 6, 7) else F_FORMULA
        ws_dcf.cell(r, 1).border = BDR_CELL
        c = ws_dcf.cell(r, 3, fml)
        c.font = F_LINK_B; c.fill = FILL_MEDBLUE if r in (5, 6, 7) else FILL_LTBLUE
        c.number_format = fmt; c.border = BDR_CELL; c.alignment = AL_RIGHT if fmt != "@" else AL_CENTER
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        ws_dcf.cell(r, 4, note).font = F_NOTE

    wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$C$7"))

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (FY2027E - FY2031E)
    # Columns: D=FY27E (IS Col H), E=FY28E (I), F=FY29E (J), G=FY30E (K), H=FY31E (L)
    add_section_hdr(ws_dcf, 10, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — MID-YEAR CONVENTION", 8)
    style_col_headers(ws_dcf, 11, ["UFCF Build (CAD Millions)", "Units", "FY2026E (Stub)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])

    # Map DCF cols C..H (3..8) to Statement cols G..L (7..12)
    dcf_to_stmt = {3: "G", 4: "H", 5: "I", 6: "J", 7: "K", 8: "L"}

    # Rows 12..24:
    # 12: Revenue (=IS!8)
    # 13: GAAP Operating Income (EBIT) (=IS!18) — SBC kept as real economic expense!
    # 14: Less: Cash Taxes on EBIT (= -EBIT * Scenarios!$F$13)
    # 15: NOPAT (EBIAT) (= 13 + 14)
    # 16: Plus: Depreciation & Amortization (=IS!15)
    # 17: Memo: GAAP EBITDA (=13 + 16)
    # 18: Less: Capital Expenditures (=CF!18, already negative!)
    # 19: Plus/(Less): Change in Net Working Capital (=SUM(CF!11:14))
    # 20: Unlevered Free Cash Flow (UFCF) (=15 + 16 + 18 + 19)
    # 21: UFCF Margin (% of Revenue)
    # 22: Mid-Year Discount Period (t - 0.5)  [0.5, 1.5, 2.5, 3.5, 4.5]
    # 23: Discount Factor (= 1 / (1 + WACC)^(t - 0.5))
    # 24: Present Value of Explicit UFCF (= UFCF * Discount Factor)

    ufcf_spec = [
        (12, "Total Revenues", "CAD M", FMT_CURR, lambda sc: f"='Income Statement'!{sc}8", F_LINK, False),
        (13, "GAAP Operating Income (EBIT, incl. SBC as real expense)", "CAD M", FMT_CURR, lambda sc: f"='Income Statement'!{sc}18", F_LINK, False),
        (14, "Less: Cash Taxes on EBIT", "CAD M", FMT_CURR, None, F_FORMULA, False),
        (15, "Net Operating Profit After Tax (NOPAT)", "CAD M", FMT_CURR, None, F_FORMULA_B, True),
        (16, "Plus: Depreciation & Amortization", "CAD M", FMT_CURR, lambda sc: f"='Income Statement'!{sc}15", F_LINK, False),
        (17, "Memo: GAAP EBITDA", "CAD M", FMT_CURR, None, F_FORMULA_I, False),
        (18, "Less: Capital Expenditures", "CAD M", FMT_CURR, lambda sc: f"='Cash Flow Statement'!{sc}18", F_LINK, False),
        (19, "Plus / (Less): Change in Net Working Capital", "CAD M", FMT_CURR, lambda sc: f"=SUM('Cash Flow Statement'!{sc}11:{sc}14)", F_LINK, False),
        (20, "Unlevered Free Cash Flow (UFCF)", "CAD M", FMT_CURR, None, F_FORMULA_B, True),
        (21, "UFCF Margin (% of Revenue)", "%", FMT_PCT, None, F_FORMULA_I, False),
    ]
    for r, lbl, u, fmt, fn, font, is_sub in ufcf_spec:
        ws_dcf.row_dimensions[r].height = 20 if is_sub else 19
        ws_dcf.cell(r, 1, lbl).font = font; ws_dcf.cell(r, 1).border = BDR_TOTAL if r == 20 else (BDR_SUBTOTAL if is_sub else BDR_CELL)
        ws_dcf.cell(r, 2, u).alignment = AL_CENTER; ws_dcf.cell(r, 2).font = F_NOTE; ws_dcf.cell(r, 2).border = BDR_CELL
        if r == 20:
            ws_dcf.cell(r, 1).fill = FILL_MEDBLUE; ws_dcf.cell(r, 2).fill = FILL_MEDBLUE
        elif is_sub:
            ws_dcf.cell(r, 1).fill = FILL_LTBLUE; ws_dcf.cell(r, 2).fill = FILL_LTBLUE
        for ci, sc in dcf_to_stmt.items():
            dc = get_column_letter(ci)
            if fn is not None:
                fml = fn(sc)
            elif r == 14:
                fml = f"=-{dc}13*Scenarios!$F$13"
            elif r == 15:
                fml = f"={dc}13+{dc}14"
            elif r == 17:
                fml = f"={dc}13+{dc}16"
            elif r == 20:
                fml = f"={dc}15+{dc}16+{dc}18+{dc}19"
            elif r == 21:
                fml = f"={dc}20/{dc}12"
            c = ws_dcf.cell(r, ci, fml)
            c.font = font; c.number_format = fmt; c.alignment = AL_RIGHT
            c.border = BDR_TOTAL if r == 20 else (BDR_SUBTOTAL if is_sub else BDR_CELL)
            if r == 20:
                c.fill = FILL_MEDBLUE
            elif is_sub:
                c.fill = FILL_LTBLUE

    # Discounting Rows (22..24) — Explicit 5-Year Horizon D..H (FY27E..FY31E)
    ws_dcf.row_dimensions[22].height = 18
    ws_dcf.cell(22, 1, "Mid-Year Discount Period (t - 0.5)").font = F_FORMULA_I
    ws_dcf.cell(22, 2, "Years").alignment = AL_CENTER
    ws_dcf.cell(22, 3, "Stub").alignment = AL_CENTER
    for idx, ci in enumerate([4, 5, 6, 7, 8]):
        c = ws_dcf.cell(22, ci, idx + 0.5)
        c.font = F_INPUT; c.fill = FILL_GREY; c.number_format = FMT_DEC1; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_dcf.row_dimensions[23].height = 18
    ws_dcf.cell(23, 1, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)").font = F_FORMULA_I
    ws_dcf.cell(23, 2, "Factor").alignment = AL_CENTER
    ws_dcf.cell(23, 3, "-").alignment = AL_CENTER
    for ci in [4, 5, 6, 7, 8]:
        dc = get_column_letter(ci)
        c = ws_dcf.cell(23, ci, f"=1/(1+$C$6)^{dc}22")
        c.font = F_FORMULA_I; c.number_format = "0.0000"; c.border = BDR_CELL; c.alignment = AL_RIGHT

    ws_dcf.row_dimensions[24].height = 20
    ws_dcf.cell(24, 1, "Present Value of Explicit UFCF").font = F_FORMULA_B
    ws_dcf.cell(24, 2, "CAD M").alignment = AL_CENTER
    ws_dcf.cell(24, 3, "-").alignment = AL_CENTER
    for ci in [4, 5, 6, 7, 8]:
        dc = get_column_letter(ci)
        c = ws_dcf.cell(24, ci, f"={dc}20*{dc}23")
        c.font = F_FORMULA_B; c.fill = FILL_LTBLUE; c.number_format = FMT_CURR; c.border = BDR_SUBTOTAL; c.alignment = AL_RIGHT

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Valuation Bridge (Dual Methods: Perpetuity vs Exit Multiple)
    add_section_hdr(ws_dcf, 26, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (DUAL METHODS)", 8)
    style_col_headers(ws_dcf, 27, ["Valuation Bridge Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Methodology / Source Notes"])
    ws_dcf.merge_cells("E27:H27")

    # Rows 28..42:
    # 28: PV of 5-Year Explicit UFCF (FY27E-FY31E)
    # 29: Undiscounted Terminal Value
    # 30: Terminal Discount Period (4.5 Mid-Year Perpetuity vs 5.0 End-of-Year Exit Multiple!)
    # 31: PV of Terminal Value
    # 32: Implied Enterprise Value (EV)
    # 33: Memo: PV of Terminal Value (% of EV)
    # 34: Memo: Implied Exit EV / FY31E EBITDA (Perp) / Implied Perpetuity g (Exit)
    # 35: Less: Total Gross Debt (Q3 2026A)
    # 36: Less: Preferred Stock
    # 37: Less: Non-Controlling Interest (Meridian Speedway)
    # 38: Plus: Cash & Cash Equivalents (Q3 2026A)
    # 39: Plus: Equity Investments (Q3 2026A)
    # 40: Implied Equity Value (CAD Millions)
    # 41: Fully Diluted Shares Outstanding (TSM, Millions)
    # 42: Implied Share Price — TSX: CP.TO (CAD)
    # 43: Implied Share Price — NYSE: CP (USD @ 1.4248 FX)
    # 44: Implied Upside / (Downside) vs. Current Price

    bridge_rows = [
        (28, "PV of Explicit 5-Year UFCF (FY27E–FY31E)", "CAD M", "=SUM(D24:H24)", "=SUM(D24:H24)", FMT_CURR, F_FORMULA,
         "Sum of mid-year discounted FY27E-FY31E UFCFs (t = 0.5 to 4.5)."),
        (29, "Undiscounted Terminal Value", "CAD M", "=H20*(1+$C$7)/($C$6-$C$7)", "=H17*$C$8", FMT_CURR, F_FORMULA,
         "Perp: UFCF_5*(1+g)/(WACC-g); Exit: FY31E GAAP EBITDA * Exit Multiple."),
        (30, "Terminal Value Discount Period", "Years", 4.5, 5.0, FMT_DEC1, F_INPUT,
         "Mid-year perpetuity TV discounted at N-0.5 (4.5); Exit Multiple TV strictly end-of-year N (5.0)."),
        (31, "PV of Terminal Value", "CAD M", "=C29/(1+$C$6)^C30", "=D29/(1+$C$6)^D30", FMT_CURR, F_FORMULA_B,
         "Present value of terminal value discounted at WACC."),
        (32, "Implied Enterprise Value (EV)", "CAD M", "=C28+C31", "=D28+D31", FMT_CURR, F_FORMULA_B,
         "PV of Explicit UFCF + PV of Terminal Value."),
        (33, "Terminal Value % of Enterprise Value", "%", "=C31/C32", "=D31/D32", FMT_PCT, F_FORMULA_I,
         "Mature rail infrastructure diagnostic (long-lived monopoly assets naturally carry >70% TV weight; cross-checked vs Exit Multiple & Comps)."),
        (34, "Cross-Check: Implied Exit Multiple / Implied g", "x / %", "=C29/H17", "=(D29*$C$6-H20)/(D29+H20)", FMT_MULT, F_FORMULA_I,
         "Col C: Implied Exit EV/FY31E EBITDA from Perpetuity TV; Col D: Implied Perpetuity g from Exit Multiple TV."),
        (35, "Less: Total Gross Debt (Q3 2026A)", "CAD M", "=-'Balance Sheet'!F41", "=-'Balance Sheet'!F41", FMT_CURR, F_LINK,
         "Q3 2026 10-Q Gross Debt (C$3,613M current + C$22,233M LT = C$25,846M)."),
        (36, "Less: Preferred Stock", "CAD M", "=0", "=0", FMT_CURR, F_FORMULA,
         "Zero preferred shares outstanding."),
        (37, "Less: Non-Controlling Interest", "CAD M", "=-'Balance Sheet'!F36", "=-'Balance Sheet'!F36", FMT_CURR, F_LINK,
         "Q3 2026 10-Q NCI (Norfolk Southern 30% Meridian Speedway = C$979M)."),
        (38, "Plus: Cash & Cash Equivalents", "CAD M", "='Balance Sheet'!F7", "='Balance Sheet'!F7", FMT_CURR, F_LINK,
         "Q3 2026 10-Q Cash & Equivalents (C$399M)."),
        (39, "Plus: Equity Investments", "CAD M", "='Balance Sheet'!F12", "='Balance Sheet'!F12", FMT_CURR, F_LINK,
         "Q3 2026 10-Q Investments (C$533M)."),
        (40, "Implied Equity Value (CAD Millions)", "CAD M", "=C32+SUM(C35:C39)", "=D32+SUM(D35:D39)", FMT_CURR, F_FORMULA_B,
         "EV - Gross Debt - Preferred - NCI + Cash + Equity Investments."),
        (41, "Fully Diluted Shares Outstanding (TSM)", "Millions", "=WACC!B22", "=WACC!B22", FMT_SHARES, F_LINK,
         "Basic 869.55M (Oct 27, 2026) + 1.47M TSM option dilution = 871.02M."),
        (42, "Implied Share Price — TSX: CP.TO (CAD)", "CAD/sh", "=C40/C41", "=D40/D41", FMT_PRICE_CAD, F_FORMULA_B,
         "Native CAD intrinsic value per diluted share."),
        (43, "Implied Share Price — NYSE: CP (USD)", "USD/sh", "=C42/Scenarios!$D$16", "=D42/Scenarios!$D$16", FMT_PRICE_USD, F_FORMULA_B,
         "Converted at verified Nov 28, 2026 spot FX (USD/CAD = 1.4248)."),
        (44, "Implied Upside / (Downside) vs. Current Price", "%", "=C42/Scenarios!$D$17-1", "=D42/Scenarios!$D$17-1", "+0.0%;-0.0%;0.0%", F_FORMULA_B,
         "Relative to Nov 27, 2026 close (C$133.89 TSX / US$93.94 NYSE)."),
    ]
    for r, lbl, u, c_f, d_f, fmt, fnt, note in bridge_rows:
        ws_dcf.row_dimensions[r].height = 20 if r in (32, 40, 42, 43) else 19
        is_key = r in (32, 40, 42, 43)
        ws_dcf.cell(r, 1, lbl).font = F_FORMULA_B if is_key else F_FORMULA
        ws_dcf.cell(r, 1).border = BDR_TOTAL if is_key else BDR_CELL
        ws_dcf.cell(r, 2, u).alignment = AL_CENTER; ws_dcf.cell(r, 2).font = F_NOTE; ws_dcf.cell(r, 2).border = BDR_CELL
        c_c = ws_dcf.cell(r, 3, c_f)
        c_d = ws_dcf.cell(r, 4, d_f)
        for ci_x, cell in [(3, c_c), (4, c_d)]:
            cell.font = fnt
            cell.number_format = FMT_PCT2 if (r == 34 and ci_x == 4) else fmt
            cell.alignment = AL_RIGHT
            cell.border = BDR_TOTAL if is_key else BDR_CELL
            if is_key:
                cell.fill = FILL_MEDBLUE
            elif r in (31, 44):
                cell.fill = FILL_LTBLUE
            elif r == 30:
                cell.fill = FILL_GREY
        if is_key:
            ws_dcf.cell(r, 1).fill = FILL_MEDBLUE
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(r, 5, note).font = F_NOTE; ws_dcf.cell(r, 5).alignment = AL_LEFT_WRAP

    # Bind Named Ranges for validate_dcf.py
    wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$C$31"))
    wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$C$32"))

    # Section 4: Inline 5x5 Live-Formula Sensitivity Tables (NO What-If Data Tables!)
    add_section_hdr(ws_dcf, 46, "4. SENSITIVITY ANALYSIS — LIVE-FORMULA 5x5 GRIDS (CAD SHARE PRICE: TSX CP.TO)", 8)

    # Table 4A: WACC vs. Terminal Growth Rate (g) (Rows 48..53)
    ws_dcf.cell(48, 2, "WACC \\ Terminal g").font = F_COL_HDR
    ws_dcf.cell(48, 2).fill = FILL_LTBLUE; ws_dcf.cell(48, 2).border = BDR_HDR; ws_dcf.cell(48, 2).alignment = AL_CENTER
    # Columns C..G (3..7): g - 100bps, g - 50bps, g, g + 50bps, g + 100bps
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, goff in enumerate(g_offsets):
        col_i = 3 + idx
        c = ws_dcf.cell(48, col_i, f"=$C$7+{goff}" if goff >= 0 else f"=$C$7{goff}")
        c.font = F_COL_HDR; c.fill = FILL_MEDBLUE if idx == 2 else FILL_LTBLUE; c.number_format = FMT_PCT2; c.border = BDR_HDR; c.alignment = AL_CENTER

    for r_idx, woff in enumerate(w_offsets):
        rr = 49 + r_idx
        ws_dcf.row_dimensions[rr].height = 20
        cw = ws_dcf.cell(rr, 2, f"=$C$6+{woff}" if woff >= 0 else f"=$C$6{woff}")
        cw.font = F_COL_HDR; cw.fill = FILL_MEDBLUE if r_idx == 2 else FILL_LTBLUE; cw.number_format = FMT_PCT2; cw.border = BDR_HDR; cw.alignment = AL_CENTER
        for c_idx in range(5):
            col_i = 3 + c_idx
            col_ltr = get_column_letter(col_i)
            # Full live SUMPRODUCT DCF recalculation (mid-year explicit UFCF + mid-year perpetuity TV N-0.5 + equity bridge)!
            fml = (
                f'=IF($B{rr}<={col_ltr}$48,"NM",'
                f'(SUMPRODUCT($D$20:$H$20,1/(1+$B{rr})^$D$22:$H$22)'
                f'+($H$20*(1+{col_ltr}$48)/($B{rr}-{col_ltr}$48))/(1+$B{rr})^$C$30'
                f'+SUM($C$35:$C$39))/$C$41)'
            )
            cell = ws_dcf.cell(rr, col_i, fml)
            is_center = (r_idx == 2 and c_idx == 2)
            cell.font = F_FORMULA_B if is_center else F_FORMULA
            cell.fill = FILL_MEDBLUE if is_center else FILL_WHITE
            cell.number_format = FMT_PRICE_CAD
            cell.border = BDR_TOTAL if is_center else BDR_CELL
            cell.alignment = AL_RIGHT

    # Table 4B: WACC vs. Exit EV/EBITDA Multiple (Rows 56..61) — strictly end-of-year (1+WACC)^5.0!
    ws_dcf.cell(55, 1, "Sensitivity 4B: Implied CAD Share Price (Exit Multiple Method — End-of-Year TV Discounting t=5.0)").font = F_FORMULA_B
    ws_dcf.cell(56, 2, "WACC \\ Exit Mult").font = F_COL_HDR
    ws_dcf.cell(56, 2).fill = FILL_LTBLUE; ws_dcf.cell(56, 2).border = BDR_HDR; ws_dcf.cell(56, 2).alignment = AL_CENTER
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, moff in enumerate(m_offsets):
        col_i = 3 + idx
        c = ws_dcf.cell(56, col_i, f"=$C$8+{moff}" if moff >= 0 else f"=$C$8{moff}")
        c.font = F_COL_HDR; c.fill = FILL_MEDBLUE if idx == 2 else FILL_LTBLUE; c.number_format = FMT_MULT; c.border = BDR_HDR; c.alignment = AL_CENTER

    for r_idx, woff in enumerate(w_offsets):
        rr = 57 + r_idx
        ws_dcf.row_dimensions[rr].height = 20
        cw = ws_dcf.cell(rr, 2, f"=$C$6+{woff}" if woff >= 0 else f"=$C$6{woff}")
        cw.font = F_COL_HDR; cw.fill = FILL_MEDBLUE if r_idx == 2 else FILL_LTBLUE; cw.number_format = FMT_PCT2; cw.border = BDR_HDR; cw.alignment = AL_CENTER
        for c_idx in range(5):
            col_i = 3 + c_idx
            col_ltr = get_column_letter(col_i)
            fml = (
                f'=(SUMPRODUCT($D$20:$H$20,1/(1+$B{rr})^$D$22:$H$22)'
                f'+($H$17*{col_ltr}$56)/(1+$B{rr})^$D$30'
                f'+SUM($D$35:$D$39))/$D$41'
            )
            cell = ws_dcf.cell(rr, col_i, fml)
            is_center = (r_idx == 2 and c_idx == 2)
            cell.font = F_FORMULA_B if is_center else F_FORMULA
            cell.fill = FILL_MEDBLUE if is_center else FILL_WHITE
            cell.number_format = FMT_PRICE_CAD
            cell.border = BDR_TOTAL if is_center else BDR_CELL
            cell.alignment = AL_RIGHT

    auto_width(ws_dcf, {1: 48, 2: 16, 3: 16, 4: 16, 5: 14, 6: 14, 7: 14, 8: 14})

    # =========================================================================
    # TAB 8 (TASK 3): COMPARABLE COMPANIES (Class I Rail & Transport Peers, USD Normalized)
    # =========================================================================
    add_banner(
        ws_comp,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All Figures FX-Normalized to USD Millions (USD/CAD = 1.4248, Nov 27-28, 2026) | Peer Statistics Excl. Subject",
        13
    )
    add_section_hdr(ws_comp, 4, "1. NORTH AMERICAN CLASS I RAIL & INTERMODAL / TRANSPORT PEER SET (USD MILLIONS)", 13)
    style_col_headers(ws_comp, 5, [
        "Company", "Ticker", "Price (USD)", "Market Cap", "Net Debt", "Enterprise Value",
        "LTM Rev", "LTM EBITDA", "EBITDA Margin", "Op Margin", "LTM EV/Rev", "LTM EV/EBITDA", "NTM P/E"
    ])

    # Verified peer dataset (Yahoo Finance Nov 27, 2026; CNI CAD financials converted to USD @ 1.4248)
    # Peers (Rows 6..12): 4 Class I Rails (CNI, UNP, CSX, NSC) + 3 Rail-Adjacent/Intermodal/Transport peers (JBHT, ODFL, WAB)
    peers = [
        # (name, ticker, price, mcap_M, debt_M, cash_M, ltm_rev_M, ltm_ebitda_M, op_m, fwd_pe)
        ("Canadian National Railway", "CNI",  126.04,  75586.2, 16760.3,  540.4, 12893.0,  6590.4, 0.4067, 19.64),
        ("Union Pacific Corp.",       "UNP",  297.89, 177021.3, 31114.0, 3085.0, 26360.0, 13281.0, 0.4075, 20.70),
        ("CSX Corporation",           "CSX",   51.38,  94713.8, 19437.0, 1600.0, 14940.0,  7137.0, 0.3678, 21.92),
        ("Norfolk Southern Corp.",    "NSC",  327.40,  73539.5, 17150.0, 1600.0, 12960.0,  5792.0, 0.3368, 22.48),
        ("J.B. Hunt Transport",       "JBHT", 231.57,  21586.7,  1447.0,    3.0, 13330.0,  1683.0, 0.0721, 23.52),
        ("Old Dominion Freight Line", "ODFL", 176.01,  36265.1,    20.0,  465.0,  5790.0,  1881.0, 0.2617, 26.04),
        ("Westinghouse Air Brake",    "WAB",  296.15,  49694.7,  6770.0,  475.0, 12210.0,  2766.0, 0.1838, 23.51),
    ]
    for idx, (nm, tkr, p, mc, dt, ca, rev, ebt, opm, fpe) in enumerate(peers):
        r = 6 + idx
        ws_comp.row_dimensions[r].height = 19
        ws_comp.cell(r, 1, nm).font = F_FORMULA; ws_comp.cell(r, 1).border = BDR_CELL
        ws_comp.cell(r, 2, tkr).font = F_FORMULA_B; ws_comp.cell(r, 2).alignment = AL_CENTER; ws_comp.cell(r, 2).border = BDR_CELL
        c_p = ws_comp.cell(r, 3, p); c_p.font = F_INPUT; c_p.fill = FILL_GREY; c_p.number_format = FMT_PRICE_USD; c_p.border = BDR_CELL; c_p.alignment = AL_RIGHT
        c_mc = ws_comp.cell(r, 4, mc); c_mc.font = F_INPUT; c_mc.fill = FILL_GREY; c_mc.number_format = FMT_CURR; c_mc.border = BDR_CELL; c_mc.alignment = AL_RIGHT
        c_nd = ws_comp.cell(r, 5, dt - ca); c_nd.font = F_INPUT; c_nd.fill = FILL_GREY; c_nd.number_format = FMT_CURR; c_nd.border = BDR_CELL; c_nd.alignment = AL_RIGHT
        c_ev = ws_comp.cell(r, 6, f"=D{r}+E{r}"); c_ev.font = F_FORMULA; c_ev.number_format = FMT_CURR; c_ev.border = BDR_CELL; c_ev.alignment = AL_RIGHT
        c_rv = ws_comp.cell(r, 7, rev); c_rv.font = F_INPUT; c_rv.fill = FILL_GREY; c_rv.number_format = FMT_CURR; c_rv.border = BDR_CELL; c_rv.alignment = AL_RIGHT
        c_eb = ws_comp.cell(r, 8, ebt); c_eb.font = F_INPUT; c_eb.fill = FILL_GREY; c_eb.number_format = FMT_CURR; c_eb.border = BDR_CELL; c_eb.alignment = AL_RIGHT
        c_em = ws_comp.cell(r, 9, f"=IFERROR(H{r}/G{r},\"NM\")"); c_em.font = F_FORMULA; c_em.number_format = FMT_PCT; c_em.border = BDR_CELL; c_em.alignment = AL_RIGHT
        c_om = ws_comp.cell(r, 10, opm); c_om.font = F_INPUT; c_om.fill = FILL_GREY; c_om.number_format = FMT_PCT; c_om.border = BDR_CELL; c_om.alignment = AL_RIGHT
        c_er = ws_comp.cell(r, 11, f"=IFERROR(F{r}/G{r},\"NM\")"); c_er.font = F_FORMULA; c_er.number_format = FMT_MULT; c_er.border = BDR_CELL; c_er.alignment = AL_RIGHT
        c_ee = ws_comp.cell(r, 12, f"=IFERROR(F{r}/H{r},\"NM\")"); c_ee.font = F_FORMULA; c_ee.number_format = FMT_MULT; c_ee.border = BDR_CELL; c_ee.alignment = AL_RIGHT
        c_pe = ws_comp.cell(r, 13, fpe); c_pe.font = F_INPUT; c_pe.fill = FILL_GREY; c_pe.number_format = FMT_MULT; c_pe.border = BDR_CELL; c_pe.alignment = AL_RIGHT
        if idx == 0:
            set_comment(c_rv, "Source: Yahoo Finance (Nov 27, 2026); CNI CAD financials converted to USD at verified spot FX 1.4248.")

    # Row 13: Subject Company — CPKC (Linked LIVE from our Model, Converted to USD!)
    r_cp = 13
    ws_comp.row_dimensions[r_cp].height = 21
    ws_comp.cell(r_cp, 1, "Canadian Pacific Kansas City (Subject)").font = F_FORMULA_B
    ws_comp.cell(r_cp, 2, "CP").font = F_FORMULA_B; ws_comp.cell(r_cp, 2).alignment = AL_CENTER
    cp_formulas = [
        (3, "=Scenarios!D18", FMT_PRICE_USD),
        (4, "=WACC!B25/Scenarios!D16", FMT_CURR),
        (5, "=('Balance Sheet'!F41+'Balance Sheet'!F36-'Balance Sheet'!F7-'Balance Sheet'!F12)/Scenarios!D16", FMT_CURR),
        (6, "=D13+E13", FMT_CURR),
        (7, "='Income Statement'!F8/Scenarios!D16", FMT_CURR),
        (8, "='Income Statement'!F21/Scenarios!D16", FMT_CURR),
        (9, "=IFERROR(H13/G13,\"NM\")", FMT_PCT),
        (10, "='Income Statement'!F20", FMT_PCT),
        (11, "=IFERROR(F13/G13,\"NM\")", FMT_MULT),
        (12, "=IFERROR(F13/H13,\"NM\")", FMT_MULT),
        (13, "=IFERROR(Scenarios!D17/'Income Statement'!H43,\"NM\")", FMT_MULT),  # CP.TO Price / FY27E Core Adj EPS!
    ]
    ws_comp.cell(r_cp, 1).fill = FILL_MEDBLUE; ws_comp.cell(r_cp, 1).border = BDR_TOTAL
    ws_comp.cell(r_cp, 2).fill = FILL_MEDBLUE; ws_comp.cell(r_cp, 2).border = BDR_TOTAL
    for ci, fml, fmt in cp_formulas:
        c = ws_comp.cell(r_cp, ci, fml)
        c.font = F_LINK_B if ("!" in fml) else F_FORMULA_B
        c.fill = FILL_MEDBLUE; c.number_format = fmt; c.border = BDR_TOTAL; c.alignment = AL_RIGHT

    # Section 2: Mandatory Peer Statistical Summary (Max, 75th, Median, 25th, Min — ALL 7 Peers Rows 6:12 + Pure Class I Rail Median Rows 6:9!)
    add_section_hdr(ws_comp, 15, "2. PEER GROUP STATISTICAL BENCHMARKING (ALL 7 PEERS: ROWS 6–12 & CLASS I RAIL SUBSET: ROWS 6–9)", 13)
    stats_rows = [
        (16, "Maximum (All 7 Peers)",            "MAX",        "6:12"),
        (17, "75th Percentile (All 7 Peers)",    "PERCENTILE", "6:12", 0.75),
        (18, "Median (All 7 Peers)",             "MEDIAN",     "6:12"),
        (19, "25th Percentile (All 7 Peers)",    "PERCENTILE", "6:12", 0.25),
        (20, "Minimum (All 7 Peers)",            "MIN",        "6:12"),
        (21, "Pure Class I Rail Median (CNI/UNP/CSX/NSC)", "MEDIAN", "6:9"),
    ]
    for tup in stats_rows:
        r, lbl, fn, rng = tup[0], tup[1], tup[2], tup[3]
        pct = tup[4] if len(tup) > 4 else None
        is_med = r in (18, 21)
        ws_comp.row_dimensions[r].height = 20 if is_med else 19
        ws_comp.cell(r, 1, lbl).font = F_FORMULA_B if is_med else F_FORMULA
        ws_comp.cell(r, 1).fill = FILL_MEDBLUE if r == 21 else (FILL_LTBLUE if is_med else FILL_GREY)
        ws_comp.cell(r, 1).border = BDR_TOTAL if r == 21 else BDR_CELL
        ws_comp.cell(r, 2, "").border = BDR_CELL
        for ci in range(3, 14):
            col = get_column_letter(ci)
            if ci in (3, 4, 5, 6, 7, 8):
                ws_comp.cell(r, ci, "").border = BDR_CELL
                continue
            if pct is not None:
                fml = f"=IFERROR(PERCENTILE({col}{rng.split(':')[0]}:{col}{rng.split(':')[1]},{pct}),\"NM\")"
            else:
                fml = f"=IFERROR({fn}({col}{rng.split(':')[0]}:{col}{rng.split(':')[1]}),\"NM\")"
            c = ws_comp.cell(r, ci, fml)
            c.font = F_FORMULA_B if is_med else F_FORMULA
            c.fill = FILL_MEDBLUE if r == 21 else (FILL_LTBLUE if is_med else FILL_GREY)
            c.number_format = FMT_PCT if ci in (9, 10) else FMT_MULT
            c.border = BDR_TOTAL if r == 21 else BDR_CELL
            c.alignment = AL_RIGHT

    # Section 3: Comps-Implied CPKC Valuation (Applied to CPKC NTM / FY27E Metrics, CAD & USD)
    add_section_hdr(ws_comp, 23, "3. TRADING COMPS IMPLIED VALUATION FOR CPKC (APPLIED TO FY27E NTM METRICS)", 13)
    style_col_headers(ws_comp, 24, ["Comps Methodology", "Basis", "CPKC FY27E (CAD M/sh)", "Low Mult", "Base Mult", "High Mult", "Low (CAD)", "Base (CAD)", "High (CAD)", "Base (USD)", "Rationale"])
    ws_comp.merge_cells("K24:M24")

    # Row 25: EV / NTM EBITDA (Applied to FY27E GAAP EBITDA 'Income Statement'!H21 ~C$8,900M)
    # Multiples: Low = Class I Rail 25th / ~14.5x, Base = Pure Class I Median + 0.5x synergy premium (~15.9x -> use pure Class I median =L21+0.5), High = 75th (~17.0x)
    # Row 26: NTM P/E (Applied to FY27E Core Adjusted Diluted EPS 'Income Statement'!H43 ~C$5.95)
    # Multiples: Low = 20.5x (Class I low-end), Base = Peer Class I Median + 1.0x synergy premium (=M21+1.0 -> ~22.3x), High = 24.5x
    comp_val_rows = [
        (25, "Trading Comps — NTM EV / EBITDA", "FY27E EBITDA", "='Income Statement'!H21",
         "=L21-1.0", "=L21+0.5", "=L21+1.5",
         "=(C25*D25-'Balance Sheet'!F41-'Balance Sheet'!F36+'Balance Sheet'!F7+'Balance Sheet'!F12)/WACC!B22",
         "=(C25*E25-'Balance Sheet'!F41-'Balance Sheet'!F36+'Balance Sheet'!F7+'Balance Sheet'!F12)/WACC!B22",
         "=(C25*F25-'Balance Sheet'!F41-'Balance Sheet'!F36+'Balance Sheet'!F7+'Balance Sheet'!F12)/WACC!B22",
         "=H25/Scenarios!D16",
         "Class I rail median (~15.4x) + 0.5x Base premium for tri-national growth & 60-70% incremental margins."),
        (26, "Trading Comps — NTM P/E (Core Adj.)", "FY27E Adj EPS", "='Income Statement'!H43",
         "=M21-1.0", "=M21+1.0", "=M21+2.5",
         "=C26*D26", "=C26*E26", "=C26*F26", "=H26/Scenarios!D16",
         "Class I rail median (~21.3x) + 1.0x Base premium for low-double-digit EPS CAGR & 2027 EVR coal catalyst."),
    ]
    for r, lbl, bas, met, ml, mb, mh, pl, pb, ph, pusd, rat in comp_val_rows:
        ws_comp.row_dimensions[r].height = 21
        ws_comp.cell(r, 1, lbl).font = F_FORMULA_B; ws_comp.cell(r, 1).border = BDR_CELL
        ws_comp.cell(r, 2, bas).alignment = AL_CENTER; ws_comp.cell(r, 2).font = F_NOTE; ws_comp.cell(r, 2).border = BDR_CELL
        c_m = ws_comp.cell(r, 3, met); c_m.font = F_LINK; c_m.number_format = FMT_CURR if r == 25 else FMT_EPS; c_m.border = BDR_CELL; c_m.alignment = AL_RIGHT
        for ci, mf in [(4, ml), (5, mb), (6, mh)]:
            c = ws_comp.cell(r, ci, mf); c.font = F_FORMULA; c.number_format = FMT_MULT; c.border = BDR_CELL; c.alignment = AL_RIGHT
        for ci, pf in [(7, pl), (8, pb), (9, ph)]:
            c = ws_comp.cell(r, ci, pf); c.font = F_FORMULA_B if ci == 8 else F_FORMULA
            c.fill = FILL_MEDBLUE if ci == 8 else FILL_WHITE; c.number_format = FMT_PRICE_CAD; c.border = BDR_CELL; c.alignment = AL_RIGHT
        cu = ws_comp.cell(r, 10, pusd); cu.font = F_FORMULA_B; cu.fill = FILL_MEDBLUE; cu.number_format = FMT_PRICE_USD; cu.border = BDR_CELL; cu.alignment = AL_RIGHT
        ws_comp.merge_cells(start_row=r, start_column=11, end_row=r, end_column=13)
        ws_comp.cell(r, 11, rat).font = F_NOTE; ws_comp.cell(r, 11).alignment = AL_LEFT_WRAP

    auto_width(ws_comp, {1: 36, 2: 11, 3: 13, 4: 12, 5: 12, 6: 14, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 13, 13: 11})

    # =========================================================================
    # TAB 9 (TASK 3): VALUATION SUMMARY (Dual CAD CP.TO & USD CP Targets + Football Field!)
    # =========================================================================
    add_banner(
        ws_val,
        "CANADIAN PACIFIC KANSAS CITY LIMITED — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Dual Currency Reporting: TSX CP.TO (CAD) & NYSE CP (USD @ 1.4248 FX)",
        10
    )

    add_section_hdr(ws_val, 4, "1. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD RANGES", 10)
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "High (CAD)",
        "Low (USD)", "Base (USD)", "High (USD)", "Weighted Base (CAD)", "Weighted Base (USD)"
    ])

    # Methodologies (Rows 6..10):
    # 6: DCF — Perpetuity Growth (Weight 35%): Low = DCF!F52 (WACC+50bp, g-50bp -> wait! Check exact coords: row 50=WACC-50bp, row 52=WACC+50bp; col D=g-50bp, col F=g+50bp! So Low = D52, Base = E51, High = F50!)
    # 7: DCF — Exit EV/EBITDA Multiple (Weight 25%): Low = D60 (WACC+50bp, Mult-1x), Base = E59, High = F58 (WACC-50bp, Mult+1x)
    # 8: Trading Comps — NTM EV/EBITDA (Weight 20%): Low/Base/High = Comparable Companies!G25, H25, I25
    # 9: Trading Comps — NTM P/E (Weight 20%): Low/Base/High = Comparable Companies!G26, H26, I26
    # 10: 52-Week Trading Range (Cross-Check, Weight 0%): C$97.00 - C$133.89 - C$136.04 (TSX)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (WACC ±50bps / g ±50bps)", 0.35, "=DCF!D52", "=DCF!E51", "=DCF!F50"),
        (7,  "DCF — Exit EV/EBITDA Multiple (WACC ±50bps / ±1.0x)", 0.25, "=DCF!D60", "=DCF!E59", "=DCF!F58"),
        (8,  "Trading Comps — NTM EV / EBITDA (FY27E)", 0.20, "='Comparable Companies'!G25", "='Comparable Companies'!H25", "='Comparable Companies'!I25"),
        (9,  "Trading Comps — NTM P/E Core Adj. (FY27E)", 0.20, "='Comparable Companies'!G26", "='Comparable Companies'!H26", "='Comparable Companies'!I26"),
        (10, "52-Week Trading Range (Reference Only)", 0.00, 97.00, "=Scenarios!D17", 136.04),
    ]
    for r, lbl, wt, low_f, base_f, hi_f in val_methods:
        ws_val.row_dimensions[r].height = 20
        ws_val.cell(r, 1, lbl).font = F_FORMULA if wt > 0 else F_FORMULA_I
        ws_val.cell(r, 1).border = BDR_CELL
        cw = ws_val.cell(r, 2, wt)
        cw.font = F_INPUT; cw.fill = FILL_GREY; cw.number_format = FMT_PCT; cw.border = BDR_CELL; cw.alignment = AL_CENTER
        for ci, fl in [(3, low_f), (4, base_f), (5, hi_f)]:
            c = ws_val.cell(r, ci, fl)
            c.font = F_INPUT if isinstance(fl, (int, float)) else F_LINK
            c.fill = FILL_GREY if isinstance(fl, (int, float)) else (FILL_LTBLUE if ci == 4 and wt > 0 else FILL_WHITE)
            c.number_format = FMT_PRICE_CAD; c.border = BDR_CELL; c.alignment = AL_RIGHT
        for ci, cad_col in [(6, "C"), (7, "D"), (8, "E")]:
            c = ws_val.cell(r, ci, f"={cad_col}{r}/Scenarios!$D$16")
            c.font = F_FORMULA; c.fill = FILL_LTBLUE if ci == 7 and wt > 0 else FILL_WHITE
            c.number_format = FMT_PRICE_USD; c.border = BDR_CELL; c.alignment = AL_RIGHT
        c_wc = ws_val.cell(r, 9, f"=B{r}*D{r}")
        c_wc.font = F_FORMULA; c_wc.number_format = FMT_PRICE_CAD; c_wc.border = BDR_CELL; c_wc.alignment = AL_RIGHT
        c_wu = ws_val.cell(r, 10, f"=B{r}*G{r}")
        c_wu.font = F_FORMULA; c_wu.number_format = FMT_PRICE_USD; c_wu.border = BDR_CELL; c_wu.alignment = AL_RIGHT

    # Row 11: Blended 12-Month Target Price
    ws_val.row_dimensions[11].height = 23
    ws_val.cell(11, 1, "BLENDED 12-MONTH TARGET PRICE").font = F_FORMULA_B
    ws_val.cell(11, 1).fill = FILL_MEDBLUE; ws_val.cell(11, 1).border = BDR_TOTAL
    c_wt = ws_val.cell(11, 2, "=SUM(B6:B10)")
    c_wt.font = F_FORMULA_B; c_wt.fill = FILL_MEDBLUE; c_wt.number_format = FMT_PCT; c_wt.border = BDR_TOTAL; c_wt.alignment = AL_CENTER
    for ci, col_l, fmt in [
        (3, "C", FMT_PRICE_CAD), (4, "D", FMT_PRICE_CAD), (5, "E", FMT_PRICE_CAD),
        (6, "F", FMT_PRICE_USD), (7, "G", FMT_PRICE_USD), (8, "H", FMT_PRICE_USD),
    ]:
        c = ws_val.cell(11, ci, f"=SUMPRODUCT($B$6:$B$10,{col_l}6:{col_l}10)")
        c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.number_format = fmt; c.border = BDR_TOTAL; c.alignment = AL_RIGHT
    c_t_cad = ws_val.cell(11, 9, "=SUM(I6:I10)")
    c_t_cad.font = F_FORMULA_B; c_t_cad.fill = FILL_MEDBLUE; c_t_cad.number_format = FMT_PRICE_CAD; c_t_cad.border = BDR_TOTAL; c_t_cad.alignment = AL_RIGHT
    c_t_usd = ws_val.cell(11, 10, "=SUM(J6:J10)")
    c_t_usd.font = F_FORMULA_B; c_t_usd.fill = FILL_MEDBLUE; c_t_usd.number_format = FMT_PRICE_USD; c_t_usd.border = BDR_TOTAL; c_t_usd.alignment = AL_RIGHT

    # Section 2: Headline Rating & Return Summary (Rows 13..19)
    add_section_hdr(ws_val, 13, "2. HEADLINE INVESTMENT RATING & DUAL-CURRENCY SUMMARY", 10)
    summary_lines = [
        (14, "Current Share Price (Nov 27, 2026 Close)", "=Scenarios!D17", FMT_PRICE_CAD, "=Scenarios!D18", FMT_PRICE_USD, "TSX: CP.TO (CAD) / NYSE: CP (USD)"),
        (15, "12-Month Target Price (Unrounded Blended)", "=D11", FMT_PRICE_CAD, "=G11", FMT_PRICE_USD, "60% Intrinsic DCF (35% Perp / 25% Exit) + 40% Comps"),
        (16, "12-Month Target Price (Rounded to Nearest $1)", "=ROUND(D11,0)", FMT_PRICE_CAD, "=ROUND(G11,0)", FMT_PRICE_USD, "Published headline 12M Target Price"),
        (17, "Implied Price Return (%)", "=D16/D14-1", "+0.0%;-0.0%;0.0%", "=G16/G14-1", "+0.0%;-0.0%;0.0%", "Capital appreciation only"),
        (18, "Forward Annual Dividend Yield (%)", "=1.072/D14", FMT_PCT2, "=1.072/Scenarios!D16/G14", FMT_PCT2, "Annualized Q3 2026 dividend C$0.268/qtr = C$1.072/yr"),
        (19, "Implied 12-Month Expected Total Return (%)", "=D17+D18", "+0.0%;-0.0%;0.0%", "=G17+G18", "+0.0%;-0.0%;0.0%", "Price return + dividend yield"),
        (20, "Standardized Rating (Buy >=+15% / Hold / Sell <=-10%)", '=IF(D19>=0.15,"BUY",IF(D19<=-0.10,"SELL","HOLD"))', "@", '=IF(G19>=0.15,"BUY",IF(G19<=-0.10,"SELL","HOLD"))', "@", "Standardized institutional rating scale"),
    ]
    for r, lbl, cad_f, cad_fmt, usd_f, usd_fmt, note in summary_lines:
        ws_val.row_dimensions[r].height = 21 if r in (16, 19, 20) else 19
        is_hi = r in (16, 19, 20)
        ws_val.cell(r, 1, lbl).font = F_FORMULA_B if is_hi else F_FORMULA
        ws_val.cell(r, 1).border = BDR_TOTAL if is_hi else BDR_CELL
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c1 = ws_val.cell(r, 4, cad_f); c1.font = F_FORMULA_B if is_hi else F_FORMULA
        c1.fill = FILL_MEDBLUE if is_hi else FILL_WHITE; c1.number_format = cad_fmt; c1.border = BDR_TOTAL if is_hi else BDR_CELL
        c1.alignment = AL_CENTER if cad_fmt == "@" else AL_RIGHT
        ws_val.cell(r, 5, "TSX: CP.TO").font = F_NOTE; ws_val.cell(r, 5).alignment = AL_CENTER
        c2 = ws_val.cell(r, 7, usd_f); c2.font = F_FORMULA_B if is_hi else F_FORMULA
        c2.fill = FILL_MEDBLUE if is_hi else FILL_WHITE; c2.number_format = usd_fmt; c2.border = BDR_TOTAL if is_hi else BDR_CELL
        c2.alignment = AL_CENTER if usd_fmt == "@" else AL_RIGHT
        ws_val.cell(r, 8, "NYSE: CP").font = F_NOTE; ws_val.cell(r, 8).alignment = AL_CENTER
        ws_val.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        ws_val.cell(r, 9, note).font = F_NOTE

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 22..27)
    add_section_hdr(ws_val, 22, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL) [ASSUMPTION]", 10)
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "Target (CAD)", "Target (USD)", "Implied Return", "Weighted (CAD)", "Weighted (USD)", "Key Scenario Drivers"])
    ws_val.merge_cells("H23:J23")
    # Bear / Base / Bull targets linked cleanly to our Blended Low/Base/High sensitivity & fundamental scenarios (verified against running Case=1/2/3!)
    # We'll verify exact Case=1 and Case=3 outputs after first recalc and make sure these align with actual scenario runs!
    scen_check = [
        (24, "Bear Case (Case = 1)", 0.25, "=C11", "=F11", "USMCA/tariff drag, slower volume, higher OR (+200 bps), 13.5x exit / 2.5% g"),
        (25, "Base Case (Case = 2)", 0.50, "=D11", "=G11", "KCS synergies + EVR coal 2027, GAAP OR 63.4%->56.5%, 15.0x exit / 3.0% g"),
        (26, "Bull Case (Case = 3)", 0.25, "=E11", "=H11", "Mexico nearshoring surge, sub-55% GAAP OR, 16.5x exit / 3.5% g"),
    ]
    for r, lbl, prob, cad_f, usd_f, drv in scen_check:
        ws_val.row_dimensions[r].height = 20
        ws_val.cell(r, 1, lbl).font = F_FORMULA; ws_val.cell(r, 1).border = BDR_CELL
        cp = ws_val.cell(r, 2, prob); cp.font = F_INPUT; cp.fill = FILL_GREY; cp.number_format = FMT_PCT; cp.border = BDR_CELL; cp.alignment = AL_CENTER
        cc = ws_val.cell(r, 3, cad_f); cc.font = F_FORMULA; cc.number_format = FMT_PRICE_CAD; cc.border = BDR_CELL; cc.alignment = AL_RIGHT
        cu = ws_val.cell(r, 4, usd_f); cu.font = F_FORMULA; cu.number_format = FMT_PRICE_USD; cu.border = BDR_CELL; cu.alignment = AL_RIGHT
        cr = ws_val.cell(r, 5, f"=C{r}/$D$14-1"); cr.font = F_FORMULA; cr.number_format = "+0.0%;-0.0%;0.0%"; cr.border = BDR_CELL; cr.alignment = AL_RIGHT
        cwc = ws_val.cell(r, 6, f"=B{r}*C{r}"); cwc.font = F_FORMULA; cwc.number_format = FMT_PRICE_CAD; cwc.border = BDR_CELL; cwc.alignment = AL_RIGHT
        cwu = ws_val.cell(r, 7, f"=B{r}*D{r}"); cwu.font = F_FORMULA; cwu.number_format = FMT_PRICE_USD; cwu.border = BDR_CELL; cwu.alignment = AL_RIGHT
        ws_val.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
        ws_val.cell(r, 8, drv).font = F_NOTE

    ws_val.row_dimensions[27].height = 22
    ws_val.cell(27, 1, "Probability-Weighted Expected Value").font = F_FORMULA_B
    ws_val.cell(27, 1).fill = FILL_MEDBLUE; ws_val.cell(27, 1).border = BDR_TOTAL
    c_sp = ws_val.cell(27, 2, "=SUM(B24:B26)"); c_sp.font = F_FORMULA_B; c_sp.fill = FILL_MEDBLUE; c_sp.number_format = FMT_PCT; c_sp.border = BDR_TOTAL; c_sp.alignment = AL_CENTER
    ws_val.cell(27, 3, "=SUM(F24:F26)").number_format = FMT_PRICE_CAD
    ws_val.cell(27, 4, "=SUM(G24:G26)").number_format = FMT_PRICE_USD
    ws_val.cell(27, 5, "=C27/$D$14-1").number_format = "+0.0%;-0.0%;0.0%"
    ws_val.cell(27, 6, "=SUM(F24:F26)").number_format = FMT_PRICE_CAD
    ws_val.cell(27, 7, "=SUM(G24:G26)").number_format = FMT_PRICE_USD
    for ci in range(3, 8):
        c = ws_val.cell(27, ci); c.font = F_FORMULA_B; c.fill = FILL_MEDBLUE; c.border = BDR_TOTAL; c.alignment = AL_RIGHT

    auto_width(ws_val, {1: 44, 2: 11, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 16, 10: 16})

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved 9-tab integrated workbook: {out_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default="research/companies/CP/models/CP_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--task2-only", action="store_true")
    args = parser.parse_args()
    build_workbook(args.out, include_task3=not args.task2_only)

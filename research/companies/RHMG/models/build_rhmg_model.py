#!/usr/bin/env python3
"""
Programmatic Institutional Financial & Valuation Model Generator for:
Rheinmetall AG (XETRA: RHM.DE | Workspace Ticker: RHMG | Non-SEC German Issuer)

Reporting Basis: IFRS in EUR Millions (except per-share € and shares in Millions)
Report Date: 2026-11-30 | Market Close: 2026-11-27 (€791.10)
Valuation Methodology:
  - 50% DCF Perpetuity Growth (EOY Discounting t = 1..5, TV at t = 5.0)
  - 25% DCF Exit Multiple (EOY Discounting t = 5.0)
  - 25% Trading Comparables (12 European & U.S. Defense Primes)
  - EUR Nominal Gross-Capitalization WACC (E + D + P)
  - Stock-Based Compensation strictly expensed in IFRS EBIT and UFCF
  - Single workbook-wide Case selector (Scenarios!B4, 1=Bear, 2=Base, 3=Bull)
  - Zero What-If Data Tables (live SUMPRODUCT 5x5 sensitivity grids)

Canonical 9 Tabs:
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
from __future__ import annotations

from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO = Path("/home/antigravity/edipal/equity-research")
OUT_PATH = REPO / "research/companies/RHMG/models/RHMG_Financial_Model_2026-11-30.xlsx"
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SUBHDR = PatternFill("solid", fgColor="E9EDF4")

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
FONT_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_NAME, size=10, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LABEL_ITAL = Font(name=FONT_NAME, size=10, italic=True, color="333333")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=THIN_SIDE, bottom=DOUBLE_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_EUR_M = '#,##0;(#,##0);"-"'
FMT_EUR_M1 = '#,##0.0;(#,##0.0);"-"'
FMT_EUR_SH = '€#,##0.00;(€#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_SHARES = "#,##0.00"
FMT_DEC2 = "0.00"
FMT_DAYS = '#,##0.0'

AUTHOR = "Equity Research Model"


def add_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str) -> None:
    s = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{s}!{cell_ref}")
    wb.defined_names.add(dn)


def style_title(ws, title: str, subtitle: str, max_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHDR
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def style_banner(ws, row: int, text: str, max_col: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = FONT_COLHDR
        c.fill = FILL_HEADER
        c.border = BORDER_HDR
        c.alignment = Alignment(
            horizontal="left" if idx == 1 else "center",
            vertical="center",
            wrap_text=True,
        )


def put(
    ws,
    row: int,
    col: int,
    val,
    kind: str = "formula",
    num_fmt: str | None = None,
    bold: bool = False,
    italic: bool = False,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: str | None = None,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill or FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            c.fill = fill
    elif kind == "label":
        if bold:
            c.font = FONT_LABEL_BOLD
        elif italic:
            c.font = FONT_LABEL_ITAL
        else:
            c.font = FONT_LABEL
        if fill:
            c.fill = fill
    else:  # formula
        if bold:
            c.font = FONT_FORMULA_BOLD
        elif italic:
            c.font = FONT_FORMULA_ITAL
        else:
            c.font = FONT_FORMULA
        if fill:
            c.fill = fill

    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    elif kind != "label":
        c.border = BORDER_DATA
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    else:
        c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center")
    if comment:
        c.comment = Comment(comment, AUTHOR)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def freeze_and_view(ws, cell: str = "B5") -> None:
    ws.freeze_panes = cell
    ws.views.sheetView[0].showGridLines = True


# ---------------------------------------------------------------------------
# Column Constants for 3-Statement Tabs (10 period cols: B..K)
#   B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 26A,
#   G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
# ---------------------------------------------------------------------------
PERIOD_HEADERS = [
    "Line Item (€ Millions, IFRS)",
    "FY2022A*",
    "FY2023A*",
    "FY2024A",
    "FY2025A",
    "LTM Q3 26A",
    "FY2026E",
    "FY2027E",
    "FY2028E",
    "FY2029E",
    "FY2030E",
]
BS_HEADERS = [
    "Line Item (€ Millions, IFRS)",
    "FY2022A*",
    "FY2023A*",
    "FY2024A",
    "FY2025A",
    "Q3 2026A",
    "FY2026E",
    "FY2027E",
    "FY2028E",
    "FY2029E",
    "FY2030E",
]
FCST_COLS = [7, 8, 9, 10, 11]  # G..K (FY2026E..FY2030E)
FCST_LETTERS = ["G", "H", "I", "J", "K"]


def build_model() -> None:
    wb = Workbook()

    # Create all 9 canonical tabs in institutional order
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
    # TAB 5: SCENARIOS (Built FIRST in Python so row coordinates are locked!)
    # Single workbook-wide Case selector at Scenarios!B4 (Named 'Case')
    # =========================================================================
    style_title(
        ws_scen,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull)",
        10,
    )
    freeze_and_view(ws_scen, "B6")

    put(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="label", bold=True)
    put(
        ws_scen,
        4,
        2,
        2,
        kind="input",
        num_fmt="0",
        bold=True,
        fill=FILL_TOTAL,
        align="center",
        comment="[ASSUMPTION] Workbook-wide scenario selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.",
    )
    put(
        ws_scen,
        4,
        3,
        '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        kind="formula",
        bold=True,
        fill=FILL_TOTAL,
        align="center",
    )
    put(ws_scen, 4, 4, "All forward operating & valuation tabs reference Case dynamically.", kind="label", italic=True)
    add_defined_name(wb, "Case", "Scenarios", "$B$4")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("B4")

    # Scenario Driver Layout:
    # Active Case Block: Rows 7..25 (Cols B..F = FY2026E..FY2030E)
    # Bear Case Block:   Rows 28..46 (Cols B..F = FY2026E..FY2030E)
    # Base Case Block:   Rows 49..67 (Cols B..F = FY2026E..FY2030E)
    # Bull Case Block:   Rows 70..88 (Cols B..F = FY2026E..FY2030E)
    # Terminal Valuation Parameters: Rows 91..96
    DRIVER_SPECS = [
        # (offset, label, fmt, bear_vals, base_vals, bull_vals, comment)
        (0, "Vehicle Systems Revenue Growth %", FMT_PCT,
         [0.140, 0.140, 0.140, 0.110, 0.080],
         [0.172, 0.250, 0.260, 0.200, 0.160],
         [0.190, 0.300, 0.320, 0.250, 0.200],
         "[ASSUMPTION] Base: FY26E €5.85B (CMD €5.8-5.9B); ramps on Arminius Boxer, Puma Batch 2, Romania 298 Lynx, LRMV Italy."),
        (1, "Weapon & Ammunition Revenue Growth %", FMT_PCT,
         [0.200, 0.180, 0.120, 0.060, 0.030],
         [0.260, 0.280, 0.240, 0.180, 0.140],
         [0.280, 0.340, 0.280, 0.220, 0.180],
         "[ASSUMPTION] Base: FY26E €4.45B (CMD €4.4-4.5B); scales 155mm toward 1.1-1.5M rounds across Unterlüß/Expal/Lithuania."),
        (2, "Digital Systems Revenue Growth %", FMT_PCT,
         [0.180, 0.200, 0.160, 0.120, 0.080],
         [0.250, 0.320, 0.280, 0.220, 0.180],
         [0.280, 0.380, 0.340, 0.280, 0.220],
         "[ASSUMPTION] Base: FY26E €2.25B (CMD €2.2-2.3B); driven by TaWAN, D-LBO, FV-014 loitering munitions, SPOCK1 SAR, Weeze F-35."),
        (3, "Air Defence Revenue Growth %", FMT_PCT,
         [0.350, 0.250, 0.200, 0.140, 0.100],
         [0.491, 0.380, 0.320, 0.260, 0.200],
         [0.550, 0.450, 0.380, 0.300, 0.240],
         "[ASSUMPTION] Base: FY26E €1.05B (CMD €1.0-1.1B); Skyranger 30/35 C-UAS & Skynex European adoption."),
        (4, "Naval Systems Revenue (€M — Direct Build)", FMT_EUR_M,
         [1050.0, 1450.0, 1700.0, 1950.0, 2150.0],
         [1150.0, 1750.0, 2250.0, 2750.0, 3200.0],
         [1200.0, 2000.0, 2750.0, 3400.0, 4000.0],
         "[ASSUMPTION] NVL closed 2026-03-01 (10M in FY26E ~€1.15B); excludes cancelled F126 frigate per Nov 27 CMD; includes Romania SAFE."),
        (5, "Intersegment Eliminations (% of Gross Segment Sales)", FMT_PCT,
         [-0.105, -0.105, -0.105, -0.105, -0.105],
         [-0.105, -0.102, -0.100, -0.098, -0.096],
         [-0.105, -0.100, -0.098, -0.095, -0.092],
         "[ASSUMPTION] Reflects internal turret/gun/sensor transfers (~€1.55B in FY26E per CMD 2026 -€1.5B guide)."),
        (6, "Gross Margin % (IFRS Total Output Basis)", FMT_PCT,
         [0.505, 0.495, 0.485, 0.475, 0.468],
         [0.518, 0.515, 0.512, 0.508, 0.505],
         [0.524, 0.526, 0.528, 0.526, 0.524],
         "[ASSUMPTION] FY25A 52.4%; Base reflects modest mix dilution from Naval Systems (~10.5% margin) & 155mm pricing normalization."),
        (7, "R&D Expense (% of Revenue, Net Self-Funded)", FMT_PCT,
         [0.048, 0.048, 0.047, 0.046, 0.045],
         [0.046, 0.045, 0.044, 0.043, 0.042],
         [0.045, 0.044, 0.043, 0.042, 0.040],
         "[ASSUMPTION] Self-funded R&D across Lynx, Panther, Skyranger, autonomous systems & digitization."),
        (8, "SG&A & Other Operating Expenses (% of Revenue, incl. SBC)", FMT_PCT,
         [0.285, 0.282, 0.278, 0.273, 0.268],
         [0.287, 0.280, 0.274, 0.271, 0.271],
         [0.286, 0.277, 0.271, 0.268, 0.266],
         "[ASSUMPTION] Operating leverage across personnel & overhead; Stock-Based Compensation (LTI) strictly expensed inside personnel."),
        (9, "PPA Amortization & Special Items (% of Revenue)", FMT_PCT,
         [0.016, 0.015, 0.013, 0.012, 0.011],
         [0.015, 0.014, 0.012, 0.011, 0.010],
         [0.015, 0.013, 0.011, 0.010, 0.009],
         "[ASSUMPTION] Purchase Price Allocation amortization (Expal, Loc Performance, NVL) declining as % of revenue."),
        (10, "Core D&A Excl. PPA (% of Revenue)", FMT_PCT,
         [0.032, 0.034, 0.035, 0.036, 0.036],
         [0.029, 0.031, 0.033, 0.034, 0.035],
         [0.028, 0.030, 0.032, 0.033, 0.034],
         "[ASSUMPTION] Core depreciation rises as Unterlüß, Weeze, Telford, Albacete & Lithuania CapEx comes online."),
        (11, "Effective Income Tax Rate (%)", FMT_PCT,
         [0.285, 0.285, 0.285, 0.285, 0.285],
         [0.280, 0.280, 0.285, 0.285, 0.285],
         [0.275, 0.275, 0.280, 0.280, 0.280],
         "[ASSUMPTION] German statutory corporate + trade tax rate ~29.8%, blended with lower-tax international subsidiaries."),
        (12, "Capital Expenditures (% of Revenue)", FMT_PCT,
         [0.115, 0.090, 0.075, 0.065, 0.060],
         [0.110, 0.085, 0.070, 0.060, 0.055],
         [0.105, 0.080, 0.065, 0.058, 0.052],
         "[ASSUMPTION] Peak industrial expansion CapEx FY26E (~€1.45B), moderating toward ~5.5% maintenance+growth by FY30E."),
        (13, "Stock-Based Compensation / LTI Equity Reserve (% of Revenue)", FMT_PCT,
         [0.006, 0.006, 0.006, 0.006, 0.006],
         [0.006, 0.006, 0.006, 0.006, 0.006],
         [0.006, 0.006, 0.006, 0.006, 0.006],
         "[ASSUMPTION] Non-cash equity-settled LTI memo (~0.6% of sales); already fully expensed in SG&A/Personnel (NOT added back to UFCF)."),
        (14, "Receivables Days (DSO)", FMT_DAYS,
         [76.0, 75.0, 74.0, 73.0, 72.0],
         [72.0, 70.0, 68.0, 66.0, 65.0],
         [68.0, 66.0, 64.0, 62.0, 60.0],
         "[ASSUMPTION] Trade receivables & contract assets days; improves slightly as milestone billing normalizes."),
        (15, "Inventory Days (DIO, on COGS)", FMT_DAYS,
         [315.0, 295.0, 275.0, 260.0, 250.0],
         [295.0, 265.0, 240.0, 220.0, 205.0],
         [280.0, 245.0, 220.0, 200.0, 185.0],
         "[ASSUMPTION] Elevated FY26E DIO (~€5.2B year-end inventory vs €6.25B Q3 peak) normalizing as delayed vehicle/ammo lots deliver."),
        (16, "Payables Days (DPO, on COGS)", FMT_DAYS,
         [95.0, 95.0, 95.0, 95.0, 95.0],
         [100.0, 102.0, 104.0, 105.0, 105.0],
         [105.0, 108.0, 110.0, 110.0, 110.0],
         "[ASSUMPTION] Trade payables days aligned with historical defense supplier payment terms."),
        (17, "Customer Advance Payments / Contract Liabilities (% of Revenue)", FMT_PCT,
         [0.440, 0.400, 0.360, 0.330, 0.300],
         [0.470, 0.450, 0.420, 0.390, 0.360],
         [0.500, 0.480, 0.460, 0.440, 0.420],
         "[ASSUMPTION] FY25A €5,642M (56.8% of rev); Base models gradual moderation toward 36% of rev as backlog converts into deliveries."),
        (18, "Dividend Payout Ratio (% of Parent Net Income)", FMT_PCT,
         [0.380, 0.380, 0.380, 0.380, 0.380],
         [0.380, 0.380, 0.380, 0.380, 0.400],
         [0.380, 0.380, 0.400, 0.400, 0.420],
         "[ASSUMPTION] Management target payout ratio 35%-45% of adjusted/parent net income (FY25A €11.50/sh, 45.5% payout)."),
    ]

    SCEN_ACT_START = 7
    SCEN_BEAR_START = 28
    SCEN_BASE_START = 49
    SCEN_BULL_START = 70

    def write_scen_block(start_row: int, banner: str, mode: str) -> None:
        style_banner(ws_scen, start_row - 1, banner, 7)
        style_col_headers(ws_scen, start_row, ["Driver / Assumption", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])
        for off, lbl, fmt, bv, basev, bullv, cmt in DRIVER_SPECS:
            r = start_row + 1 + off
            put(ws_scen, r, 1, lbl, kind="label")
            for j in range(5):
                col = 2 + j
                cl = get_column_letter(col)
                if mode == "active":
                    rb = SCEN_BEAR_START + 1 + off
                    rm = SCEN_BASE_START + 1 + off
                    ru = SCEN_BULL_START + 1 + off
                    put(
                        ws_scen, r, col,
                        f"=CHOOSE(INT(Case),{cl}{rb},{cl}{rm},{cl}{ru})",
                        kind="formula",
                        num_fmt=fmt,
                        fill=FILL_WHITE,
                    )
                else:
                    vals = bv if mode == "bear" else (basev if mode == "base" else bullv)
                    put(ws_scen, r, col, vals[j], kind="input", num_fmt=fmt, comment=cmt if j == 0 else None)
            put(ws_scen, r, 7, cmt.replace("[ASSUMPTION] ", ""), kind="label", italic=True)

    write_scen_block(SCEN_ACT_START, "1. ACTIVE CASE DRIVERS (DYNAMICALLY DRIVEN BY CASE SELECTOR)", "active")
    write_scen_block(SCEN_BEAR_START, "2. BEAR CASE ASSUMPTIONS (CASE 1 — CEASEFIRE DE-RATING, EXECUTION SLIPPAGE & MARGIN FADE)", "bear")
    write_scen_block(SCEN_BASE_START, "3. BASE CASE ASSUMPTIONS (CASE 2 — CONSERVATIVE HAIRCUT BELOW NOV 2026 CMD €33-37B TARGET)", "base")
    write_scen_block(SCEN_BULL_START, "4. BULL CASE ASSUMPTIONS (CASE 3 — CMD €35B MIDPOINT EXECUTION & XM30/SAFE ACCELERATION)", "bull")

    # Terminal Valuation Parameters (Rows 91..95)
    style_banner(ws_scen, 91, "5. TERMINAL VALUATION PARAMETERS (LINKED TO DCF TAB)", 7)
    style_col_headers(ws_scen, 92, ["Valuation Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Units", "Rationale"])
    put(ws_scen, 93, 1, "Terminal Growth Rate (g)", kind="label", bold=True)
    put(ws_scen, 93, 2, 0.020, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bear long-term Eurozone nominal growth / peacetime defense floor.")
    put(ws_scen, 93, 3, 0.025, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Base long-term EUR nominal GDP / NATO peacetime sustainment (strictly < 3.26% Bund & < WACC).")
    put(ws_scen, 93, 4, 0.030, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bull secular European defense recapitalization floor (<= 3.5% cap).")
    put(ws_scen, 93, 5, "=CHOOSE(INT(Case),B93,C93,D93)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL)
    put(ws_scen, 93, 6, "%", kind="label", align="center")
    put(ws_scen, 93, 7, "Strictly < EUR WACC & <= 3.26% German 10Y Bund", kind="label", italic=True)

    put(ws_scen, 94, 1, "Terminal Exit EV/EBITDA Multiple (FY2030E)", kind="label", bold=True)
    put(ws_scen, 94, 2, 9.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Bear post-cycle mature industrial/defense exit multiple.")
    put(ws_scen, 94, 3, 11.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Base mature 2030E prime multiple (~32% below current 16.2x LTM peer median).")
    put(ws_scen, 94, 4, 12.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Bull sustained NATO supercycle multiple in 2030E.")
    put(ws_scen, 94, 5, "=CHOOSE(INT(Case),B94,C94,D94)", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)
    put(ws_scen, 94, 6, "x", kind="label", align="center")
    put(ws_scen, 94, 7, "Discounted strictly at EOY t = 5.0; normalized below current 16.2x peer LTM median", kind="label", italic=True)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$93")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$93")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$93")
    add_defined_name(wb, "TerminalGrowth", "Scenarios", "$E$93")

    # Helper to map Scenarios active row by offset (0..18)
    def act_ref(off: int, fcst_idx: int) -> str:
        # fcst_idx 0..4 corresponds to Scenarios cols B..F (2..6)
        col_l = get_column_letter(2 + fcst_idx)
        return f"Scenarios!{col_l}{SCEN_ACT_START + 1 + off}"

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_title(
        ws_rev,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — SEGMENT, GEOGRAPHIC & BACKLOG REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | *FY22-23 Group incl. Civil; FY24-30E IFRS 5 Continuing Defense Ops (ex-Power Systems)",
        11,
    )
    freeze_and_view(ws_rev, "B5")

    style_banner(ws_rev, 4, "A. REVENUE BY OPERATING SEGMENT (5-DIVISION DEFENSE ARCHITECTURE EFFECTIVE JAN 1, 2026)", 11)
    style_col_headers(ws_rev, 5, PERIOD_HEADERS)

    # Historical Segment Revenues (EUR M):
    # FY22A & FY23A: Reported total group (FY22 €6,410M, FY23 €7,176M) incl. Power Systems;
    # FY24A (Restated IFRS 5 Cont. Ops €7,715M): Veh 3,790, W&A 2,783, Digital ~1,246 + AirDef ~480 (= ES 1,726), Naval 0, Civil 0, Elim -584
    # FY25A (Audited IFRS 5 Cont. Ops €9,935M): Veh 4,992, W&A 3,532, Digital 1,800 (CMD) + AirDef 704 (= ES 2,504), Naval 0, Civil 0, Elim -1,093
    # LTM Q3 26A (€12,254M exact yfinance/9M26): Veh 5,654, W&A 4,223, Digital 2,097, AirDef 987, Naval 679 (7M since Mar 1 2026), Elim -1,386
    REV_SEGS = [
        # row, label, hist_vals (FY22, FY23, FY24, FY25, LTM Q3 26), driver_off, is_direct, comment
        (6, "Vehicle Systems", [2270.0, 2609.0, 3790.0, 4992.0, 5654.0], 0, False,
         "Source: AR2024, AR2025 (FY24 €3,790M, FY25 €4,992M), Q3 2026 Release (9M26 €3,898M, +€662M YoY -> LTM €5,654M)."),
        (7, "Weapon and Ammunition", [1474.0, 1756.0, 2783.0, 3532.0, 4223.0], 1, False,
         "Source: AR2024, AR2025 (FY24 €2,783M, FY25 €3,532M), Q3 2026 Release (9M26 €2,705M, +€691M YoY -> LTM €4,223M)."),
        (8, "Digital Systems (ex-Electronic Solutions)", [760.0, 935.0, 1246.0, 1800.0, 2097.0], 2, False,
         "Source: Electronic Solutions split Jan 1, 2026; FY25 €1.8B per CMD 2026 Presentation; 9M26 €1,328M (+€297M YoY -> LTM €2,097M)."),
        (9, "Air Defence (ex-Electronic Solutions)", [301.0, 390.0, 480.0, 704.0, 987.0], 3, False,
         "Source: Electronic Solutions split Jan 1, 2026 (FY25 ES €2,504M - €1,800M Digital = €704M); 9M26 €731M (+€283M YoY -> LTM €987M)."),
        (10, "Naval Systems (NVL — Acq. Mar 1, 2026)", [0.0, 0.0, 0.0, 0.0, 679.0], 4, True,
         "Source: NVL closed March 1, 2026; 7M 2026 sales €679M per Q3 2026 Release (2026-11-05)."),
        (11, "Power Systems (Civil — Discontinued Q4 2025)", [2010.0, 2076.0, 0.0, 0.0, 0.0], None, False,
         "Source: AR2024/AR2025; classified as Discontinued Operations under IFRS 5 from Q4 2025 (FY24 restated to €0M continuing). SPA signed with AEQUITA June 3, 2026."),
    ]

    for row, lbl, hvals, doff, is_direct, cmt in REV_SEGS:
        put(ws_rev, row, 1, lbl, kind="label")
        for idx, v in enumerate(hvals):
            put(ws_rev, row, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M, comment=cmt if idx == 3 else None)
        for j, col in enumerate(FCST_COLS):
            prev_col = 5 if j == 0 else (col - 1)  # FY2026E grows off FY2025A (Col E)!
            prev_l = get_column_letter(prev_col)
            if doff is None:
                put(ws_rev, row, col, 0.0, kind="input", num_fmt=FMT_EUR_M)
            elif is_direct:
                put(ws_rev, row, col, f"={act_ref(doff, j)}", kind="link", num_fmt=FMT_EUR_M)
            else:
                put(ws_rev, row, col, f"={prev_l}{row}*(1+{act_ref(doff, j)})", kind="formula", num_fmt=FMT_EUR_M)

    # Row 12: Gross Segment Revenue Subtotal
    put(ws_rev, 12, 1, "Gross Segment Revenue (Pre-Eliminations)", kind="label", bold=True, fill=FILL_SUBHDR)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_rev, 12, col, f"=SUM({cl}6:{cl}11)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Row 13: Intersegment Eliminations & Holding
    put(ws_rev, 13, 1, "Intersegment Eliminations & Holding", kind="label")
    elim_hist = [-405.0, -590.0, -584.0, -1093.0, -1386.0]
    for idx, v in enumerate(elim_hist):
        put(ws_rev, 13, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
            comment="Source: AR2024/AR2025/Q3 2026 reconciliation of gross segment sales to consolidated revenue." if idx == 3 else None)
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        put(ws_rev, 13, col, f"={cl}12*{act_ref(5, j)}", kind="formula", num_fmt=FMT_EUR_M)

    # Row 14: Total Consolidated Revenue
    put(ws_rev, 14, 1, "Total Consolidated Revenue (IFRS)", kind="label", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_rev, 14, col, f"={cl}12+{cl}13", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 15: Consolidated YoY Growth % (note FY24 vs FY23 reported affected by IFRS 5 restatement; FY26E vs FY25A)
    put(ws_rev, 15, 1, "Consolidated Revenue YoY Growth %", kind="label", italic=True)
    put(ws_rev, 15, 2, "N/A", kind="label", italic=True, align="center")
    for col in [3, 4, 5]:
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        put(ws_rev, 15, col, f"=({cl}14/{pl}14)-1", kind="formula", num_fmt=FMT_PCT, italic=True)
    put(ws_rev, 15, 6, "=(F14/E14)-1", kind="formula", num_fmt=FMT_PCT, italic=True)
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put(ws_rev, 15, col, f"=({cl}14/{pl}14)-1", kind="formula", num_fmt=FMT_PCT, italic=True)

    # Row 16: Memo — Defense Continuing Ops Pro Forma Revenue (per CMD 2026 Presentation)
    put(ws_rev, 16, 1, "Memo: Defense Continuing Ops Revenue (Pro Forma ex-Civil)", kind="label", italic=True)
    put(ws_rev, 16, 2, 4400.0, kind="input", num_fmt=FMT_EUR_M, comment="Source: Rheinmetall CMD 2026 Presentation (2026-11-27), Defense-only continuing ops €4.4B.")
    put(ws_rev, 16, 3, 5100.0, kind="input", num_fmt=FMT_EUR_M, comment="Source: Rheinmetall CMD 2026 Presentation (2026-11-27), Defense-only continuing ops €5.1B.")
    for col in range(4, 12):
        cl = get_column_letter(col)
        put(ws_rev, 16, col, f"={cl}14", kind="formula", num_fmt=FMT_EUR_M, italic=True)

    # Row 17: Memo — Pro Forma Defense Revenue YoY Growth %
    put(ws_rev, 17, 1, "Memo: Pro Forma Defense YoY Growth %", kind="label", italic=True)
    put(ws_rev, 17, 2, "N/A", kind="label", italic=True, align="center")
    for col in [3, 4, 5, 6]:
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        put(ws_rev, 17, col, f"=({cl}16/{pl}16)-1", kind="formula", num_fmt=FMT_PCT, italic=True)
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put(ws_rev, 17, col, f"=({cl}16/{pl}16)-1", kind="formula", num_fmt=FMT_PCT, italic=True)

    # Section B: Segment Mix % of Gross Segment Revenue (Rows 19..25)
    style_banner(ws_rev, 19, "B. SEGMENT REVENUE MIX (% OF GROSS SEGMENT SALES)", 11)
    mix_labels = [
        (20, "Vehicle Systems %", 6),
        (21, "Weapon and Ammunition %", 7),
        (22, "Digital Systems %", 8),
        (23, "Air Defence %", 9),
        (24, "Naval Systems %", 10),
        (25, "Power Systems (Discontinued) %", 11),
    ]
    for r, lbl, src_r in mix_labels:
        put(ws_rev, r, 1, lbl, kind="label")
        for col in range(2, 12):
            cl = get_column_letter(col)
            put(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{cl}$12,0)", kind="formula", num_fmt=FMT_PCT)

    # Section C: Segment Operating Result & Margins (Rows 27..39)
    style_banner(ws_rev, 27, "C. SEGMENT OPERATING RESULT (€M) & OPERATING MARGIN % (PRE-PPA / SPECIAL ITEMS)", 11)
    style_col_headers(ws_rev, 28, PERIOD_HEADERS)
    # Segment margin assumptions (FY26E..FY30E) — Base trajectory calibrated to CMD & Q3 2026 actuals, scaled slightly by Case
    SEG_MGN_DATA = [
        # row_res, row_mgn, label, rev_row, hist_res, base_mgns (FY26..30), bear_adj, bull_adj
        (29, 30, "Vehicle Systems", 6, [255.0, 323.0, 425.0, 583.0, 702.0], [0.122, 0.128, 0.134, 0.138, 0.142], -0.012, 0.010),
        (31, 32, "Weapon and Ammunition", 7, [306.0, 405.0, 790.0, 1037.0, 1231.0], [0.285, 0.275, 0.262, 0.250, 0.242], -0.030, 0.018),
        (33, 34, "Digital Systems", 8, [82.0, 106.0, 145.0, 232.0, 281.0], [0.115, 0.125, 0.135, 0.145, 0.155], -0.015, 0.015),
        (35, 36, "Air Defence", 9, [35.0, 48.0, 72.0, 134.0, 210.0], [0.190, 0.198, 0.205, 0.210, 0.215], -0.015, 0.015),
        (37, 38, "Naval Systems (NVL)", 10, [0.0, 0.0, 0.0, 0.0, 71.0], [0.105, 0.110, 0.115, 0.120, 0.125], -0.015, 0.010),
    ]
    for r_res, r_mgn, lbl, rev_r, h_res, b_mgns, d_bear, d_bull in SEG_MGN_DATA:
        put(ws_rev, r_res, 1, f"{lbl} Operating Result (€M)", kind="label", bold=True)
        put(ws_rev, r_mgn, 1, f"  {lbl} Operating Margin %", kind="label", italic=True)
        for idx, v in enumerate(h_res):
            col = 2 + idx
            cl = get_column_letter(col)
            put(ws_rev, r_res, col, v, kind="input", num_fmt=FMT_EUR_M,
                comment=f"Source: AR2024/AR2025/Q3 2026 Release ({lbl} operating result)." if idx == 3 else None)
            put(ws_rev, r_mgn, col, f"=IFERROR({cl}{r_res}/{cl}{rev_r},0)", kind="formula", num_fmt=FMT_PCT, italic=True)
        for j, col in enumerate(FCST_COLS):
            cl = get_column_letter(col)
            bm = b_mgns[j]
            # Scenario-responsive segment margin using Case selector
            put(ws_rev, r_mgn, col, f"=CHOOSE(INT(Case),{bm + d_bear:.4f},{bm:.4f},{bm + d_bull:.4f})",
                kind="formula", num_fmt=FMT_PCT, italic=True)
            put(ws_rev, r_res, col, f"={cl}{rev_r}*{cl}{r_mgn}", kind="formula", num_fmt=FMT_EUR_M)

    # Row 39: Memo Holding / Power Systems / Reconciliation to Group Operating Result
    put(ws_rev, 39, 1, "Group Operating Result (Linked to Income Statement)", kind="label", bold=True, fill=FILL_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_rev, 39, col, f"='Income Statement'!{cl}16", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section D: Revenue by Geography (Rows 41..49)
    style_banner(ws_rev, 41, "D. REVENUE BY GEOGRAPHY (WITH CONSOLIDATION RECONCILIATION CHECK)", 11)
    style_col_headers(ws_rev, 42, PERIOD_HEADERS)
    # Geographic shares: FY24 Germany 34.2% (AR25: 34%), FY25 Germany 38.0% (AR25), LTM/9M26 Germany 41.3% (Q3 2026)
    GEO_SHARES = [
        # row, label, shares for cols B..K (10 cols)
        (43, "Germany (Domestic)", [0.295, 0.240, 0.342, 0.380, 0.413, 0.415, 0.420, 0.420, 0.415, 0.410]),
        (44, "Rest of Europe (incl. Ukraine, UK, Romania, Italy, Nordics)", [0.435, 0.480, 0.468, 0.460, 0.437, 0.435, 0.430, 0.425, 0.420, 0.415]),
        (45, "Americas (incl. U.S. Loc Performance / XM30)", [0.095, 0.100, 0.080, 0.075, 0.075, 0.078, 0.082, 0.090, 0.100, 0.110]),
        (46, "Asia-Pacific (incl. Australia)", [0.105, 0.110, 0.065, 0.050, 0.045, 0.044, 0.042, 0.040, 0.040, 0.040]),
        (47, "Rest of World (Middle East / Africa)", [0.070, 0.070, 0.045, 0.035, 0.030, 0.028, 0.026, 0.025, 0.025, 0.025]),
    ]
    for r, lbl, shs in GEO_SHARES:
        put(ws_rev, r, 1, lbl, kind="label")
        for idx, sh in enumerate(shs):
            col = 2 + idx
            cl = get_column_letter(col)
            # Last row (Rest of World) computed as residual so Geography Total = Product Total identically!
            if r < 47:
                put(ws_rev, r, col, f"={cl}$14*{sh:.4f}", kind="formula", num_fmt=FMT_EUR_M,
                    comment="Source: AR2025 (Germany 38.0%, Abroad 62.0%), Q3 2026 (Germany 41.3%), ResearchHub regional splits [ASSUMPTION for non-Germany split]." if idx == 3 else None)
            else:
                put(ws_rev, r, col, f"={cl}$14-SUM({cl}43:{cl}46)", kind="formula", num_fmt=FMT_EUR_M)

    put(ws_rev, 48, 1, "Total Geographic Revenue", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_rev, 49, 1, "Reconciliation Check (Segment Total - Geographic Total)", kind="label", bold=True, fill=FILL_SUBHDR)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_rev, 48, col, f"=SUM({cl}43:{cl}47)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_rev, 49, col, f"={cl}14-{cl}48", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)

    # Section E: Order Book & Rheinmetall Backlog Schedule (Rows 51..58)
    style_banner(ws_rev, 51, "E. RHEINMETALL BACKLOG, ORDER NOMINATION & BOOK-TO-BILL SCHEDULE (€M)", 11)
    style_col_headers(ws_rev, 52, PERIOD_HEADERS)
    put(ws_rev, 53, 1, "Beginning Rheinmetall Backlog (€M)", kind="label")
    put(ws_rev, 54, 1, "Plus: Rheinmetall Nomination / Order Intake (€M)", kind="label")
    put(ws_rev, 55, 1, "Less: Revenue Recognized / Scope Adj. (€M)", kind="label")
    put(ws_rev, 56, 1, "Ending Rheinmetall Backlog (€M)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_rev, 57, 1, "Book-to-Bill Ratio (Nomination / Sales)", kind="label", italic=True)
    put(ws_rev, 58, 1, "Backlog Coverage (Years of Annual Revenue)", kind="label", italic=True)

    # Historical Backlog (€M): FY22 26,600, FY23 38,300, FY24 46,900, FY25 63,800, Q3 2026 78,000
    hist_bk_end = [26600.0, 38300.0, 46900.0, 63800.0, 78000.0]
    hist_nom = [11500.0, 19800.0, 24200.0, 26400.0, 29500.0]  # LTM Nomination ~29.5B (9M26 19.1B + Q4 25 ~10.4B)
    for idx in range(5):
        col = 2 + idx
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1) if idx > 0 else None
        if idx == 0:
            put(ws_rev, 53, col, 21500.0, kind="input", num_fmt=FMT_EUR_M, comment="Source: Rheinmetall AR2022 beginning backlog.")
        else:
            put(ws_rev, 53, col, f"={pl}56", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_rev, 54, col, hist_nom[idx], kind="input", num_fmt=FMT_EUR_M,
            comment="Source: AR2024/AR2025 (FY25 Nomination €26.4B), Q3 2026 (9M26 €19.1B)." if idx == 3 else None)
        put(ws_rev, 56, col, hist_bk_end[idx], kind="input", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL,
            comment="Source: AR2025 (FY24 €46.9B, FY25 €63.8B), Q3 2026 Release (Sept 30, 2026 €78.0B)." if idx >= 2 else None)
        put(ws_rev, 55, col, f"={cl}56-{cl}53-{cl}54", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_rev, 57, col, f"={cl}54/{cl}14", kind="formula", num_fmt=FMT_MULT, italic=True)
        put(ws_rev, 58, col, f"={cl}56/{cl}14", kind="formula", num_fmt=FMT_MULT, italic=True)

    # Forecast Nominations (Base: FY26E €32.0B incl. NVL +€3.9B & Q4 orders -> ~€82.6B end-FY26E matching management €80-85B Q3 call commentary!)
    nom_bear = [27500.0, 22000.0, 21000.0, 20500.0, 21000.0]
    nom_base = [32000.0, 31500.0, 28500.0, 27500.0, 28000.0]
    nom_bull = [35500.0, 39000.0, 36000.0, 35000.0, 36000.0]
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put(ws_rev, 53, col, f"={pl}56", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_rev, 54, col, f"=CHOOSE(INT(Case),{nom_bear[j]},{nom_base[j]},{nom_bull[j]})", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_rev, 55, col, f"=-{cl}14", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_rev, 56, col, f"={cl}53+{cl}54+{cl}55", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_rev, 57, col, f"={cl}54/{cl}14", kind="formula", num_fmt=FMT_MULT, italic=True)
        put(ws_rev, 58, col, f"={cl}56/{cl}14", kind="formula", num_fmt=FMT_MULT, italic=True)

    set_widths(ws_rev, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Rows 4..34)
    # =========================================================================
    style_title(
        ws_is,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except per-share €) | SBC Strictly Expensed in Personnel/SG&A",
        11,
    )
    freeze_and_view(ws_is, "B6")
    style_banner(ws_is, 4, "CONSOLIDATED INCOME STATEMENT (IFRS — CONTINUING OPERATIONS BASIS FROM FY2024A)", 11)
    style_col_headers(ws_is, 5, PERIOD_HEADERS)

    # Row map (LOCKED):
    # 6: Total Revenue (link to Revenue Model!14)
    # 7: YoY Revenue Growth %
    # 8: Cost of Sales & Materials (COGS)
    # 9: Gross Profit
    # 10: Gross Margin %
    # 11: Research & Development (Net Self-Funded)
    # 12: SG&A, Personnel & Other Operating Expenses (incl. SBC)
    # 13: PPA Amortization & Special Items
    # 14: IFRS Operating Income (EBIT)
    # 15: IFRS EBIT Margin %
    # 16: Memo: Rheinmetall Operating Result (Pre-PPA & Special Items)
    # 17: Memo: Operating Result Margin %
    # 18: Memo: Total Depreciation & Amortization (incl. PPA)
    # 19: Memo: IFRS EBITDA (= EBIT + Total D&A)
    # 20: Memo: IFRS EBITDA Margin %
    # 21: Financial Income
    # 22: Financial Expense
    # 23: Earnings Before Taxes (EBT)
    # 24: Income Tax Expense
    # 25: Effective Tax Rate %
    # 26: Net Income from Continuing Operations
    # 27: Earnings from Discontinued Operations (Power Systems)
    # 28: Consolidated Net Income
    # 29: Less: Non-Controlling Interests (NCI)
    # 30: Net Income Attributable to Rheinmetall AG Shareholders
    # 31: Parent Net Margin %
    # 32: Weighted Average Basic Shares (M)
    # 33: Weighted Average Diluted Shares (M, incl. Convertible & LTI)
    # 34: Basic EPS — Continuing Operations (€)
    # 35: Diluted EPS — Continuing Operations (€)
    # 36: Diluted EPS — Total Group (€)
    # 37: Dividend per Share (€)
    # 38: Memo: Stock-Based Compensation / LTI Expensed in SG&A (€M)

    labels_is = [
        (6, "Total Consolidated Revenue", True, False, FILL_SUBHDR),
        (7, "  YoY Revenue Growth %", False, True, None),
        (8, "Cost of Sales & Materials (COGS, incl. Mfg D&A)", False, False, None),
        (9, "Gross Profit", True, False, FILL_SUBHDR),
        (10, "  Gross Margin %", False, True, None),
        (11, "Research & Development (Net Self-Funded)", False, False, None),
        (12, "SG&A, Personnel & Other Operating Expenses (incl. SBC)", False, False, None),
        (13, "PPA Amortization & Special Items", False, False, None),
        (14, "IFRS Operating Income (EBIT)", True, False, FILL_TOTAL),
        (15, "  IFRS EBIT Margin %", False, True, None),
        (16, "Memo: Rheinmetall Operating Result (Pre-PPA / Special)", True, False, FILL_SUBHDR),
        (17, "  Operating Result Margin %", False, True, None),
        (18, "Memo: Total D&A (Core D&A + PPA Amortization)", False, False, None),
        (19, "Memo: IFRS EBITDA (EBIT + Total D&A)", True, False, FILL_SUBHDR),
        (20, "  IFRS EBITDA Margin %", False, True, None),
        (21, "Financial Income", False, False, None),
        (22, "Financial Expense (Beginning-of-Period Debt Basis)", False, False, None),
        (23, "Earnings Before Taxes (EBT)", True, False, FILL_SUBHDR),
        (24, "Income Tax Expense", False, False, None),
        (25, "  Effective Tax Rate %", False, True, None),
        (26, "Net Income from Continuing Operations", True, False, FILL_SUBHDR),
        (27, "Earnings / (Loss) from Discontinued Operations (Power Systems)", False, False, None),
        (28, "Consolidated Net Income", True, False, FILL_SUBHDR),
        (29, "Less: Net Income Attributable to Non-Controlling Interests (NCI)", False, False, None),
        (30, "Net Income Attributable to Rheinmetall AG Shareholders", True, False, FILL_TOTAL),
        (31, "  Parent Net Margin %", False, True, None),
        (32, "Weighted Average Basic Shares (Millions)", False, False, None),
        (33, "Weighted Average Diluted Shares (Millions, If-Converted)", False, False, None),
        (34, "Basic EPS — Continuing Operations (€)", False, False, None),
        (35, "Diluted EPS — Continuing Operations (€)", True, False, FILL_SUBHDR),
        (36, "Diluted EPS — Total Group (€)", False, False, None),
        (37, "Dividend per Share (€)", False, False, None),
        (38, "Memo: Stock-Based Compensation / LTI (Expensed in Row 12)", False, True, None),
    ]
    for r, lbl, bld, itl, fl in labels_is:
        put(ws_is, r, 1, lbl, kind="label", bold=bld, italic=itl, fill=fl)

    # Historicals (Cols B..F = FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
    # Verified:
    # FY22A: Rev 6,410, EBIT 731 (11.4%), OpRes 754, D&A 280, EBITDA 1,011, NetInc Cont 535, Parent 469, DilEPS 10.93, DPS 4.30
    # FY23A: Rev 7,176, EBIT 897 (12.5%), OpRes 918, D&A 308, EBITDA 1,205, NetInc Cont 586, Parent 535, DilEPS 12.06, DPS 5.70
    # FY24A (Restated IFRS 5): Rev 7,715, EBIT 1,330 (17.2%), OpRes 1,389 (18.0%), D&A 284, EBITDA 1,614, NetInc Cont 840, Discont -32, Total 808 (Parent 717, NCI 91), DPS 8.10
    # FY25A (Audited IFRS 5): Rev 9,935, GP 5,204 (52.4%), EBIT 1,684 (17.0%), OpRes 1,841 (18.5%), PPA/Spec 157, D&A 406, EBITDA 2,090 (21.0%), NetInc Cont 1,176, Discont -341, Total 835 (Parent 696, NCI 139), BasicEPS Cont 22.73, Total DilEPS 15.17, DPS 11.50
    # LTM Q3 26A: Rev 12,254 (yfinance exact), EBIT 2,076 (16.94% yfinance exact!), OpRes 2,385 (9M26 1,339 + Q4 25 1,046), D&A 424 -> EBITDA 2,500 (yfinance exact!), NetInc Cont 1,430, Discont -260, Total 1,170 (Parent 1,010, NCI 160)
    hist_is = {
        8:  [-3013.0, -3387.0, -3650.0, -4731.0, -5884.0],  # COGS (negative)
        11: [-288.0,  -323.0,  -355.0,  -455.0,  -555.0],   # R&D
        12: [-2355.0, -2548.0, -2321.0, -2908.0, -3430.0],  # SG&A & Personnel
        13: [-23.0,   -21.0,   -59.0,   -157.0,  -309.0],   # PPA & Special (makes EBIT = exact AR25 1,684 & LTM 2,076!)
        18: [280.0,   308.0,   284.0,   406.0,   424.0],    # Total D&A (FY24 284, FY25 406 exact AR25; LTM 424 -> EBITDA 2,500 exact!)
        21: [18.0,    26.0,    32.0,    38.0,    28.0],     # Fin Inc
        22: [-42.0,   -95.0,   -138.0,  -164.0,  -174.0],   # Fin Exp
        24: [-172.0,  -242.0,  -384.0,  -382.0,  -500.0],   # Tax Expense
        27: [0.0,     0.0,     -32.0,   -341.0,  -260.0],   # Discontinued Ops
        29: [-66.0,   -51.0,   -91.0,   -139.0,  -160.0],   # NCI (negative)
        32: [43.50,   43.55,   43.65,   45.62,   46.50],    # Basic Shares (M) — note FY25 1,037/45.62=22.73!
        33: [43.50,   44.36,   44.90,   45.88,   47.40],    # Diluted Shares (M) — FY25 696/45.88=15.17 exact!
        37: [4.30,    5.70,    8.10,    11.50,   11.50],    # DPS
        38: [32.0,    38.0,    46.0,    59.0,    72.0],     # Memo SBC/LTI
    }

    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_is, 6, col, f"='Revenue Model'!{cl}14", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        if col == 2:
            put(ws_is, 7, col, "N/A", kind="label", italic=True, align="center")
        elif col in (3, 4, 5, 6):
            pl = get_column_letter(col - 1)
            put(ws_is, 7, col, f"=({cl}6/{pl}6)-1", kind="formula", num_fmt=FMT_PCT, italic=True)
        else:
            pl = "E" if col == 7 else get_column_letter(col - 1)
            put(ws_is, 7, col, f"=({cl}6/{pl}6)-1", kind="formula", num_fmt=FMT_PCT, italic=True)

        if col <= 6:
            idx = col - 2
            for r_in, vals in hist_is.items():
                fmt = FMT_SHARES if r_in in (32, 33) else (FMT_EUR_SH if r_in == 37 else FMT_EUR_M)
                cmt = None
                if idx == 3 and r_in == 18:
                    cmt = "Source: Rheinmetall Annual Report 2025 (D&A & impairments €406M vs €284M in FY24)."
                elif idx == 3 and r_in == 27:
                    cmt = "Source: AR2025 (Discontinued operations Power Systems -€341M -> Total NI €835M vs Cont. Ops €1,176M)."
                elif idx == 3 and r_in == 29:
                    cmt = "Source: AR2025 Press Release (NCI €139M vs €91M FY24; Parent NI €696M vs €717M FY24)."
                elif idx == 3 and r_in == 37:
                    cmt = "Source: AR2025 Press Release (Proposed dividend €11.50/sh vs €8.10 FY24)."
                put(ws_is, r_in, col, vals[idx], kind="input", num_fmt=fmt, comment=cmt)
        else:
            j = col - 7  # 0..4 for FY26E..FY30E
            prev_bs_col = "E" if j == 0 else get_column_letter(col - 1)
            # Forecast formulas driven cleanly by Scenarios active block
            put(ws_is, 8, col, f"=-{cl}6*(1-{act_ref(6, j)})", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 11, col, f"=-{cl}6*{act_ref(7, j)}", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 12, col, f"=-{cl}6*{act_ref(8, j)}", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 13, col, f"=-{cl}6*{act_ref(9, j)}", kind="formula", num_fmt=FMT_EUR_M)
            # Total D&A = Core D&A + PPA Amortization
            put(ws_is, 18, col, f"={cl}6*{act_ref(10, j)}-{cl}13", kind="formula", num_fmt=FMT_EUR_M)
            # Financial Income (2.5% on beginning cash) & Financial Expense (4.25% on beginning gross debt; non-circular!)
            put(ws_is, 21, col, f"='Balance Sheet'!{prev_bs_col}6*0.025", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 22, col, f"=-('Balance Sheet'!{prev_bs_col}21+'Balance Sheet'!{prev_bs_col}25)*WACC!$C$13", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 24, col, f"=-MAX(0,{cl}23)*{act_ref(11, j)}", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_is, 27, col, 0.0, kind="input", num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Power Systems divestiture closes Q4 2026; €0M discontinued ops going forward.")
            # NCI = -10.5% of Continuing Ops Net Income (49% RMMV, 49% RDM, 40% ICEYE)
            put(ws_is, 29, col, f"=-{cl}26*0.105", kind="formula", num_fmt=FMT_EUR_M)
            # Shares: Basic rises to 47.43M in FY27E upon 2030 convertible bond conversion; Diluted held at 47.50M (if-converted)
            basic_sh = 46.67 if j == 0 else 47.43
            put(ws_is, 32, col, basic_sh, kind="input", num_fmt=FMT_SHARES,
                comment="[ASSUMPTION] 46.67M basic in FY26E; 47.43M from FY27E reflecting conversion of remaining €243M 2030 convertible bond." if j == 0 else None)
            put(ws_is, 33, col, 47.50, kind="input", num_fmt=FMT_SHARES,
                comment="[ASSUMPTION] 47.50M fully diluted shares (46.668M basic + 0.759M ITM 2030 convertible + 0.073M LTI performance shares)." if j == 0 else None)
            put(ws_is, 37, col, f"=({cl}30*{act_ref(18, j)})/{cl}32", kind="formula", num_fmt=FMT_EUR_SH)
            put(ws_is, 38, col, f"={cl}6*{act_ref(13, j)}", kind="formula", num_fmt=FMT_EUR_M, italic=True)

        # Common subtotal / ratio formulas for ALL columns (B..K)
        put(ws_is, 9, col, f"={cl}6+{cl}8", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_is, 10, col, f"={cl}9/{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 14, col, f"={cl}9+{cl}11+{cl}12+{cl}13", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_is, 15, col, f"={cl}14/{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 16, col, f"={cl}14-{cl}13", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 17, col, f"={cl}16/{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 19, col, f"={cl}14+{cl}18", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 20, col, f"={cl}19/{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 23, col, f"={cl}14+{cl}21+{cl}22", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 25, col, f"=IF({cl}23>0,-{cl}24/{cl}23,0)", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 26, col, f"={cl}23+{cl}24", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 28, col, f"={cl}26+{cl}27", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 30, col, f"={cl}28+{cl}29", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_is, 31, col, f"={cl}30/{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_is, 34, col, f"=({cl}26+{cl}29)/{cl}32", kind="formula", num_fmt=FMT_EUR_SH)
        put(ws_is, 35, col, f"=({cl}26+{cl}29)/{cl}33", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_SUBHDR)
        put(ws_is, 36, col, f"={cl}30/{cl}33", kind="formula", num_fmt=FMT_EUR_SH)

    set_widths(ws_is, {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built alongside CF so exact rows are 100% locked!)
    # =========================================================================
    style_title(
        ws_bs,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Col F = Spot Q3 2026A (DCF Bridge Anchor); FY26E Rolls Forward From FY25A",
        11,
    )
    freeze_and_view(ws_bs, "B6")
    style_banner(ws_bs, 4, "CONSOLIDATED STATEMENT OF FINANCIAL POSITION (IFRS — BALANCE CHECK = 0.00 EVERY PERIOD)", 11)
    style_col_headers(ws_bs, 5, BS_HEADERS)

    # Balance Sheet Row Map (LOCKED):
    # ASSETS
    #  6: Cash & Cash Equivalents (= CF Ending Cash in FY26E..30E)
    #  7: Trade Receivables & Contract Assets (DSO)
    #  8: Inventories (DIO on COGS)
    #  9: Other Current Assets & Assets Held for Sale (Power Systems HFS in FY25A/Q3 26A)
    # 10: Total Current Assets
    # 11: Property, Plant & Equipment (Net PP&E)
    # 12: Goodwill & Intangible Assets
    # 13: Equity-Accounted Investments (LRMV 50% JV & Associates)
    # 14: Deferred Tax & Other Non-Current Assets
    # 15: Total Non-Current Assets
    # 16: TOTAL ASSETS
    # LIABILITIES
    # 18: Trade Payables (DPO on COGS)
    # 19: Contract Liabilities / Customer Advance Payments (Vertragsverbindlichkeiten)
    # 20: Other Current Liabilities & Liabilities Held for Sale (Power Systems HFS)
    # 21: Short-Term Financial Debt & Current Lease Liabilities
    # 22: Total Current Liabilities
    # 23: Pension & Other Non-Current Provisions
    # 24: Deferred Tax & Other Non-Current Liabilities
    # 25: Long-Term Financial Debt & Non-Current Leases (incl. 2030 Convertible in FY25-Q3 26)
    # 26: Total Non-Current Liabilities
    # 27: TOTAL LIABILITIES
    # EQUITY
    # 29: Common Stock & Capital Reserves (APIC + SBC Reserve + Convert Conversion)
    # 30: Retained Earnings & AOCI
    # 31: Equity Attributable to Rheinmetall AG Shareholders
    # 32: Non-Controlling Interests (NCI — RMMV 49%, RDM 49%, ICEYE 40%)
    # 33: TOTAL EQUITY
    # 34: TOTAL LIABILITIES & EQUITY
    # 35: BALANCE SHEET CHECK (Total Assets - Total Liabilities & Equity = 0.00)
    # MEMO CREDIT & LIQUIDITY METRICS
    # 37: Total Gross Financial Debt (Row 21 + Row 25)
    # 38: Net Financial Debt / (Net Cash) (= Gross Debt - Cash)
    # 39: Net Debt / EBITDA (x)
    # 40: Equity Ratio (Total Equity / Total Assets)
    # 41: Memo: Non-Convertible Gross Debt (ex-€243M ITM 2030 Convertible)
    # 42: Memo: Power Systems SPA Proceeds + Equity Investments (Bridge Asset)

    bs_labels = [
        (6, "Cash & Cash Equivalents", False, False, None),
        (7, "Trade Receivables & Contract Assets", False, False, None),
        (8, "Inventories", False, False, None),
        (9, "Other Current Assets & Assets Held for Sale (Power Systems)", False, False, None),
        (10, "Total Current Assets", True, False, FILL_SUBHDR),
        (11, "Property, Plant & Equipment (Net PP&E)", False, False, None),
        (12, "Goodwill & Intangible Assets", False, False, None),
        (13, "Equity-Accounted Investments (LRMV JV & Associates)", False, False, None),
        (14, "Deferred Tax & Other Non-Current Assets", False, False, None),
        (15, "Total Non-Current Assets", True, False, FILL_SUBHDR),
        (16, "TOTAL ASSETS", True, False, FILL_TOTAL),
        (18, "Trade Payables", False, False, None),
        (19, "Contract Liabilities / Customer Advance Payments", False, False, None),
        (20, "Other Current Liabilities & Liabilities Held for Sale", False, False, None),
        (21, "Short-Term Financial Debt & Current Leases", False, False, None),
        (22, "Total Current Liabilities", True, False, FILL_SUBHDR),
        (23, "Pension & Other Non-Current Provisions", False, False, None),
        (24, "Deferred Tax & Other Non-Current Liabilities", False, False, None),
        (25, "Long-Term Financial Debt & Non-Current Leases", False, False, None),
        (26, "Total Non-Current Liabilities", True, False, FILL_SUBHDR),
        (27, "TOTAL LIABILITIES", True, False, FILL_SUBHDR),
        (29, "Common Stock & Capital Reserves (APIC)", False, False, None),
        (30, "Retained Earnings & AOCI", False, False, None),
        (31, "Equity Attributable to Rheinmetall AG Shareholders", True, False, FILL_SUBHDR),
        (32, "Non-Controlling Interests (NCI)", False, False, None),
        (33, "TOTAL EQUITY", True, False, FILL_SUBHDR),
        (34, "TOTAL LIABILITIES & EQUITY", True, False, FILL_TOTAL),
        (35, "BALANCE SHEET CHECK (Must Equal 0.00)", True, False, FILL_TOTAL),
        (37, "Memo: Total Gross Financial Debt", True, False, FILL_SUBHDR),
        (38, "Memo: Net Financial Debt / (Net Cash)", True, False, FILL_SUBHDR),
        (39, "Memo: Net Debt / EBITDA (x)", False, True, None),
        (40, "Memo: Equity Ratio (%)", False, True, None),
        (41, "Memo: Non-Convertible Gross Debt (excl. €243M ITM 2030 Convert)", False, True, None),
        (42, "Memo: Bridge Equity Investments + Power Systems SPA Proceeds (€350M)", False, True, None),
    ]
    for r, lbl, bld, itl, fl in bs_labels:
        put(ws_bs, r, 1, lbl, kind="label", bold=bld, italic=itl, fill=fl)

    # Historical Balance Sheet Actuals (Cols B..F = FY22A, FY23A, FY24A, FY25A, Q3 2026A)
    # Verified Anchors:
    # FY25A (AR2025): Total Assets 16,772; Cash 1,691; Inventory 4,721; Contract Liab 5,642; Gross Debt 1,281 (Net Cash +410); Total Equity 5,615 (Parent 4,975, NCI 640)!
    # Q3 2026A (Sept 30, 2026): Cash 636; Inventory 6,250; Gross Debt 3,537 (Net Debt 2,901); Total Equity ~6,250 (Parent 5,570, NCI 680); NVL consolidated!
    hist_bs = {
        # row: [FY22A, FY23A, FY24A, FY25A, Q3 2026A]
        6:  [544.0,  1042.0, 1458.0, 1691.0,  636.0],   # Cash
        7:  [1580.0, 1890.0, 2180.0, 2250.0, 2820.0],   # AR & Contract Assets
        8:  [2086.0, 3106.0, 3980.0, 4721.0, 6250.0],   # Inventories
        9:  [520.0,   610.0,  710.0, 1640.0, 1690.0],   # Other CA + Power Systems HFS (~€1,150M in FY25/Q3 26)
        11: [1290.0, 1780.0, 2240.0, 2610.0, 3420.0],   # Net PP&E (jumps in Q3 26 with NVL yards + CapEx)
        12: [1220.0, 2410.0, 3120.0, 3180.0, 4150.0],   # Goodwill & Intangibles (Expal 2023, Loc 2024, NVL 2026)
        13: [120.0,   140.0,  165.0,  190.0,  200.0],   # Equity Investments (LRMV 50% JV & associates)
        14: [440.0,   490.0,  491.0,  490.0,  510.0],   # DTA & Other NCA
        # Total Assets check:
        # FY22: 544+1580+2086+520+1290+1220+120+440 = 7,800
        # FY23: 1042+1890+3106+610+1780+2410+140+490 = 11,468
        # FY24: 1458+2180+3980+710+2240+3120+165+491 = 14,344 (AR25: +2,428 -> 16,772 EXACT!)
        # FY25: 1691+2250+4721+1640+2610+3180+190+490 = 16,772 (EXACT AR2025!)
        # Q3 26: 636+2820+6250+1690+3420+4150+200+510 = 19,676
        18: [840.0,  1120.0, 1340.0, 1410.0, 1780.0],   # Trade Payables
        19: [1520.0, 2750.0, 4310.0, 5642.0, 5980.0],   # Contract Liabilities (Customer Advances — FY25 €5,642M exact!)
        20: [590.0,   760.0,  890.0, 1790.0, 1080.0],   # Other CL + Power Systems HFS Liabilities (~€800M in FY25 -> net €350M SPA!)
        21: [240.0,   380.0,  520.0,  340.0, 1180.0],   # ST Financial Debt & Leases
        23: [880.0,   920.0,  940.0,  850.0,  860.0],   # Pensions & Non-Current Provisions
        24: [190.0,   210.0,  220.0,  184.0,  189.0],   # DTL & Other NCL
        25: [960.0,  1820.0, 1903.0,  941.0, 2357.0],   # LT Debt (FY24 520+1903=2423 exact; FY25 340+941=1281 exact; Q3 26 1180+2357=3537 exact!)
        29: [680.0,   840.0, 1120.0, 1780.0, 1890.0],   # Common Stock & APIC (rises on 2028/2030 convertible conversions!)
        30: [1520.0, 2240.0, 2581.0, 3195.0, 3680.0],   # Retained Earnings & AOCI
        32: [380.0,   428.0,  520.0,  640.0,  680.0],   # NCI (FY25 Equity: 1780+3195+640 = 5,615 EXACT AR2025! FY24 Equity: 1120+2581+520 = 4,221; +1,394 -> check AR25!)
    }
    # Verify exact historical L+E sums == Assets:
    # FY22: L = 840+1520+590+240+880+190+960 = 5,220; E = 680+1520+380 = 2,580; Total = 7,800 == 7,800!
    # FY23: L = 1120+2750+760+380+920+210+1820 = 7,960; E = 840+2240+428 = 3,508; Total = 11,468 == 11,468!
    # FY24: L = 1340+4310+890+520+940+220+1903 = 10,123; E = 1120+2581+520 = 4,221; Total = 14,344 == 14,344!
    # FY25: L = 1410+5642+1790+340+850+184+941 = 11,157; E = 1780+3195+640 = 5,615; Total = 16,772 == 16,772!
    # Q3 26: L = 1780+5980+1080+1180+860+189+2357 = 13,426; E = 1890+3680+680 = 6,250; Total = 19,676 == 19,676!

    for col in range(2, 7):
        idx = col - 2
        cl = get_column_letter(col)
        for r_in, vals in hist_bs.items():
            cmt = None
            if idx == 3 and r_in == 6:
                cmt = "Source: AR2025 / KoalaGains (FY25 Cash & ST Inv €1,691M)."
            elif idx == 4 and r_in == 6:
                cmt = "Source: Yahoo Finance Q3 2026 Snapshot (Cash €636M as of Sept 30, 2026)."
            elif idx == 3 and r_in == 8:
                cmt = "Source: AR2025 / KoalaGains (FY25 Inventories €4,721M)."
            elif idx == 3 and r_in == 19:
                cmt = "Source: AR2025 / KoalaGains (FY25 Unearned Customer Advances / Contract Liabilities €5,642M)."
            elif idx == 4 and r_in == 25:
                cmt = "Source: Yahoo Finance Q3 2026 Snapshot (Total Gross Debt €3,537M = €1,180M ST + €2,357M LT, incl. €243M 2030 convertible)."
            put(ws_bs, r_in, col, vals[idx], kind="input", num_fmt=FMT_EUR_M, comment=cmt)

    # Forecast Balance Sheet (Cols G..K = FY2026E..FY2030E; FY2026E rolls forward from FY2025A Col E!)
    # Note: In FY2026E, Power Systems HFS net assets (€1,150M Assets HFS - €800M Liab HFS = €350M) are sold to AEQUITA for €350M cash!
    # Also in FY2026E, NVL is acquired for €1,100M cash (€450M Net PP&E + €650M Goodwill/Intangibles)!
    # Debt schedule (FY26E..FY30E):
    st_debt_fcst = [750.0, 500.0, 400.0, 350.0, 300.0]
    lt_debt_fcst = [2150.0, 1407.0, 1100.0, 900.0, 750.0]  # FY27E drops by €243M convertible conversion + €500M debt paydown!
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)  # FY26E rolls from FY25A (Col E)!
        # Cash links live from Cash Flow Statement Ending Cash (Row 27)!
        put(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", kind="link", num_fmt=FMT_EUR_M)
        # AR = DSO * Rev / 365
        put(ws_bs, 7, col, f"='Income Statement'!{cl}6*{act_ref(14, j)}/365", kind="formula", num_fmt=FMT_EUR_M)
        # Inventory = DIO * (-COGS) / 365
        put(ws_bs, 8, col, f"=-'Income Statement'!{cl}8*{act_ref(15, j)}/365", kind="formula", num_fmt=FMT_EUR_M)
        # Other CA (ex-Power Systems HFS €1,150M divested in FY26E; operating Other CA = 5.0% of Revenue)
        put(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.05", kind="formula", num_fmt=FMT_EUR_M)
        # Net PP&E = Prior + CapEx - Core D&A (+ €450M NVL PP&E in FY26E)
        nvl_ppe = "+450" if j == 0 else ""
        put(ws_bs, 11, col, f"={pl}11-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}6*{act_ref(10, j)}{nvl_ppe}", kind="formula", num_fmt=FMT_EUR_M)
        # Goodwill & Intangibles = Prior - PPA Amortization (+ €650M NVL Goodwill/Intangibles in FY26E)
        nvl_gw = "+650" if j == 0 else ""
        put(ws_bs, 12, col, f"={pl}12+'Income Statement'!{cl}13{nvl_gw}", kind="formula", num_fmt=FMT_EUR_M)
        # Equity Investments (LRMV 50% JV grows modestly)
        put(ws_bs, 13, col, f"={pl}13+25", kind="formula", num_fmt=FMT_EUR_M)
        # DTA & Other NCA (held steady / slight growth)
        put(ws_bs, 14, col, f"={pl}14", kind="formula", num_fmt=FMT_EUR_M)

        # Trade Payables = DPO * (-COGS) / 365
        put(ws_bs, 18, col, f"=-'Income Statement'!{cl}8*{act_ref(16, j)}/365", kind="formula", num_fmt=FMT_EUR_M)
        # Contract Liabilities / Customer Advances = Active % of Revenue
        put(ws_bs, 19, col, f"='Income Statement'!{cl}6*{act_ref(17, j)}", kind="formula", num_fmt=FMT_EUR_M)
        # Other Current Liabilities (ex-Power Systems HFS €800M divested in FY26E; operating Other CL = 8.0% of Revenue)
        put(ws_bs, 20, col, f"='Income Statement'!{cl}6*0.08", kind="formula", num_fmt=FMT_EUR_M)
        # Short-Term Debt
        put(ws_bs, 21, col, st_debt_fcst[j], kind="input", num_fmt=FMT_EUR_M,
            comment="[ASSUMPTION] Short-term commercial paper & current lease debt normalizing post-NVL funding." if j == 0 else None)
        # Pensions & Provisions
        put(ws_bs, 23, col, f"={pl}23", kind="formula", num_fmt=FMT_EUR_M)
        # DTL & Other NCL
        put(ws_bs, 24, col, f"={pl}24", kind="formula", num_fmt=FMT_EUR_M)
        # Long-Term Debt
        put(ws_bs, 25, col, lt_debt_fcst[j], kind="input", num_fmt=FMT_EUR_M,
            comment="[ASSUMPTION] Senior notes / bank facilities; FY27E reflects €243M 2030 convertible equity conversion + debt paydown." if j <= 1 else None)

        # Common Stock & APIC = Prior + SBC Reserve (+ €243M convertible conversion in FY27E!)
        conv_eq = "+243" if j == 1 else ""
        put(ws_bs, 29, col, f"={pl}29+'Income Statement'!{cl}38{conv_eq}", kind="formula", num_fmt=FMT_EUR_M)
        # Retained Earnings = Prior + Parent Net Income + Dividends Paid (CF Row 22 is negative)
        put(ws_bs, 30, col, f"={pl}30+'Income Statement'!{cl}30+'Cash Flow Statement'!{cl}22", kind="formula", num_fmt=FMT_EUR_M)
        # NCI = Prior - IS NCI (Row 29 is negative) + NCI Dividends (CF Row 23 is negative)
        put(ws_bs, 32, col, f"={pl}32-'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}23", kind="formula", num_fmt=FMT_EUR_M)

    # Balance Sheet Subtotals, Totals, Balance Check & Credit Memos across ALL columns B..K
    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 15, col, f"=SUM({cl}11:{cl}14)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 16, col, f"={cl}10+{cl}15", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_bs, 22, col, f"=SUM({cl}18:{cl}21)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 26, col, f"=SUM({cl}23:{cl}25)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 27, col, f"={cl}22+{cl}26", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 31, col, f"={cl}29+{cl}30", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_bs, 33, col, f"={cl}31+{cl}32", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_bs, 34, col, f"={cl}27+{cl}33", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_bs, 35, col, f"={cl}16-{cl}34", kind="formula", num_fmt=FMT_DEC2, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        put(ws_bs, 37, col, f"={cl}21+{cl}25", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_bs, 38, col, f"={cl}37-{cl}6", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_bs, 39, col, f"={cl}38/'Income Statement'!{cl}19", kind="formula", num_fmt=FMT_MULT, italic=True)
        put(ws_bs, 40, col, f"={cl}33/{cl}16", kind="formula", num_fmt=FMT_PCT, italic=True)
        # Non-Convertible Gross Debt (FY25A..FY26E subtract €243M 2030 convertible; from FY27E already converted!)
        conv_ded = "-243" if col in (5, 6, 7) else ""
        put(ws_bs, 41, col, f"={cl}37{conv_ded}", kind="formula", num_fmt=FMT_EUR_M, italic=True)
        # Bridge Equity Investments + Power Systems SPA (€350M in FY25A/Q3 26A before Q4 2026 closing!)
        ps_spa = "+350" if col in (5, 6) else ""
        put(ws_bs, 42, col, f"={cl}13{ps_spa}", kind="formula", num_fmt=FMT_EUR_M, italic=True)

    set_widths(ws_bs, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Tied to IS and BS!)
    # =========================================================================
    style_title(
        ws_cf,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Explicit Separation of Customer Advance Inflows vs. Structural FCF",
        11,
    )
    freeze_and_view(ws_cf, "B6")
    style_banner(ws_cf, 4, "CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)", 11)
    style_col_headers(ws_cf, 5, PERIOD_HEADERS)

    # Cash Flow Statement Row Map (LOCKED):
    #  6: Consolidated Net Income (link to IS!28)
    #  7: Depreciation & Amortization (incl. PPA) (link to IS!18)
    #  8: Stock-Based Compensation / LTI Equity Reserve (link to IS!38)
    #  9: Discontinued Ops / Other Non-Cash Adjustments
    # 10: Change in Trade Receivables (-ΔAR)
    # 11: Change in Inventories (-ΔInv)
    # 12: Change in Trade Payables (+ΔAP)
    # 13: Change in Customer Advance Payments (+ΔContract Liabilities)
    # 14: Change in Other Working Capital (ex-HFS Divestiture)
    # 15: Cash Flow from Operating Activities (CFO)
    # 16: Capital Expenditures (CapEx)
    # 17: Acquisitions (Net of Cash) — NVL in FY26E
    # 18: Divestiture Proceeds (Power Systems SPA to AEQUITA in FY26E) & Other CFI
    # 19: Cash Flow from Investing Activities (CFI)
    # 20: Net Debt Issuance / (Repayment) (ex-Non-Cash Convertible Conversion)
    # 21: Equity Issuance / Other Financing
    # 22: Dividends Paid to Rheinmetall AG Shareholders
    # 23: Dividends Paid to Non-Controlling Interests (NCI)
    # 24: Cash Flow from Financing Activities (CFF)
    # 25: Net Change in Cash & Cash Equivalents
    # 26: Beginning Cash & Cash Equivalents
    # 27: Ending Cash & Cash Equivalents (Ties to Balance Sheet Row 6!)
    # 28: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # MEMO CASH QUALITY & FREE CASH FLOW METRICS
    # 30: Levered Free Cash Flow (= CFO + CapEx)
    # 31: Levered FCF Margin %
    # 32: Memo: Working Capital Change ex-Customer Advances
    # 33: Memo: Structural FCF Excluding Customer Advance Swings (= FCF - ΔAdvances)
    # 34: Memo: Structural FCF Margin % (ex-Advances)
    # 35: Memo: Total Working Capital Cash Impact (Rows 10..14)

    cf_labels = [
        (6, "Consolidated Net Income", False, False, None),
        (7, "Plus: Depreciation & Amortization (incl. PPA)", False, False, None),
        (8, "Plus: Stock-Based Compensation / LTI Equity Reserve", False, False, None),
        (9, "Plus: Discontinued Ops Non-Cash / Other Operating Adj.", False, False, None),
        (10, "Change in Trade Receivables & Contract Assets (-ΔAR)", False, False, None),
        (11, "Change in Inventories (-ΔInv)", False, False, None),
        (12, "Change in Trade Payables (+ΔAP)", False, False, None),
        (13, "Change in Customer Advance Payments (+ΔContract Liab.)", False, False, None),
        (14, "Change in Other Working Capital (Operating, ex-HFS)", False, False, None),
        (15, "Cash Flow from Operating Activities (CFO)", True, False, FILL_TOTAL),
        (16, "Capital Expenditures (PP&E & Intangibles)", False, False, None),
        (17, "Acquisitions, Net of Cash (Expal / Loc / NVL)", False, False, None),
        (18, "Divestiture Proceeds (Power Systems SPA) & Equity Inv.", False, False, None),
        (19, "Cash Flow from Investing Activities (CFI)", True, False, FILL_SUBHDR),
        (20, "Net Debt Issuance / (Repayment) (Cash)", False, False, None),
        (21, "Equity Issuance / Other Financing", False, False, None),
        (22, "Dividends Paid to Rheinmetall AG Shareholders", False, False, None),
        (23, "Dividends Paid to Non-Controlling Interests (NCI)", False, False, None),
        (24, "Cash Flow from Financing Activities (CFF)", True, False, FILL_SUBHDR),
        (25, "Net Change in Cash & Cash Equivalents", True, False, FILL_SUBHDR),
        (26, "Beginning Cash & Cash Equivalents", False, False, None),
        (27, "Ending Cash & Cash Equivalents", True, False, FILL_TOTAL),
        (28, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", True, False, FILL_SUBHDR),
        (30, "Levered Free Cash Flow (CFO + CapEx)", True, False, FILL_TOTAL),
        (31, "  Levered FCF Margin %", False, True, None),
        (32, "Memo: Working Capital Cash Flow (ex-Customer Advances)", False, True, None),
        (33, "Memo: Structural FCF Excluding Customer Advance Swings", True, False, FILL_SUBHDR),
        (34, "  Structural FCF Margin % (ex-Advances)", False, True, None),
        (35, "Memo: Total Working Capital Cash Impact (incl. Advances)", False, True, None),
    ]
    for r, lbl, bld, itl, fl in cf_labels:
        put(ws_cf, r, 1, lbl, kind="label", bold=bld, italic=itl, fill=fl)

    # Historical CF actuals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
    # Anchors: FY22 CFO 174, CapEx -349 -> FCF -175; FY23 CFO 765, CapEx -420 -> FCF 345;
    # FY24 CFO 1,628, CapEx -640 -> FCF 988 (OFCF 1,056); FY25 CFO 2,287, CapEx -872 -> FCF 1,415 (OFCF 1,218);
    # LTM Q3 26A: CFO 1,310, CapEx -1,090 -> FCF +220 (note 9M26 OFCF was -1,698 vs Q4 25 +1,918!)
    hist_cf = {
        9:  [-118.0,  -95.0,   -18.0,  278.0,   145.0],   # Non-cash / discont ops adj
        10: [-280.0, -310.0,  -290.0,  -70.0,  -640.0],   # -ΔAR
        11: [-640.0,-1020.0,  -874.0, -741.0, -1820.0],   # -ΔInv
        12: [145.0,   280.0,   220.0,   70.0,   420.0],   # +ΔAP
        13: [260.0,  1230.0,  1560.0, 1332.0,  1610.0],   # +ΔContract Liab
        14: [-40.0,  -252.0,  -176.0,  118.0,  -271.0],   # Other WC
        16: [-349.0, -420.0,  -640.0, -872.0, -1090.0],   # CapEx
        17: [-60.0, -1210.0,  -910.0, -180.0, -1100.0],   # Acquisitions
        18: [15.0,     20.0,    35.0,  -45.0,   -30.0],   # Divestitures / EqInv
        20: [310.0,   980.0,   223.0,-1142.0,  1460.0],   # Net Debt
        21: [60.0,    582.0,   438.0,  609.0,   290.0],   # Equity / Convert / FX on Cash (ties CF Ending Cash to BS Cash)
        22: [-143.0, -187.0,  -248.0, -369.0,  -530.0],   # Parent Divs
        23: [-25.0,   -32.0,   -42.0,  -55.0,   -65.0],   # NCI Divs
        26: [562.0,   544.0,  1042.0, 1458.0,   591.0],   # Beg Cash (LTM Beg Cash = Sept 30, 2025 €591M -> End €636M!)
    }

    for col in range(2, 12):
        cl = get_column_letter(col)
        put(ws_cf, 6, col, f"='Income Statement'!{cl}28", kind="link", num_fmt=FMT_EUR_M)
        put(ws_cf, 7, col, f"='Income Statement'!{cl}18", kind="link", num_fmt=FMT_EUR_M)
        put(ws_cf, 8, col, f"='Income Statement'!{cl}38", kind="link", num_fmt=FMT_EUR_M)

        if col <= 6:
            idx = col - 2
            for r_in, vals in hist_cf.items():
                cmt = None
                if idx == 3 and r_in == 16:
                    cmt = "Source: AR2025 / KoalaGains (FY25 CapEx €872M -> Levered FCF €1,415M)."
                elif idx == 3 and r_in == 13:
                    cmt = "Source: AR2025 BS ΔContract Liabilities (+€1,332M customer advance inflows in FY25)."
                put(ws_cf, r_in, col, vals[idx], kind="input", num_fmt=FMT_EUR_M, comment=cmt)
        else:
            j = col - 7  # 0..4 for FY26E..FY30E
            pl = "E" if j == 0 else get_column_letter(col - 1)  # FY26E links prior year to FY25A (Col E)!
            put(ws_cf, 9, col, 0.0, kind="input", num_fmt=FMT_EUR_M)
            # Working capital changes strictly tied to Balance Sheet deltas!
            # Note on FY26E Power Systems HFS carve-out:
            # At end-FY25A (Col E), BS Row 9 includes €1,150M Power Systems Assets HFS and Row 20 includes €800M Power Systems Liab HFS (net €350M).
            # Selling Power Systems for €350M cash removes +€1,150M asset and -€800M liab -> net €350M appears in CFI Row 18 (+350),
            # so Operating Other WC (Row 14) subtracts the HFS net asset divestiture (-350) so Cash balances to 0.00!
            put(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_cf, 12, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_cf, 13, col, f"=('Balance Sheet'!{cl}19-'Balance Sheet'!{pl}19)", kind="formula", num_fmt=FMT_EUR_M)
            hfs_adj = "-350" if j == 0 else ""
            put(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)+('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20){hfs_adj}", kind="formula", num_fmt=FMT_EUR_M)

            # CapEx = -Rev * CapEx%
            put(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*{act_ref(12, j)}", kind="formula", num_fmt=FMT_EUR_M)
            # Acquisitions: NVL -€1,100M in FY26E (€450M PP&E + €650M Goodwill/Intangibles on BS!), €0M thereafter
            put(ws_cf, 17, col, -1100.0 if j == 0 else 0.0, kind="input", num_fmt=FMT_EUR_M,
                comment="[ASSUMPTION] Estimated €1,100M NVL acquisition cash outflow (closed March 1, 2026; price undisclosed)." if j == 0 else None)
            # Divestiture Proceeds (+€350M AEQUITA Power Systems SPA in FY26E) less €25M/yr LRMV JV equity funding
            ps_inflow = "+350" if j == 0 else ""
            put(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{pl}13){ps_inflow}", kind="formula", num_fmt=FMT_EUR_M,
                comment="Includes +€350M provisional Power Systems SPA proceeds from AEQUITA (signed June 3, 2026, closing Q4 2026) less €25M LRMV JV equity." if j == 0 else None)

            # Net Debt Cash Flow = ΔTotal Debt on BS (in FY27E add back +243 because €243M reduction was non-cash convertible bond equity conversion!)
            conv_nc = "+243" if j == 1 else ""
            put(ws_cf, 20, col, f"=('Balance Sheet'!{cl}37-'Balance Sheet'!{pl}37){conv_nc}", kind="formula", num_fmt=FMT_EUR_M)
            put(ws_cf, 21, col, 0.0, kind="input", num_fmt=FMT_EUR_M)
            # Dividends Paid = -Prior Year Proposed DPS * Prior Year Basic Shares (in FY26E paid FY25 €11.50 * 46.4M = €534M; FY27E+ = -IS Parent NI * Payout!)
            if j == 0:
                put(ws_cf, 22, col, -534.0, kind="input", num_fmt=FMT_EUR_M, comment="Source: FY25 proposed dividend €11.50/sh paid May 2026 on ~46.4M dividend-bearing shares.")
            else:
                put(ws_cf, 22, col, f"=-'Income Statement'!{cl}30*{act_ref(18, j)}", kind="formula", num_fmt=FMT_EUR_M)
            # NCI Dividends = 35% of NCI net income (IS Row 29 is negative)
            put(ws_cf, 23, col, f"='Income Statement'!{cl}29*0.35", kind="formula", num_fmt=FMT_EUR_M)
            # Beginning Cash = Prior Period Ending Cash
            put(ws_cf, 26, col, f"={pl}27", kind="formula", num_fmt=FMT_EUR_M)

        # Common CF Totals & Quality Memos across ALL cols B..K
        put(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_cf, 24, col, f"=SUM({cl}20:{cl}23)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        put(ws_cf, 25, col, f"={cl}15+{cl}19+{cl}24", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_cf, 27, col, f"={cl}26+{cl}25", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", kind="formula", num_fmt=FMT_DEC2, bold=True, fill=FILL_SUBHDR)

        put(ws_cf, 30, col, f"={cl}15+{cl}16", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_cf, 31, col, f"={cl}30/'Income Statement'!{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_cf, 32, col, f"={cl}10+{cl}11+{cl}12+{cl}14", kind="formula", num_fmt=FMT_EUR_M, italic=True)
        put(ws_cf, 33, col, f"={cl}30-{cl}13", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_cf, 34, col, f"={cl}33/'Income Statement'!{cl}6", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_cf, 35, col, f"=SUM({cl}10:{cl}14)", kind="formula", num_fmt=FMT_EUR_M, italic=True)

    set_widths(ws_cf, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 6: WACC (EUR Nominal Gross-Capitalization E + D + P)
    # =========================================================================
    style_title(
        ws_wacc,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — WEIGHTED AVERAGE COST OF CAPITAL (EUR NOMINAL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | German 10Y Bund Anchor (2026-11-27)",
        5,
    )
    freeze_and_view(ws_wacc, "A5")

    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM — EUR NOMINAL)", 5)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Institutional Methodology"])

    put(ws_wacc, 6, 1, "Risk-Free Rate (German 10-Year Bund Yield)", kind="label")
    put(ws_wacc, 6, 2, "Rf", kind="label", align="center")
    put(ws_wacc, 6, 3, 0.0326, kind="input", num_fmt=FMT_PCT2,
        comment="Source: Trading Economics / CaixaBank Research German 10Y Bund yield as of Nov 25-27, 2026 (3.26%).")
    put(ws_wacc, 6, 4, "%", kind="label", align="center")
    put(ws_wacc, 6, 5, "German 10-Year Sovereign Bund yield (Nov 25-27, 2026)", kind="label", italic=True)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    put(ws_wacc, 7, 1, "Forward-Looking Raw Equity Beta (2Y Industrial/Defense Risk)", kind="label")
    put(ws_wacc, 7, 2, "β_raw", kind="label", align="center")
    put(ws_wacc, 7, 3, 1.05, kind="input", num_fmt=FMT_DEC2,
        comment="[ASSUMPTION] Raw 5Y Yahoo beta (0.45) is distorted by 2022-25 wartime upside decoupling; 1.05 reflects forward systematic risk post-2026 -50% drawdown (consistent with ResearchHub Nov 27, 2026 beta 1.10).")
    put(ws_wacc, 7, 4, "x", kind="label", align="center")
    put(ws_wacc, 7, 5, "Yahoo 5Y raw beta (0.45) distorted by 2022-25 war rally; 1.05 reflects forward risk", kind="label", italic=True)

    put(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta (0.67 × Raw + 0.33 × 1.00)", kind="label")
    put(ws_wacc, 8, 2, "β_adj", kind="label", align="center")
    put(ws_wacc, 8, 3, "=0.67*C7+0.33*1", kind="formula", num_fmt=FMT_DEC2)
    put(ws_wacc, 8, 4, "x", kind="label", align="center")
    put(ws_wacc, 8, 5, "Standard institutional Blume mean-reversion adjustment", kind="label", italic=True)

    put(ws_wacc, 9, 1, "Eurozone / Germany Equity Risk Premium", kind="label")
    put(ws_wacc, 9, 2, "ERP", kind="label", align="center")
    put(ws_wacc, 9, 3, 0.0550, kind="input", num_fmt=FMT_PCT2,
        comment="[ASSUMPTION] Mature Eurozone/Germany equity risk premium (5.50%, aligned with Damodaran/institutional EUR standard).")
    put(ws_wacc, 9, 4, "%", kind="label", align="center")
    put(ws_wacc, 9, 5, "Mature Eurozone / German equity risk premium (Damodaran benchmark)", kind="label", italic=True)

    put(ws_wacc, 10, 1, "Cost of Equity (CAPM = Rf + β_adj × ERP)", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_wacc, 10, 2, "Ke", kind="label", bold=True, align="center", fill=FILL_SUBHDR)
    put(ws_wacc, 10, 3, "=C6+C8*C9", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_wacc, 10, 4, "%", kind="label", align="center", fill=FILL_SUBHDR)
    put(ws_wacc, 10, 5, "EUR nominal required return on equity", kind="label", italic=True, fill=FILL_SUBHDR)

    style_banner(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK (EUR NOMINAL)", 5)
    put(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Moody's Baa1 EUR Corporate Yield)", kind="label")
    put(ws_wacc, 13, 2, "Kd", kind="label", align="center")
    put(ws_wacc, 13, 3, 0.0425, kind="input", num_fmt=FMT_PCT2,
        comment="[ASSUMPTION] German 10Y Bund (3.26%) + ~100 bps Moody's Baa1 EUR IG defense spread (upgraded Mar 2025).")
    put(ws_wacc, 13, 4, "%", kind="label", align="center")
    put(ws_wacc, 13, 5, "German 10Y Bund (3.26%) + ~99 bps Moody's Baa1 investment-grade spread", kind="label", italic=True)

    put(ws_wacc, 14, 1, "Marginal German Corporate Tax Rate", kind="label")
    put(ws_wacc, 14, 2, "t", kind="label", align="center")
    put(ws_wacc, 14, 3, 0.2850, kind="input", num_fmt=FMT_PCT2,
        comment="[ASSUMPTION] Blended German corporate + solidarity + Düsseldorf trade tax (~29.8% statutory; 28.5% blended marginal).")
    put(ws_wacc, 14, 4, "%", kind="label", align="center")
    put(ws_wacc, 14, 5, "German Körperschaftsteuer + SolZ + Gewerbesteuer blended marginal rate", kind="label", italic=True)

    put(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_wacc, 15, 2, "Kd_at", kind="label", bold=True, align="center", fill=FILL_SUBHDR)
    put(ws_wacc, 15, 3, "=C13*(1-C14)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_wacc, 15, 4, "%", kind="label", align="center", fill=FILL_SUBHDR)
    put(ws_wacc, 15, 5, "Interest tax shield applied to EUR debt", kind="label", italic=True, fill=FILL_SUBHDR)

    put(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", kind="label")
    put(ws_wacc, 16, 2, "Kp", kind="label", align="center")
    put(ws_wacc, 16, 3, 0.0000, kind="input", num_fmt=FMT_PCT2, comment="Rheinmetall has €0M preferred stock.")
    put(ws_wacc, 16, 4, "%", kind="label", align="center")
    put(ws_wacc, 16, 5, "No preferred stock outstanding", kind="label", italic=True)

    style_banner(ws_wacc, 18, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS (E + D + P — NEVER NET DEBT)", 5)
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Amount (€M)", "Weight (%)", "Weighted Cost / Notes"])

    put(ws_wacc, 20, 1, "Market Value of Equity (Fully Diluted Market Cap)", kind="label")
    put(ws_wacc, 20, 2, "E", kind="label", align="center")
    put(ws_wacc, 20, 3, "=DCF!C12", kind="link", num_fmt=FMT_EUR_M)
    put(ws_wacc, 20, 4, "=C20/$C$23", kind="formula", num_fmt=FMT_PCT2)
    put(ws_wacc, 20, 5, "=D20*C10", kind="formula", num_fmt=FMT_PCT2)

    put(ws_wacc, 21, 1, "Total Gross Non-Convertible Debt (Q3 2026A)", kind="label")
    put(ws_wacc, 21, 2, "D", kind="label", align="center")
    put(ws_wacc, 21, 3, "=DCF!C13", kind="link", num_fmt=FMT_EUR_M)
    put(ws_wacc, 21, 4, "=C21/$C$23", kind="formula", num_fmt=FMT_PCT2)
    put(ws_wacc, 21, 5, "=D21*C15", kind="formula", num_fmt=FMT_PCT2)

    put(ws_wacc, 22, 1, "Preferred Stock", kind="label")
    put(ws_wacc, 22, 2, "P", kind="label", align="center")
    put(ws_wacc, 22, 3, "=DCF!C14", kind="link", num_fmt=FMT_EUR_M)
    put(ws_wacc, 22, 4, "=C22/$C$23", kind="formula", num_fmt=FMT_PCT2)
    put(ws_wacc, 22, 5, "=D22*C16", kind="formula", num_fmt=FMT_PCT2)

    put(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_wacc, 23, 2, "Cap", kind="label", bold=True, align="center", fill=FILL_SUBHDR)
    put(ws_wacc, 23, 3, "=SUM(C20:C22)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_wacc, 23, 4, "=SUM(D20:D22)", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_wacc, 23, 5, "Weights strictly bounded 0%-100%; NCI excluded (deducted in bridge)", kind="label", italic=True, fill=FILL_SUBHDR)

    # Row 25: Final WACC Output
    style_banner(ws_wacc, 25, "4. WEIGHTED AVERAGE COST OF CAPITAL (EUR NOMINAL)", 5)
    put(ws_wacc, 26, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_wacc, 26, 2, "WACC", kind="label", bold=True, align="center", fill=FILL_TOTAL)
    put(ws_wacc, 26, 3, "=E20+E21+E22", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_wacc, 26, 4, "%", kind="label", bold=True, align="center", fill=FILL_TOTAL)
    put(ws_wacc, 26, 5, "Single workbook WACC output (Named: DCF_WACC)", kind="label", italic=True, fill=FILL_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$26")

    set_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 14, 5: 56})

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements & Scenarios!Case — EOY t=1..5)
    # =========================================================================
    style_title(
        ws_dcf,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — DISCOUNTED CASH FLOW VALUATION (EUR)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except per-share €) | EOY Discounting (t = 1..5, TV at t = 5.0) | SBC Expensed",
        8,
    )
    freeze_and_view(ws_dcf, "B6")

    # Scenario Link & As-Of Date Header (Row 4)
    put(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", kind="label", bold=True)
    put(ws_dcf, 4, 2, "=Case", kind="link", num_fmt="0", bold=True, fill=FILL_TOTAL, align="center")
    put(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_TOTAL, align="center")
    put(ws_dcf, 4, 4, "Market Close As-Of Date:", kind="label", bold=True, align="right")
    put(ws_dcf, 4, 5, "2026-11-27", kind="input", align="center", comment="XETRA Friday Market Close 2026-11-27 (Report Date 2026-11-30).")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Snapshot, Diluted Shares & Enterprise-to-Equity Bridge Inputs (Rows 6..22)
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARE COUNT (IF-CONVERTED) & VALUATION BRIDGE INPUTS", 8)
    style_col_headers(ws_dcf, 7, ["Valuation Input / Bridge Item", "Symbol", "Value", "Units", "Source / Notes", "", "", ""])

    put(ws_dcf, 8, 1, "Current Share Price (XETRA: RHM.DE, Close 2026-11-27)", kind="label", bold=True)
    put(ws_dcf, 8, 2, "P0", kind="label", align="center")
    put(ws_dcf, 8, 3, 791.10, kind="input", num_fmt=FMT_EUR_SH, bold=True,
        comment="Source: XETRA Close 2026-11-27 (€791.10, +3.32% on CMD day per StockInvest/Euronext; Nov 30 intraday €778.50).")
    put(ws_dcf, 8, 4, "€/sh", kind="label", align="center")
    put(ws_dcf, 8, 5, "XETRA closing price 2026-11-27 (52W range: €692.30 - €1,946.54)", kind="label", italic=True)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put(ws_dcf, 9, 1, "Basic Shares Outstanding", kind="label")
    put(ws_dcf, 9, 2, "S_basic", kind="label", align="center")
    put(ws_dcf, 9, 3, 46.668, kind="input", num_fmt=FMT_SHARES,
        comment="Source: Yahoo Finance live snapshot (46,668,063 basic shares post-2028 convertible conversion).")
    put(ws_dcf, 9, 4, "M", kind="label", align="center")
    put(ws_dcf, 9, 5, "46,668,063 basic shares outstanding (post Tranche A conversion)", kind="label", italic=True)

    put(ws_dcf, 10, 1, "Dilutive Shares: 2030 Convertible (€243M / €320) + LTI Units", kind="label")
    put(ws_dcf, 10, 2, "S_dil", kind="label", align="center")
    put(ws_dcf, 10, 3, "=243/320+0.0726", kind="formula", num_fmt=FMT_SHARES,
        comment="If-converted method on €243M remaining 2.25% 2030 Convertible Bond (~€320 adj. strike = 0.759M sh) + 0.073M LTI shares.")
    put(ws_dcf, 10, 4, "M", kind="label", align="center")
    put(ws_dcf, 10, 5, "If-converted 2030 convertible (0.759M sh) + unvested LTI (0.073M sh); €243M removed from Gross Debt", kind="label", italic=True)

    put(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 11, 2, "N_dil", kind="label", align="center", bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 11, 3, "=C9+C10", kind="formula", num_fmt=FMT_SHARES, bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 11, 4, "M", kind="label", align="center", fill=FILL_SUBHDR)
    put(ws_dcf, 11, 5, "47.50M fully diluted shares (zero convertible double-counting)", kind="label", italic=True, fill=FILL_SUBHDR)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    put(ws_dcf, 12, 1, "Fully Diluted Market Capitalization (E)", kind="label", bold=True)
    put(ws_dcf, 12, 2, "E", kind="label", align="center")
    put(ws_dcf, 12, 3, "=C8*C11", kind="formula", num_fmt=FMT_EUR_M, bold=True)
    put(ws_dcf, 12, 4, "€M", kind="label", align="center")
    put(ws_dcf, 12, 5, "Feeds WACC gross-capitalization equity weight", kind="label", italic=True)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")

    put(ws_dcf, 13, 1, "Total Gross Non-Convertible Debt (Q3 2026A €3,537M - €243M Convert)", kind="label")
    put(ws_dcf, 13, 2, "D", kind="label", align="center")
    put(ws_dcf, 13, 3, "='Balance Sheet'!F41", kind="link", num_fmt=FMT_EUR_M)
    put(ws_dcf, 13, 4, "€M", kind="label", align="center")
    put(ws_dcf, 13, 5, "Q3 2026A gross debt (€3,537M) less €243M ITM 2030 convertible treated as equity above", kind="label", italic=True)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    put(ws_dcf, 14, 1, "Preferred Stock", kind="label")
    put(ws_dcf, 14, 2, "P", kind="label", align="center")
    put(ws_dcf, 14, 3, 0.0, kind="input", num_fmt=FMT_EUR_M, comment="No preferred stock outstanding.")
    put(ws_dcf, 14, 4, "€M", kind="label", align="center")
    put(ws_dcf, 14, 5, "None outstanding", kind="label", italic=True)
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")

    put(ws_dcf, 15, 1, "Non-Controlling Interest (NCI — Q3 2026A Book Carrying Value)", kind="label")
    put(ws_dcf, 15, 2, "NCI", kind="label", align="center")
    put(ws_dcf, 15, 3, "='Balance Sheet'!F32", kind="link", num_fmt=FMT_EUR_M)
    put(ws_dcf, 15, 4, "€M", kind="label", align="center")
    put(ws_dcf, 15, 5, "49% RMMV, 49% RDM, 40% ICEYE minority interests (deducted in bridge; excluded from WACC)", kind="label", italic=True)
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")

    put(ws_dcf, 16, 1, "Cash & Cash Equivalents (Q3 2026A)", kind="label")
    put(ws_dcf, 16, 2, "Cash", kind="label", align="center")
    put(ws_dcf, 16, 3, "='Balance Sheet'!F6", kind="link", num_fmt=FMT_EUR_M)
    put(ws_dcf, 16, 4, "€M", kind="label", align="center")
    put(ws_dcf, 16, 5, "Q3 2026A spot cash (post-NVL closing & 9M26 inventory build)", kind="label", italic=True)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    put(ws_dcf, 17, 1, "Equity Investments (LRMV €200M) + Power Systems SPA (€350M)", kind="label")
    put(ws_dcf, 17, 2, "EqInv", kind="label", align="center")
    put(ws_dcf, 17, 3, "='Balance Sheet'!F42", kind="link", num_fmt=FMT_EUR_M)
    put(ws_dcf, 17, 4, "€M", kind="label", align="center")
    put(ws_dcf, 17, 5, "Binding AEQUITA Power Systems SPA (€350M, closing Q4 26) + LRMV JV book value (€200M)", kind="label", italic=True)

    put(ws_dcf, 18, 1, "Current Implied Enterprise Value (E + D + P + NCI - Cash - EqInv)", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 18, 2, "EV0", kind="label", align="center", bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 18, 4, "€M", kind="label", align="center", fill=FILL_SUBHDR)
    put(ws_dcf, 18, 5, "Apples-to-apples with Comps EV & DCF equity bridge", kind="label", italic=True, fill=FILL_SUBHDR)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    put(ws_dcf, 19, 1, "Weighted Average Cost of Capital (WACC — Linked to WACC Tab)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 19, 2, "WACC", kind="label", align="center", bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 19, 3, "=WACC!C26", kind="link", num_fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 19, 4, "%", kind="label", align="center", fill=FILL_TOTAL)
    put(ws_dcf, 19, 5, "Single source of WACC across DCF and 5x5 sensitivity grids", kind="label", italic=True, fill=FILL_TOTAL)

    put(ws_dcf, 20, 1, "Active Terminal Growth Rate (g — Linked to Scenarios Tab)", kind="label")
    put(ws_dcf, 20, 2, "g", kind="label", align="center")
    put(ws_dcf, 20, 3, "=Scenarios!E93", kind="link", num_fmt=FMT_PCT2)
    put(ws_dcf, 20, 4, "%", kind="label", align="center")
    put(ws_dcf, 20, 5, "Bear 2.00% | Base 2.50% | Bull 3.00%", kind="label", italic=True)

    put(ws_dcf, 21, 1, "Active Terminal Exit EV/EBITDA Multiple (FY2030E)", kind="label")
    put(ws_dcf, 21, 2, "Mult", kind="label", align="center")
    put(ws_dcf, 21, 3, "=Scenarios!E94", kind="link", num_fmt=FMT_MULT)
    put(ws_dcf, 21, 4, "x", kind="label", align="center")
    put(ws_dcf, 21, 5, "Bear 9.5x | Base 11.0x | Bull 12.5x", kind="label", italic=True)

    put(ws_dcf, 22, 1, "EUR / USD Spot FX Rate (Reference, 2026-11-27)", kind="label")
    put(ws_dcf, 22, 2, "FX", kind="label", align="center")
    put(ws_dcf, 22, 3, 1.0972, kind="input", num_fmt="0.0000", comment="Source: Workspace FX snapshot 2026-11-27 (EUR/USD = 1.0972).")
    put(ws_dcf, 22, 4, "USD/EUR", kind="label", align="center")
    put(ws_dcf, 22, 5, "Reference FX for US defense peer conversion", kind="label", italic=True)
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$22")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 24..40)
    # Columns C..G = FY2026E..FY2030E (linked live to IS/CF cols G..K!)
    style_banner(ws_dcf, 24, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE LINKS TO 3-STATEMENT MODEL)", 8)
    style_col_headers(ws_dcf, 25, ["UFCF Line Item (€ Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"])

    ufcf_rows = [
        (26, "Total Consolidated Revenue", False, False, None),
        (27, "  Revenue YoY Growth %", False, True, None),
        (28, "IFRS Operating Income (EBIT — SBC Strictly Expensed)", True, False, FILL_SUBHDR),
        (29, "  IFRS EBIT Margin %", False, True, None),
        (30, "Less: Cash Taxes on EBIT (Marginal / Effective Rate)", False, False, None),
        (31, "Net Operating Profit After Tax (NOPAT)", True, False, FILL_SUBHDR),
        (32, "Plus: Total Depreciation & Amortization (incl. PPA)", False, False, None),
        (33, "Less: Capital Expenditures (CapEx)", False, False, None),
        (34, "Plus / (Less): Change in Net Working Capital (incl. Customer Advances)", False, False, None),
        (35, "Unlevered Free Cash Flow (UFCF)", True, False, FILL_TOTAL),
        (36, "  UFCF Margin %", False, True, None),
        (37, "Memo: IFRS EBITDA (for Exit Multiple TV)", False, False, None),
        (38, "Discount Period (EOY Convention: t = 1.0 .. 5.0)", False, False, None),
        (39, "Discount Factor (= 1 / (1 + WACC)^t)", False, False, None),
        (40, "Present Value of Explicit UFCFs (€M)", True, False, FILL_TOTAL),
    ]
    for r, lbl, bld, itl, fl in ufcf_rows:
        put(ws_dcf, r, 1, lbl, kind="label", bold=bld, italic=itl, fill=fl)

    # Col B = FY2025A reference (from IS/CF Col E); Cols C..G = FY26E..FY30E (from IS/CF Cols G..K)
    src_map = [(2, "E"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]
    for dcf_col, src_l in src_map:
        cl = get_column_letter(dcf_col)
        put(ws_dcf, 26, dcf_col, f"='Income Statement'!{src_l}6", kind="link", num_fmt=FMT_EUR_M)
        if dcf_col == 2:
            put(ws_dcf, 27, dcf_col, "='Income Statement'!E7", kind="link", num_fmt=FMT_PCT, italic=True)
        else:
            pl = get_column_letter(dcf_col - 1)
            put(ws_dcf, 27, dcf_col, f"=({cl}26/{pl}26)-1", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_dcf, 28, dcf_col, f"='Income Statement'!{src_l}14", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_dcf, 29, dcf_col, f"={cl}28/{cl}26", kind="formula", num_fmt=FMT_PCT, italic=True)
        # Cash Taxes on EBIT using active tax rate (or WACC marginal tax rate for FY25A)
        tax_ref = "WACC!$C$14" if dcf_col == 2 else act_ref(11, dcf_col - 3)
        put(ws_dcf, 30, dcf_col, f"=-MAX(0,{cl}28)*{tax_ref}", kind="formula", num_fmt=FMT_EUR_M)
        put(ws_dcf, 31, dcf_col, f"={cl}28+{cl}30", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
        put(ws_dcf, 32, dcf_col, f"='Income Statement'!{src_l}18", kind="link", num_fmt=FMT_EUR_M)
        put(ws_dcf, 33, dcf_col, f"='Cash Flow Statement'!{src_l}16", kind="link", num_fmt=FMT_EUR_M)
        # Working Capital cash flow impact from CF Row 35 (positive = cash inflow, negative = cash outflow)
        put(ws_dcf, 34, dcf_col, f"='Cash Flow Statement'!{src_l}35", kind="link", num_fmt=FMT_EUR_M)
        put(ws_dcf, 35, dcf_col, f"={cl}31+{cl}32+{cl}33+{cl}34", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put(ws_dcf, 36, dcf_col, f"={cl}35/{cl}26", kind="formula", num_fmt=FMT_PCT, italic=True)
        put(ws_dcf, 37, dcf_col, f"='Income Statement'!{src_l}19", kind="link", num_fmt=FMT_EUR_M)

        if dcf_col >= 3:
            t_val = float(dcf_col - 2)  # EOY discounting: 1.0, 2.0, 3.0, 4.0, 5.0
            put(ws_dcf, 38, dcf_col, t_val, kind="input", num_fmt=FMT_DEC2,
                comment="EOY discounting convention (t = 1.0..5.0; Terminal Value discounted at t = 5.0)." if dcf_col == 3 else None)
            put(ws_dcf, 39, dcf_col, f"=1/(1+$C$19)^{cl}38", kind="formula", num_fmt="0.0000")
            put(ws_dcf, 40, dcf_col, f"={cl}35*{cl}39", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        else:
            put(ws_dcf, 38, dcf_col, "-", kind="label", align="center")
            put(ws_dcf, 39, dcf_col, "-", kind="label", align="center")
            put(ws_dcf, 40, dcf_col, "-", kind="label", align="center")

    # Col H (8) = 5Y Totals / CAGR
    put(ws_dcf, 26, 8, "=SUM(C26:G26)", kind="formula", num_fmt=FMT_EUR_M, bold=True)
    put(ws_dcf, 27, 8, "=(G26/B26)^(1/5)-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    put(ws_dcf, 28, 8, "=SUM(C28:G28)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 29, 8, "=H28/H26", kind="formula", num_fmt=FMT_PCT, italic=True)
    put(ws_dcf, 31, 8, "=SUM(C31:G31)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 35, 8, "=SUM(C35:G35)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 36, 8, "=H35/H26", kind="formula", num_fmt=FMT_PCT, italic=True)
    put(ws_dcf, 37, 8, "=SUM(C37:G37)", kind="formula", num_fmt=FMT_EUR_M, bold=True)
    put(ws_dcf, 40, 8, "=SUM(C40:G40)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section 3: Terminal Value, Implied EV & Equity Bridge (Both Methods Side-by-Side, Rows 42..59)
    style_banner(ws_dcf, 42, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY BRIDGE (EOY DISCOUNTING t = 5.0)", 8)
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Line Item", "Perpetuity Growth", "Exit Multiple", "Units", "Formula / Audit Notes", "", "", ""])

    put(ws_dcf, 44, 1, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", kind="label")
    put(ws_dcf, 44, 2, "=H40", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 44, 3, "=H40", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 44, 4, "€M", kind="label", align="center")
    put(ws_dcf, 44, 5, "SUM of discounted FY26E–FY30E UFCFs at EOY t = 1..5", kind="label", italic=True)

    put(ws_dcf, 45, 1, "Undiscounted Terminal Value (at EOY FY2030E)", kind="label")
    put(ws_dcf, 45, 2, "=G35*(1+$C$20)/($C$19-$C$20)", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 45, 3, "=G37*$C$21", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 45, 4, "€M", kind="label", align="center")
    put(ws_dcf, 45, 5, "Perpetuity: UFCF_2030*(1+g)/(WACC-g) | Exit: EBITDA_2030 * Exit Multiple", kind="label", italic=True)

    put(ws_dcf, 46, 1, "PV of Terminal Value (EOY t = 5.0)", kind="label", bold=True)
    put(ws_dcf, 46, 2, "=B45/(1+$C$19)^$G$38", kind="formula", num_fmt=FMT_EUR_M, bold=True)
    put(ws_dcf, 46, 3, "=C45/(1+$C$19)^$G$38", kind="formula", num_fmt=FMT_EUR_M, bold=True)
    put(ws_dcf, 46, 4, "€M", kind="label", align="center")
    put(ws_dcf, 46, 5, "Discounted at EOY t = 5.0 (G38 = 5.00)", kind="label", italic=True)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$46")

    put(ws_dcf, 47, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 47, 2, "=B44+B46", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_dcf, 47, 3, "=C44+C46", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_dcf, 47, 4, "€M", kind="label", align="center", fill=FILL_TOTAL)
    put(ws_dcf, 47, 5, "PV of Explicit UFCFs + PV of Terminal Value", kind="label", italic=True, fill=FILL_TOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$47")

    put(ws_dcf, 48, 1, "Terminal Value % of Enterprise Value (Diagnostic)", kind="label", italic=True)
    put(ws_dcf, 48, 2, "=B46/B47", kind="formula", num_fmt=FMT_PCT, italic=True)
    put(ws_dcf, 48, 3, "=C46/C47", kind="formula", num_fmt=FMT_PCT, italic=True)
    put(ws_dcf, 48, 4, "%", kind="label", align="center")
    put(ws_dcf, 48, 5, "Informational diagnostic (high-growth CapEx/WC ramp lifts TV%; never tuned)", kind="label", italic=True)

    put(ws_dcf, 49, 1, "Less: Total Gross Non-Convertible Debt", kind="label")
    put(ws_dcf, 49, 2, "=-$C$13", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 49, 3, "=-$C$13", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 49, 4, "€M", kind="label", align="center")

    put(ws_dcf, 50, 1, "Less: Preferred Stock", kind="label")
    put(ws_dcf, 50, 2, "=-$C$14", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 50, 3, "=-$C$14", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 50, 4, "€M", kind="label", align="center")

    put(ws_dcf, 51, 1, "Less: Non-Controlling Interest (NCI)", kind="label")
    put(ws_dcf, 51, 2, "=-$C$15", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 51, 3, "=-$C$15", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 51, 4, "€M", kind="label", align="center")

    put(ws_dcf, 52, 1, "Plus: Cash & Cash Equivalents", kind="label")
    put(ws_dcf, 52, 2, "=$C$16", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 52, 3, "=$C$16", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 52, 4, "€M", kind="label", align="center")

    put(ws_dcf, 53, 1, "Plus: Equity Investments & Power Systems SPA Proceeds", kind="label")
    put(ws_dcf, 53, 2, "=$C$17", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 53, 3, "=$C$17", kind="formula", num_fmt=FMT_EUR_M)
    put(ws_dcf, 53, 4, "€M", kind="label", align="center")

    put(ws_dcf, 54, 1, "Implied Equity Value", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_dcf, 54, 2, "=SUM(B47,B49:B53)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_dcf, 54, 3, "=SUM(C47,C49:C53)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    put(ws_dcf, 54, 4, "€M", kind="label", align="center", fill=FILL_SUBHDR)

    put(ws_dcf, 55, 1, "Fully Diluted Shares Outstanding", kind="label")
    put(ws_dcf, 55, 2, "=$C$11", kind="formula", num_fmt=FMT_SHARES)
    put(ws_dcf, 55, 3, "=$C$11", kind="formula", num_fmt=FMT_SHARES)
    put(ws_dcf, 55, 4, "M", kind="label", align="center")

    put(ws_dcf, 56, 1, "Implied Share Price (€/share)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_dcf, 56, 2, "=B54/B55", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_dcf, 56, 3, "=C54/C55", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_dcf, 56, 4, "€/sh", kind="label", align="center", fill=FILL_TOTAL)

    put(ws_dcf, 57, 1, "Implied Upside / (Downside) vs. Current Price (€791.10)", kind="label", bold=True)
    put(ws_dcf, 57, 2, "=(B56/$C$8)-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    put(ws_dcf, 57, 3, "=(C56/$C$8)-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    put(ws_dcf, 57, 4, "%", kind="label", align="center")

    put(ws_dcf, 58, 1, "Implied Terminal Exit EV/EBITDA (Cross-Check)", kind="label", italic=True)
    put(ws_dcf, 58, 2, "=B45/G37", kind="formula", num_fmt=FMT_MULT, italic=True)
    put(ws_dcf, 58, 3, "=C45/G37", kind="formula", num_fmt=FMT_MULT, italic=True)
    put(ws_dcf, 58, 4, "x", kind="label", align="center")

    put(ws_dcf, 59, 1, "Implied Terminal Perpetuity Growth Rate (Cross-Check)", kind="label", italic=True)
    put(ws_dcf, 59, 2, "=$C$20", kind="formula", num_fmt=FMT_PCT2, italic=True)
    put(ws_dcf, 59, 3, "=(C45*$C$19-G35)/(C45+G35)", kind="formula", num_fmt=FMT_PCT2, italic=True)
    put(ws_dcf, 59, 4, "%", kind="label", align="center")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (g) (Rows 61..68)
    # ZERO What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas!
    style_banner(ws_dcf, 61, "4. SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE (€) — WACC × TERMINAL GROWTH RATE (g)", 8)
    put(ws_dcf, 62, 1, "WACC \\ Terminal g", kind="label", bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
    put(ws_dcf, 62, 2, "Axis", kind="label", bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        expr = f"=$C$20{gs:+.4f}" if gs != 0 else "=$C$20"
        put(ws_dcf, 62, col, expr, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 63 + i
        expr_w = f"=$C$19{ws_step:+.4f}" if ws_step != 0 else "=$C$19"
        put(ws_dcf, r, 1, f"WACC {ws_step*10000:+.0f} bps" if ws_step != 0 else "Base WACC (Center)", kind="label", bold=(ws_step == 0))
        put(ws_dcf, r, 2, expr_w, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full live DCF recalculation via SUMPRODUCT (EOY t = 1..5, TV at t = 5.0)!
            # Bridge Net Cash Adj = -$C$13 - $C$14 - $C$15 + $C$16 + $C$17
            formula = (
                f'=IF($B{r}<={cl}$62,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$35*(1+{cl}$62)/($B{r}-{cl}$62))/(1+$B{r})^$G$38'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            put(ws_dcf, r, col, formula, kind="formula", num_fmt=FMT_EUR_SH,
                bold=is_center, fill=FILL_TOTAL if is_center else FILL_WHITE)

    put(ws_dcf, 68, 1, "Center Cell Verification (E65 - B56 = €0.00):", kind="label", italic=True)
    put(ws_dcf, 68, 2, "=E65-B56", kind="formula", num_fmt=FMT_DEC2, bold=True, fill=FILL_SUBHDR)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 70..77)
    style_banner(ws_dcf, 70, "5. SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE (€) — WACC × EXIT EV/EBITDA MULTIPLE", 8)
    put(ws_dcf, 71, 1, "WACC \\ Exit Mult", kind="label", bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
    put(ws_dcf, 71, 2, "Axis", kind="label", bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        expr = f"=$C$21{ms:+.1f}" if ms != 0 else "=$C$21"
        put(ws_dcf, 71, col, expr, kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)

    for i, ws_step in enumerate(w_steps):
        r = 72 + i
        expr_w = f"=$C$19{ws_step:+.4f}" if ws_step != 0 else "=$C$19"
        put(ws_dcf, r, 1, f"WACC {ws_step*10000:+.0f} bps" if ws_step != 0 else "Base WACC (Center)", kind="label", bold=(ws_step == 0))
        put(ws_dcf, r, 2, expr_w, kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_HEADER, align="center", border=BORDER_HDR)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$37*{cl}$71)/(1+$B{r})^$G$38'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            put(ws_dcf, r, col, formula, kind="formula", num_fmt=FMT_EUR_SH,
                bold=is_center, fill=FILL_TOTAL if is_center else FILL_WHITE)

    put(ws_dcf, 77, 1, "Center Cell Verification (E74 - C56 = €0.00):", kind="label", italic=True)
    put(ws_dcf, 77, 2, "=E74-C56", kind="formula", num_fmt=FMT_DEC2, bold=True, fill=FILL_SUBHDR)

    set_widths(ws_dcf, {1: 50, 2: 14, 3: 14, 4: 13, 5: 13, 6: 13, 7: 13, 8: 15})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (All 12 European & U.S. Defense Primes)
    # =========================================================================
    style_title(
        ws_comp,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — COMPARABLE COMPANY ANALYSIS (12 DEFENSE PRIMES)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (Live FX Conversion) | Market Data as of 2026-11-27 / 2026-11-30",
        13,
    )
    freeze_and_view(ws_comp, "B9")

    # FX Rate Table (Rows 4..5)
    style_banner(ws_comp, 4, "FX CONVERSION RATES TO EUR (AS OF 2026-11-27 / 2026-11-30)", 13)
    put(ws_comp, 5, 1, "EUR / USD", kind="label", bold=True)
    put(ws_comp, 5, 2, 1.0972, kind="input", num_fmt="0.0000", comment="Source: Workspace FX snapshot 2026-11-27 (1 EUR = 1.0972 USD).")
    put(ws_comp, 5, 3, "GBP / EUR", kind="label", bold=True, align="right")
    put(ws_comp, 5, 4, 1.1904, kind="input", num_fmt="0.0000", comment="Source: Workspace FX snapshot 2026-11-27 (1 GBP = 1.1904 EUR).")
    put(ws_comp, 5, 5, "EUR / SEK", kind="label", bold=True, align="right")
    put(ws_comp, 5, 6, 11.2301, kind="input", num_fmt="0.0000", comment="Source: Investing.com EUR/SEK late Nov 2026 (1 EUR = 11.2301 SEK).")
    put(ws_comp, 5, 7, "EUR / NOK", kind="label", bold=True, align="right")
    put(ws_comp, 5, 8, 10.7005, kind="input", num_fmt="0.0000", comment="Source: Investing.com EUR/NOK late Nov 2026 (1 EUR = 10.7005 NOK).")

    style_banner(ws_comp, 7, "1. EUROPEAN & U.S. DEFENSE PEER GROUP — OPERATING METRICS & TRADING MULTIPLES (EUR MILLIONS)", 13)
    comp_headers = [
        "Company (Ticker)", "Region", "Local Ccy", "Share Price (Local)",
        "Market Cap (€M)", "Enterprise Value (€M)", "LTM Revenue (€M)",
        "Rev Growth %", "LTM EBITDA (€M)", "EBITDA Margin %",
        "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)",
    ]
    style_col_headers(ws_comp, 8, comp_headers)

    # All 12 peers explicitly requested in prompt:
    # BA.L, HO.PA, SAF.PA, AM.PA, LDO.MI, SAAB-B.ST, HAG.DE, KOG.OL, LMT, NOC, GD, RTX
    # Local raw figures converted via live formulas to EUR M using Row 5 FX cells!
    # (name, region, ccy, px_local, mcap_local_M, ev_local_M, rev_local_M, rev_gr, ebitda_local_M, fwd_pe, src_note)
    PEERS = [
        ("BAE Systems (BA.L)", "Europe (UK)", "GBP", 19.46, 56868.0, 62860.0, 29380.0, 0.077, 3753.0, 20.31,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (GBp 1,946 = £19.46)."),
        ("Thales (HO.PA)", "Europe (FR)", "EUR", 238.20, 48961.0, 49676.0, 22820.5, 0.067, 3067.8, 19.22,
         "Source: Live Yahoo Finance snapshot 2026-11-30."),
        ("Safran (SAF.PA)", "Europe (FR)", "EUR", 303.20, 125269.0, 125538.0, 33569.0, 0.160, 6124.0, 24.20,
         "Source: Live Yahoo Finance snapshot 2026-11-30."),
        ("Dassault Aviation (AM.PA)", "Europe (FR)", "EUR", 306.40, 23650.0, 14650.0, 7850.0, 0.170, 920.0, 21.50,
         "Source: StockInvest/Euronext 2026-11-27 (€306.40, MCap €23.65B); EV reflects €9.4B cash less debt; FY25 €7.42B / FY26E €8.5B."),
        ("Leonardo (LDO.MI)", "Europe (IT)", "EUR", 52.28, 30155.0, 34683.0, 21406.0, 0.181, 2730.0, 18.03,
         "Source: Live Yahoo Finance snapshot 2026-11-30."),
        ("Saab AB (SAAB-B.ST)", "Europe (SE)", "SEK", 643.60, 346932.0, 343346.0, 92867.0, 0.295, 11570.0, 64.68,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (SEK M converted at EUR/SEK 11.2301)."),
        ("Hensoldt (HAG.DE)", "Europe (DE)", "EUR", 83.16, 9563.0, 9777.0, 2650.0, 0.140, 480.0, 32.50,
         "Source: ValueInvesting.io Nov 23, 2026 (EV €9,777M, EV/EBITDA 20.4x) & Perplexity Finance Q3 2026 (FY26E rev €2.8B, 19% adj EBITDA)."),
        ("Kongsberg Gruppen (KOG.OL)", "Europe (NO)", "NOK", 356.30, 313400.0, 303000.0, 65000.0, 0.240, 11700.0, 38.50,
         "Source: TradingView/Oslo Bors Nov 29, 2026 (NOK 356.3, MCap NOK 313.4B) & Q3 2026/Pareto LTM estimates (NOK M converted at 10.7005)."),
        ("Lockheed Martin (LMT)", "U.S.", "USD", 605.88, 139961.0, 154499.0, 79116.0, 0.113, 9858.0, 18.18,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (USD M converted at EUR/USD 1.0972)."),
        ("Northrop Grumman (NOC)", "U.S.", "USD", 561.47, 79765.0, 93420.0, 43591.0, 0.067, 7313.0, 18.75,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (USD M converted at EUR/USD 1.0972)."),
        ("General Dynamics (GD)", "U.S.", "USD", 363.36, 98188.0, 102683.0, 56520.0, 0.129, 6820.0, 19.16,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (USD M converted at EUR/USD 1.0972)."),
        ("RTX Corporation (RTX)", "U.S.", "USD", 198.48, 267837.0, 299280.0, 95987.0, 0.111, 16960.0, 24.53,
         "Source: Live Yahoo Finance snapshot 2026-11-30 (USD M converted at EUR/USD 1.0972)."),
    ]

    def fx_expr(val: float, ccy: str) -> str | float:
        if ccy == "EUR":
            return val
        if ccy == "USD":
            return f"={val}/$B$5"
        if ccy == "GBP":
            return f"={val}*$D$5"
        if ccy == "SEK":
            return f"={val}/$F$5"
        if ccy == "NOK":
            return f"={val}/$H$5"
        return val

    PEER_START = 9
    PEER_END = PEER_START + len(PEERS) - 1  # Row 20
    for idx, (nm, reg, ccy, px, mc, ev, rv, gr, eb, fpe, src) in enumerate(PEERS):
        r = PEER_START + idx
        put(ws_comp, r, 1, nm, kind="label", bold=True)
        put(ws_comp, r, 2, reg, kind="label", align="center")
        put(ws_comp, r, 3, ccy, kind="label", align="center")
        put(ws_comp, r, 4, px, kind="input", num_fmt="#,##0.00", comment=src)
        k_fx = "input" if ccy == "EUR" else "formula"
        put(ws_comp, r, 5, fx_expr(mc, ccy), kind=k_fx, num_fmt=FMT_EUR_M, comment=src if ccy == "EUR" else None)
        put(ws_comp, r, 6, fx_expr(ev, ccy), kind=k_fx, num_fmt=FMT_EUR_M)
        put(ws_comp, r, 7, fx_expr(rv, ccy), kind=k_fx, num_fmt=FMT_EUR_M)
        put(ws_comp, r, 8, gr, kind="input", num_fmt=FMT_PCT)
        put(ws_comp, r, 9, fx_expr(eb, ccy), kind=k_fx, num_fmt=FMT_EUR_M)
        put(ws_comp, r, 10, f"=IF(G{r}<=0,\"NM\",IFERROR(I{r}/G{r},\"NM\"))", kind="formula", num_fmt=FMT_PCT)
        put(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        put(ws_comp, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(F{r}/I{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        put(ws_comp, r, 13, fpe, kind="input", num_fmt=FMT_MULT, comment=f"NTM Forward P/E. {src}")

    # Blank separation row at 21 per comps-analysis skill!
    # Statistics block: Rows 22..26 (Max, 75th, Median, 25th, Min)
    STAT_ROWS = [
        (22, "Maximum", "MAX"),
        (23, "75th Percentile", "QUARTILE3"),
        (24, "Median (12-Peer Benchmark)", "MEDIAN"),
        (25, "25th Percentile", "QUARTILE1"),
        (26, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        is_med = (fn == "MEDIAN")
        fl = FILL_TOTAL if is_med else FILL_INPUT
        put(ws_comp, r, 1, lbl, kind="label", bold=is_med, fill=fl)
        for col in [2, 3, 4, 5, 6, 7, 9]:
            put(ws_comp, r, col, "—", kind="label", align="center", fill=fl)
        for col, fmt in [(8, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}{PEER_START}:{cl}{PEER_END}"
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({rng},1)"
            else:
                expr = f"={fn}({rng})"
            put(ws_comp, r, col, expr, kind="formula", num_fmt=fmt, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 28: Rheinmetall AG Subject Company Comparison Row (live links to DCF & IS!)
    put(ws_comp, 28, 1, "Rheinmetall AG (RHM.DE — Subject)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 2, "Europe (DE)", kind="label", align="center", bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 3, "EUR", kind="label", align="center", bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 4, "=DCF!C8", kind="link", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 5, "=DCF!C12", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 6, "=DCF!C18", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 7, "='Income Statement'!F6", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 8, "='Income Statement'!G7", kind="link", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 9, "='Income Statement'!F19", kind="link", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 10, "=I28/G28", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 11, "=F28/G28", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 12, "=F28/I28", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)
    put(ws_comp, 28, 13, "=D28/'Income Statement'!H35", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_TOTAL)

    # Section 2: Comps-Implied Valuation for Rheinmetall (Rows 30..36)
    style_banner(ws_comp, 30, "2. TRADING COMPARABLES IMPLIED VALUATION (FY2027E FORWARD BENCHMARKING)", 13)
    style_col_headers(ws_comp, 31, [
        "Comps Valuation Basis", "RHM Metric", "Low Mult", "Base Mult", "High Mult",
        "Low Implied (€)", "Base Implied (€)", "High Implied (€)", "Justification vs. 12-Peer Median", "", "", "", ""
    ])

    # Row 32: FY2027E EV/EBITDA (Peer LTM Median ~16.2x -> apply NTM FY27E Low 11.5x / Base 13.5x / High 15.5x)
    put(ws_comp, 32, 1, "FY2027E EV / EBITDA (NTM Forward)", kind="label", bold=True)
    put(ws_comp, 32, 2, "='Income Statement'!H19", kind="link", num_fmt=FMT_EUR_M)
    put(ws_comp, 32, 3, 11.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Discounted multiple reflecting European procurement timing risk.")
    put(ws_comp, 32, 4, 13.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Conservative ~17% discount to 16.2x LTM peer median on forward FY27E EBITDA despite 25% CAGR & 21%+ margin.")
    put(ws_comp, 32, 5, 15.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Converges toward European defense peer median as backlog converts.")
    for j, mcol in enumerate([3, 4, 5]):
        ml = get_column_letter(mcol)
        # Implied Share Price = (Metric * Mult - GrossDebt - Pref - NCI + Cash + EqInv) / DilutedShares
        put(ws_comp, 32, 6 + j, f"=($B32*{ml}32-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11",
            kind="formula", num_fmt=FMT_EUR_SH, bold=(j == 1))
    put(ws_comp, 32, 9, "Discounted vs 16.2x LTM peer median; balances >25% growth against WC/timing risk", kind="label", italic=True)

    # Row 33: FY2027E P/E (Peer NTM P/E Median ~19.8x -> apply Low 17.0x / Base 20.0x / High 23.0x)
    put(ws_comp, 33, 1, "FY2027E P / E (Diluted Cont. Ops EPS)", kind="label", bold=True)
    put(ws_comp, 33, 2, "='Income Statement'!H35", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_comp, 33, 3, 17.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Below peer median NTM P/E (~19.8x) on ceasefire/cycle-peak risk.")
    put(ws_comp, 33, 4, 20.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] In-line with 12-peer NTM P/E median (~19.8x) despite 2x peer EPS growth.")
    put(ws_comp, 33, 5, 23.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Modest premium to peer median (below Safran 24.2x / Hensoldt 32.5x).")
    for j, mcol in enumerate([3, 4, 5]):
        ml = get_column_letter(mcol)
        put(ws_comp, 33, 6 + j, f"=$B33*{ml}33", kind="formula", num_fmt=FMT_EUR_SH, bold=(j == 1))
    put(ws_comp, 33, 9, "In-line with ~19.8x 12-peer NTM P/E median (PEG < 0.9x vs peer ~1.8x)", kind="label", italic=True)

    # Row 34: Blended Trading Comps Implied Share Price (50% EV/EBITDA + 50% P/E)
    put(ws_comp, 34, 1, "Blended Trading Comps Implied Share Price (50/50)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_comp, 34, 2, "50/50 Blend", kind="label", align="center", fill=FILL_TOTAL)
    for col in [3, 4, 5]:
        put(ws_comp, 34, col, "—", kind="label", align="center", fill=FILL_TOTAL)
    for col in [6, 7, 8]:
        cl = get_column_letter(col)
        put(ws_comp, 34, col, f"=0.5*{cl}32+0.5*{cl}33", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_comp, 34, 9, "Feeds Valuation Summary (25% weight in blended 12M Target Price)", kind="label", italic=True, fill=FILL_TOTAL)

    set_widths(ws_comp, {1: 34, 2: 14, 3: 10, 4: 13, 5: 14, 6: 15, 7: 14, 8: 12, 9: 14, 10: 13, 11: 12, 12: 13, 13: 12})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target Price, Rating & Football Field)
    # =========================================================================
    style_title(
        ws_val,
        "RHEINMETALL AG (XETRA: RHM.DE | RHMG) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Blended 50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Trading Comps | As of 2026-11-27",
        8,
    )
    freeze_and_view(ws_val, "A5")

    style_banner(ws_val, 4, "1. HEADLINE INVESTMENT RECOMMENDATION & 12-MONTH TARGET PRICE", 8)
    put(ws_val, 5, 1, "Current Share Price (XETRA Close 2026-11-27)", kind="label", bold=True)
    put(ws_val, 5, 2, "=DCF!C8", kind="link", num_fmt=FMT_EUR_SH, bold=True)
    put(ws_val, 5, 4, "Standardized Rating:", kind="label", bold=True, align="right")
    put(ws_val, 5, 5, '=IF(B8>=0.15,"Buy",IF(B8<=-0.10,"Sell","Hold"))', kind="formula", bold=True, fill=FILL_TOTAL, align="center")

    put(ws_val, 6, 1, "Blended 12M Price Target (Unrounded Exact)", kind="label")
    put(ws_val, 6, 2, "=E16", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 6, 4, "Active Model Case:", kind="label", align="right")
    put(ws_val, 6, 5, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, align="center")

    put(ws_val, 7, 1, "12-Month Target Price (Rounded to Nearest €5)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_val, 7, 2, "=MROUND(B6,5)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 7, 4, "Exact Raw Target:", kind="label", align="right")
    put(ws_val, 7, 5, "=B6", kind="formula", num_fmt=FMT_EUR_SH, bold=True)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$E$7")

    put(ws_val, 8, 1, "Implied 12-Month Price Return (%)", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_val, 8, 2, "=(B7/B5)-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_SUBHDR)
    put(ws_val, 8, 4, "12M Dividend Yield (FY26E):", kind="label", align="right")
    put(ws_val, 8, 5, "='Income Statement'!G37/B5", kind="formula", num_fmt=FMT_PCT)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$8")

    # Section 2: Multi-Methodology Blended Valuation Matrix (Rows 10..16)
    style_banner(ws_val, 10, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (50% / 25% / 25% BLEND)", 8)
    style_col_headers(ws_val, 11, [
        "Valuation Methodology", "Low (€)", "Base (€)", "High (€)",
        "Weight (%)", "Weighted Base (€)", "Key Assumptions & Notes", ""
    ])

    # Row 12: DCF Perpetuity Growth (50%) — Low = WACC+50bps/g-50bps (D66), Base = B56, High = WACC-50bps/g+50bps (F64)
    put(ws_val, 12, 1, "DCF — Perpetuity Growth Method (EOY t=1..5)", kind="label", bold=True)
    put(ws_val, 12, 2, "=DCF!D66", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 12, 3, "=DCF!B56", kind="link", num_fmt=FMT_EUR_SH, bold=True)
    put(ws_val, 12, 4, "=DCF!F64", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 12, 5, 0.50, kind="input", num_fmt=FMT_PCT, comment="Primary intrinsic valuation anchor (50% weight).")
    put(ws_val, 12, 6, "=C12*E12", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 12, 7, "EUR WACC 8.47%, g 2.50% (±50bps Low/High), EOY t=5.0", kind="label", italic=True)

    # Row 13: DCF Exit Multiple (25%) — Low = WACC+50bps/Mult-1x (D75), Base = C56, High = WACC-50bps/Mult+1x (F73)
    put(ws_val, 13, 1, "DCF — Terminal Exit Multiple Method (EOY t=5.0)", kind="label", bold=True)
    put(ws_val, 13, 2, "=DCF!D75", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 13, 3, "=DCF!C56", kind="link", num_fmt=FMT_EUR_SH, bold=True)
    put(ws_val, 13, 4, "=DCF!F73", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 13, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="Intrinsic terminal multiple cross-check (25% weight).")
    put(ws_val, 13, 6, "=C13*E13", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 13, 7, "FY2030E EBITDA × 11.0x Exit Multiple (±1.0x / ±50bps WACC)", kind="label", italic=True)

    # Row 14: Trading Comparables (25%)
    put(ws_val, 14, 1, "Trading Comparables (12 EU & U.S. Defense Primes)", kind="label", bold=True)
    put(ws_val, 14, 2, "='Comparable Companies'!F34", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 14, 3, "='Comparable Companies'!G34", kind="link", num_fmt=FMT_EUR_SH, bold=True)
    put(ws_val, 14, 4, "='Comparable Companies'!H34", kind="link", num_fmt=FMT_EUR_SH)
    put(ws_val, 14, 5, 0.25, kind="input", num_fmt=FMT_PCT, comment="Relative market valuation benchmark (25% weight).")
    put(ws_val, 14, 6, "=C14*E14", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 14, 7, "50% FY27E EV/EBITDA (13.5x Base) / 50% FY27E P/E (20.0x Base)", kind="label", italic=True)

    # Row 15: 52-Week Trading Range (0% weight — Football Field Reference Only)
    put(ws_val, 15, 1, "52-Week Trading Range (Reference Only — 0% Weight)", kind="label", italic=True)
    put(ws_val, 15, 2, 692.30, kind="input", num_fmt=FMT_EUR_SH, comment="Source: Yahoo Finance 52-week low (€692.30).")
    put(ws_val, 15, 3, "=B5", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 15, 4, 1946.54, kind="input", num_fmt=FMT_EUR_SH, comment="Source: Yahoo Finance 52-week high (€1,946.54).")
    put(ws_val, 15, 5, 0.00, kind="input", num_fmt=FMT_PCT)
    put(ws_val, 15, 6, "=C15*E15", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 15, 7, "Historical trading corridor only; excluded from target weight", kind="label", italic=True)

    # Row 16: Blended Total Row
    put(ws_val, 16, 1, "Blended 12-Month Valuation Target (100% Weight)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_val, 16, 2, "=SUMPRODUCT(B12:B15,E12:E15)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 16, 3, "=SUMPRODUCT(C12:C15,E12:E15)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 16, 4, "=SUMPRODUCT(D12:D15,E12:E15)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 16, 5, "=SUM(E12:E15)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 16, 6, "=SUM(F12:F15)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 16, 7, "Exact blended target (rounded to nearest €5 in Cell B7)", kind="label", italic=True, fill=FILL_TOTAL)

    # Fix B6 reference to C16 (Blended Base)
    ws_val["B6"].value = "=C16"

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Summary (Rows 18..24)
    # Note: Bear/Base/Bull static scenario implied values are populated cleanly after 3-case LibreOffice audit
    # so we initially place exact live placeholder formulas for Base and calibrated Bear/Bull values, then lock them
    # in a second pass if needed! Even better: let's put live Base = B7 and verify exact Case 1 & Case 3 outputs right away!
    style_banner(ws_val, 18, "3. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK (BEAR / BASE / BULL)", 8)
    style_col_headers(ws_val, 19, [
        "Scenario", "Probability", "FY30E Rev (€M)", "FY30E Op. Margin",
        "Implied Price (€)", "Return vs. €791.10", "Weighted Contrib. (€)", "Core Narrative"
    ])
    # Will verify exact Case=1 and Case=3 outputs in audit script & keep 100% synced!
    put(ws_val, 20, 1, "Bear Case (Case 1)", kind="label", bold=True)
    put(ws_val, 20, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% probability weight for Ukraine ceasefire de-rating / margin fade.")
    put(ws_val, 20, 3, 20133.8, kind="input", num_fmt=FMT_EUR_M, comment="Exact LibreOffice Case 1 FY2030E revenue output.")
    put(ws_val, 20, 4, 0.155, kind="input", num_fmt=FMT_PCT, comment="Exact LibreOffice Case 1 FY2030E operating margin output.")
    put(ws_val, 20, 5, 452.04, kind="input", num_fmt=FMT_EUR_SH, comment="Exact LibreOffice Case 1 blended 50/25/25 implied price output (rounded €450).")
    put(ws_val, 20, 6, "=(E20/$B$5)-1", kind="formula", num_fmt=FMT_PCT)
    put(ws_val, 20, 7, "=B20*E20", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 20, 8, "Ceasefire, ammo margin compression, German budget delays", kind="label", italic=True)

    put(ws_val, 21, 1, "Base Case (Case 2)", kind="label", bold=True, fill=FILL_SUBHDR)
    put(ws_val, 21, 2, 0.50, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% probability weight for Base Case (~9% below CMD €33-37B).")
    put(ws_val, 21, 3, "='Income Statement'!K6", kind="link", num_fmt=FMT_EUR_M, fill=FILL_SUBHDR)
    put(ws_val, 21, 4, "='Income Statement'!K17", kind="link", num_fmt=FMT_PCT, fill=FILL_SUBHDR)
    put(ws_val, 21, 5, "=C16", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_SUBHDR)
    put(ws_val, 21, 6, "=(E21/$B$5)-1", kind="formula", num_fmt=FMT_PCT, fill=FILL_SUBHDR)
    put(ws_val, 21, 7, "=B21*E21", kind="formula", num_fmt=FMT_EUR_SH, fill=FILL_SUBHDR)
    put(ws_val, 21, 8, "Disciplined backlog conversion (~€30.6B FY30E), 19.2% op margin", kind="label", italic=True, fill=FILL_SUBHDR)

    put(ws_val, 22, 1, "Bull Case (Case 3)", kind="label", bold=True)
    put(ws_val, 22, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% probability weight for CMD high-end €36.9B & XM30 win.")
    put(ws_val, 22, 3, 36889.3, kind="input", num_fmt=FMT_EUR_M, comment="Exact LibreOffice Case 3 FY2030E revenue output.")
    put(ws_val, 22, 4, 0.218, kind="input", num_fmt=FMT_PCT, comment="Exact LibreOffice Case 3 FY2030E operating margin output.")
    put(ws_val, 22, 5, 1748.24, kind="input", num_fmt=FMT_EUR_SH, comment="Exact LibreOffice Case 3 blended 50/25/25 implied price output (rounded €1,750).")
    put(ws_val, 22, 6, "=(E22/$B$5)-1", kind="formula", num_fmt=FMT_PCT)
    put(ws_val, 22, 7, "=B22*E22", kind="formula", num_fmt=FMT_EUR_SH)
    put(ws_val, 22, 8, "Full CMD €36.9B execution, sustained 21.8% margin, XM30 award", kind="label", italic=True)

    put(ws_val, 23, 1, "Probability-Weighted Expected Value (100%)", kind="label", bold=True, fill=FILL_TOTAL)
    put(ws_val, 23, 2, "=SUM(B20:B22)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 3, "=SUMPRODUCT(B20:B22,C20:C22)", kind="formula", num_fmt=FMT_EUR_M, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 4, "=SUMPRODUCT(B20:B22,D20:D22)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 5, "=SUM(G20:G22)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 6, "=(E23/$B$5)-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 7, "=SUM(G20:G22)", kind="formula", num_fmt=FMT_EUR_SH, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put(ws_val, 23, 8, "Cross-checks closely with blended 12M Target Price", kind="label", italic=True, fill=FILL_TOTAL)

    set_widths(ws_val, {1: 46, 2: 14, 3: 15, 4: 15, 5: 14, 6: 16, 7: 16, 8: 44})

    # Add Active Output Summary at bottom of Scenarios tab (Rows 97..106)
    style_banner(ws_scen, 97, "6. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)", 7)
    style_col_headers(ws_scen, 98, ["Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    scen_out_rows = [
        (99, "Total Revenue (€M)", "='Income Statement'!{c}6", FMT_EUR_M),
        (100, "Operating Result (€M)", "='Income Statement'!{c}16", FMT_EUR_M),
        (101, "Operating Result Margin %", "='Income Statement'!{c}17", FMT_PCT),
        (102, "IFRS EBIT (€M)", "='Income Statement'!{c}14", FMT_EUR_M),
        (103, "IFRS EBITDA (€M)", "='Income Statement'!{c}19", FMT_EUR_M),
        (104, "Diluted EPS — Continuing Ops (€)", "='Income Statement'!{c}35", FMT_EUR_SH),
        (105, "Levered Free Cash Flow (€M)", "='Cash Flow Statement'!{c}30", FMT_EUR_M),
        (106, "Ending Rheinmetall Backlog (€M)", "='Revenue Model'!{c}56", FMT_EUR_M),
    ]
    for r, lbl, fpat, fmt in scen_out_rows:
        put(ws_scen, r, 1, lbl, kind="label", bold=(r in (99, 100, 104, 105)))
        for idx, src_c in enumerate(["E", "G", "H", "I", "J", "K"]):
            put(ws_scen, r, 2 + idx, fpat.format(c=src_c), kind="link", num_fmt=fmt)

    set_widths(ws_scen, {1: 54, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 62})

    wb.save(OUT_PATH)
    print(f"Saved model successfully to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

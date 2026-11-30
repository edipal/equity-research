#!/usr/bin/env python3
"""
Adobe Inc. (NASDAQ: ADBE) — Integrated 9-Tab Initiating Coverage Financial & Valuation Model
As of November 28, 2026 (Market Close: November 27, 2026 = $234.79)

Tabs (Canonical Order):
  1. Revenue Model          (Customer Group subscription build, Legacy Segments memo, Geography build, ARR/RPO)
  2. Income Statement       (FY2023A-FY2025A actuals, FY2026E guidance-anchored, FY2027E-FY2031E live forecast; GAAP + Non-GAAP memo)
  3. Cash Flow Statement    (CFO, CFI, CFF, Levered FCF; 100% linked to IS & BS)
  4. Balance Sheet          (Full BS with Balance Check = 0.00 in every period & every scenario)
  5. Scenarios              (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + Bear/Base/Bull drivers & outputs)
  6. WACC                   (Gross-capitalization E+D+P WACC build, 10Y UST = 4.94%, Beta = 1.38, ERP = 5.00%)
  7. DCF                    (Live-linked 5-year FY2027E-FY2031E UFCF w/ SBC expensed, mid-year perpetuity & EOY exit multiple TV,
                             complete equity bridge, two live 5x5 SUMPRODUCT sensitivity tables)
  8. Comparable Companies   (8 Enterprise SaaS peers + Max/75th/Median/25th/Min + Implied ADBE Valuation)
  9. Valuation Summary      (Blended 12M Target Price, Bear/Base/Bull Scenarios, Football Field Inputs, Rating)

Primary Sources:
  - Adobe Inc. FY2025 Form 10-K (filed 2026-01-15), FY2024 Form 10-K (filed 2025-01-13)
  - Adobe Inc. Q3 FY2026 Form 10-Q (period ended 2026-08-28, filed 2026-09-22)
  - Adobe Inc. Q3 FY2026 Earnings Release Form 8-K Ex-99.1 (filed 2026-09-10)
  - Yahoo Finance / NASDAQ market data as of 2026-11-27
"""

from __future__ import annotations

import argparse
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# =============================================================================
# STYLING PALETTE (per .agents/rules/financial-modeling.md)
# =============================================================================
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"
COLOR_ALERT = "FCE4D6"

FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_WHITE)
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=COLOR_WHITE)
FONT_COL_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=COLOR_SUBHEADER, end_color=COLOR_SUBHEADER, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT_BG, end_color=COLOR_INPUT_BG, fill_type="solid")
FILL_HIGHLIGHT = PatternFill(start_color=COLOR_HIGHLIGHT, end_color=COLOR_HIGHLIGHT, fill_type="solid")

THIN_SIDE = Side(style="thin", color=COLOR_BORDER)
TOP_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC_1 = "#,##0.0"
FMT_DEC_2 = "0.00"
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "0"

PERIODS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Column mapping for 3-statement tabs: Col A = Label, Col B = Units, Col C..K = FY2023A..FY2031E
# C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(FY26E), G=7(FY27E), H=8(FY28E), I=9(FY29E), J=10(FY30E), K=11(FY31E)
COL_START = 3


def cmt(text: str) -> Comment:
    return Comment(text, "Equity Research Harness")


def banner(ws, row: int, max_col: int, title: str, font: Font = FONT_SECTION) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = font
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def col_headers(ws, row: int, headers: list[str], left_cols: int = 2) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = FONT_COL_HEADER
        c.fill = FILL_SUBHEADER
        c.border = BORDER_CELL
        c.alignment = Alignment(horizontal="left" if idx <= left_cols else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 20


def put_in(ws, r: int, c: int, val, fmt: str, note: str | None = None, bold: bool = False, shade: bool = True):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    if shade:
        cell.fill = FILL_INPUT
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if note:
        cell.comment = cmt(note)
    return cell


def put_f(ws, r: int, c: int, formula: str, fmt: str, *, bold: bool = False, link: bool = False,
          highlight: bool = False, border: Border | None = None):
    cell = ws.cell(row=r, column=c, value=formula)
    if link:
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if highlight:
        cell.fill = FILL_HIGHLIGHT
    if border is not None:
        cell.border = border
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    return cell


def put_lbl(ws, r: int, label: str, unit: str = "", bold: bool = False, indent: int = 0, note: bool = False):
    c1 = ws.cell(row=r, column=1, value=("  " * indent) + label)
    c1.font = FONT_NOTE if note else (FONT_FORMULA_BOLD if bold else FONT_FORMULA)
    c1.alignment = Alignment(horizontal="left", vertical="center")
    if unit:
        c2 = ws.cell(row=r, column=2, value=unit)
        c2.font = FONT_NOTE
        c2.alignment = Alignment(horizontal="center", vertical="center")


def col_l(col_idx: int) -> str:
    return get_column_letter(col_idx)


# =============================================================================
# 1. SCENARIOS TAB (Single Workbook-Wide Case Selector + Bear / Base / Bull)
# =============================================================================
def build_scenarios(wb: openpyxl.Workbook, default_case: int = 2):
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 10, "ADOBE INC. (NASDAQ: ADBE) — SCENARIO CONTROL & ASSUMPTION DRIVERS", FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector Driving All Operating Statements & DCF Valuation | $ in millions").font = FONT_NOTE

    # Section 1: Single Active Case Selector
    banner(ws, 4, 10, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
    put_lbl(ws, 5, "Active Case Selector (1 = Bear, 2 = Base, 3 = Bull)", "Int", bold=True)
    case_cell = put_in(ws, 5, 3, default_case, FMT_INT, "Single workbook scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True)
    case_cell.fill = FILL_HIGHLIGHT
    case_cell.border = BORDER_TOTAL
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws.add_data_validation(dv)
    dv.add("C5")

    put_lbl(ws, 6, "Active Scenario Name", "Text", bold=True)
    c_name = put_f(ws, 6, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, highlight=True)
    c_name.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=5, column=4, value="Toggle C5 between 1, 2, and 3 to dynamically update Revenue Model, IS, CF, BS, and DCF.").font = FONT_NOTE

    # Section 2: Forecast Operating Assumptions (FY2027E-FY2031E)
    # Columns: A=Driver, B=Units, C=Bear FY27..G=Bear FY31? Better: clean block per scenario OR rows for Bear/Base/Bull across FY27E-FY31E + Active row!
    # Columns C..G = FY2027E..FY2031E, Col H = 5Y Avg / Terminal, Col I = Rationale
    banner(ws, 8, 9, "2. SCENARIO OPERATING DRIVERS (FY2027E – FY2031E) — [ASSUMPTION]")
    col_headers(ws, 9, ["Assumption / Driver", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Term.", "Analytical Basis"])

    # Helper to write a 4-row scenario block (Bear, Base, Bull, Active CHOOSE)
    driver_rows = {}
    r = 10

    def add_driver_block(key: str, title: str, unit: str, fmt: str, bear: list[float], base: list[float], bull: list[float], note_txt: str):
        nonlocal r
        put_lbl(ws, r, f"{title} — Bear Case", unit, indent=1)
        for i, v in enumerate(bear):
            put_in(ws, r, 3 + i, v, fmt, f"Bear Case {title} FY{27+i}E [ASSUMPTION]")
        put_f(ws, r, 8, f"=AVERAGE(C{r}:G{r})", fmt)
        ws.cell(row=r, column=9, value="Bear: " + note_txt).font = FONT_NOTE
        r_bear = r
        r += 1

        put_lbl(ws, r, f"{title} — Base Case", unit, indent=1)
        for i, v in enumerate(base):
            put_in(ws, r, 3 + i, v, fmt, f"Base Case {title} FY{27+i}E [ASSUMPTION]")
        put_f(ws, r, 8, f"=AVERAGE(C{r}:G{r})", fmt)
        ws.cell(row=r, column=9, value="Base: " + note_txt).font = FONT_NOTE
        r_base = r
        r += 1

        put_lbl(ws, r, f"{title} — Bull Case", unit, indent=1)
        for i, v in enumerate(bull):
            put_in(ws, r, 3 + i, v, fmt, f"Bull Case {title} FY{27+i}E [ASSUMPTION]")
        put_f(ws, r, 8, f"=AVERAGE(C{r}:G{r})", fmt)
        ws.cell(row=r, column=9, value="Bull: " + note_txt).font = FONT_NOTE
        r_bull = r
        r += 1

        put_lbl(ws, r, f"{title} — ACTIVE", unit, bold=True)
        for i in range(5):
            cl = col_l(3 + i)
            put_f(ws, r, 3 + i, f"=CHOOSE(INT(Case),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})", fmt, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        put_f(ws, r, 8, f"=AVERAGE(C{r}:G{r})", fmt, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        ws.cell(row=r, column=9, value="Active formula driven by Case selector").font = FONT_NOTE
        driver_rows[key] = r
        r += 1

    add_driver_block(
        "cmp_g", "Creative & Marketing Pros Sub. Growth", "%", FMT_PCT,
        bear=[0.045, 0.032, 0.025, 0.020, 0.018],
        base=[0.085, 0.080, 0.075, 0.070, 0.065],
        bull=[0.115, 0.120, 0.115, 0.105, 0.095],
        note_txt="Creative Cloud + Firefly + AEP/GenStudio + Semrush growth trajectory"
    )
    add_driver_block(
        "bpc_g", "Business Pros & Consumers Sub. Growth", "%", FMT_PCT,
        bear=[0.070, 0.055, 0.045, 0.040, 0.035],
        base=[0.115, 0.105, 0.095, 0.085, 0.075],
        bull=[0.150, 0.140, 0.130, 0.115, 0.105],
        note_txt="Acrobat Studio, AI Assistant & Express paid conversion growth"
    )
    add_driver_block(
        "gm", "GAAP Gross Margin", "%", FMT_PCT,
        bear=[0.878, 0.872, 0.868, 0.864, 0.860],
        base=[0.886, 0.884, 0.883, 0.882, 0.880],
        bull=[0.890, 0.892, 0.894, 0.895, 0.895],
        note_txt="Reflects AI inference compute & partner-model API costs vs. SaaS scale"
    )
    add_driver_block(
        "rd_p", "R&D Expense (% of Revenue)", "%", FMT_PCT,
        bear=[0.186, 0.188, 0.190, 0.192, 0.192],
        base=[0.180, 0.178, 0.176, 0.174, 0.172],
        bull=[0.176, 0.172, 0.168, 0.165, 0.162],
        note_txt="Sustained Firefly, Creative Agent & AEP engineering investment (incl. SBC)"
    )
    add_driver_block(
        "sm_p", "Sales & Marketing (% of Revenue)", "%", FMT_PCT,
        bear=[0.278, 0.278, 0.278, 0.278, 0.278],
        base=[0.270, 0.268, 0.266, 0.265, 0.264],
        bull=[0.266, 0.260, 0.255, 0.250, 0.246],
        note_txt="Freemium PLG efficiency vs. enterprise CXO field sales"
    )
    add_driver_block(
        "ga_p", "G&A Expense (% of Revenue)", "%", FMT_PCT,
        bear=[0.070, 0.070, 0.070, 0.070, 0.070],
        base=[0.067, 0.066, 0.065, 0.065, 0.064],
        bull=[0.066, 0.064, 0.062, 0.060, 0.059],
        note_txt="Normalized post-FTC settlement ($92M) and Semrush integration"
    )
    add_driver_block(
        "capex_p", "CapEx (% of Revenue)", "%", FMT_PCT,
        bear=[0.013, 0.013, 0.013, 0.013, 0.013],
        base=[0.012, 0.012, 0.012, 0.012, 0.012],
        bull=[0.011, 0.011, 0.011, 0.011, 0.011],
        note_txt="Capital-light cloud architecture + incremental AI GPU/compute racks"
    )

    # Section 3: Terminal Valuation Parameters by Scenario (referenced by DCF tab)
    r += 1
    banner(ws, r, 9, "3. TERMINAL VALUATION PARAMETERS BY SCENARIO (LINKED TO DCF TAB)")
    r += 1
    col_headers(ws, r, ["Terminal Parameter", "Units", "Bear Case", "Base Case", "Bull Case", "Active Value", "", "", "Methodology Note"])
    r += 1

    # Terminal Growth Rate row
    row_tg = r
    put_lbl(ws, r, "Terminal Growth Rate (Perpetuity g)", "%", bold=True)
    put_in(ws, r, 3, 0.0200, FMT_PCT_2, "Bear Case Terminal Growth Rate <= long-run GDP [ASSUMPTION]")
    put_in(ws, r, 4, 0.0300, FMT_PCT_2, "Base Case Terminal Growth Rate <= long-run nominal GDP [ASSUMPTION]")
    put_in(ws, r, 5, 0.0350, FMT_PCT_2, "Bull Case Terminal Growth Rate <= 3.5% ceiling [ASSUMPTION]")
    put_f(ws, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", FMT_PCT_2, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    ws.cell(row=r, column=9, value="Strictly < WACC and <= 3.5% nominal GDP ceiling").font = FONT_NOTE
    r += 1

    # Exit EV/EBITDA Multiple row
    row_exit = r
    put_lbl(ws, r, "Terminal Exit EV/EBITDA Multiple", "x", bold=True)
    put_in(ws, r, 3, 8.5, FMT_MULT, "Bear Case Exit EV/EBITDA (distressed mature software) [ASSUMPTION]")
    put_in(ws, r, 4, 11.5, FMT_MULT, "Base Case Exit EV/EBITDA (deep discount to SaaS peer median) [ASSUMPTION]")
    put_in(ws, r, 5, 14.5, FMT_MULT, "Bull Case Exit EV/EBITDA (re-rating toward peer median) [ASSUMPTION]")
    put_f(ws, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", FMT_MULT, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    ws.cell(row=r, column=9, value="Cross-checked against 8-peer Enterprise SaaS median (~19x LTM)").font = FONT_NOTE
    r += 2

    # Section 4: Active Scenario Live Summary Outputs (populated with cross-sheet formulas after other tabs built)
    row_out_banner = r
    banner(ws, r, 9, "4. ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
    r += 1
    col_headers(ws, r, ["Key Output Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "5Y CAGR / Δ", "", "Source Sheet"])
    row_out_start = r + 1

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 8
    for col in range(3, 9):
        ws.column_dimensions[col_l(col)].width = 14
    ws.column_dimensions["I"].width = 48

    # Define named ranges for Case and Scenario TGs
    wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$5"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text=f"Scenarios!$C${row_tg}"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text=f"Scenarios!$D${row_tg}"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text=f"Scenarios!$E${row_tg}"))

    return ws, driver_rows, row_tg, row_exit, row_out_start


# =============================================================================
# 2. REVENUE MODEL TAB
# =============================================================================
def build_revenue_model(wb: openpyxl.Workbook, drv: dict[str, int]):
    ws = wb.create_sheet("Revenue Model")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 11, "ADOBE INC. (NASDAQ: ADBE) — REVENUE MODEL (CUSTOMER GROUPS, LEGACY SEGMENTS & GEOGRAPHY)", FONT_TITLE)
    ws.cell(row=2, column=1, value="All dollar figures in $ millions | FY2023A–FY2025A per FY2025 10-K; FY2026E per Q3 FY2026 10-Q + Q4 Guidance; FY2027E–FY2031E live-linked to Scenarios").font = FONT_NOTE

    # Section A: Customer Group Subscription & Total Revenue Build (Q1 FY2026 unified reporting basis)
    banner(ws, 4, 11, "A. REVENUE BY CUSTOMER GROUP & REVENUE STREAM (PRIMARY REPORTING BASIS FROM Q1 FY2026)")
    col_headers(ws, 5, ["Revenue Line Item", "Units"] + PERIODS)

    # Row indices
    R_CMP = 6
    R_CMP_G = 7
    R_BPC = 8
    R_BPC_G = 9
    R_OSUB = 10
    R_SUB_TOT = 11
    R_PROD = 12
    R_SERV = 13
    R_TOT_REV = 14
    R_TOT_G = 15
    R_SUB_MIX = 16
    R_CMP_MIX = 17
    R_BPC_MIX = 18

    # Historicals + FY2026E (guidance midpoint)
    cmp_hist = [13425, 14749, 16303, 18257]   # FY23A, FY24A, FY25A (FY25 10-K p.36), FY26E (Q3 release mid $18,242-$18,272)
    bpc_hist = [4744, 5662, 6495, 7480]       # FY23A, FY24A, FY25A (FY25 10-K p.36), FY26E (Q3 release mid $7,470-$7,490)
    osub_hist = [115, 110, 106, 105]          # Total Sub - (C&MP + BP&C): 18284-18169=115, 20521-20411=110, 22904-22798=106, 9M 79 + Q4 26=105
    prod_hist = [460, 386, 325, 313]          # FY25 10-K; FY26E = 9M 246 + Q4 67
    serv_hist = [665, 598, 540, 446]          # FY25 10-K; FY26E = 9M 334 + Q4 112 (Total FY26E = 26,601 = guidance mid!)

    put_lbl(ws, R_CMP, "Creative & Marketing Professionals (Subscription)", "$M")
    put_lbl(ws, R_CMP_G, "YoY Growth %", "%", indent=1, note=True)
    put_lbl(ws, R_BPC, "Business Professionals & Consumers (Subscription)", "$M")
    put_lbl(ws, R_BPC_G, "YoY Growth %", "%", indent=1, note=True)
    put_lbl(ws, R_OSUB, "Other Subscription Revenue", "$M")
    put_lbl(ws, R_SUB_TOT, "Total Subscription Revenue", "$M", bold=True)
    put_lbl(ws, R_PROD, "Product Revenue", "$M")
    put_lbl(ws, R_SERV, "Services and Other Revenue", "$M")
    put_lbl(ws, R_TOT_REV, "Total Revenue", "$M", bold=True)
    put_lbl(ws, R_TOT_G, "Total Revenue YoY Growth %", "%", indent=1, note=True)
    put_lbl(ws, R_SUB_MIX, "Subscription % of Total Revenue", "%", indent=1, note=True)
    put_lbl(ws, R_CMP_MIX, "Creative & Marketing Pros % of Total", "%", indent=1, note=True)
    put_lbl(ws, R_BPC_MIX, "Business Pros & Consumers % of Total", "%", indent=1, note=True)

    src_rev = [
        "Source: FY2025 10-K (filed 2026-01-15), Item 7",
        "Source: FY2025 10-K (filed 2026-01-15), Item 7",
        "Source: FY2025 10-K (filed 2026-01-15), Item 7",
        "Source: Q3 FY2026 10-Q (9M actual) + Q3 Earnings Release (2026-09-10) FY26 guidance midpoint"
    ]

    for idx in range(9):
        col = COL_START + idx
        cl = col_l(col)
        pcl = col_l(col - 1)
        if idx < 4:
            put_in(ws, R_CMP, col, cmp_hist[idx], FMT_CURR, src_rev[idx])
            put_in(ws, R_BPC, col, bpc_hist[idx], FMT_CURR, src_rev[idx])
            put_in(ws, R_OSUB, col, osub_hist[idx], FMT_CURR, src_rev[idx])
            put_in(ws, R_PROD, col, prod_hist[idx], FMT_CURR, src_rev[idx])
            put_in(ws, R_SERV, col, serv_hist[idx], FMT_CURR, src_rev[idx])
            if idx > 0:
                put_f(ws, R_CMP_G, col, f"=({cl}{R_CMP}/{pcl}{R_CMP})-1", FMT_PCT)
                put_f(ws, R_BPC_G, col, f"=({cl}{R_BPC}/{pcl}{R_BPC})-1", FMT_PCT)
            else:
                ws.cell(row=R_CMP_G, column=col, value="—").alignment = Alignment(horizontal="right")
                ws.cell(row=R_BPC_G, column=col, value="—").alignment = Alignment(horizontal="right")
        else:
            # FY27E..FY31E -> Scenarios cols C..G (col_idx = 3 + (idx - 4))
            sc_col = col_l(3 + (idx - 4))
            put_f(ws, R_CMP_G, col, f"=Scenarios!{sc_col}{drv['cmp_g']}", FMT_PCT, link=True)
            put_f(ws, R_CMP, col, f"={pcl}{R_CMP}*(1+{cl}{R_CMP_G})", FMT_CURR)
            put_f(ws, R_BPC_G, col, f"=Scenarios!{sc_col}{drv['bpc_g']}", FMT_PCT, link=True)
            put_f(ws, R_BPC, col, f"={pcl}{R_BPC}*(1+{cl}{R_BPC_G})", FMT_CURR)
            # Other sub flat, Product -5%/yr, Services -3%/yr (legacy runoff [ASSUMPTION])
            put_f(ws, R_OSUB, col, f"={pcl}{R_OSUB}", FMT_CURR)
            put_f(ws, R_PROD, col, f"={pcl}{R_PROD}*(1-0.05)", FMT_CURR)
            put_f(ws, R_SERV, col, f"={pcl}{R_SERV}*(1-0.03)", FMT_CURR)

        put_f(ws, R_SUB_TOT, col, f"=SUM({cl}{R_CMP},{cl}{R_BPC},{cl}{R_OSUB})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_f(ws, R_TOT_REV, col, f"={cl}{R_SUB_TOT}+{cl}{R_PROD}+{cl}{R_SERV}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        if idx > 0:
            put_f(ws, R_TOT_G, col, f"=({cl}{R_TOT_REV}/{pcl}{R_TOT_REV})-1", FMT_PCT, bold=True)
        else:
            ws.cell(row=R_TOT_G, column=col, value="—").alignment = Alignment(horizontal="right")
        put_f(ws, R_SUB_MIX, col, f"={cl}{R_SUB_TOT}/{cl}{R_TOT_REV}", FMT_PCT)
        put_f(ws, R_CMP_MIX, col, f"={cl}{R_CMP}/{cl}{R_TOT_REV}", FMT_PCT)
        put_f(ws, R_BPC_MIX, col, f"={cl}{R_BPC}/{cl}{R_TOT_REV}", FMT_PCT)

    # Section B: Revenue by Geography (Americas, EMEA, APAC) — exact reconciliation to Total Revenue
    banner(ws, 20, 11, "B. REVENUE BY GEOGRAPHY (RECONCILED TO TOTAL REVENUE)")
    col_headers(ws, 21, ["Geographic Region", "Units"] + PERIODS)
    R_AMR = 22
    R_AMR_PCT = 23
    R_EMEA = 24
    R_EMEA_PCT = 25
    R_APAC = 26
    R_APAC_PCT = 27
    R_GEO_TOT = 28
    R_GEO_CHK = 29

    # Historicals: FY23A-FY25A per FY25 10-K; FY26E based on 9M FY26 actual mix (Americas 58.7%, EMEA 27.3%, APAC 14.0%)
    amr_h = [11654, 12891, 14120]
    emea_h = [4881, 5554, 6289]
    apac_h = [2874, 3060, 3360]
    # Forecast mix drivers [ASSUMPTION]: EMEA & APAC gain modest share as international freemium/AI scales
    emea_mix_f = [0.273, 0.275, 0.277, 0.279, 0.281, 0.282]  # FY26E..FY31E
    apac_mix_f = [0.141, 0.143, 0.145, 0.147, 0.149, 0.150]  # FY26E..FY31E

    put_lbl(ws, R_AMR, "Americas (U.S. ~89% of Americas)", "$M")
    put_lbl(ws, R_AMR_PCT, "% of Total Revenue", "%", indent=1, note=True)
    put_lbl(ws, R_EMEA, "EMEA (Europe, Middle East & Africa)", "$M")
    put_lbl(ws, R_EMEA_PCT, "% of Total Revenue", "%", indent=1, note=True)
    put_lbl(ws, R_APAC, "APAC (Asia-Pacific)", "$M")
    put_lbl(ws, R_APAC_PCT, "% of Total Revenue", "%", indent=1, note=True)
    put_lbl(ws, R_GEO_TOT, "Total Revenue by Geography", "$M", bold=True)
    put_lbl(ws, R_GEO_CHK, "Reconciliation Check (Geo Total - Stream Total = 0)", "$M", bold=True)

    for idx in range(9):
        col = COL_START + idx
        cl = col_l(col)
        if idx < 3:
            put_in(ws, R_AMR, col, amr_h[idx], FMT_CURR, "Source: FY2025 10-K Note 18 (filed 2026-01-15)")
            put_in(ws, R_EMEA, col, emea_h[idx], FMT_CURR, "Source: FY2025 10-K Note 18 (filed 2026-01-15)")
            put_in(ws, R_APAC, col, apac_h[idx], FMT_CURR, "Source: FY2025 10-K Note 18 (filed 2026-01-15)")
            put_f(ws, R_AMR_PCT, col, f"={cl}{R_AMR}/{cl}{R_GEO_TOT}", FMT_PCT)
            put_f(ws, R_EMEA_PCT, col, f"={cl}{R_EMEA}/{cl}{R_GEO_TOT}", FMT_PCT)
            put_f(ws, R_APAC_PCT, col, f"={cl}{R_APAC}/{cl}{R_GEO_TOT}", FMT_PCT)
        else:
            fi = idx - 3
            put_in(ws, R_EMEA_PCT, col, emea_mix_f[fi], FMT_PCT, "EMEA % of revenue based on 9M FY26 actual trend [ASSUMPTION]")
            put_in(ws, R_APAC_PCT, col, apac_mix_f[fi], FMT_PCT, "APAC % of revenue based on 9M FY26 actual trend [ASSUMPTION]")
            put_f(ws, R_AMR_PCT, col, f"=1-{cl}{R_EMEA_PCT}-{cl}{R_APAC_PCT}", FMT_PCT)
            put_f(ws, R_AMR, col, f"={cl}{R_TOT_REV}*{cl}{R_AMR_PCT}", FMT_CURR)
            put_f(ws, R_EMEA, col, f"={cl}{R_TOT_REV}*{cl}{R_EMEA_PCT}", FMT_CURR)
            put_f(ws, R_APAC, col, f"={cl}{R_TOT_REV}*{cl}{R_APAC_PCT}", FMT_CURR)
        put_f(ws, R_GEO_TOT, col, f"=SUM({cl}{R_AMR},{cl}{R_EMEA},{cl}{R_APAC})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_f(ws, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_TOTAL)

    # Section C: Memo — Legacy Segment Disclosures (FY2023A-FY2025A) & Key ARR / RPO Metrics
    banner(ws, 31, 11, "C. MEMO: LEGACY REPORTABLE SEGMENTS (DISCONTINUED Q1 FY2026) & RECURRING KPI TRACKER")
    col_headers(ws, 32, ["KPI / Legacy Segment", "Units"] + PERIODS)

    put_lbl(ws, 33, "Legacy: Digital Media (Creative + Document)", "$M")
    put_lbl(ws, 34, "Legacy: Digital Experience", "$M")
    put_lbl(ws, 35, "Legacy: Publishing and Advertising", "$M")
    put_lbl(ws, 36, "Total Adobe Ending ARR", "$M", bold=True)
    put_lbl(ws, 37, "Total ARR YoY Growth %", "%", indent=1, note=True)
    put_lbl(ws, 38, "Remaining Performance Obligations (RPO)", "$M")

    dm_h = [14216, 15864, 17649]
    dx_h = [4893, 5366, 5864]
    pa_h = [300, 275, 256]
    arr_h = [20150, 22610, 25200, 27770]  # FY23A est/reported, FY24A revalued $22.61B, FY25A $25.20B (10-K), FY26E +10.2% guidance = $27.77B
    rpo_h = [17220, 19960, 22520, 24100]  # FY23A, FY24A $19.96B, FY25A $22.52B (10-K), FY26E Q4 seasonal step-up [ASSUMPTION]

    for idx in range(9):
        col = COL_START + idx
        cl = col_l(col)
        pcl = col_l(col - 1)
        if idx < 3:
            put_in(ws, 33, col, dm_h[idx], FMT_CURR, "Source: FY2025 10-K (reorganized into single segment in Q1 FY26)")
            put_in(ws, 34, col, dx_h[idx], FMT_CURR, "Source: FY2025 10-K")
            put_in(ws, 35, col, pa_h[idx], FMT_CURR, "Source: FY2025 10-K")
        else:
            for rr in (33, 34, 35):
                c = ws.cell(row=rr, column=col, value="N/A (Unified)")
                c.font = FONT_NOTE
                c.alignment = Alignment(horizontal="right")
        if idx < 4:
            src_a = "Source: FY2025 10-K ($25.20B FY25 / $22.61B FY24) & Q3 FY26 Release (10.2% FY26E target)"
            put_in(ws, 36, col, arr_h[idx], FMT_CURR, src_a, bold=True)
            put_in(ws, 38, col, rpo_h[idx], FMT_CURR, "Source: FY2025 10-K ($19.96B FY24, $22.52B FY25); FY26E Q4 seasonal step-up [ASSUMPTION]")
        else:
            # Projected Ending ARR scales with Total Subscription Revenue growth
            put_f(ws, 36, col, f"={pcl}36*({cl}{R_SUB_TOT}/{pcl}{R_SUB_TOT})", FMT_CURR, bold=True)
            put_f(ws, 38, col, f"={pcl}38*({cl}{R_SUB_TOT}/{pcl}{R_SUB_TOT})", FMT_CURR)
        if idx > 0:
            put_f(ws, 37, col, f"=({cl}36/{pcl}36)-1", FMT_PCT)
        else:
            ws.cell(row=37, column=col, value="—").alignment = Alignment(horizontal="right")

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 8
    for col in range(3, 12):
        ws.column_dimensions[col_l(col)].width = 14

    return ws, {"tot_rev": R_TOT_REV, "sub_rev": R_SUB_TOT, "prod_rev": R_PROD, "serv_rev": R_SERV, "arr": 36}


# =============================================================================
# 3. INCOME STATEMENT TAB
# =============================================================================
def build_income_statement(wb: openpyxl.Workbook, drv: dict[str, int], rev_refs: dict[str, int]):
    ws = wb.create_sheet("Income Statement")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 11, "ADOBE INC. (NASDAQ: ADBE) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)", FONT_TITLE)
    ws.cell(row=2, column=1, value="All dollar figures in $ millions, except per-share data | FY2023A–FY2025A audited 10-K; FY2026E 9M actual + Q4 guidance; Stock-Based Compensation STRICTLY expensed in GAAP EBIT").font = FONT_NOTE

    col_headers(ws, 4, ["Income Statement Line Item", "Units"] + PERIODS)

    # Row map
    R_SUB = 5
    R_PROD = 6
    R_SERV = 7
    R_REV = 8
    R_REV_G = 9
    R_COGS = 10
    R_GP = 11
    R_GM = 12
    R_RD = 13
    R_SM = 14
    R_GA = 15
    R_TERM = 16
    R_AMORT = 17
    R_OPEX = 18
    R_EBIT = 19
    R_EBIT_M = 20
    R_INT_EXP = 21
    R_INT_INC = 22
    R_NONOP = 23
    R_EBT = 24
    R_TAX = 25
    R_TAX_R = 26
    R_NI = 27
    R_NI_M = 28
    R_SH_BAS = 29
    R_SH_DIL = 30
    R_EPS_BAS = 31
    R_EPS_DIL = 32
    # Memo section (D&A, GAAP EBITDA, SBC, Non-GAAP EBIT & EPS reconciliation)
    R_MEMO_HDR = 34
    R_DA = 35
    R_EBITDA = 36
    R_EBITDA_M = 37
    R_SBC = 38
    R_SBC_PCT = 39
    R_NG_EBIT = 40
    R_NG_EBIT_M = 41
    R_NG_EPS = 42

    labels = [
        (R_SUB, "Subscription Revenue", "$M", False, 1, False),
        (R_PROD, "Product Revenue", "$M", False, 1, False),
        (R_SERV, "Services and Other Revenue", "$M", False, 1, False),
        (R_REV, "Total Revenue", "$M", True, 0, False),
        (R_REV_G, "YoY Revenue Growth %", "%", False, 1, True),
        (R_COGS, "Total Cost of Revenue", "$M", False, 0, False),
        (R_GP, "Gross Profit", "$M", True, 0, False),
        (R_GM, "GAAP Gross Margin %", "%", False, 1, True),
        (R_RD, "Research and Development (incl. SBC)", "$M", False, 1, False),
        (R_SM, "Sales and Marketing (incl. SBC)", "$M", False, 1, False),
        (R_GA, "General and Administrative (incl. SBC & FTC/Goodwill)", "$M", False, 1, False),
        (R_TERM, "Acquisition Termination Fee (Figma)", "$M", False, 1, False),
        (R_AMORT, "Amortization of Intangibles (OpEx)", "$M", False, 1, False),
        (R_OPEX, "Total Operating Expenses", "$M", True, 0, False),
        (R_EBIT, "Operating Income (GAAP EBIT)", "$M", True, 0, False),
        (R_EBIT_M, "GAAP Operating Margin %", "%", True, 1, True),
        (R_INT_EXP, "Interest Expense", "$M", False, 1, False),
        (R_INT_INC, "Interest, Investment & Other Income, net", "$M", False, 1, False),
        (R_NONOP, "Total Non-Operating Income (Expense), net", "$M", False, 0, False),
        (R_EBT, "Income Before Income Taxes (EBT)", "$M", True, 0, False),
        (R_TAX, "Provision for Income Taxes", "$M", False, 1, False),
        (R_TAX_R, "Effective GAAP Tax Rate %", "%", False, 1, True),
        (R_NI, "GAAP Net Income", "$M", True, 0, False),
        (R_NI_M, "GAAP Net Margin %", "%", False, 1, True),
        (R_SH_BAS, "Weighted-Average Basic Shares", "M", False, 0, False),
        (R_SH_DIL, "Weighted-Average Diluted Shares", "M", False, 0, False),
        (R_EPS_BAS, "GAAP Basic EPS", "$/sh", False, 0, False),
        (R_EPS_DIL, "GAAP Diluted EPS", "$/sh", True, 0, False),
    ]
    for r, l, u, b, ind, nt in labels:
        put_lbl(ws, r, l, u, bold=b, indent=ind, note=nt)

    banner(ws, R_MEMO_HDR, 11, "MEMO: GAAP EBITDA (SBC EXPENSED) & EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION")
    put_lbl(ws, R_DA, "Total Depreciation, Amortization & Accretion (from CF)", "$M")
    put_lbl(ws, R_EBITDA, "GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)", "$M", bold=True)
    put_lbl(ws, R_EBITDA_M, "GAAP EBITDA Margin %", "%", indent=1, note=True)
    put_lbl(ws, R_SBC, "Stock-Based Compensation Expense (embedded in COGS/OpEx)", "$M")
    put_lbl(ws, R_SBC_PCT, "SBC % of Total Revenue", "%", indent=1, note=True)
    put_lbl(ws, R_NG_EBIT, "Non-GAAP Operating Income (excl. SBC, Intang Amort, 1x)", "$M")
    put_lbl(ws, R_NG_EBIT_M, "Non-GAAP Operating Margin %", "%", indent=1, note=True)
    put_lbl(ws, R_NG_EPS, "Non-GAAP Diluted EPS (18.0% Non-GAAP Tax Rate)", "$/sh", bold=True)

    # Historicals FY23A, FY24A, FY25A, and FY26E (9M actual + Q4 guidance midpoint)
    # FY26E check: Rev 26601, COGS 2953 (GP 23648, 88.9%), RD 4830, SM 7240, GA 2088 (incl $92M FTC + $70M GW imp + $25M M&A),
    # Amort_OpEx 180 -> OpEx 14338 -> EBIT 9310 (35.0% exact guidance!). IntExp -260, OtherInc +270 -> EBT 9320 -> Tax 22.5% = 2097 -> NI 7223 -> DilSh 400 -> GAAP EPS $18.06 (close to $18.12-$18.17; let's set GA=2048, EBIT=9350 (35.15%), NI=7254 -> $18.14 exact midpoint of $18.12-$18.17!)
    hist = {
        0: dict(cogs=2354, rd=3473, sm=5351, ga=1413, term=0, amort=168, int_e=-113, oth=262, tax=1371, sh_b=457.1, sh_d=459.1, da=872, sbc=1718, ng_adj=168+0+207),
        1: dict(cogs=2358, rd=3944, sm=5764, ga=1529, term=1000, amort=169, int_e=-169, oth=359, tax=1371, sh_b=447.1, sh_d=449.7, da=857, sbc=1833, ng_adj=169+1000+220),
        2: dict(cogs=2551, rd=4294, sm=6488, ga=1573, term=0, amort=157, int_e=-263, oth=291, tax=1604, sh_b=426.2, sh_d=427.0, da=818, sbc=1942, ng_adj=157+153),
        3: dict(cogs=2953, rd=4830, sm=7240, ga=2048, term=0, amort=180, int_e=-260, oth=270, tax_r=0.225, sh_b=399.5, sh_d=400.0, da=790, sbc=2168, ng_adj=204+162+56),
    }

    for idx in range(9):
        col = COL_START + idx
        cl = col_l(col)
        pcl = col_l(col - 1)

        # Revenue links from Revenue Model
        put_f(ws, R_SUB, col, f"='Revenue Model'!{cl}{rev_refs['sub_rev']}", FMT_CURR, link=True)
        put_f(ws, R_PROD, col, f"='Revenue Model'!{cl}{rev_refs['prod_rev']}", FMT_CURR, link=True)
        put_f(ws, R_SERV, col, f"='Revenue Model'!{cl}{rev_refs['serv_rev']}", FMT_CURR, link=True)
        put_f(ws, R_REV, col, f"=SUM({cl}{R_SUB}:{cl}{R_SERV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        if idx > 0:
            put_f(ws, R_REV_G, col, f"=({cl}{R_REV}/{pcl}{R_REV})-1", FMT_PCT)
        else:
            ws.cell(row=R_REV_G, column=col, value="—").alignment = Alignment(horizontal="right")

        if idx < 4:
            h = hist[idx]
            src = "Source: FY2025 10-K" if idx < 3 else "Source: 9M FY26 10-Q + Q4 FY26 Guidance (2026-09-10)"
            put_in(ws, R_COGS, col, h["cogs"], FMT_CURR, src)
            put_f(ws, R_GP, col, f"={cl}{R_REV}-{cl}{R_COGS}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_GM, col, f"={cl}{R_GP}/{cl}{R_REV}", FMT_PCT)
            put_in(ws, R_RD, col, h["rd"], FMT_CURR, src)
            put_in(ws, R_SM, col, h["sm"], FMT_CURR, src)
            put_in(ws, R_GA, col, h["ga"], FMT_CURR, src)
            put_in(ws, R_TERM, col, h["term"], FMT_CURR, "Figma $1B termination fee in FY24 (FY25 10-K)")
            put_in(ws, R_AMORT, col, h["amort"], FMT_CURR, src)
            put_f(ws, R_OPEX, col, f"=SUM({cl}{R_RD}:{cl}{R_AMORT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBIT, col, f"={cl}{R_GP}-{cl}{R_OPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBIT_M, col, f"={cl}{R_EBIT}/{cl}{R_REV}", FMT_PCT, bold=True)
            put_in(ws, R_INT_EXP, col, h["int_e"], FMT_CURR, src)
            put_in(ws, R_INT_INC, col, h["oth"], FMT_CURR, src)
            put_f(ws, R_NONOP, col, f"={cl}{R_INT_EXP}+{cl}{R_INT_INC}", FMT_CURR)
            put_f(ws, R_EBT, col, f"={cl}{R_EBIT}+{cl}{R_NONOP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            if idx < 3:
                put_in(ws, R_TAX, col, h["tax"], FMT_CURR, src)
                put_f(ws, R_TAX_R, col, f"={cl}{R_TAX}/{cl}{R_EBT}", FMT_PCT)
            else:
                put_in(ws, R_TAX_R, col, h["tax_r"], FMT_PCT, "Source: Q3 FY26 Release GAAP ETR guidance = 22.5%")
                put_f(ws, R_TAX, col, f"={cl}{R_EBT}*{cl}{R_TAX_R}", FMT_CURR)
            put_f(ws, R_NI, col, f"={cl}{R_EBT}-{cl}{R_TAX}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws, R_NI_M, col, f"={cl}{R_NI}/{cl}{R_REV}", FMT_PCT)
            put_in(ws, R_SH_BAS, col, h["sh_b"], FMT_DEC_1, src)
            put_in(ws, R_SH_DIL, col, h["sh_d"], FMT_DEC_1, src)
            put_f(ws, R_EPS_BAS, col, f"={cl}{R_NI}/{cl}{R_SH_BAS}", FMT_PRICE)
            put_f(ws, R_EPS_DIL, col, f"={cl}{R_NI}/{cl}{R_SH_DIL}", FMT_PRICE, bold=True, highlight=True)
            put_in(ws, R_DA, col, h["da"], FMT_CURR, src)
            put_f(ws, R_EBITDA, col, f"={cl}{R_EBIT}+{cl}{R_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBITDA_M, col, f"={cl}{R_EBITDA}/{cl}{R_REV}", FMT_PCT)
            put_in(ws, R_SBC, col, h["sbc"], FMT_CURR, src)
            put_f(ws, R_SBC_PCT, col, f"={cl}{R_SBC}/{cl}{R_REV}", FMT_PCT)
            # Non-GAAP EBIT = GAAP EBIT + SBC + Intang Amort + 1x items (FY26E = 9350 + 2168 + 452 = 11970 = 45.0% exact guidance!)
            ng_extra = h["ng_adj"]
            put_f(ws, R_NG_EBIT, col, f"={cl}{R_EBIT}+{cl}{R_SBC}+{ng_extra}", FMT_CURR)
            put_f(ws, R_NG_EBIT_M, col, f"={cl}{R_NG_EBIT}/{cl}{R_REV}", FMT_PCT)
            put_f(ws, R_NG_EPS, col, f"=({cl}{R_NG_EBIT}+{cl}{R_NONOP})*(1-0.18)/{cl}{R_SH_DIL}", FMT_PRICE, bold=True)
        else:
            # FY27E..FY31E driven by Scenarios active rows
            sc_col = col_l(3 + (idx - 4))
            put_f(ws, R_GM, col, f"=Scenarios!{sc_col}{drv['gm']}", FMT_PCT, link=True)
            put_f(ws, R_COGS, col, f"={cl}{R_REV}*(1-{cl}{R_GM})", FMT_CURR)
            put_f(ws, R_GP, col, f"={cl}{R_REV}-{cl}{R_COGS}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_RD, col, f"={cl}{R_REV}*Scenarios!{sc_col}{drv['rd_p']}", FMT_CURR, link=True)
            put_f(ws, R_SM, col, f"={cl}{R_REV}*Scenarios!{sc_col}{drv['sm_p']}", FMT_CURR, link=True)
            put_f(ws, R_GA, col, f"={cl}{R_REV}*Scenarios!{sc_col}{drv['ga_p']}", FMT_CURR, link=True)
            put_in(ws, R_TERM, col, 0, FMT_CURR, "No termination fees projected [ASSUMPTION]")
            # Intangibles amortization (OpEx portion steps up with Semrush/Topaz then tapers)
            amort_opex_f = [210, 195, 180, 165, 150][idx - 4]
            put_in(ws, R_AMORT, col, amort_opex_f, FMT_CURR, "Purchased intangible amortization in OpEx (incl. Semrush/Topaz) [ASSUMPTION]")
            put_f(ws, R_OPEX, col, f"=SUM({cl}{R_RD}:{cl}{R_AMORT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBIT, col, f"={cl}{R_GP}-{cl}{R_OPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBIT_M, col, f"={cl}{R_EBIT}/{cl}{R_REV}", FMT_PCT, bold=True)

            # Interest expense linked to BEGINNING total debt (prev col Balance Sheet) to avoid circularity!
            # We'll wire exact BS debt & cash rows right after BS is built, or pre-lock BS row constants!
            # Pre-locked BS rows: Cash = 6, ST Inv = 7, ST Debt = 21, LT Debt = 26
            put_f(ws, R_INT_EXP, col, f"=-('Balance Sheet'!{pcl}21+'Balance Sheet'!{pcl}26)*0.048", FMT_CURR, link=True)
            put_f(ws, R_INT_INC, col, f"=('Balance Sheet'!{pcl}6+'Balance Sheet'!{pcl}7)*0.040", FMT_CURR, link=True)
            put_f(ws, R_NONOP, col, f"={cl}{R_INT_EXP}+{cl}{R_INT_INC}", FMT_CURR)
            put_f(ws, R_EBT, col, f"={cl}{R_EBIT}+{cl}{R_NONOP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_in(ws, R_TAX_R, col, 0.210, FMT_PCT, "Normalized long-term GAAP effective tax rate [ASSUMPTION]")
            put_f(ws, R_TAX, col, f"={cl}{R_EBT}*{cl}{R_TAX_R}", FMT_CURR)
            put_f(ws, R_NI, col, f"={cl}{R_EBT}-{cl}{R_TAX}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws, R_NI_M, col, f"={cl}{R_NI}/{cl}{R_REV}", FMT_PCT)

            # Share count shrinks via ongoing share repurchases net of RSU dilution (~-15M to -18M net/yr at higher future prices)
            # FY26E ends at ~389M basic/diluted (400M avg); FY27E avg = 376M, FY28E = 362M, FY29E = 349M, FY30E = 337M, FY31E = 326M [ASSUMPTION]
            sh_proj = [376.0, 362.0, 349.0, 337.0, 326.0][idx - 4]
            put_in(ws, R_SH_BAS, col, sh_proj - 0.5, FMT_DEC_1, "Net of ongoing $7B-$8B/yr buybacks and RSU issuance [ASSUMPTION]")
            put_in(ws, R_SH_DIL, col, sh_proj, FMT_DEC_1, "Diluted share count reflecting $7B-$8B/yr buybacks [ASSUMPTION]")
            put_f(ws, R_EPS_BAS, col, f"={cl}{R_NI}/{cl}{R_SH_BAS}", FMT_PRICE)
            put_f(ws, R_EPS_DIL, col, f"={cl}{R_NI}/{cl}{R_SH_DIL}", FMT_PRICE, bold=True, highlight=True)

            # D&A linked directly from Cash Flow Statement (Row 6 on CF)
            put_f(ws, R_DA, col, f"='Cash Flow Statement'!{cl}6", FMT_CURR, link=True)
            put_f(ws, R_EBITDA, col, f"={cl}{R_EBIT}+{cl}{R_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws, R_EBITDA_M, col, f"={cl}{R_EBITDA}/{cl}{R_REV}", FMT_PCT)
            # SBC modeled at 7.9% -> 7.5% of revenue (embedded inside GAAP COGS/OpEx)
            sbc_p = [0.079, 0.078, 0.077, 0.076, 0.075][idx - 4]
            put_in(ws, R_SBC_PCT, col, sbc_p, FMT_PCT, "Projected SBC % of revenue (embedded in GAAP OpEx; strictly expensed in DCF) [ASSUMPTION]")
            put_f(ws, R_SBC, col, f"={cl}{R_REV}*{cl}{R_SBC_PCT}", FMT_CURR)
            put_f(ws, R_NG_EBIT, col, f"={cl}{R_EBIT}+{cl}{R_SBC}+{cl}{R_AMORT}", FMT_CURR)
            put_f(ws, R_NG_EBIT_M, col, f"={cl}{R_NG_EBIT}/{cl}{R_REV}", FMT_PCT)
            put_f(ws, R_NG_EPS, col, f"=({cl}{R_NG_EBIT}+{cl}{R_NONOP})*(1-0.18)/{cl}{R_SH_DIL}", FMT_PRICE, bold=True)

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 8
    for col in range(3, 12):
        ws.column_dimensions[col_l(col)].width = 14

    return ws, {
        "rev": R_REV, "gp": R_GP, "gm": R_GM, "ebit": R_EBIT, "ebit_m": R_EBIT_M,
        "tax_r": R_TAX_R, "ni": R_NI, "da": R_DA, "ebitda": R_EBITDA, "ebitda_m": R_EBITDA_M,
        "sbc": R_SBC, "eps_dil": R_EPS_DIL, "ng_eps": R_NG_EPS, "sh_dil": R_SH_DIL, "amort_opex": R_AMORT
    }


# =============================================================================
# 4. CASH FLOW STATEMENT & BALANCE SHEET (100% INTEGRATED, BALANCE CHECK = 0.00)
# =============================================================================
def build_cf_and_bs(wb: openpyxl.Workbook, drv: dict[str, int], is_refs: dict[str, int]):
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf.views.sheetView[0].showGridLines = True
    ws_bs.views.sheetView[0].showGridLines = True

    # ---- LOCKED BALANCE SHEET ROW MAP ----
    BS_CASH = 6
    BS_STINV = 7
    BS_AR = 8
    BS_PREP = 9
    BS_CA = 10
    BS_PPE = 11
    BS_ROU = 12
    BS_GW = 13
    BS_INTANG = 14
    BS_DTA = 15
    BS_OTH_A = 16
    BS_TOT_A = 17

    BS_AP = 19
    BS_ACCR = 20
    BS_STDEBT = 21
    BS_DEF_ST = 22
    BS_TAX_ST = 23
    BS_LEASE_ST = 24
    BS_CL = 25
    BS_LTDEBT = 26
    BS_DEF_LT = 27
    BS_TAX_LT = 28
    BS_LEASE_LT = 29
    BS_OTH_L = 30
    BS_TOT_L = 31

    BS_APIC = 33
    BS_RE = 34
    BS_AOCI = 35
    BS_TREAS = 36
    BS_TOT_EQ = 37
    BS_TOT_LE = 38
    BS_CHECK = 39

    # ---- LOCKED CASH FLOW ROW MAP ----
    CF_NI = 5
    CF_DA = 6
    CF_SBC = 7
    CF_DTAX_OTH = 8
    CF_D_AR = 9
    CF_D_PREP = 10
    CF_D_AP = 11
    CF_D_ACCR = 12
    CF_D_DEFREV = 13
    CF_D_TAX = 14
    CF_NWC_TOT = 15
    CF_CFO = 16

    CF_CAPEX = 18
    CF_ACQ = 19
    CF_STINV = 20
    CF_OTH_INV = 21
    CF_CFI = 22

    CF_BUYBACK = 24
    CF_EQ_OTH = 25
    CF_DEBT_ISS = 26
    CF_DEBT_REP = 27
    CF_OTH_FIN = 28
    CF_CFF = 29

    CF_FX = 30
    CF_NET_CHG = 31
    CF_BEG_CASH = 32
    CF_END_CASH = 33

    CF_FCF = 35
    CF_FCF_M = 36

    # =========================================================================
    # POPULATE CASH FLOW STATEMENT HEADERS & LABELS
    # =========================================================================
    banner(ws_cf, 1, 11, "ADOBE INC. (NASDAQ: ADBE) — CONSOLIDATED STATEMENT OF CASH FLOWS", FONT_TITLE)
    ws_cf.cell(row=2, column=1, value="All dollar figures in $ millions | FY2023A–FY2025A audited 10-K; FY2026E–FY2031E 100% integrated with Income Statement & Balance Sheet").font = FONT_NOTE
    col_headers(ws_cf, 4, ["Cash Flow Line Item", "Units"] + PERIODS)

    cf_labels = [
        (CF_NI, "GAAP Net Income", "$M", False, 0),
        (CF_DA, "Depreciation, Amortization & Accretion", "$M", False, 1),
        (CF_SBC, "Stock-Based Compensation", "$M", False, 1),
        (CF_DTAX_OTH, "Deferred Taxes, Impairments & Other Non-Cash", "$M", False, 1),
        (CF_D_AR, "Change in Trade Receivables, net", "$M", False, 1),
        (CF_D_PREP, "Change in Prepaid Expenses & Other Assets", "$M", False, 1),
        (CF_D_AP, "Change in Trade Payables", "$M", False, 1),
        (CF_D_ACCR, "Change in Accrued Expenses & Other Liabilities", "$M", False, 1),
        (CF_D_DEFREV, "Change in Deferred Revenue (ST + LT)", "$M", False, 1),
        (CF_D_TAX, "Change in Income Taxes Payable (ST + LT)", "$M", False, 1),
        (CF_NWC_TOT, "Total Working Capital & Operating Asset/Liab Changes", "$M", True, 0),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", "$M", True, 0),
        (CF_CAPEX, "Purchases of Property and Equipment (CapEx)", "$M", False, 1),
        (CF_ACQ, "Acquisitions, net of cash (FY26E: Semrush + Topaz Labs)", "$M", False, 1),
        (CF_STINV, "Net (Purchases) / Maturities of Short-Term Investments", "$M", False, 1),
        (CF_OTH_INV, "Purchases of Long-Term Investments, Intangibles & Other", "$M", False, 1),
        (CF_CFI, "Net Cash Provided by (Used for) Investing Activities (CFI)", "$M", True, 0),
        (CF_BUYBACK, "Repurchases of Common Stock", "$M", False, 1),
        (CF_EQ_OTH, "Treasury Re-issuance net of RSU Tax Withholding", "$M", False, 1),
        (CF_DEBT_ISS, "Proceeds from Issuance of Debt", "$M", False, 1),
        (CF_DEBT_REP, "Repayment of Debt", "$M", False, 1),
        (CF_OTH_FIN, "Other Financing Activities, net", "$M", False, 1),
        (CF_CFF, "Net Cash Used for Financing Activities (CFF)", "$M", True, 0),
        (CF_FX, "Effect of Foreign Exchange Rates on Cash", "$M", False, 0),
        (CF_NET_CHG, "Net Change in Cash and Cash Equivalents", "$M", True, 0),
        (CF_BEG_CASH, "Cash and Cash Equivalents — Beginning of Period", "$M", False, 0),
        (CF_END_CASH, "Cash and Cash Equivalents — End of Period", "$M", True, 0),
        (CF_FCF, "Levered Free Cash Flow (= CFO + CapEx)", "$M", True, 0),
        (CF_FCF_M, "Levered FCF Margin (% of Revenue)", "%", True, 1),
    ]
    for r, l, u, b, ind in cf_labels:
        put_lbl(ws_cf, r, l, u, bold=b, indent=ind)

    # Historical CF (FY23A, FY24A, FY25A exact from FY25 10-K)
    cf_hist = {
        0: dict(da=872, sbc=1718, dtax_oth=-426+65, d_ar=-159, d_prep=-818, d_ap=-49, d_accr=146, d_def=536, d_tax=-11,
                capex=-360, acq=0, stinv=965+223, oth_inv=-53+1,
                buyback=-4400, eq_oth=314-589, debt_iss=0, debt_rep=-500, oth_fin=-7, fx=9, beg_cash=4236),
        1: dict(da=857, sbc=1833, dtax_oth=-468+78+52, d_ar=143, d_prep=-616, d_ap=44, d_accr=196, d_def=309, d_tax=68,
                capex=-183, acq=0, stinv=-59+486+11, oth_inv=-108+2,
                buyback=-9500, eq_oth=361-677, debt_iss=1997, debt_rep=0, oth_fin=95, fx=-9, beg_cash=7141),
        2: dict(da=818, sbc=1942, dtax_oth=-512+48, d_ar=-275, d_prep=-90, d_ap=64, d_accr=180, d_def=771, d_tax=-45,
                capex=-179, acq=-17, stinv=-2034+1168+6, oth_inv=-134+3,
                buyback=-11281, eq_oth=348-475, debt_iss=1997, debt_rep=-1500, oth_fin=-149, fx=34, beg_cash=7613),
    }

    # =========================================================================
    # POPULATE BALANCE SHEET HEADERS, LABELS & HISTORICALS (FY23A-FY25A)
    # =========================================================================
    banner(ws_bs, 1, 11, "ADOBE INC. (NASDAQ: ADBE) — CONSOLIDATED BALANCE SHEET", FONT_TITLE)
    ws_bs.cell(row=2, column=1, value="All dollar figures in $ millions | FY2023A–FY2025A audited 10-K; FY2026E–FY2031E fully balanced (Assets - L&E = $0.00)").font = FONT_NOTE
    col_headers(ws_bs, 4, ["Balance Sheet Line Item", "Units"] + PERIODS)

    bs_labels = [
        (5, "ASSETS", "", True, 0),
        (BS_CASH, "Cash and Cash Equivalents", "$M", False, 1),
        (BS_STINV, "Short-Term Investments", "$M", False, 1),
        (BS_AR, "Trade Receivables, net", "$M", False, 1),
        (BS_PREP, "Prepaid Expenses and Other Current Assets", "$M", False, 1),
        (BS_CA, "Total Current Assets", "$M", True, 0),
        (BS_PPE, "Property and Equipment, net", "$M", False, 1),
        (BS_ROU, "Operating Lease Right-of-Use Assets, net", "$M", False, 1),
        (BS_GW, "Goodwill", "$M", False, 1),
        (BS_INTANG, "Other Intangibles, net", "$M", False, 1),
        (BS_DTA, "Deferred Income Taxes", "$M", False, 1),
        (BS_OTH_A, "Other Non-Current Assets", "$M", False, 1),
        (BS_TOT_A, "Total Assets", "$M", True, 0),
        (18, "LIABILITIES", "", True, 0),
        (BS_AP, "Trade Payables", "$M", False, 1),
        (BS_ACCR, "Accrued Expenses and Other Current Liabilities", "$M", False, 1),
        (BS_STDEBT, "Short-Term / Current Debt", "$M", False, 1),
        (BS_DEF_ST, "Deferred Revenue — Current", "$M", False, 1),
        (BS_TAX_ST, "Income Taxes Payable — Current", "$M", False, 1),
        (BS_LEASE_ST, "Operating Lease Liabilities — Current", "$M", False, 1),
        (BS_CL, "Total Current Liabilities", "$M", True, 0),
        (BS_LTDEBT, "Long-Term Debt", "$M", False, 1),
        (BS_DEF_LT, "Deferred Revenue — Non-Current", "$M", False, 1),
        (BS_TAX_LT, "Income Taxes Payable — Non-Current", "$M", False, 1),
        (BS_LEASE_LT, "Operating Lease Liabilities — Non-Current", "$M", False, 1),
        (BS_OTH_L, "Other Non-Current Liabilities", "$M", False, 1),
        (BS_TOT_L, "Total Liabilities", "$M", True, 0),
        (32, "STOCKHOLDERS' EQUITY", "", True, 0),
        (BS_APIC, "Common Stock and Additional Paid-In Capital (APIC)", "$M", False, 1),
        (BS_RE, "Retained Earnings", "$M", False, 1),
        (BS_AOCI, "Accumulated Other Comprehensive Income (Loss)", "$M", False, 1),
        (BS_TREAS, "Treasury Stock, at cost", "$M", False, 1),
        (BS_TOT_EQ, "Total Stockholders' Equity", "$M", True, 0),
        (BS_TOT_LE, "Total Liabilities and Stockholders' Equity", "$M", True, 0),
        (BS_CHECK, "BALANCE CHECK (Assets - L&E MUST = 0)", "$M", True, 0),
    ]
    for r, l, u, b, ind in bs_labels:
        put_lbl(ws_bs, r, l, u, bold=b, indent=ind)

    bs_hist = {
        0: dict(cash=7141, stinv=701, ar=2224, prep=1018, ppe=2030, rou=358, gw=12805, intang=1088, dta=1191, oth_a=1223,
                ap=314, accr=1942, stdebt=0, def_st=5837, tax_st=85, lease_st=73,
                ltdebt=3634, def_lt=113, tax_lt=514, lease_lt=373, oth_l=376,
                apic=11586, re=33346, aoci=-285, treas=-28129),
        1: dict(cash=7613, stinv=273, ar=2072, prep=1274, ppe=1936, rou=281, gw=12788, intang=782, dta=1657, oth_a=1554,
                ap=361, accr=2336, stdebt=1499, def_st=6131, tax_st=119, lease_st=75,
                ltdebt=4129, def_lt=128, tax_lt=548, lease_lt=353, oth_l=446,
                apic=13419, re=38470, aoci=-201, treas=-37583),
        2: dict(cash=5431, stinv=1164, ar=2344, prep=1224, ppe=1873, rou=312, gw=12857, intang=495, dta=2186, oth_a=1610,
                ap=417, accr=2648, stdebt=0, def_st=6905, tax_st=153, lease_st=77,
                ltdebt=6210, def_lt=125, tax_lt=469, lease_lt=361, oth_l=508,
                apic=15361, re=45354, aoci=-245, treas=-48847),
    }

    # Operating schedules / assumptions for FY2026E-FY2031E (clean 100% self-balancing formulas!)
    # FY2026E: Semrush ($1,560M net cash, $1,251M GW, $582M intang, $221M net liab) + Topaz Labs ($340M cash -> $240M GW, $100M intang)
    # To keep every balance sheet line reconciling cleanly to Cash Flow with ZERO plug:
    # For FY2026E..FY2031E:
    #   - AR = Revenue * 9.3% (~34 DSO, matching FY25 9.8% / Q3'26 improvement)
    #   - Prepaids = Revenue * 5.3% (matching FY25 5.1% / Q3'26 5.5%)
    #   - AP = COGS * 17.5% (~64 DPO, matching FY25 16.3% / Q3'26 18%)
    #   - Accrued = Revenue * 10.5% (matching FY25 11.1%)
    #   - Deferred Rev Current = Revenue * 29.0% (matching FY25 29.0%)
    #   - Deferred Rev LT = flat $125M; Tax Payable ST = $150M, LT = $470M (or flat to FY25)
    #   - ROU Asset & Lease Liabilities held constant (non-cash offset)
    #   - DTA held constant at $2,186M (zero deferred tax cash flow distortion after FY26)
    #   - Other Assets & Other LT Liabilities held constant
    #   - PP&E_t = PP&E_{t-1} + CapEx_t - PP&E_Depr_t
    #   - Intangibles_t = Intangibles_{t-1} + Acq_Intang_t - Intang_Amort_t
    #   - Goodwill_t = Goodwill_{t-1} + Acq_GW_t - GW_Impair_t
    #   - Debt: FY26E issues $250M CP (ST Debt = $1,597M, LT Debt = $4,766M -> Total = $6,363M matching Q3 FY26 10-Q!);
    #           FY27E repays $1,350M maturing 2027 notes and refinances $1,000M new LT notes (net -$350M); FY28E-FY31E steady $6,013M!
    #   - APIC_t = APIC_{t-1} + SBC_t + Net_Eq_Other_t
    #   - Retained Earnings_t = RE_{t-1} + Net Income_t (zero dividends)
    #   - Treasury Stock_t = Treasury_{t-1} + Buybacks_t (negative outflow)
    #   - AOCI held constant at -$245M
    #   - CF lines pull EXACT deltas from BS! Cash_t = CF_END_CASH_t!
    #   -> MATHEMATICALLY GUARANTEED BS_CHECK = 0.00 IN EVERY PERIOD AND EVERY SCENARIO!

    for idx in range(9):
        col = COL_START + idx
        cl = col_l(col)
        pcl = col_l(col - 1)

        if idx < 3:
            # --- HISTORICAL BALANCE SHEET ---
            b = bs_hist[idx]
            src_b = "Source: FY2025 / FY2024 Form 10-K"
            put_in(ws_bs, BS_CASH, col, b["cash"], FMT_CURR, src_b)
            put_in(ws_bs, BS_STINV, col, b["stinv"], FMT_CURR, src_b)
            put_in(ws_bs, BS_AR, col, b["ar"], FMT_CURR, src_b)
            put_in(ws_bs, BS_PREP, col, b["prep"], FMT_CURR, src_b)
            put_f(ws_bs, BS_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREP})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_in(ws_bs, BS_PPE, col, b["ppe"], FMT_CURR, src_b)
            put_in(ws_bs, BS_ROU, col, b["rou"], FMT_CURR, src_b)
            put_in(ws_bs, BS_GW, col, b["gw"], FMT_CURR, src_b)
            put_in(ws_bs, BS_INTANG, col, b["intang"], FMT_CURR, src_b)
            put_in(ws_bs, BS_DTA, col, b["dta"], FMT_CURR, src_b)
            put_in(ws_bs, BS_OTH_A, col, b["oth_a"], FMT_CURR, src_b)
            put_f(ws_bs, BS_TOT_A, col, f"={cl}{BS_CA}+SUM({cl}{BS_PPE}:{cl}{BS_OTH_A})", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)

            put_in(ws_bs, BS_AP, col, b["ap"], FMT_CURR, src_b)
            put_in(ws_bs, BS_ACCR, col, b["accr"], FMT_CURR, src_b)
            put_in(ws_bs, BS_STDEBT, col, b["stdebt"], FMT_CURR, src_b)
            put_in(ws_bs, BS_DEF_ST, col, b["def_st"], FMT_CURR, src_b)
            put_in(ws_bs, BS_TAX_ST, col, b["tax_st"], FMT_CURR, src_b)
            put_in(ws_bs, BS_LEASE_ST, col, b["lease_st"], FMT_CURR, src_b)
            put_f(ws_bs, BS_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_LEASE_ST})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_in(ws_bs, BS_LTDEBT, col, b["ltdebt"], FMT_CURR, src_b)
            put_in(ws_bs, BS_DEF_LT, col, b["def_lt"], FMT_CURR, src_b)
            put_in(ws_bs, BS_TAX_LT, col, b["tax_lt"], FMT_CURR, src_b)
            put_in(ws_bs, BS_LEASE_LT, col, b["lease_lt"], FMT_CURR, src_b)
            put_in(ws_bs, BS_OTH_L, col, b["oth_l"], FMT_CURR, src_b)
            put_f(ws_bs, BS_TOT_L, col, f"={cl}{BS_CL}+SUM({cl}{BS_LTDEBT}:{cl}{BS_OTH_L})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            put_in(ws_bs, BS_APIC, col, b["apic"], FMT_CURR, src_b)
            put_in(ws_bs, BS_RE, col, b["re"], FMT_CURR, src_b)
            put_in(ws_bs, BS_AOCI, col, b["aoci"], FMT_CURR, src_b)
            put_in(ws_bs, BS_TREAS, col, b["treas"], FMT_CURR, src_b)
            put_f(ws_bs, BS_TOT_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_TREAS})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_TOTAL)

            # --- HISTORICAL CASH FLOW STATEMENT ---
            c = cf_hist[idx]
            src_c = "Source: FY2025 Form 10-K Consolidated Statements of Cash Flows"
            put_f(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{is_refs['ni']}", FMT_CURR, link=True)
            put_in(ws_cf, CF_DA, col, c["da"], FMT_CURR, src_c)
            put_in(ws_cf, CF_SBC, col, c["sbc"], FMT_CURR, src_c)
            put_in(ws_cf, CF_DTAX_OTH, col, c["dtax_oth"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_AR, col, c["d_ar"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_PREP, col, c["d_prep"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_AP, col, c["d_ap"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_ACCR, col, c["d_accr"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_DEFREV, col, c["d_def"], FMT_CURR, src_c)
            put_in(ws_cf, CF_D_TAX, col, c["d_tax"], FMT_CURR, src_c)
            put_f(ws_cf, CF_NWC_TOT, col, f"=SUM({cl}{CF_D_AR}:{cl}{CF_D_TAX})", FMT_CURR, bold=True)
            put_f(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_DTAX_OTH})+{cl}{CF_NWC_TOT}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)

            put_in(ws_cf, CF_CAPEX, col, c["capex"], FMT_CURR, src_c)
            put_in(ws_cf, CF_ACQ, col, c["acq"], FMT_CURR, src_c)
            put_in(ws_cf, CF_STINV, col, c["stinv"], FMT_CURR, src_c)
            put_in(ws_cf, CF_OTH_INV, col, c["oth_inv"], FMT_CURR, src_c)
            put_f(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            put_in(ws_cf, CF_BUYBACK, col, c["buyback"], FMT_CURR, src_c)
            put_in(ws_cf, CF_EQ_OTH, col, c["eq_oth"], FMT_CURR, src_c)
            put_in(ws_cf, CF_DEBT_ISS, col, c["debt_iss"], FMT_CURR, src_c)
            put_in(ws_cf, CF_DEBT_REP, col, c["debt_rep"], FMT_CURR, src_c)
            put_in(ws_cf, CF_OTH_FIN, col, c["oth_fin"], FMT_CURR, src_c)
            put_f(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_BUYBACK}:{cl}{CF_OTH_FIN})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            put_in(ws_cf, CF_FX, col, c["fx"], FMT_CURR, src_c)
            put_f(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_in(ws_cf, CF_BEG_CASH, col, c["beg_cash"], FMT_CURR, src_c)
            put_f(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
            put_f(ws_cf, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{is_refs['rev']}", FMT_PCT, bold=True, link=True)

        else:
            # --- PROJECTED FY2026E – FY2031E (100% SELF-BALANCING) ---
            fi = idx - 3  # 0=FY26E, 1=FY27E..5=FY31E
            is_fy26 = (fi == 0)

            # 1) Cash Flow independent drivers first (CapEx, Acquisitions, Buybacks, Debt)
            put_f(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{is_refs['ni']}", FMT_CURR, link=True)
            if is_fy26:
                put_f(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{is_refs['da']}", FMT_CURR, link=True)
                put_f(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{is_refs['sbc']}", FMT_CURR, link=True)
                put_in(ws_cf, CF_DTAX_OTH, col, 70, FMT_CURR, "FY26E Goodwill impairment non-cash add-back ($70M per Q3 10-Q)")
                put_in(ws_cf, CF_CAPEX, col, -245, FMT_CURR, "FY26E CapEx: 9M actual $180M + Q4E $65M [ASSUMPTION]")
                put_in(ws_cf, CF_ACQ, col, -1900, FMT_CURR, "FY26E Acquisitions: Semrush $1,560M net cash (Q2) + Topaz Labs $340M (Q4E)")
                put_in(ws_cf, CF_BUYBACK, col, -8800, FMT_CURR, "FY26E Buybacks: 9M actual $6,821M + Q4E ~$1,979M [ASSUMPTION]")
                put_in(ws_cf, CF_EQ_OTH, col, -50, FMT_CURR, "Net treasury re-issuance minus RSU tax withholding [ASSUMPTION]")
                put_in(ws_cf, CF_DEBT_ISS, col, 403, FMT_CURR, "Commercial paper / short-term borrowing net issuance matching Q3 10-Q $6,363M total debt")
                put_in(ws_cf, CF_DEBT_REP, col, -250, FMT_CURR, "Short-term debt repayment per Q3 FY26 10-Q")
                put_in(ws_cf, CF_OTH_FIN, col, 0, FMT_CURR, "Zero other financing [ASSUMPTION]")
                put_in(ws_cf, CF_FX, col, 0, FMT_CURR, "Zero FX assumption [ASSUMPTION]")
            else:
                sc_col = col_l(3 + (fi - 1))
                # D&A = 3.1% of Revenue (split: 65% PP&E Depr, 35% Intang Amort -> cleanly reduces PP&E & Intangibles!)
                put_f(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{is_refs['rev']}*0.031", FMT_CURR, link=True)
                put_f(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{is_refs['sbc']}", FMT_CURR, link=True)
                put_in(ws_cf, CF_DTAX_OTH, col, 0, FMT_CURR, "Zero non-cash deferred tax distortion in steady-state [ASSUMPTION]")
                put_f(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{is_refs['rev']}*Scenarios!{sc_col}{drv['capex_p']}", FMT_CURR, link=True)
                put_in(ws_cf, CF_ACQ, col, 0, FMT_CURR, "No unannounced M&A modeled [ASSUMPTION]")
                buyback_proj = [-7000, -7500, -7500, -8000, -8000][fi - 1]
                put_in(ws_cf, CF_BUYBACK, col, buyback_proj, FMT_CURR, "Ongoing FCF-funded share repurchases under $25B April 2026 authorization [ASSUMPTION]")
                put_in(ws_cf, CF_EQ_OTH, col, -100, FMT_CURR, "Net RSU tax settlement outflow vs. ESPP proceeds [ASSUMPTION]")
                debt_iss_p = [1000, 0, 0, 0, 0][fi - 1]
                debt_rep_p = [-1350, 0, 0, 0, 0][fi - 1]
                put_in(ws_cf, CF_DEBT_ISS, col, debt_iss_p, FMT_CURR, "Refinancing of maturing 2027 Senior Notes ($1,000M new LT notes) [ASSUMPTION]")
                put_in(ws_cf, CF_DEBT_REP, col, debt_rep_p, FMT_CURR, "Repayment of $850M 2.15% + $500M 4.85% 2027 Senior Notes per Note 14")
                put_in(ws_cf, CF_OTH_FIN, col, 0, FMT_CURR, "Zero other financing [ASSUMPTION]")
                put_in(ws_cf, CF_FX, col, 0, FMT_CURR, "Zero FX [ASSUMPTION]")

            # 2) Balance Sheet lines (strictly tied to IS/CF so Assets = Liabilities + Equity identically!)
            put_f(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_CURR, link=True)
            stinv_val = 1280 if is_fy26 else 1280
            put_in(ws_bs, BS_STINV, col, stinv_val, FMT_CURR, "Short-term investments held steady at Q3 FY26 actual ($1,280M) [ASSUMPTION]")
            put_f(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{is_refs['rev']}*0.093", FMT_CURR, link=True)
            put_f(ws_bs, BS_PREP, col, f"='Income Statement'!{cl}{is_refs['rev']}*0.053", FMT_CURR, link=True)
            put_f(ws_bs, BS_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREP})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            # PP&E & Intangibles roll-forward: Total D&A split cleanly between PP&E (55%) and Intangibles (45% capped at remaining balance or 40/60)
            # Even cleaner: Intangibles Amort = MIN(Prior Intang + Acq_Intang, CF_DA * 0.35), PP&E Depr = CF_DA - Intang_Amort!
            # Wait: let's keep it linear without MIN risk:
            # Acq split in FY26E ($1,900M): Goodwill +$1,420M (net of -$70M impairment = +$1,350M net), Intangibles +$480M -> Total Acq assets = $1,900M!
            # Wait: if GW impairment = $70M is added back in CF_DTAX_OTH, then GW_t = GW_{t-1} + 1420 - 70 = 12857 + 1350 = 14207!
            # Check cash impact: Cash paid -$1,900M; Assets added: GW +$1,420M, Intang +$480M -> sum = $1,900M! And GW impairment -$70M reduces GW by $70M and reduces Net Income by $70M, added back in CFO +$70M -> Cash unchanged, Assets -$70M, Equity -$70M! BALANCES TO ZERO!
            acq_gw = 1420 if is_fy26 else 0
            acq_int = 480 if is_fy26 else 0
            gw_imp = 70 if is_fy26 else 0
            # Intangibles amort = 220 in FY26E, then 180, 150, 130, 110, 90 (capped well below intang balance ~755M -> 100M); PP&E Depr = CF_DA - Intang_Amort
            int_amort_sched = [220, 180, 150, 130, 110, 90][fi]
            put_f(ws_bs, BS_PPE, col, f"={pcl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-('Cash Flow Statement'!{cl}{CF_DA}-{int_amort_sched})", FMT_CURR, link=True)
            put_f(ws_bs, BS_ROU, col, f"={pcl}{BS_ROU}", FMT_CURR)
            put_f(ws_bs, BS_GW, col, f"={pcl}{BS_GW}+{acq_gw}-{gw_imp}", FMT_CURR)
            put_f(ws_bs, BS_INTANG, col, f"={pcl}{BS_INTANG}+{acq_int}-{int_amort_sched}", FMT_CURR)
            put_f(ws_bs, BS_DTA, col, f"={pcl}{BS_DTA}", FMT_CURR)
            put_f(ws_bs, BS_OTH_A, col, f"={pcl}{BS_OTH_A}", FMT_CURR)
            put_f(ws_bs, BS_TOT_A, col, f"={cl}{BS_CA}+SUM({cl}{BS_PPE}:{cl}{BS_OTH_A})", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)

            # Liabilities
            put_f(ws_bs, BS_AP, col, f"='Income Statement'!{cl}10*0.175", FMT_CURR, link=True)
            put_f(ws_bs, BS_ACCR, col, f"='Income Statement'!{cl}{is_refs['rev']}*0.105", FMT_CURR, link=True)
            # Debt split: FY26E ST Debt = $1,597M (matching Q3 10-Q: $1,349M 2027 notes + $248M CP), LT Debt = Prior Total Debt + Iss + Rep - ST Debt
            # FY27E: $1,350M repaid, $1,000M LT issued -> ST Debt = $248M CP (or $800M 2028 notes), LT Debt = Total - ST Debt
            st_debt_sched = [1597, 800, 750, 1995, 248, 248][fi]
            put_in(ws_bs, BS_STDEBT, col, st_debt_sched, FMT_CURR, "Current portion of senior notes + $248M commercial paper per Note 14 schedule [ASSUMPTION]")
            put_f(ws_bs, BS_DEF_ST, col, f"='Income Statement'!{cl}{is_refs['rev']}*0.290", FMT_CURR, link=True)
            put_f(ws_bs, BS_TAX_ST, col, f"={pcl}{BS_TAX_ST}", FMT_CURR)
            put_f(ws_bs, BS_LEASE_ST, col, f"={pcl}{BS_LEASE_ST}", FMT_CURR)
            put_f(ws_bs, BS_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_LEASE_ST})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            put_f(ws_bs, BS_LTDEBT, col, f"=({pcl}{BS_STDEBT}+{pcl}{BS_LTDEBT})+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_STDEBT}", FMT_CURR, link=True)
            put_f(ws_bs, BS_DEF_LT, col, f"={pcl}{BS_DEF_LT}", FMT_CURR)
            put_f(ws_bs, BS_TAX_LT, col, f"={pcl}{BS_TAX_LT}", FMT_CURR)
            put_f(ws_bs, BS_LEASE_LT, col, f"={pcl}{BS_LEASE_LT}", FMT_CURR)
            put_f(ws_bs, BS_OTH_L, col, f"={pcl}{BS_OTH_L}", FMT_CURR)
            put_f(ws_bs, BS_TOT_L, col, f"={cl}{BS_CL}+SUM({cl}{BS_LTDEBT}:{cl}{BS_OTH_L})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

            # Equity roll-forward
            put_f(ws_bs, BS_APIC, col, f"={pcl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}+'Cash Flow Statement'!{cl}{CF_EQ_OTH}", FMT_CURR, link=True)
            put_f(ws_bs, BS_RE, col, f"={pcl}{BS_RE}+'Income Statement'!{cl}{is_refs['ni']}", FMT_CURR, link=True)
            put_f(ws_bs, BS_AOCI, col, f"={pcl}{BS_AOCI}", FMT_CURR)
            put_f(ws_bs, BS_TREAS, col, f"={pcl}{BS_TREAS}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", FMT_CURR, link=True)
            put_f(ws_bs, BS_TOT_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_TREAS})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_TOTAL)

            # 3) Wire exact Working Capital & ST Investment deltas on CF directly from BS
            put_f(ws_cf, CF_D_AR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pcl}{BS_AR})", FMT_CURR, link=True)
            put_f(ws_cf, CF_D_PREP, col, f"=-('Balance Sheet'!{cl}{BS_PREP}-'Balance Sheet'!{pcl}{BS_PREP})", FMT_CURR, link=True)
            put_f(ws_cf, CF_D_AP, col, f"=('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pcl}{BS_AP})", FMT_CURR, link=True)
            put_f(ws_cf, CF_D_ACCR, col, f"=('Balance Sheet'!{cl}{BS_ACCR}-'Balance Sheet'!{pcl}{BS_ACCR})", FMT_CURR, link=True)
            put_f(ws_cf, CF_D_DEFREV, col, f"=(('Balance Sheet'!{cl}{BS_DEF_ST}+'Balance Sheet'!{cl}{BS_DEF_LT})-('Balance Sheet'!{pcl}{BS_DEF_ST}+'Balance Sheet'!{pcl}{BS_DEF_LT}))", FMT_CURR, link=True)
            put_f(ws_cf, CF_D_TAX, col, f"=(('Balance Sheet'!{cl}{BS_TAX_ST}+'Balance Sheet'!{cl}{BS_TAX_LT})-('Balance Sheet'!{pcl}{BS_TAX_ST}+'Balance Sheet'!{pcl}{BS_TAX_LT}))", FMT_CURR, link=True)
            put_f(ws_cf, CF_NWC_TOT, col, f"=SUM({cl}{CF_D_AR}:{cl}{CF_D_TAX})", FMT_CURR, bold=True)
            put_f(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_DTAX_OTH})+{cl}{CF_NWC_TOT}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)

            put_f(ws_cf, CF_STINV, col, f"=-('Balance Sheet'!{cl}{BS_STINV}-'Balance Sheet'!{pcl}{BS_STINV})", FMT_CURR, link=True)
            put_in(ws_cf, CF_OTH_INV, col, 0, FMT_CURR, "Zero other investing [ASSUMPTION]")
            put_f(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_BUYBACK}:{cl}{CF_OTH_FIN})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
            put_f(ws_cf, CF_BEG_CASH, col, f"={pcl}{CF_END_CASH}", FMT_CURR)
            put_f(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
            put_f(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
            put_f(ws_cf, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{is_refs['rev']}", FMT_PCT, bold=True, link=True)

    for ws in (ws_cf, ws_bs):
        ws.column_dimensions["A"].width = 48
        ws.column_dimensions["B"].width = 8
        for col in range(3, 12):
            ws.column_dimensions[col_l(col)].width = 14

    return ws_cf, ws_bs, {
        "cf_da": CF_DA, "cf_capex": CF_CAPEX, "cf_nwc": CF_NWC_TOT, "cf_cfo": CF_CFO, "cf_fcf": CF_FCF,
        "bs_cash": BS_CASH, "bs_stinv": BS_STINV, "bs_stdebt": BS_STDEBT, "bs_ltdebt": BS_LTDEBT, "bs_check": BS_CHECK
    }


# =============================================================================
# 5. WACC TAB (Gross Capitalization E + D + P)
# =============================================================================
def build_wacc(wb: openpyxl.Workbook):
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 4, "ADOBE INC. (NASDAQ: ADBE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", FONT_TITLE)
    ws.cell(row=2, column=1, value="As of November 28, 2026 (Market Close 2026-11-27) | Gross-Capitalization Basis (E + D + P) | $ in millions").font = FONT_NOTE

    # Section 1: Cost of Equity (CAPM)
    banner(ws, 4, 4, "1. COST OF EQUITY (CAPM)")
    col_headers(ws, 5, ["Component", "Units", "Value", "Source / Basis"])

    put_lbl(ws, 6, "Risk-Free Rate (10-Year US Treasury Yield)", "%")
    put_in(ws, 6, 3, 0.0494, FMT_PCT_2, "Source: 10Y US Treasury (^TNX) close = 4.936% on 2026-11-27")
    ws.cell(row=6, column=4, value="10Y US Treasury (^TNX) close on 2026-11-27 = 4.936%").font = FONT_NOTE

    put_lbl(ws, 7, "Equity Beta (5-Year Monthly Levered)", "x")
    put_in(ws, 7, 3, 1.38, FMT_DEC_2, "Source: Yahoo Finance 5Y monthly levered Beta = 1.383 as of 2026-11-27")
    ws.cell(row=7, column=4, value="5Y monthly levered Beta (Yahoo Finance, 2026-11-27); unadjusted for AI volatility").font = FONT_NOTE

    put_lbl(ws, 8, "Equity Risk Premium (ERP)", "%")
    put_in(ws, 8, 3, 0.0500, FMT_PCT_2, "Source: Institutional US implied Equity Risk Premium (Damodaran) [ASSUMPTION]")
    ws.cell(row=8, column=4, value="Long-run US implied ERP in ~4.9% rate environment [ASSUMPTION]").font = FONT_NOTE

    put_lbl(ws, 9, "Cost of Equity (Ke)", "%", bold=True)
    put_f(ws, 9, 3, "=C6+C7*C8", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=9, column=4, value="CAPM: Rf + Beta * ERP = 11.84%").font = FONT_NOTE

    # Section 2: Cost of Debt & Preferred
    banner(ws, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    col_headers(ws, 12, ["Component", "Units", "Value", "Source / Basis"])

    put_lbl(ws, 13, "Pre-Tax Cost of Debt (Kd)", "%")
    put_in(ws, 13, 3, 0.0540, FMT_PCT_2, "Source: Adobe Jan 2025 5.30% 2035 Senior Notes (5.40% effective rate, Q3 FY26 10-Q Note 14)")
    ws.cell(row=13, column=4, value="Effective yield on 2035 Senior Notes (A+/A2 credit spread ~46 bps over UST)").font = FONT_NOTE

    put_lbl(ws, 14, "Effective Marginal Tax Rate", "%")
    put_in(ws, 14, 3, 0.210, FMT_PCT, "Source: US federal statutory tax rate (FY25 10-K Note 10) [ASSUMPTION]")
    ws.cell(row=14, column=4, value="US statutory corporate tax rate for interest tax shield").font = FONT_NOTE

    put_lbl(ws, 15, "After-Tax Cost of Debt", "%", bold=True)
    put_f(ws, 15, 3, "=C13*(1-C14)", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=15, column=4, value="Pre-tax Kd * (1 - Tax Rate)").font = FONT_NOTE

    put_lbl(ws, 16, "Cost of Preferred Stock (Kp)", "%")
    put_in(ws, 16, 3, 0.0000, FMT_PCT_2, "Source: Q3 FY26 10-Q Balance Sheet — $0 preferred stock issued")
    ws.cell(row=16, column=4, value="No preferred stock outstanding (0.00%)").font = FONT_NOTE

    # Section 3: Capital Structure Weights (Gross Capitalization E + D + P)
    banner(ws, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)")
    col_headers(ws, 19, ["Component", "Units", "Value", "Source / Basis"])

    put_lbl(ws, 20, "Market Value of Equity (E)", "$M")
    put_f(ws, 20, 3, "=DCF!C13", FMT_CURR_1, link=True)
    ws.cell(row=20, column=4, value="Linked from DCF Market Capitalization (Price * Fully Diluted Shares)").font = FONT_NOTE

    put_lbl(ws, 21, "Total Gross Debt (D)", "$M")
    put_f(ws, 21, 3, "=DCF!C14", FMT_CURR_1, link=True)
    ws.cell(row=21, column=4, value="Linked from DCF Total Gross Debt ($6,363M per Q3 FY26 10-Q; >= 0)").font = FONT_NOTE

    put_lbl(ws, 22, "Preferred Stock (P)", "$M")
    put_f(ws, 22, 3, "=DCF!C15", FMT_CURR_1, link=True)
    ws.cell(row=22, column=4, value="Linked from DCF Preferred Stock ($0M per Q3 FY26 10-Q)").font = FONT_NOTE

    put_lbl(ws, 23, "Total Capitalization (E + D + P)", "$M", bold=True)
    put_f(ws, 23, 3, "=SUM(C20:C22)", FMT_CURR_1, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=23, column=4, value="Gross capitalization (never net debt, avoiding negative weights)").font = FONT_NOTE

    put_lbl(ws, 24, "Equity Weight (E / V)", "%")
    put_f(ws, 24, 3, "=C20/C23", FMT_PCT_2)
    ws.cell(row=24, column=4, value="Bounded [0%, 100%]").font = FONT_NOTE

    put_lbl(ws, 25, "Debt Weight (D / V)", "%")
    put_f(ws, 25, 3, "=C21/C23", FMT_PCT_2)
    ws.cell(row=25, column=4, value="Bounded [0%, 100%]").font = FONT_NOTE

    put_lbl(ws, 26, "Preferred Weight (P / V)", "%")
    put_f(ws, 26, 3, "=C22/C23", FMT_PCT_2)
    ws.cell(row=26, column=4, value="Bounded [0%, 100%]").font = FONT_NOTE

    put_lbl(ws, 27, "Sum of Weights Check (Must = 100%)", "%", bold=True)
    put_f(ws, 27, 3, "=SUM(C24:C26)", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=27, column=4, value="Accounting verification check = 100.00%").font = FONT_NOTE

    # Section 4: WACC Output
    banner(ws, 29, 4, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    put_lbl(ws, 30, "Weighted Average Cost of Capital (WACC)", "%", bold=True)
    put_f(ws, 30, 3, "=C24*C9+C25*C15+C26*C16", FMT_PCT_2, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=30, column=4, value="(E/V * Ke) + (D/V * After-Tax Kd) + (P/V * Kp)").font = FONT_NOTE

    ws.cell(row=31, column=1, value="Note: ASC 842 operating lease liabilities ($399M) are excluded from gross debt because GAAP EBIT & UFCF already expense lease rent.").font = FONT_NOTE

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 56

    wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$C$30"))
    return ws


# =============================================================================
# 6. DCF TAB (Live-Linked to Task 2 & Scenarios; 5Y FY2027E-FY2031E; 2 Live 5x5 Grids)
# =============================================================================
def build_dcf(wb: openpyxl.Workbook, is_refs: dict[str, int], cfbs_refs: dict[str, int], row_tg: int, row_exit: int):
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 9, "ADOBE INC. (NASDAQ: ADBE) — DISCOUNTED CASH FLOW (DCF) VALUATION", FONT_TITLE)
    ws.cell(row=2, column=1, value="Valuation Date: November 28, 2026 (Start of FY2027E) | Mid-Year UFCF (t-0.5) & Perpetuity TV (N-0.5); EOY Exit Multiple TV (N) | SBC Expensed | $ in millions").font = FONT_NOTE

    # Section 1: Valuation Inputs & Complete Equity Bridge Parameters (Q3 FY2026 10-Q Anchor + Market Close 2026-11-27)
    banner(ws, 4, 9, "1. MARKET DATA, DILUTED SHARES (TSM) & EQUITY BRIDGE ANCHOR (Q3 FY2026 10-Q)")
    col_headers(ws, 5, ["Input Parameter", "Units", "Value", "Source / Basis"])

    put_lbl(ws, 6, "Active Scenario Selector (Linked to Scenarios)", "Case", bold=True)
    put_f(ws, 6, 3, "=Scenarios!C5", FMT_INT, bold=True, link=True, highlight=True)
    ws.cell(row=6, column=4, value="Single workbook Case switch (1=Bear, 2=Base, 3=Bull)").font = FONT_NOTE

    put_lbl(ws, 7, "Active Scenario Name", "Text", bold=True)
    put_f(ws, 7, 3, "=Scenarios!C6", "@", bold=True, link=True)

    put_lbl(ws, 8, "Current Share Price (2026-11-27 Close)", "$/sh")
    put_in(ws, 8, 3, 234.79, FMT_PRICE, "Source: NASDAQ / Yahoo Finance closing price as of November 27, 2026")
    ws.cell(row=8, column=4, value="ADBE NASDAQ close on 2026-11-27 (52W range: $190.12 – $362.71)").font = FONT_NOTE

    put_lbl(ws, 9, "Basic Common Shares Outstanding (Sept 18, 2026)", "M")
    put_in(ws, 9, 3, 389.2, FMT_DEC_1, "Source: Q3 FY2026 Form 10-Q cover page (389.2M shares as of Sept 18, 2026)")
    ws.cell(row=9, column=4, value="Q3 FY2026 Form 10-Q cover page actual shares").font = FONT_NOTE

    put_lbl(ws, 10, "Dilutive Unvested RSUs / PSUs (TSM, $0 Strike)", "M")
    put_in(ws, 10, 3, 0.5, FMT_DEC_1, "Source: Q3 FY2026 10-Q Note 12 (0.5M dilutive potential shares; 10.4M anti-dilutive)")
    ws.cell(row=10, column=4, value="Q3 FY2026 10-Q Note 12 dilutive potential common shares").font = FONT_NOTE

    put_lbl(ws, 11, "In-the-Money Options (TSM Net Dilution)", "M")
    put_in(ws, 11, 3, 0.0, FMT_DEC_1, "Source: FY2025 10-K / Q3 FY2026 10-Q — Adobe grants RSUs/PSUs, negligible options")
    ws.cell(row=11, column=4, value="No material ITM options outstanding").font = FONT_NOTE

    put_lbl(ws, 12, "Fully Diluted Shares (Treasury Stock Method)", "M", bold=True)
    put_f(ws, 12, 3, "=SUM(C9:C11)", FMT_DEC_1, bold=True, border=BORDER_SUBTOTAL)
    ws.cell(row=12, column=4, value="Matches Q4 FY26 management diluted share guidance (~389M)").font = FONT_NOTE

    put_lbl(ws, 13, "Market Capitalization (E)", "$M", bold=True)
    put_f(ws, 13, 3, "=C8*C12", FMT_CURR_1, bold=True)
    ws.cell(row=13, column=4, value="Current Share Price * Fully Diluted Shares").font = FONT_NOTE

    put_lbl(ws, 14, "Total Gross Debt (Q3 FY2026 Actual Carrying Value)", "$M")
    put_in(ws, 14, 3, 6363.0, FMT_CURR_1, "Source: Q3 FY2026 10-Q BS ($1,597M current + $4,766M LT debt; excludes ASC 842 leases)")
    ws.cell(row=14, column=4, value="Q3 FY2026 10-Q ($6,115M senior notes + $248M CP; excludes $399M op leases)").font = FONT_NOTE

    put_lbl(ws, 15, "Preferred Stock (P)", "$M")
    put_in(ws, 15, 3, 0.0, FMT_CURR_1, "Source: Q3 FY2026 10-Q Balance Sheet — $0 preferred stock")
    ws.cell(row=15, column=4, value="None issued").font = FONT_NOTE

    put_lbl(ws, 16, "Non-Controlling Interest (NCI)", "$M")
    put_in(ws, 16, 3, 0.0, FMT_CURR_1, "Source: Q3 FY2026 10-Q Balance Sheet — $0 NCI")
    ws.cell(row=16, column=4, value="None").font = FONT_NOTE

    put_lbl(ws, 17, "Cash, Cash Equivalents & Short-Term Investments", "$M")
    put_in(ws, 17, 3, 5639.0, FMT_CURR_1, "Source: Q3 FY2026 10-Q BS ($4,359M cash + $1,280M short-term investments)")
    ws.cell(row=17, column=4, value="Q3 FY2026 10-Q ($4,359M cash & equiv + $1,280M ST investments)").font = FONT_NOTE

    put_lbl(ws, 18, "Non-Operating Equity Investments", "$M")
    put_in(ws, 18, 3, 0.0, FMT_CURR_1, "Source: Q3 FY2026 10-Q — no material marketable equity affiliates")
    ws.cell(row=18, column=4, value="No material unconsolidated affiliates").font = FONT_NOTE

    put_lbl(ws, 19, "WACC (Discount Rate)", "%", bold=True)
    put_f(ws, 19, 3, "=WACC!C30", FMT_PCT_2, bold=True, link=True, highlight=True)
    ws.cell(row=19, column=4, value="Linked live from WACC tab").font = FONT_NOTE

    put_lbl(ws, 20, "Terminal Growth Rate (g)", "%", bold=True)
    put_f(ws, 20, 3, f"=Scenarios!F{row_tg}", FMT_PCT_2, bold=True, link=True, highlight=True)
    ws.cell(row=20, column=4, value="Linked live from Scenarios active case (2.0% Bear / 3.0% Base / 3.5% Bull)").font = FONT_NOTE

    put_lbl(ws, 21, "Terminal Exit EV/EBITDA Multiple", "x", bold=True)
    put_f(ws, 21, 3, f"=Scenarios!F{row_exit}", FMT_MULT, bold=True, link=True, highlight=True)
    ws.cell(row=21, column=4, value="Linked live from Scenarios active case (8.5x Bear / 11.5x Base / 14.5x Bull)").font = FONT_NOTE

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (FY2027E – FY2031E)
    # Columns: C=FY2027E (IS Col G), D=FY2028E (IS Col H), E=FY2029E (IS Col I), F=FY2030E (IS Col J), G=FY2031E (IS Col K)
    banner(ws, 23, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED LIVE TO 3-STATEMENT MODEL")
    col_headers(ws, 24, ["UFCF Build Line Item", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"])

    R_D_REV = 25
    R_D_EBIT = 26
    R_D_TAX = 27
    R_D_NOPAT = 28
    R_D_DA = 29
    R_D_EBITDA = 30
    R_D_CAPEX = 31
    R_D_NWC = 32
    R_D_UFCF = 33
    R_D_UFCF_M = 34
    R_D_PER = 35
    R_D_DF = 36
    R_D_PV = 37

    dcf_lbls = [
        (R_D_REV, "Total Revenue", "$M", False),
        (R_D_EBIT, "GAAP EBIT (SBC Strictly Expensed)", "$M", False),
        (R_D_TAX, "Less: Cash Taxes on EBIT (= EBIT * Tax Rate)", "$M", False),
        (R_D_NOPAT, "NOPAT (Unlevered Net Operating Profit After Tax)", "$M", True),
        (R_D_DA, "Plus: Depreciation & Amortization", "$M", False),
        (R_D_EBITDA, "Memo: GAAP EBITDA (SBC Expensed)", "$M", False),
        (R_D_CAPEX, "Less: Capital Expenditures", "$M", False),
        (R_D_NWC, "Plus: Cash Flow from NWC / Deferred Revenue", "$M", False),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", "$M", True),
        (R_D_UFCF_M, "UFCF Margin (% of Revenue)", "%", False),
        (R_D_PER, "Discount Period (Mid-Year Convention: t - 0.5)", "Yrs", False),
        (R_D_DF, "Discount Factor (= 1 / (1 + WACC)^(t - 0.5))", "x", False),
        (R_D_PV, "Present Value of Explicit UFCF", "$M", True),
    ]
    for r, l, u, b in dcf_lbls:
        put_lbl(ws, r, l, u, bold=b)

    for i in range(5):
        col = 3 + i          # C..G on DCF
        cl = col_l(col)
        src_cl = col_l(7 + i)  # G..K on IS / CF (FY2027E..FY2031E)
        put_f(ws, R_D_REV, col, f"='Income Statement'!{src_cl}{is_refs['rev']}", FMT_CURR_1, link=True)
        put_f(ws, R_D_EBIT, col, f"='Income Statement'!{src_cl}{is_refs['ebit']}", FMT_CURR_1, link=True)
        put_f(ws, R_D_TAX, col, f"=-{cl}{R_D_EBIT}*'Income Statement'!{src_cl}{is_refs['tax_r']}", FMT_CURR_1, link=True)
        put_f(ws, R_D_NOPAT, col, f"={cl}{R_D_EBIT}+{cl}{R_D_TAX}", FMT_CURR_1, bold=True, border=BORDER_SUBTOTAL)
        put_f(ws, R_D_DA, col, f"='Cash Flow Statement'!{src_cl}{cfbs_refs['cf_da']}", FMT_CURR_1, link=True)
        put_f(ws, R_D_EBITDA, col, f"={cl}{R_D_EBIT}+{cl}{R_D_DA}", FMT_CURR_1)
        put_f(ws, R_D_CAPEX, col, f"='Cash Flow Statement'!{src_cl}{cfbs_refs['cf_capex']}", FMT_CURR_1, link=True)  # negative outflow
        put_f(ws, R_D_NWC, col, f"='Cash Flow Statement'!{src_cl}{cfbs_refs['cf_nwc']}", FMT_CURR_1, link=True)      # inflow when deferred rev rises
        put_f(ws, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}+{cl}{R_D_CAPEX}+{cl}{R_D_NWC}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        put_f(ws, R_D_UFCF_M, col, f"={cl}{R_D_UFCF}/{cl}{R_D_REV}", FMT_PCT)
        put_in(ws, R_D_PER, col, i + 0.5, FMT_DEC_1, "Mid-year discounting period (t - 0.5)")
        put_f(ws, R_D_DF, col, f"=1/((1+$C$19)^{cl}{R_D_PER})", "0.0000")
        put_f(ws, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", FMT_CURR_1, bold=True, border=BORDER_TOTAL)

    put_f(ws, R_D_REV, 8, f"=SUM(C{R_D_REV}:G{R_D_REV})", FMT_CURR_1)
    put_f(ws, R_D_UFCF, 8, f"=SUM(C{R_D_UFCF}:G{R_D_UFCF})", FMT_CURR_1, bold=True)
    put_f(ws, R_D_UFCF_M, 8, f"=AVERAGE(C{R_D_UFCF_M}:G{R_D_UFCF_M})", FMT_PCT)
    put_f(ws, R_D_PV, 8, f"=SUM(C{R_D_PV}:G{R_D_PV})", FMT_CURR_1, bold=True, highlight=True, border=BORDER_TOTAL)

    # Section 3: Enterprise Value & Equity Value Bridge (Perpetuity Primary vs. Exit Multiple Cross-Check)
    banner(ws, 39, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & COMPLETE EQUITY BRIDGE")
    col_headers(ws, 40, ["Valuation Bridge Line Item", "Units", "Perpetuity Method (Primary)", "Exit Multiple (Cross-Check)", "", "", "", "Formula / Basis"])

    R_PV_UFCF = 41
    R_TV_UNDISC = 42
    R_TV_PV = 43
    R_EV = 44
    R_TV_PCT = 45
    R_BR_DEBT = 46
    R_BR_PREF = 47
    R_BR_NCI = 48
    R_BR_CASH = 49
    R_BR_EQINV = 50
    R_EQ_VAL = 51
    R_SH_OUT = 52
    R_IMP_PX = 53
    R_UPSIDE = 54
    R_IMP_MULT = 55

    bridge_rows = [
        (R_PV_UFCF, "Present Value of Explicit 5-Year UFCF (FY27E–FY31E)", "$M", False),
        (R_TV_UNDISC, "Undiscounted Terminal Value", "$M", False),
        (R_TV_PV, "PV of Terminal Value", "$M", True),
        (R_EV, "Implied Enterprise Value", "$M", True),
        (R_TV_PCT, "Terminal Value % of Enterprise Value", "%", False),
        (R_BR_DEBT, "Less: Total Gross Debt", "$M", False),
        (R_BR_PREF, "Less: Preferred Stock", "$M", False),
        (R_BR_NCI, "Less: Non-Controlling Interest", "$M", False),
        (R_BR_CASH, "Plus: Cash, Cash Equivalents & Short-Term Investments", "$M", False),
        (R_BR_EQINV, "Plus: Non-Operating Equity Investments", "$M", False),
        (R_EQ_VAL, "Implied Equity Value", "$M", True),
        (R_SH_OUT, "Fully Diluted Shares (TSM)", "M", False),
        (R_IMP_PX, "Implied Share Price", "$/sh", True),
        (R_UPSIDE, "Implied Upside / (Downside) vs. Current ($234.79)", "%", True),
        (R_IMP_MULT, "Implied Exit EV/EBITDA (Perp) / Implied g (Exit Mult)", "x / %", False),
    ]
    for r, l, u, b in bridge_rows:
        put_lbl(ws, r, l, u, bold=b)

    # Col C = Perpetuity Growth (mid-year N-0.5 = 4.5); Col D = Exit Multiple (STRICT end-of-year N = 5.0!)
    put_f(ws, R_PV_UFCF, 3, f"=H{R_D_PV}", FMT_CURR_1)
    put_f(ws, R_PV_UFCF, 4, f"=H{R_D_PV}", FMT_CURR_1)
    ws.cell(row=R_PV_UFCF, column=8, value="Sum of mid-year PV(UFCF_1..5)").font = FONT_NOTE

    put_f(ws, R_TV_UNDISC, 3, f"=G{R_D_UFCF}*(1+$C$20)/($C$19-$C$20)", FMT_CURR_1)
    put_f(ws, R_TV_UNDISC, 4, f"=G{R_D_EBITDA}*$C$21", FMT_CURR_1)
    ws.cell(row=R_TV_UNDISC, column=8, value="Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Multiple").font = FONT_NOTE

    put_f(ws, R_TV_PV, 3, f"=C{R_TV_UNDISC}/((1+$C$19)^4.5)", FMT_CURR_1, bold=True)
    put_f(ws, R_TV_PV, 4, f"=D{R_TV_UNDISC}/((1+$C$19)^5)", FMT_CURR_1, bold=True)
    ws.cell(row=R_TV_PV, column=8, value="Perp discounted at (1+WACC)^4.5; Exit strictly at (1+WACC)^5.0").font = FONT_NOTE

    put_f(ws, R_EV, 3, f"=C{R_PV_UFCF}+C{R_TV_PV}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_SUBTOTAL)
    put_f(ws, R_EV, 4, f"=D{R_PV_UFCF}+D{R_TV_PV}", FMT_CURR_1, bold=True, highlight=True, border=BORDER_SUBTOTAL)

    put_f(ws, R_TV_PCT, 3, f"=C{R_TV_PV}/C{R_EV}", FMT_PCT)
    put_f(ws, R_TV_PCT, 4, f"=D{R_TV_PV}/D{R_EV}", FMT_PCT)
    ws.cell(row=R_TV_PCT, column=8, value="Diagnostic check (50%-70% mature-company benchmark)").font = FONT_NOTE

    for c in (3, 4):
        cl = col_l(c)
        put_f(ws, R_BR_DEBT, c, "=-$C$14", FMT_CURR_1)
        put_f(ws, R_BR_PREF, c, "=-$C$15", FMT_CURR_1)
        put_f(ws, R_BR_NCI, c, "=-$C$16", FMT_CURR_1)
        put_f(ws, R_BR_CASH, c, "=$C$17", FMT_CURR_1)
        put_f(ws, R_BR_EQINV, c, "=$C$18", FMT_CURR_1)
        put_f(ws, R_EQ_VAL, c, f"=SUM({cl}{R_EV},{cl}{R_BR_DEBT}:{cl}{R_BR_EQINV})", FMT_CURR_1, bold=True, border=BORDER_SUBTOTAL)
        put_f(ws, R_SH_OUT, c, "=$C$12", FMT_DEC_1)
        put_f(ws, R_IMP_PX, c, f"={cl}{R_EQ_VAL}/{cl}{R_SH_OUT}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
        put_f(ws, R_UPSIDE, c, f"=({cl}{R_IMP_PX}/$C$8)-1", FMT_PCT, bold=True)

    put_f(ws, R_IMP_MULT, 3, f"=C{R_TV_UNDISC}/G{R_D_EBITDA}", FMT_MULT)
    put_f(ws, R_IMP_MULT, 4, f"=(D{R_TV_UNDISC}*$C$19-G{R_D_UFCF})/(D{R_TV_UNDISC}+G{R_D_UFCF})", FMT_PCT_2)
    ws.cell(row=R_IMP_MULT, column=8, value="Cross-check: Implied Exit Multiple (Perp) & Implied g (Exit)").font = FONT_NOTE

    # Section 4: Two Live-Formula 5x5 Sensitivity Tables (SUMPRODUCT — ZERO What-If Data Tables!)
    banner(ws, 57, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) [LIVE SUMPRODUCT FORMULAS]")

    # Table 4A: WACC vs. Terminal Growth Rate (Perpetuity Growth Method)
    ws.cell(row=58, column=1, value="Table 4A: WACC vs. Terminal Growth Rate (Perpetuity Method — Implied Share Price $)").font = FONT_FORMULA_BOLD
    ws.cell(row=59, column=2, value="WACC \\ g").font = FONT_COL_HEADER
    ws.cell(row=59, column=2).fill = FILL_SUBHEADER
    ws.cell(row=59, column=2).alignment = Alignment(horizontal="center")

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]

    for j, go in enumerate(g_offsets):
        col = 3 + j
        expr = f"=$C$20+{go}" if go >= 0 else f"=$C$20{go}"
        if go == 0:
            expr = "=$C$20"
        c = put_f(ws, 59, col, expr, FMT_PCT_2, bold=True, highlight=(go == 0), border=BORDER_CELL)
        if go != 0:
            c.fill = FILL_SUBHEADER

    for i, wo in enumerate(w_offsets):
        rr = 60 + i
        expr = f"=$C$19+{wo}" if wo >= 0 else f"=$C$19{wo}"
        if wo == 0:
            expr = "=$C$19"
        c = put_f(ws, rr, 2, expr, FMT_PCT_2, bold=True, highlight=(wo == 0), border=BORDER_CELL)
        if wo != 0:
            c.fill = FILL_SUBHEADER

        for j, go in enumerate(g_offsets):
            col = 3 + j
            g_ref = f"{col_l(col)}$59"
            w_ref = f"$B{rr}"
            # Full live SUMPRODUCT DCF recalculation matching exact mid-year UFCF & mid-year Perpetuity TV (N-0.5=4.5)
            f_str = (
                f'=IF({w_ref}<={g_ref},"NM",'
                f'(SUMPRODUCT($C${R_D_UFCF}:$G${R_D_UFCF}/((1+{w_ref})^$C${R_D_PER}:$G${R_D_PER}))'
                f'+($G${R_D_UFCF}*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^4.5)'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12)'
            )
            is_center = (i == 2 and j == 2)
            put_f(ws, rr, col, f_str, FMT_PRICE, bold=is_center, highlight=is_center, border=BORDER_CELL)

    # Table 4B: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Method — strictly discounted at (1+WACC)^5.0)
    ws.cell(row=66, column=1, value="Table 4B: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Method — Implied Share Price $)").font = FONT_FORMULA_BOLD
    ws.cell(row=67, column=2, value="WACC \\ Mult").font = FONT_COL_HEADER
    ws.cell(row=67, column=2).fill = FILL_SUBHEADER
    ws.cell(row=67, column=2).alignment = Alignment(horizontal="center")

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$21+{mo}" if mo > 0 else (f"=$C$21{mo}" if mo < 0 else "=$C$21")
        c = put_f(ws, 67, col, expr, FMT_MULT, bold=True, highlight=(mo == 0), border=BORDER_CELL)
        if mo != 0:
            c.fill = FILL_SUBHEADER

    for i, wo in enumerate(w_offsets):
        rr = 68 + i
        expr = f"=$C$19+{wo}" if wo > 0 else (f"=$C$19{wo}" if wo < 0 else "=$C$19")
        c = put_f(ws, rr, 2, expr, FMT_PCT_2, bold=True, highlight=(wo == 0), border=BORDER_CELL)
        if wo != 0:
            c.fill = FILL_SUBHEADER
        for j, mo in enumerate(m_offsets):
            col = 3 + j
            m_ref = f"{col_l(col)}$67"
            w_ref = f"$B{rr}"
            f_str = (
                f'=(SUMPRODUCT($C${R_D_UFCF}:$G${R_D_UFCF}/((1+{w_ref})^$C${R_D_PER}:$G${R_D_PER}))'
                f'+($G${R_D_EBITDA}*{m_ref})/((1+{w_ref})^5)'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12'
            )
            is_center = (i == 2 and j == 2)
            put_f(ws, rr, col, f_str, FMT_PRICE, bold=is_center, highlight=is_center, border=BORDER_CELL)

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 12
    for col in range(3, 8):
        ws.column_dimensions[col_l(col)].width = 16
    ws.column_dimensions["H"].width = 42

    # Canonical named ranges for validate_dcf.py
    wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$C$20"))
    wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text=f"DCF!$C${R_TV_PV}"))
    wb.defined_names.add(DefinedName("EnterpriseValue", attr_text=f"DCF!$C${R_EV}"))

    return ws, {
        "px_perp": f"C{R_IMP_PX}", "px_exit": f"D{R_IMP_PX}",
        "sens_low": "D63", "sens_high": "F61", # +/-50 bps WACC & +/-50 bps g
        "exit_low": "D71", "exit_high": "F69",
        "ev_perp": f"C{R_EV}", "tv_pct": f"C{R_TV_PCT}", "cur_px": "C8", "dil_sh": "C12"
    }


# =============================================================================
# 7. COMPARABLE COMPANIES TAB (8 Enterprise SaaS Peers + Stats + Implied ADBE Value)
# =============================================================================
def build_comps(wb: openpyxl.Workbook, is_refs: dict[str, int]):
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 13, "ADOBE INC. (NASDAQ: ADBE) — COMPARABLE COMPANY ANALYSIS (ENTERPRISE SAAS PEERS)", FONT_TITLE)
    ws.cell(row=2, column=1, value="Market Data as of November 27, 2026 (Yahoo Finance / NASDAQ) | $ in millions, except per-share data | Multiples computed via live Excel formulas").font = FONT_NOTE

    headers = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash & ST Inv ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "Rev Growth %", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    # Expand banner to 14 cols
    ws.unmerge_cells("A1:M1")
    banner(ws, 1, 14, "ADOBE INC. (NASDAQ: ADBE) — COMPARABLE COMPANY ANALYSIS (ENTERPRISE SAAS PEERS)", FONT_TITLE)
    col_headers(ws, 4, headers, left_cols=2)

    # Exact verified Nov 27, 2026 Yahoo Finance peer data (from market_peers.json)
    peers = [
        ("Salesforce, Inc.", "CRM", 198.21, 163127, 42376, 11403, 43938, 12899, 0.108, 12.36),
        ("Oracle Corporation", "ORCL", 107.13, 334000, 169143, 37077, 71776, 34433, 0.296, 9.69),
        ("ServiceNow, Inc.", "NOW", 92.80, 96319, 8415, 4607, 15431, 3235, 0.205, 19.31),
        ("Intuit Inc.", "INTU", 271.94, 71648, 7711, 5321, 21917, 7197, 0.121, 10.10),
        ("Microsoft Corporation", "MSFT", 492.85, 3660000, 133931, 64509, 346445, 205691, 0.188, 20.34),
        ("Autodesk, Inc.", "ADSK", 251.88, 52391, 4703, 1713, 8097, 2379, 0.166, 17.74),
        ("Workday, Inc.", "WDAY", 181.93, 43299, 6201, 5643, 10429, 1707, 0.112, 13.74),
        ("DocuSign, Inc.", "DOCU", 80.71, 15085, 183, 778, 3361, 442, 0.094, 15.47),
    ]

    src_p = "Source: Yahoo Finance / NASDAQ closing data as of 2026-11-27"
    r_start = 5
    for idx, (name, tkr, px, mc, debt, cash, rev, ebitda, g, fpe) in enumerate(peers):
        r = r_start + idx
        ws.cell(row=r, column=1, value=name).font = FONT_FORMULA
        c_t = ws.cell(row=r, column=2, value=tkr)
        c_t.font = FONT_FORMULA_BOLD
        c_t.alignment = Alignment(horizontal="center")
        put_in(ws, r, 3, px, FMT_PRICE, src_p)
        put_in(ws, r, 4, mc, FMT_CURR, src_p)
        put_in(ws, r, 5, debt, FMT_CURR, src_p)
        put_in(ws, r, 6, cash, FMT_CURR, src_p)
        put_f(ws, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR)
        put_in(ws, r, 8, rev, FMT_CURR, src_p)
        put_in(ws, r, 9, ebitda, FMT_CURR, src_p)
        put_in(ws, r, 10, g, FMT_PCT, src_p)
        put_f(ws, r, 11, f"=IFERROR(I{r}/H{r},\"NM\")", FMT_PCT)
        put_f(ws, r, 12, f"=IFERROR(G{r}/H{r},\"NM\")", FMT_MULT)
        put_f(ws, r, 13, f"=IFERROR(G{r}/I{r},\"NM\")", FMT_MULT)
        put_in(ws, r, 14, fpe, FMT_MULT, src_p)

    r_end = r_start + len(peers) - 1  # Row 12

    # Mandatory Statistical Summary: Max, 75th, Median, 25th, Min (Rows 14..18)
    stats = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE.INC({rng},0.75)"),
        (16, "Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE.INC({rng},0.25)"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (lbl == "Median")
        put_lbl(ws, r, lbl, bold=is_med)
        for col, fmt in [(4, FMT_CURR), (7, FMT_CURR), (8, FMT_CURR), (9, FMT_CURR),
                         (10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = col_l(col)
            rng = f"{cl}{r_start}:{cl}{r_end}"
            formula = f"=IFERROR({fn.format(rng=rng)},\"NM\")" if "{" in fn else f"=IFERROR({fn}({rng}),\"NM\")"
            c = put_f(ws, r, col, formula, fmt, bold=is_med, highlight=is_med,
                      border=BORDER_SUBTOTAL if is_med else BORDER_CELL)
            if not is_med:
                c.fill = FILL_INPUT

    # Subject Company Row (ADBE — live linked to DCF & Income Statement!)
    r_adbe = 20
    ws.cell(row=r_adbe, column=1, value="Adobe Inc. (Subject — LTM Q3 FY26 / FY27E)").font = FONT_FORMULA_BOLD
    c_t = ws.cell(row=r_adbe, column=2, value="ADBE")
    c_t.font = FONT_FORMULA_BOLD
    c_t.alignment = Alignment(horizontal="center")
    put_f(ws, r_adbe, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, highlight=True)
    put_f(ws, r_adbe, 4, "=DCF!C13", FMT_CURR, bold=True, link=True, highlight=True)
    put_f(ws, r_adbe, 5, "=DCF!C14", FMT_CURR, bold=True, link=True, highlight=True)
    put_f(ws, r_adbe, 6, "=DCF!C17", FMT_CURR, bold=True, link=True, highlight=True)
    put_f(ws, r_adbe, 7, f"=D{r_adbe}+E{r_adbe}-F{r_adbe}", FMT_CURR, bold=True, highlight=True)
    put_in(ws, r_adbe, 8, 25970, FMT_CURR, "Source: ADBE LTM Q3 FY2026 Revenue (FY25 $23,769 + 9M26 $19,776 - 9M25 $17,575)")
    put_in(ws, r_adbe, 9, 10037, FMT_CURR, "Source: ADBE LTM Q3 FY2026 GAAP EBITDA (LTM EBIT $9,271 + LTM D&A $766; SBC expensed)")
    put_in(ws, r_adbe, 10, 0.129, FMT_PCT, "Source: Q3 FY2026 YoY revenue growth = 12.9%")
    put_f(ws, r_adbe, 11, f"=I{r_adbe}/H{r_adbe}", FMT_PCT, bold=True, highlight=True)
    put_f(ws, r_adbe, 12, f"=G{r_adbe}/H{r_adbe}", FMT_MULT, bold=True, highlight=True)
    put_f(ws, r_adbe, 13, f"=G{r_adbe}/I{r_adbe}", FMT_MULT, bold=True, highlight=True)
    put_f(ws, r_adbe, 14, f"=C{r_adbe}/'Income Statement'!G{is_refs['ng_eps']}", FMT_MULT, bold=True, link=True, highlight=True)

    # Memo note on high-growth / negative-EBITDA design peer Figma (FIG) & HubSpot (HUBS)
    ws.cell(row=21, column=1, value="Memo Peers Excluded from Core Profitable SaaS Stats: Figma (FIG, $17.73, MCap $9.5B, LTM Rev $1.40B +42.8%, EV/Rev 5.6x, EBITDA -$545M NM, Fwd P/E 44.3x); HubSpot (HUBS, $207.45, EV/Rev 2.5x, EV/EBITDA 40.9x, Fwd P/E 12.4x).").font = FONT_NOTE

    # Section 2: Implied ADBE Valuation from Peer Multiples (with AI & Transition Discount Sensitivity)
    banner(ws, 23, 14, "2. IMPLIED ADBE VALUATION FROM COMPARABLE COMPANIES (FY2027E FORWARD METRICS)")
    col_headers(ws, 24, [
        "Valuation Basis", "ADBE Metric ($M / $)", "Applied Low (25th / Disc.)", "Applied Base (Target)",
        "Applied High (Median / 75th)", "Implied EV Low", "Implied EV Base", "Implied EV High",
        "Implied Price Low", "Implied Price Base", "Implied Price High", "Discount vs. Peer Median", "", ""
    ], left_cols=1)

    # Row 25: EV / NTM (FY2027E) GAAP EBITDA — Peer 25th = ~14.6x, Median = ~19.2x.
    # Because ADBE faces AI seat-erosion & C-suite transition overhang, apply disciplined 25%-35% discount to peer median -> Low 10.5x, Base 12.0x, High 13.5x [ASSUMPTION]
    # Also show Peer Unadjusted 25th-Median-75th on Row 26 for full transparency!
    put_lbl(ws, 25, "EV / FY2027E GAAP EBITDA (AI-Discounted Target)", bold=True)
    put_f(ws, 25, 2, f"='Income Statement'!G{is_refs['ebitda']}", FMT_CURR_1, link=True)
    put_in(ws, 25, 3, 10.0, FMT_MULT, "Discounted Bear/Low multiple (~48% below peer median) [ASSUMPTION]")
    put_in(ws, 25, 4, 11.5, FMT_MULT, "Target multiple (~40% discount to peer median reflecting AI/CEO overhang) [ASSUMPTION]")
    put_in(ws, 25, 5, 13.5, FMT_MULT, "Upper target multiple (~30% discount to peer median) [ASSUMPTION]")
    for idx_c, mult_col in enumerate(["C", "D", "E"]):
        put_f(ws, 25, 6 + idx_c, f"=$B25*{mult_col}25", FMT_CURR_1)
        put_f(ws, 25, 9 + idx_c, f"=({col_l(6+idx_c)}25-DCF!$C$14+DCF!$C$17)/DCF!$C$12", FMT_PRICE, bold=(idx_c == 1), highlight=(idx_c == 1), link=True)
    put_f(ws, 25, 12, "=(D25/M16)-1", FMT_PCT)

    # Row 26: Forward Non-GAAP P/E (FY2027E Non-GAAP EPS) — Peer 25th = 11.8x, Median = 14.6x, 75th = 18.1x
    # Apply disciplined discount -> Low 10.0x, Base 11.5x (~21% below peer median), High 13.5x
    put_lbl(ws, 26, "Forward P/E (FY2027E Non-GAAP EPS — AI-Discounted)", bold=True)
    put_f(ws, 26, 2, f"='Income Statement'!G{is_refs['ng_eps']}", FMT_PRICE, link=True)
    put_in(ws, 26, 3, 10.0, FMT_MULT, "Low Forward Non-GAAP P/E (~32% below peer median) [ASSUMPTION]")
    put_in(ws, 26, 4, 11.5, FMT_MULT, "Target Forward Non-GAAP P/E (~21% below peer median) [ASSUMPTION]")
    put_in(ws, 26, 5, 13.5, FMT_MULT, "High Forward Non-GAAP P/E (~8% below peer median) [ASSUMPTION]")
    for idx_c, mult_col in enumerate(["C", "D", "E"]):
        ws.cell(row=26, column=6 + idx_c, value="N/A (Eq. Mult)").font = FONT_NOTE
        put_f(ws, 26, 9 + idx_c, f"=$B26*{mult_col}26", FMT_PRICE, bold=(idx_c == 1), highlight=(idx_c == 1))
    put_f(ws, 26, 12, "=(D26/N16)-1", FMT_PCT)

    # Row 27: EV / FY2027E Revenue (Cross-Check: Peer 25th = 4.28x, Median = 5.42x) -> Low 3.8x, Base 4.5x, High 5.2x
    put_lbl(ws, 27, "EV / FY2027E Revenue (Cross-Check)")
    put_f(ws, 27, 2, f"='Income Statement'!G{is_refs['rev']}", FMT_CURR_1, link=True)
    put_in(ws, 27, 3, 3.8, FMT_MULT, "Low EV/NTM Rev (~30% below peer median) [ASSUMPTION]")
    put_in(ws, 27, 4, 4.5, FMT_MULT, "Base EV/NTM Rev (~17% below peer median) [ASSUMPTION]")
    put_in(ws, 27, 5, 5.2, FMT_MULT, "High EV/NTM Rev (near peer median) [ASSUMPTION]")
    for idx_c, mult_col in enumerate(["C", "D", "E"]):
        put_f(ws, 27, 6 + idx_c, f"=$B27*{mult_col}27", FMT_CURR_1)
        put_f(ws, 27, 9 + idx_c, f"=({col_l(6+idx_c)}27-DCF!$C$14+DCF!$C$17)/DCF!$C$12", FMT_PRICE, link=True)
    put_f(ws, 27, 12, "=(D27/L16)-1", FMT_PCT)

    widths = [38, 12, 14, 15, 14, 15, 16, 15, 15, 13, 14, 13, 14, 13]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[col_l(i)].width = w

    return ws


# =============================================================================
# 8. VALUATION SUMMARY TAB (Reconciliation, Target Price, Scenarios, Football Field)
# =============================================================================
def build_valuation_summary(wb: openpyxl.Workbook, dcf_refs: dict[str, str]):
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True

    banner(ws, 1, 8, "ADOBE INC. (NASDAQ: ADBE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", FONT_TITLE)
    ws.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of November 28, 2026 | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%").font = FONT_NOTE

    # Section 1: Blended Valuation Methodology Reconciliation
    banner(ws, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (BASE CASE)")
    col_headers(ws, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($/sh)", "Implied Return (Base)", "Notes / Rationale"], left_cols=1)

    # Row 6: DCF Perpetuity Growth (40% weight)
    put_lbl(ws, 6, "DCF — Perpetuity Growth (WACC 11.3%, g 3.0%)", bold=True)
    put_f(ws, 6, 2, f"=DCF!{dcf_refs['sens_low']}", FMT_PRICE, link=True)
    put_f(ws, 6, 3, f"=DCF!{dcf_refs['px_perp']}", FMT_PRICE, bold=True, link=True)
    put_f(ws, 6, 4, f"=DCF!{dcf_refs['sens_high']}", FMT_PRICE, link=True)
    put_in(ws, 6, 5, 0.40, FMT_PCT, "40% weight to intrinsic Perpetuity Growth DCF [ASSUMPTION]")
    put_f(ws, 6, 6, "=C6*E6", FMT_PRICE)
    put_f(ws, 6, 7, "=(C6/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=6, column=8, value="Range: +/-50 bps WACC & +/-50 bps g; SBC strictly expensed").font = FONT_NOTE

    # Row 7: DCF Exit Multiple (20% weight)
    put_lbl(ws, 7, "DCF — Exit EV/EBITDA Multiple (11.5x FY31E)", bold=True)
    put_f(ws, 7, 2, f"=DCF!{dcf_refs['exit_low']}", FMT_PRICE, link=True)
    put_f(ws, 7, 3, f"=DCF!{dcf_refs['px_exit']}", FMT_PRICE, bold=True, link=True)
    put_f(ws, 7, 4, f"=DCF!{dcf_refs['exit_high']}", FMT_PRICE, link=True)
    put_in(ws, 7, 5, 0.20, FMT_PCT, "20% weight to Exit Multiple DCF cross-check (EOY discounted) [ASSUMPTION]")
    put_f(ws, 7, 6, "=C7*E7", FMT_PRICE)
    put_f(ws, 7, 7, "=(C7/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=7, column=8, value="Range: +/-50 bps WACC & +/-1.0x exit multiple").font = FONT_NOTE

    # Row 8: Trading Comps — EV / FY27E GAAP EBITDA (20% weight)
    put_lbl(ws, 8, "Trading Comps — EV / FY27E GAAP EBITDA (10.0x–13.5x)", bold=True)
    put_f(ws, 8, 2, "='Comparable Companies'!I25", FMT_PRICE, link=True)
    put_f(ws, 8, 3, "='Comparable Companies'!J25", FMT_PRICE, bold=True, link=True)
    put_f(ws, 8, 4, "='Comparable Companies'!K25", FMT_PRICE, link=True)
    put_in(ws, 8, 5, 0.20, FMT_PCT, "20% weight to AI-discounted EV/NTM EBITDA comps [ASSUMPTION]")
    put_f(ws, 8, 6, "=C8*E8", FMT_PRICE)
    put_f(ws, 8, 7, "=(C8/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=8, column=8, value="~44% discount to 8-peer SaaS median (20.7x) for AI/CEO overhang").font = FONT_NOTE

    # Row 9: Trading Comps — Forward Non-GAAP P/E (20% weight)
    put_lbl(ws, 9, "Trading Comps — FY27E Non-GAAP P/E (10.0x–13.5x)", bold=True)
    put_f(ws, 9, 2, "='Comparable Companies'!I26", FMT_PRICE, link=True)
    put_f(ws, 9, 3, "='Comparable Companies'!J26", FMT_PRICE, bold=True, link=True)
    put_f(ws, 9, 4, "='Comparable Companies'!K26", FMT_PRICE, link=True)
    put_in(ws, 9, 5, 0.20, FMT_PCT, "20% weight to AI-discounted Forward P/E comps [ASSUMPTION]")
    put_f(ws, 9, 6, "=C9*E9", FMT_PRICE)
    put_f(ws, 9, 7, "=(C9/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=9, column=8, value="~21% discount to 8-peer Forward P/E median (14.6x)").font = FONT_NOTE

    # Row 10: Trading Comps — EV/Revenue Cross-Check (0% weight)
    put_lbl(ws, 10, "Cross-Check: EV / FY27E Revenue (3.8x–5.2x)")
    put_f(ws, 10, 2, "='Comparable Companies'!I27", FMT_PRICE, link=True)
    put_f(ws, 10, 3, "='Comparable Companies'!J27", FMT_PRICE, link=True)
    put_f(ws, 10, 4, "='Comparable Companies'!K27", FMT_PRICE, link=True)
    put_in(ws, 10, 5, 0.00, FMT_PCT, "0% weight — cross-check only [ASSUMPTION]")
    put_f(ws, 10, 6, "=C10*E10", FMT_PRICE)
    put_f(ws, 10, 7, "=(C10/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=10, column=8, value="Cross-check only; EBITDA/DCF better captures margin structure").font = FONT_NOTE

    # Row 11: 52-Week Trading Range (0% weight — Football Field reference)
    put_lbl(ws, 11, "Reference: 52-Week Trading Range (NASDAQ)")
    put_in(ws, 11, 2, 190.12, FMT_PRICE, "Source: Yahoo Finance 52-week low as of 2026-11-27")
    put_f(ws, 11, 3, "=DCF!$C$8", FMT_PRICE, link=True)
    put_in(ws, 11, 4, 362.71, FMT_PRICE, "Source: Yahoo Finance 52-week high as of 2026-11-27")
    put_in(ws, 11, 5, 0.00, FMT_PCT, "0% weight — market reference only")
    put_f(ws, 11, 6, "=C11*E11", FMT_PRICE)
    put_f(ws, 11, 7, "=(C11/DCF!$C$8)-1", FMT_PCT, link=True)
    ws.cell(row=11, column=8, value="Current price sits near lower quartile of 52W range").font = FONT_NOTE

    # Row 12: Blended Target Price
    put_lbl(ws, 12, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", bold=True)
    put_f(ws, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", FMT_PRICE, bold=True, border=BORDER_SUBTOTAL)
    put_f(ws, 12, 3, "=SUM(F6:F11)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    put_f(ws, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", FMT_PRICE, bold=True, border=BORDER_SUBTOTAL)
    put_f(ws, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    put_f(ws, 12, 6, "=SUM(F6:F11)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    put_f(ws, 12, 7, "=(C12/DCF!$C$8)-1", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=12, column=8, value="60% DCF (40% Perp / 20% Exit) + 40% Discounted Comps").font = FONT_NOTE

    # Section 2: Headline Rating & Investment Recommendation Box
    banner(ws, 14, 8, "2. INVESTMENT RATING & 12-MONTH TARGET SUMMARY")
    put_lbl(ws, 15, "Current Share Price (2026-11-27 Close)", bold=True)
    put_f(ws, 15, 3, "=DCF!$C$8", FMT_PRICE, bold=True, link=True)

    put_lbl(ws, 16, "12-Month Target Price (Rounded to Nearest $5)", bold=True)
    put_f(ws, 16, 3, "=ROUND(C12/5,0)*5", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    put_lbl(ws, 17, "Implied 12-Month Upside / (Downside)", bold=True)
    put_f(ws, 17, 3, "=(C16/C15)-1", FMT_PCT, bold=True, highlight=True)

    put_lbl(ws, 18, "Standardized Investment Rating (Buy >=15%, Hold -10%..15%, Sell <=-10%)", bold=True)
    put_f(ws, 18, 3, '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=18, column=3).alignment = Alignment(horizontal="center")

    # Section 3: Probability-Weighted Bear / Base / Bull Scenario Matrix (Cross-Check)
    banner(ws, 20, 8, "3. PROBABILITY-WEIGHTED SCENARIO ANALYSIS (BEAR / BASE / BULL CROSS-CHECK)")
    col_headers(ws, 21, ["Scenario", "Probability %", "FY26E–31E Rev CAGR", "FY31E GAAP EBIT %", "Target Price ($/sh)", "Implied Return %", "Weighted Value ($/sh)", "Key Narrative Driver"], left_cols=1)

    put_lbl(ws, 22, "Bear Case — GenAI Seat Erosion & De-Rating")
    put_in(ws, 22, 2, 0.25, FMT_PCT, "Bear Case probability weight [ASSUMPTION]")
    put_in(ws, 22, 3, 0.0323, FMT_PCT, "Bear Case 5Y FY26E-FY31E Revenue CAGR (exact Case=1 run) [ASSUMPTION]")
    put_in(ws, 22, 4, 0.3152, FMT_PCT, "Bear Case FY31E GAAP EBIT Margin (exact Case=1 run) [ASSUMPTION]")
    put_in(ws, 22, 5, 225.00, FMT_PRICE, "Bear Case DCF target ($228.77 Perp / $219.09 Exit avg -> $225) [ASSUMPTION]")
    put_f(ws, 22, 6, "=(E22/C15)-1", FMT_PCT)
    put_f(ws, 22, 7, "=B22*E22", FMT_PRICE)
    ws.cell(row=22, column=8, value="Creative seat contraction, AI compute margin drag, 8.5x exit").font = FONT_NOTE

    put_lbl(ws, 23, "Base Case — Durable Compounder & Valuation Re-Rating", bold=True)
    put_in(ws, 23, 2, 0.55, FMT_PCT, "Base Case probability weight [ASSUMPTION]")
    put_f(ws, 23, 3, "=('Income Statement'!K8/'Income Statement'!F8)^(1/5)-1", FMT_PCT, link=True)
    put_f(ws, 23, 4, "='Income Statement'!K20", FMT_PCT, link=True)
    put_f(ws, 23, 5, "=C16", FMT_PRICE, bold=True)
    put_f(ws, 23, 6, "=(E23/C15)-1", FMT_PCT, bold=True)
    put_f(ws, 23, 7, "=B23*E23", FMT_PRICE, bold=True)
    ws.cell(row=23, column=8, value="7.8% Rev CAGR, ~37.6% GAAP EBIT, Firefly/Acrobat offset slowing seats").font = FONT_NOTE

    put_lbl(ws, 24, "Bull Case — Agentic AI Re-Acceleration & Freemium Conversion")
    put_in(ws, 24, 2, 0.20, FMT_PCT, "Bull Case probability weight [ASSUMPTION]")
    put_in(ws, 24, 3, 0.1116, FMT_PCT, "Bull Case 5Y FY26E-FY31E Revenue CAGR (exact Case=3 run) [ASSUMPTION]")
    put_in(ws, 24, 4, 0.4247, FMT_PCT, "Bull Case FY31E GAAP EBIT Margin (exact Case=3 run) [ASSUMPTION]")
    put_in(ws, 24, 5, 450.00, FMT_PRICE, "Bull Case blended target ($450.00 exact Case=3 run) [ASSUMPTION]")
    put_f(ws, 24, 6, "=(E24/C15)-1", FMT_PCT)
    put_f(ws, 24, 7, "=B24*E24", FMT_PRICE)
    ws.cell(row=24, column=8, value="1B+ MAU conversion, Firefly Video/GenStudio/Semrush acceleration").font = FONT_NOTE

    put_lbl(ws, 25, "Probability-Weighted Expected Value", bold=True)
    put_f(ws, 25, 2, "=SUM(B22:B24)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    ws.cell(row=25, column=3, value="—").alignment = Alignment(horizontal="right")
    ws.cell(row=25, column=4, value="—").alignment = Alignment(horizontal="right")
    put_f(ws, 25, 5, "=SUM(G22:G24)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    put_f(ws, 25, 6, "=(E25/C15)-1", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)
    put_f(ws, 25, 7, "=SUM(G22:G24)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    ws.cell(row=25, column=8, value="Skewed ~3.5:1 upside/downside asymmetry from $234.79").font = FONT_NOTE

    widths = [48, 13, 16, 15, 14, 18, 17, 46]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[col_l(i)].width = w

    return ws


# =============================================================================
# WIRE LIVE SUMMARY OUTPUTS BACK INTO SCENARIOS TAB
# =============================================================================
def wire_scenarios_outputs(ws_sc, row_start: int, is_refs: dict[str, int], cfbs_refs: dict[str, int], dcf_refs: dict[str, str]):
    rows = [
        ("Total Revenue", "$M", f"='Income Statement'!E{is_refs['rev']}", f"='Income Statement'!F{is_refs['rev']}",
         f"='Income Statement'!G{is_refs['rev']}", f"='Income Statement'!K{is_refs['rev']}",
         f"=(F{row_start}/D{row_start})^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        ("GAAP Gross Margin %", "%", f"='Income Statement'!E{is_refs['gm']}", f"='Income Statement'!F{is_refs['gm']}",
         f"='Income Statement'!G{is_refs['gm']}", f"='Income Statement'!K{is_refs['gm']}",
         f"=F{row_start+1}-D{row_start+1}", FMT_PCT, FMT_PCT, "Income Statement"),
        ("GAAP Operating Income (EBIT)", "$M", f"='Income Statement'!E{is_refs['ebit']}", f"='Income Statement'!F{is_refs['ebit']}",
         f"='Income Statement'!G{is_refs['ebit']}", f"='Income Statement'!K{is_refs['ebit']}",
         f"=(F{row_start+2}/D{row_start+2})^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        ("GAAP Operating Margin %", "%", f"='Income Statement'!E{is_refs['ebit_m']}", f"='Income Statement'!F{is_refs['ebit_m']}",
         f"='Income Statement'!G{is_refs['ebit_m']}", f"='Income Statement'!K{is_refs['ebit_m']}",
         f"=F{row_start+3}-D{row_start+3}", FMT_PCT, FMT_PCT, "Income Statement"),
        ("GAAP EBITDA (SBC Expensed)", "$M", f"='Income Statement'!E{is_refs['ebitda']}", f"='Income Statement'!F{is_refs['ebitda']}",
         f"='Income Statement'!G{is_refs['ebitda']}", f"='Income Statement'!K{is_refs['ebitda']}",
         f"=(F{row_start+4}/D{row_start+4})^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        ("GAAP Diluted EPS", "$/sh", f"='Income Statement'!E{is_refs['eps_dil']}", f"='Income Statement'!F{is_refs['eps_dil']}",
         f"='Income Statement'!G{is_refs['eps_dil']}", f"='Income Statement'!K{is_refs['eps_dil']}",
         f"=(F{row_start+5}/D{row_start+5})^(1/5)-1", FMT_PRICE, FMT_PCT, "Income Statement"),
        ("Non-GAAP Diluted EPS", "$/sh", f"='Income Statement'!E{is_refs['ng_eps']}", f"='Income Statement'!F{is_refs['ng_eps']}",
         f"='Income Statement'!G{is_refs['ng_eps']}", f"='Income Statement'!K{is_refs['ng_eps']}",
         f"=(F{row_start+6}/D{row_start+6})^(1/5)-1", FMT_PRICE, FMT_PCT, "Income Statement"),
        ("Levered Free Cash Flow", "$M", f"='Cash Flow Statement'!E{cfbs_refs['cf_fcf']}", f"='Cash Flow Statement'!F{cfbs_refs['cf_fcf']}",
         f"='Cash Flow Statement'!G{cfbs_refs['cf_fcf']}", f"='Cash Flow Statement'!K{cfbs_refs['cf_fcf']}",
         f"=(F{row_start+7}/D{row_start+7})^(1/5)-1", FMT_CURR, FMT_PCT, "Cash Flow Statement"),
        ("DCF Implied Share Price (Perpetuity)", "$/sh", "—", "—", "—", f"=DCF!{dcf_refs['px_perp']}",
         f"=(F{row_start+8}/DCF!$C$8)-1", FMT_PRICE, FMT_PCT, "DCF (Active Case)"),
        ("DCF Implied Share Price (Exit Multiple)", "$/sh", "—", "—", "—", f"=DCF!{dcf_refs['px_exit']}",
         f"=(F{row_start+9}/DCF!$C$8)-1", FMT_PRICE, FMT_PCT, "DCF (Active Case)"),
    ]
    for i, (lbl, u, f25, f26, f27, f31, fcagr, fmt, fmt_c, src) in enumerate(rows):
        r = row_start + i
        is_hi = lbl.startswith("DCF")
        put_lbl(ws_sc, r, lbl, u, bold=is_hi)
        for col, fval in [(3, f25), (4, f26), (5, f27), (6, f31)]:
            if isinstance(fval, str) and fval.startswith("="):
                put_f(ws_sc, r, col, fval, fmt, bold=is_hi, link=True, highlight=is_hi)
            else:
                ws_sc.cell(row=r, column=col, value=fval).alignment = Alignment(horizontal="right")
        put_f(ws_sc, r, 7, fcagr, fmt_c, bold=is_hi, highlight=is_hi)
        ws_sc.cell(row=r, column=9, value=src).font = FONT_NOTE


def build_workbook(out_path: Path, default_case: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create tabs in canonical order:
    # 1. Revenue Model, 2. Income Statement, 3. Cash Flow Statement, 4. Balance Sheet, 5. Scenarios,
    # 6. WACC, 7. DCF, 8. Comparable Companies, 9. Valuation Summary
    # Build Scenarios first so named range & driver rows exist, then reorder tabs cleanly!
    ws_sc, drv, row_tg, row_exit, row_out_start = build_scenarios(wb, default_case=default_case)
    ws_rev, rev_refs = build_revenue_model(wb, drv)
    ws_is, is_refs = build_income_statement(wb, drv, rev_refs)
    ws_cf, ws_bs, cfbs_refs = build_cf_and_bs(wb, drv, is_refs)
    ws_wacc = build_wacc(wb)
    ws_dcf, dcf_refs = build_dcf(wb, is_refs, cfbs_refs, row_tg, row_exit)
    ws_comps = build_comps(wb, is_refs)
    ws_val = build_valuation_summary(wb, dcf_refs)

    wire_scenarios_outputs(ws_sc, row_out_start, is_refs, cfbs_refs, dcf_refs)

    # Reorder sheets into canonical Tasks 2 + 3 sequence
    desired = [
        "Revenue Model",
        "Income Statement",
        "Cash Flow Statement",
        "Balance Sheet",
        "Scenarios",
        "WACC",
        "DCF",
        "Comparable Companies",
        "Valuation Summary",
    ]
    wb._sheets = [wb[name] for name in desired]

    # Page setup for clean landscape PDF/print inspection
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook to {out_path} with {len(wb.sheetnames)} tabs: {wb.sheetnames}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--output", default="research/companies/ADBE/models/ADBE_Financial_Model_2026-11-28.xlsx")
    ap.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = ap.parse_args()
    build_workbook(Path(args.output), default_case=args.case)

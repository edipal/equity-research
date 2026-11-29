#!/usr/bin/env python3
"""
Institutional 9-Tab Financial Model & Valuation Workbook Generator
Microsoft Corporation (NASDAQ: MSFT) — Initiating Coverage (As of 2026-11-28)
Canonical Tabs:
  Task 2: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios
  Task 3: WACC, DCF, Comparable Companies, Valuation Summary

All historical financials sourced from Microsoft SEC EDGAR filings:
  - FY2024 Form 10-K (filed 2024-07-30)
  - FY2026 Form 10-K (filed 2026-07-29)
  - Q1 FY2027 Form 10-Q (filed 2026-10-28, period ended 2026-09-30)
Market data sourced from Yahoo Finance as of 2026-11-27 close ($492.85/sh).
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Styling Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="595959")
F_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")

B_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_SUBTOTAL = Border(top=Side(style="thin", color="000000"), bottom=Side(style="thin", color="000000"))
B_TOTAL = Border(top=Side(style="thin", color="000000"), bottom=DOUBLE_SIDE)
B_HEADER = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD_M = "$#,##0;($#,##0);\"-\""
FMT_USD_M1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT1 = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def set_banner(ws, row, text, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 22
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def set_title(ws, title, subtitle, max_col=12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    ws.row_dimensions[1].height = 28
    for col in range(2, max_col + 1):
        ws.cell(row=1, column=col).fill = FILL_NAVY

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    s = ws.cell(row=2, column=1, value=subtitle)
    s.font = F_SUBTITLE
    s.alignment = ALIGN_L
    ws.row_dimensions[2].height = 18


def style_header_row(ws, row, headers, start_col=1):
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        col = start_col + i
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = F_HEADER
        cell.fill = FILL_HEADER
        cell.border = B_HEADER
        cell.alignment = ALIGN_L if i == 0 else ALIGN_C


def put_input(ws, row, col, val, num_fmt=FMT_USD_M, comment=None, bold=False, fill=FILL_INPUT):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = F_INPUT_BOLD if bold else F_INPUT
    if fill:
        cell.fill = fill
    cell.number_format = num_fmt
    cell.alignment = ALIGN_R if isinstance(val, (int, float)) else ALIGN_C
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def put_formula(ws, row, col, formula, num_fmt=FMT_USD_M, bold=False, italic=False, link=False, fill=None, border=None):
    cell = ws.cell(row=row, column=col, value=formula)
    if link:
        cell.font = F_LINK_BOLD if bold else F_LINK
    elif italic:
        cell.font = F_FORMULA_ITALIC
    else:
        cell.font = F_FORMULA_BOLD if bold else F_FORMULA
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.number_format = num_fmt
    cell.alignment = ALIGN_R
    return cell


def set_label(ws, row, col, text, bold=False, italic=False, fill=None, indent=0):
    cell = ws.cell(row=row, column=col, value=text)
    if bold:
        cell.font = F_FORMULA_BOLD
    elif italic:
        cell.font = F_FORMULA_ITALIC
    else:
        cell.font = F_FORMULA
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def autofit_columns(ws, widths):
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w


def build_workbook(output_path: Path, active_case: int = 2, scenario_snapshots=None):
    """
    Build the complete 9-tab MSFT Financial Model & Valuation Workbook.
    Column mapping across main operating sheets (IS, CF, BS, Revenue Model):
      Col A: Line Item
      Col B: FY2022A
      Col C: FY2023A
      Col D: FY2024A
      Col E: FY2025A
      Col F: FY2026A
      Col G: LTM Q1FY27A (IS/CF: 12M ended 2026-09-30; BS: As of 2026-09-30)
      Col H: FY2027E
      Col I: FY2028E
      Col J: FY2029E
      Col K: FY2030E
      Col L: FY2031E
    """
    wb = openpyxl.Workbook()
    # Create canonical 9 tabs in exact order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    PERIODS_11 = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
        "LTM Q1FY27A",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    PROJ_YEARS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    PROJ_COLS = ["H", "I", "J", "K", "L"]  # cols 8..12 on operating tabs

    # =========================================================================
    # TAB 5: SCENARIOS (Single workbook-wide Case selector + Bear/Base/Bull)
    # Build Scenarios layout FIRST so row coordinates are locked for all tabs!
    # =========================================================================
    set_title(
        ws_scen,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — SCENARIO MANAGER (BEAR / BASE / BULL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector Driving All 3-Statement & DCF Projections | All Forecast Drivers [ASSUMPTION]",
        max_col=8,
    )

    # Row 4: Single Case Selector (Named Range "Case" -> Scenarios!$C$4)
    set_label(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    ws_scen.cell(row=4, column=2, value="Case:").font = F_HEADER
    ws_scen.cell(row=4, column=2).alignment = ALIGN_R
    put_input(
        ws_scen, 4, 3, active_case, num_fmt="0",
        comment="Active Case Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case. Drives Revenue Model, IS, CF, BS, and DCF.",
        bold=True, fill=FILL_TOTAL,
    )
    ws_scen.cell(row=4, column=3).border = B_TOTAL
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")

    put_formula(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', num_fmt="@", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_scen.cell(row=4, column=4).alignment = ALIGN_C

    # Define stacked Bear / Base / Bull blocks with uniform 16-row stride
    # Each block: Banner (offset 0), Header (offset 1), 13 driver rows (offsets 2..14), blank (offset 15)
    # Block start rows: Bear = 6, Base = 22, Bull = 38; Active Case = 54
    SCEN_STRIDE = 16
    BEAR_START, BASE_START, BULL_START, ACTIVE_START = 6, 22, 38, 54

    # 13 standardized driver rows inside each block (offsets +2 to +14):
    # +2: Server Products & Cloud Services Growth (%)
    # +3: Microsoft 365 Commercial Growth (%)
    # +4: Microsoft 365 Consumer Growth (%)
    # +5: LinkedIn Growth (%)
    # +6: Dynamics Products & Cloud Growth (%)
    # +7: Other Segments Blended Growth (Enterprise/Xbox/Win/Search) (%)
    # +8: Gross Margin (%)
    # +9: R&D % of Revenue
    # +10: Sales & Marketing % of Revenue
    # +11: G&A % of Revenue
    # +12: D&A % of Revenue
    # +13: Cash CapEx % of Revenue
    # +14: Terminal Growth Rate (g) [Col C] / Exit EV/EBITDA Multiple (x) [Col D]

    scen_blocks = [
        ("1. BEAR CASE ASSUMPTIONS (Case = 1) — AI Digestion, Higher Depreciation & OpenAI Leakage [ASSUMPTION]", BEAR_START, {
            "srv":    [0.300, 0.200, 0.140, 0.110, 0.080],
            "m365c":  [0.115, 0.095, 0.080, 0.070, 0.060],
            "m365r":  [0.080, 0.060, 0.050, 0.040, 0.035],
            "lnkd":   [0.070, 0.065, 0.060, 0.055, 0.050],
            "dyn":    [0.100, 0.090, 0.080, 0.070, 0.065],
            "other":  [-0.025, 0.015, 0.020, 0.020, 0.020],
            "gm":     [0.658, 0.648, 0.645, 0.648, 0.650],
            "rd":     [0.106, 0.105, 0.104, 0.103, 0.102],
            "sm":     [0.075, 0.074, 0.073, 0.072, 0.071],
            "ga":     [0.023, 0.023, 0.022, 0.022, 0.021],
            "da":     [0.150, 0.165, 0.168, 0.165, 0.160],
            "capex":  [0.400, 0.350, 0.290, 0.240, 0.200],
            "tg":     0.0250,
            "exit_m": 12.0,
        }),
        ("2. BASE CASE ASSUMPTIONS (Case = 2) — Durable Hyperscale AI & Copilot Monetization [ASSUMPTION]", BASE_START, {
            "srv":    [0.380, 0.280, 0.220, 0.170, 0.135],
            "m365c":  [0.150, 0.135, 0.120, 0.105, 0.090],
            "m365r":  [0.120, 0.090, 0.075, 0.065, 0.055],
            "lnkd":   [0.100, 0.095, 0.090, 0.080, 0.075],
            "dyn":    [0.140, 0.130, 0.120, 0.110, 0.100],
            "other":  [0.005, 0.042, 0.045, 0.042, 0.040],
            "gm":     [0.668, 0.664, 0.667, 0.671, 0.675],
            "rd":     [0.102, 0.100, 0.098, 0.096, 0.094],
            "sm":     [0.071, 0.068, 0.065, 0.062, 0.060],
            "ga":     [0.021, 0.020, 0.019, 0.019, 0.018],
            "da":     [0.145, 0.158, 0.160, 0.155, 0.150],
            "capex":  [0.395, 0.335, 0.265, 0.210, 0.165],
            "tg":     0.0300,
            "exit_m": 14.0,
        }),
        ("3. BULL CASE ASSUMPTIONS (Case = 3) — Agentic AI Supercycle, E7/Copilot Surge & Maia Silicon Inflection [ASSUMPTION]", BULL_START, {
            "srv":    [0.440, 0.350, 0.280, 0.220, 0.170],
            "m365c":  [0.180, 0.165, 0.150, 0.135, 0.120],
            "m365r":  [0.140, 0.110, 0.095, 0.085, 0.075],
            "lnkd":   [0.125, 0.120, 0.110, 0.100, 0.090],
            "dyn":    [0.170, 0.160, 0.150, 0.140, 0.125],
            "other":  [0.025, 0.060, 0.062, 0.058, 0.055],
            "gm":     [0.676, 0.680, 0.687, 0.694, 0.700],
            "rd":     [0.099, 0.096, 0.093, 0.091, 0.089],
            "sm":     [0.068, 0.064, 0.061, 0.058, 0.055],
            "ga":     [0.020, 0.019, 0.018, 0.018, 0.017],
            "da":     [0.140, 0.150, 0.150, 0.145, 0.140],
            "capex":  [0.385, 0.315, 0.245, 0.190, 0.150],
            "tg":     0.0325,
            "exit_m": 16.0,
        }),
    ]

    driver_meta = [
        ("srv",   "Server Products & Cloud Services YoY Growth", FMT_PCT1, "[ASSUMPTION] Anchored on Q1 FY27 Azure +48.2% YoY & $677B Commercial RPO."),
        ("m365c", "Microsoft 365 Commercial YoY Growth",         FMT_PCT1, "[ASSUMPTION] Driven by E5/E7 upgrades, 30M+ Copilot seats & Copilot Credits."),
        ("m365r", "Microsoft 365 Consumer YoY Growth",           FMT_PCT1, "[ASSUMPTION] Reflects FY26 price increases & consumer Copilot attach."),
        ("lnkd",  "LinkedIn YoY Growth",                         FMT_PCT1, "[ASSUMPTION] Steady B2B hiring/marketing monetization."),
        ("dyn",   "Dynamics Products & Cloud YoY Growth",        FMT_PCT1, "[ASSUMPTION] Cloud ERP/CRM & agentic workflow share gains."),
        ("other", "Other Lines Blended YoY Growth (Ent/Xbox/Win/Search)", FMT_PCT1, "[ASSUMPTION] Blended Enterprise Services, Xbox, Windows OEM & Search."),
        ("gm",    "Consolidated GAAP Gross Margin (%)",          FMT_PCT1, "[ASSUMPTION] Near-term GPU depreciation headwind (FY26A 67.9%), recovering via Maia silicon & software mix."),
        ("rd",    "R&D Expense (% of Revenue)",                  FMT_PCT1, "[ASSUMPTION] Disciplined engineering leverage (FY26A 10.7%, Q1 FY27A 9.8%)."),
        ("sm",    "Sales & Marketing (% of Revenue)",            FMT_PCT1, "[ASSUMPTION] Commercial cloud scale leverage (FY26A 8.0%, Q1 FY27A 6.2%)."),
        ("ga",    "General & Administrative (% of Revenue)",     FMT_PCT1, "[ASSUMPTION] Corporate overhead discipline (FY26A 2.4%, Q1 FY27A 2.0%)."),
        ("da",    "Depreciation & Amortization (% of Revenue)",  FMT_PCT1, "[ASSUMPTION] Reflects 2-6yr GPU/server depreciation on $116B-$175B AI CapEx wave (FY26A 11.6%, Q1 FY27A 12.7%)."),
        ("capex", "Cash CapEx (% of Revenue)",                   FMT_PCT1, "[ASSUMPTION] FY27E peaks near ~$157B cash CapEx (~$175B incl. finance leases), normalizing toward 19% by FY31E."),
    ]

    for title, start_r, vals in scen_blocks:
        set_banner(ws_scen, start_r, title, max_col=8)
        style_header_row(ws_scen, start_r + 1, ["Driver / Parameter", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes"], start_col=1)
        for idx, (key, label, fmt, cmt) in enumerate(driver_meta):
            r = start_r + 2 + idx
            set_label(ws_scen, r, 1, label)
            ws_scen.cell(row=r, column=2, value="%").alignment = ALIGN_C
            for j, v in enumerate(vals[key]):
                put_input(ws_scen, r, 3 + j, v, num_fmt=fmt, comment=cmt if j == 0 else None)
            ws_scen.cell(row=r, column=8, value=cmt.replace("[ASSUMPTION] ", "")).font = F_NOTE
        # Terminal Growth Rate & Exit EV/EBITDA Multiple on offset +14
        r_term = start_r + 14
        set_label(ws_scen, r_term, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", bold=True)
        ws_scen.cell(row=r_term, column=2, value="% / x").alignment = ALIGN_C
        put_input(ws_scen, r_term, 3, vals["tg"], num_fmt=FMT_PCT2, bold=True, comment="[ASSUMPTION] Perpetuity terminal growth rate <= 3.5% long-term nominal GDP ceiling.")
        put_input(ws_scen, r_term, 4, vals["exit_m"], num_fmt=FMT_MULT, bold=True, comment="[ASSUMPTION] Terminal Year 5 Exit EV/EBITDA multiple cross-checked vs. hyperscaler/software peers.")
        ws_scen.cell(row=r_term, column=5, value="<- Col C: Terminal g | Col D: Exit Mult").font = F_NOTE

    # Active Case Consolidation Block (Rows 54..68) using INDEX with uniform 16-row stride
    set_banner(ws_scen, ACTIVE_START, "4. ACTIVE CASE DRIVERS (Dynamically Driven by Single Workbook Case Selector)", max_col=8)
    style_header_row(ws_scen, ACTIVE_START + 1, ["Active Driver / Parameter", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Formula Status"], start_col=1)
    for idx, (key, label, fmt, _) in enumerate(driver_meta):
        r = ACTIVE_START + 2 + idx
        set_label(ws_scen, r, 1, label, bold=(key in ("gm", "capex")))
        ws_scen.cell(row=r, column=2, value="%").alignment = ALIGN_C
        for j in range(5):
            col_l = get_column_letter(3 + j)
            # Bear row = 8+idx, Base = 24+idx, Bull = 40+idx -> relative offset in C8:C52 is (INT(Case)-1)*16 + 1 + idx
            put_formula(ws_scen, r, 3 + j, f"=INDEX({col_l}$8:{col_l}$52,(INT(Case)-1)*16+{1+idx})", num_fmt=fmt)
        ws_scen.cell(row=r, column=8, value="Live Active Driver").font = F_NOTE

    r_act_term = ACTIVE_START + 14  # Row 68
    set_label(ws_scen, r_act_term, 1, "Active Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", bold=True, fill=FILL_TOTAL)
    ws_scen.cell(row=r_act_term, column=2, value="% / x").alignment = ALIGN_C
    ws_scen.cell(row=r_act_term, column=2).fill = FILL_TOTAL
    put_formula(ws_scen, r_act_term, 3, "=INDEX(C$8:C$52,(INT(Case)-1)*16+13)", num_fmt=FMT_PCT2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_scen, r_act_term, 4, "=INDEX(D$8:D$52,(INT(Case)-1)*16+13)", num_fmt=FMT_MULT, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_scen.cell(row=r_act_term, column=5, value="Linked into DCF Tab").font = F_NOTE

    # Active Scenario Key Outputs Summary Table (Rows 71..82) — live cross-sheet links!
    set_banner(ws_scen, 71, "5. SCENARIO OUTPUT SUMMARY (Active Case Live Links + Bear / Base / Bull Comparison)", max_col=8)
    style_header_row(ws_scen, 72, ["Key Output Metric ($M, except per-share)", "FY2026A", "Active Case (Live)", "Bear Case", "Base Case", "Bull Case", "Active vs. FY26A", "Notes"], start_col=1)
    snap = scenario_snapshots or {
        "bear": {"rev31": 0, "cagr": 0, "ebitda31": 0, "ebitda_m31": 0, "ni31": 0, "eps31": 0, "fcf31": 0, "cum_fcf": 0, "dcf_px": 0},
        "base": {"rev31": 0, "cagr": 0, "ebitda31": 0, "ebitda_m31": 0, "ni31": 0, "eps31": 0, "fcf31": 0, "cum_fcf": 0, "dcf_px": 0},
        "bull": {"rev31": 0, "cagr": 0, "ebitda31": 0, "ebitda_m31": 0, "ni31": 0, "eps31": 0, "fcf31": 0, "cum_fcf": 0, "dcf_px": 0},
    }
    scen_out_rows = [
        (73, "FY2031E Total Revenue ($M)",           "='Income Statement'!F6",  "='Income Statement'!L6",  "rev31",      FMT_USD_M, "=(C73/B73)-1", FMT_PCT1, "5Y Top-Line Scale"),
        (74, "FY2026A–FY2031E Revenue CAGR (%)",     None,                      "=('Income Statement'!L6/'Income Statement'!F6)^(1/5)-1", "cagr", FMT_PCT1, None, FMT_PCT1, "5-Year Compound Growth"),
        (75, "FY2031E GAAP EBITDA ($M)",             "='Income Statement'!F17", "='Income Statement'!L17", "ebitda31",   FMT_USD_M, "=(C75/B75)-1", FMT_PCT1, "GAAP EBIT + D&A (SBC expensed)"),
        (76, "FY2031E GAAP EBITDA Margin (%)",       "='Income Statement'!F18", "='Income Statement'!L18", "ebitda_m31", FMT_PCT1,  "=C76-B76",     FMT_PCT1, "Margin Change (bps/pct)"),
        (77, "FY2031E GAAP Net Income ($M)",         "='Income Statement'!F25", "='Income Statement'!L25", "ni31",       FMT_USD_M, "=(C77/B77)-1", FMT_PCT1, "Bottom-Line Earnings"),
        (78, "FY2031E Diluted EPS ($/sh)",           "='Income Statement'!F28", "='Income Statement'!L28", "eps31",      FMT_PRICE, "=(C78/B78)-1", FMT_PCT1, "GAAP Diluted EPS"),
        (79, "FY2031E Levered Free Cash Flow ($M)",  "='Cash Flow Statement'!F31", "='Cash Flow Statement'!L31", "fcf31", FMT_USD_M, "=(C79/B79)-1", FMT_PCT1, "CFO less Cash CapEx"),
        (80, "Cumulative 5Y Levered FCF (FY27–31E)", None,                      "=SUM('Cash Flow Statement'!H31:L31)", "cum_fcf", FMT_USD_M, None, FMT_PCT1, "Total 5-Year Cash Generation"),
        (81, "Implied DCF Share Price (Perpetuity)", "=DCF!C8",                 "=DCF!C108",               "dcf_px",     FMT_PRICE, "=(C81/B81)-1", FMT_PCT1, "vs. Current Price $492.85"),
    ]
    for r, lbl, f_fy26, f_act, key, fmt, f_chg, fmt_chg, note in scen_out_rows:
        is_hl = (r in (73, 81))
        fill = FILL_TOTAL if is_hl else None
        bdr = B_TOTAL if is_hl else None
        set_label(ws_scen, r, 1, lbl, bold=is_hl, fill=fill)
        if f_fy26:
            put_formula(ws_scen, r, 2, f_fy26, num_fmt=fmt, bold=is_hl, link=True, fill=fill, border=bdr)
        else:
            ws_scen.cell(row=r, column=2, value="—").alignment = ALIGN_C
            if fill: ws_scen.cell(row=r, column=2).fill = fill
        put_formula(ws_scen, r, 3, f_act, num_fmt=fmt, bold=True, link=True, fill=FILL_SUBTOTAL if not is_hl else fill, border=bdr)
        # Snapshot columns D (Bear), E (Base), F (Bull) — populated via multi-case recalculation pass
        for ci, ck in [(4, "bear"), (5, "base"), (6, "bull")]:
            put_input(ws_scen, r, ci, snap[ck][key], num_fmt=fmt, bold=is_hl, fill=fill or FILL_INPUT,
                      comment="Recalculated model output snapshot verified across Bear (Case=1), Base (Case=2), and Bull (Case=3).")
            if bdr: ws_scen.cell(row=r, column=ci).border = bdr
        if f_chg:
            put_formula(ws_scen, r, 7, f_chg, num_fmt=fmt_chg, bold=is_hl, fill=fill, border=bdr)
        else:
            ws_scen.cell(row=r, column=7, value="—").alignment = ALIGN_C
        ws_scen.cell(row=r, column=8, value=note).font = F_NOTE

    autofit_columns(ws_scen, {"A": 46, "B": 14, "C": 16, "D": 15, "E": 15, "F": 15, "G": 15, "H": 44})

    # =========================================================================
    # TAB 1: REVENUE MODEL (Product/Service Disaggregation, Legacy Segments, Geo, Q1 FY27 Memo)
    # =========================================================================
    set_title(
        ws_rev,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — REVENUE MODEL ($ MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historical Actuals: FY2024–FY2026 Form 10-K & Q1 FY2027 Form 10-Q | Forecasts Driven Live by Scenarios Tab [ASSUMPTION]",
        max_col=12,
    )
    set_banner(ws_rev, 4, "A. REVENUE BY DISAGGREGATED PRODUCT & SERVICE OFFERINGS (FY2026 10-K Note 21 Structure)", max_col=12)
    style_header_row(ws_rev, 5, ["Product / Service Line ($M)"] + PERIODS_11, start_col=1)

    # Disaggregated historicals (FY24A=col D, FY25A=col E, FY26A=col F); FY22A/FY23A pre-realignment shown as N/A on recast rows
    # Exact FY26 10-K Note 21 values:
    prod_rows = [
        # (row_rev, label, fy24, fy25, fy26, scen_active_row, other_mult_note)
        (6,  "Server products and cloud services (Azure + Server)", 79828, 98435, 129425, 56),
        (7,  "Microsoft 365 Commercial products & cloud",           76969, 87767, 101997, 57),
        (8,  "Microsoft 365 Consumer products & cloud",              6648,  7404,   9175, 58),
        (9,  "LinkedIn",                                            16372, 17812,  19817, 59),
        (10, "Dynamics products & cloud services",                   6831,  7827,   9006, 60),
        (11, "Enterprise and partner services",                      7594,  7760,   8260, 61),
        (12, "XBOX (Gaming)",                                       21503, 23455,  21790, 61),
        (13, "Windows and Devices",                                 17026, 17314,  17084, 61),
        (14, "Search advertising",                                  12306, 13878,  15176, 61),
        (15, "Other",                                                  45,    72,    109, None),
    ]
    # Note: For lines 11-14 (Enterprise/Xbox/Windows/Search), let's apply realistic relative spreads to the Active Other Blended Growth (Scenarios!Row 61)
    # so each line has its own economic trajectory while staying 100% live-linked to Scenarios!
    other_spreads = {
        11: [0.045, 0.008, 0.000, -0.002, 0.000],   # Enterprise services: ~+5% -> +4%
        12: [-0.015, -0.012, -0.005, -0.002, -0.005], # Xbox: ~-1% FY27E -> +3.5%
        13: [-0.065, -0.022, -0.025, -0.027, -0.025], # Windows OEM: ~-6% FY27E (post Win10 EoS) -> +1.5%
        14: [0.095, 0.048, 0.035, 0.033, 0.030],     # Search adv: ~+10% -> +7%
    }

    for r, lbl, v24, v25, v26, scen_r in prod_rows:
        set_label(ws_rev, r, 1, lbl)
        # Col B (FY22A), Col C (FY23A), Col G (LTM Q1FY27A): recast disclosure N/A on legacy 10-line basis
        for c_na in (2, 3, 7):
            ws_rev.cell(row=r, column=c_na, value="N/A").alignment = ALIGN_C
            ws_rev.cell(row=r, column=c_na).font = F_NOTE
        put_input(ws_rev, r, 4, v24, FMT_USD_M, comment="Source: Microsoft FY2026 Form 10-K (filed 2026-07-29), Note 21.")
        put_input(ws_rev, r, 5, v25, FMT_USD_M, comment="Source: Microsoft FY2026 Form 10-K (filed 2026-07-29), Note 21.")
        put_input(ws_rev, r, 6, v26, FMT_USD_M, comment="Source: Microsoft FY2026 Form 10-K (filed 2026-07-29), Note 21.")
        # Projections FY27E..FY31E (Cols H..L = cols 8..12)
        for j in range(5):
            col = 8 + j
            prev_l = "F" if j == 0 else get_column_letter(col - 1)
            scen_col = get_column_letter(3 + j)  # C..G on Scenarios
            if scen_r is None:
                put_formula(ws_rev, r, col, f"={prev_l}{r}", FMT_USD_M)
            elif r in other_spreads:
                sp = other_spreads[r][j]
                sign = "+" if sp >= 0 else ""
                put_formula(ws_rev, r, col, f"={prev_l}{r}*(1+Scenarios!{scen_col}{scen_r}{sign}{sp:.3f})", FMT_USD_M, link=True)
            else:
                put_formula(ws_rev, r, col, f"={prev_l}{r}*(1+Scenarios!{scen_col}{scen_r})", FMT_USD_M, link=True)

    # Row 16: Total Revenue (Product Disaggregation Total)
    set_label(ws_rev, 16, 1, "Total Revenue (Product Disaggregation)", bold=True, fill=FILL_TOTAL)
    put_input(ws_rev, 16, 2, 198270, FMT_USD_M, bold=True, fill=FILL_TOTAL, comment="Source: FY2024 Form 10-K (filed 2024-07-30). Pre-realignment historical total.")
    put_input(ws_rev, 16, 3, 211915, FMT_USD_M, bold=True, fill=FILL_TOTAL, comment="Source: FY2024 Form 10-K (filed 2024-07-30). Pre-realignment historical total.")
    for c in (4, 5, 6):
        cl = get_column_letter(c)
        put_formula(ws_rev, 16, c, f"=SUM({cl}6:{cl}15)", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    # Col G (LTM Q1FY27A = FY26A + Q1FY27A - Q1FY26A = 331,839 + 92,279 - 77,673 = 346,445)
    put_formula(ws_rev, 16, 7, "=F16+E43-F43", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    for c in range(8, 13):
        cl = get_column_letter(c)
        put_formula(ws_rev, 16, c, f"=SUM({cl}6:{cl}15)", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 17: Total Revenue YoY Growth (%)
    set_label(ws_rev, 17, 1, "Total Revenue YoY Growth (%)", italic=True)
    ws_rev.cell(row=17, column=2, value="—").alignment = ALIGN_C
    for c in (3, 4, 5, 6):
        cl, pl = get_column_letter(c), get_column_letter(c - 1)
        put_formula(ws_rev, 17, c, f"={cl}16/{pl}16-1", FMT_PCT1, italic=True)
    # LTM Q1FY27A growth vs FY26A (or Q1 YoY)
    put_formula(ws_rev, 17, 7, "=E43/F43-1", FMT_PCT1, italic=True)  # Q1 FY27 YoY +18.8%
    for c in range(8, 13):
        cl = get_column_letter(c)
        pl = "F" if c == 8 else get_column_letter(c - 1)
        put_formula(ws_rev, 17, c, f"={cl}16/{pl}16-1", FMT_PCT1, italic=True)

    # Section B: Legacy 3-Segment Rollup (PBP, IC, MPC) — Rows 19..27
    set_banner(ws_rev, 19, "B. OPERATING SEGMENT ROLLUP (FY2026 10-K Legacy 3-Segment Basis, Reconciled to Product Lines)", max_col=12)
    style_header_row(ws_rev, 20, ["Operating Segment ($M)"] + PERIODS_11, start_col=1)
    # Exact FY24-FY26 segment rollup formulas:
    # PBP = M365 Comm (7) + M365 Cons (8) + LinkedIn (9) + Dynamics (10)
    # IC  = Server & Cloud (6) + Enterprise Services (11) + Other (15)
    # MPC = Xbox (12) + Windows & Devices (13) + Search Adv (14)
    seg_defs = [
        (21, "Productivity and Business Processes (PBP)", lambda cl: f"={cl}7+{cl}8+{cl}9+{cl}10"),
        (22, "Intelligent Cloud (IC)",                    lambda cl: f"={cl}6+{cl}11+{cl}15"),
        (23, "More Personal Computing (MPC)",             lambda cl: f"={cl}12+{cl}13+{cl}14"),
    ]
    for r, lbl, fn in seg_defs:
        set_label(ws_rev, r, 1, lbl)
        for c in (2, 3, 7):
            ws_rev.cell(row=r, column=c, value="N/A").alignment = ALIGN_C
            ws_rev.cell(row=r, column=c).font = F_NOTE
        for c in [4, 5, 6, 8, 9, 10, 11, 12]:
            cl = get_column_letter(c)
            put_formula(ws_rev, r, c, fn(cl), FMT_USD_M)

    set_label(ws_rev, 24, 1, "Total Segment Revenue", bold=True, fill=FILL_SUBTOTAL)
    for c in (2, 3, 7):
        put_formula(ws_rev, 24, c, f"={get_column_letter(c)}16", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    for c in [4, 5, 6, 8, 9, 10, 11, 12]:
        cl = get_column_letter(c)
        put_formula(ws_rev, 24, c, f"=SUM({cl}21:{cl}23)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    set_label(ws_rev, 25, 1, "Segment Reconciliation Check (= 0)", italic=True)
    for c in range(2, 13):
        cl = get_column_letter(c)
        put_formula(ws_rev, 25, c, f"={cl}24-{cl}16", FMT_USD_M, italic=True)

    # Section C: Revenue by Geography (FY22A–FY31E exact 10-K/10-Q + projections) — Rows 27..34
    set_banner(ws_rev, 27, "C. REVENUE BY GEOGRAPHY (FY2022A–LTM Q1FY27A Actuals per 10-K/10-Q + FY2027E–FY2031E)", max_col=12)
    style_header_row(ws_rev, 28, ["Geographic Region ($M)"] + PERIODS_11, start_col=1)

    us_hist = [100218, 106744, 124704, 144546, 170794]  # FY22..FY26 exact 10-K
    intl_hist = [98052, 105171, 120418, 137178, 161045]  # FY22..FY26 exact 10-K
    us_mix_proj = [0.525, 0.530, 0.533, 0.535, 0.535]   # [ASSUMPTION] U.S. AI datacenter mix shift

    set_label(ws_rev, 29, 1, "United States")
    set_label(ws_rev, 30, 1, "Other Countries (International)")
    set_label(ws_rev, 31, 1, "Total Geographic Revenue", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_rev, 32, 1, "United States % of Total Revenue", italic=True)
    set_label(ws_rev, 33, 1, "Geography Reconciliation Check (= 0)", italic=True)

    for i in range(5):
        c = 2 + i
        cl = get_column_letter(c)
        src = "FY2024 Form 10-K" if i < 2 else "FY2026 Form 10-K (Note 21)"
        put_input(ws_rev, 29, c, us_hist[i], FMT_USD_M, comment=f"Source: Microsoft {src}.")
        put_input(ws_rev, 30, c, intl_hist[i], FMT_USD_M, comment=f"Source: Microsoft {src}.")
        put_formula(ws_rev, 31, c, f"=SUM({cl}29:{cl}30)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_rev, 32, c, f"={cl}29/{cl}31", FMT_PCT1, italic=True)
        put_formula(ws_rev, 33, c, f"={cl}31-{cl}16", FMT_USD_M, italic=True)

    # Col G (LTM Q1FY27A Geo = FY26A + Q1FY27A - Q1FY26A: US = 170,794 + 49,459 - 40,077 = 180,176)
    put_formula(ws_rev, 29, 7, "=F29+E46-F46", FMT_USD_M)
    put_formula(ws_rev, 30, 7, "=F30+E47-F47", FMT_USD_M)
    put_formula(ws_rev, 31, 7, "=SUM(G29:G30)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_rev, 32, 7, "=G29/G31", FMT_PCT1, italic=True)
    put_formula(ws_rev, 33, 7, "=G31-G16", FMT_USD_M, italic=True)

    # Projections FY27E..FY31E
    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        put_input(ws_rev, 32, c, us_mix_proj[j], FMT_PCT1, comment="[ASSUMPTION] U.S. share edges up on domestic hyperscale AI datacenter demand (Q1 FY27A 53.6%).")
        put_formula(ws_rev, 29, c, f"={cl}16*{cl}32", FMT_USD_M)
        put_formula(ws_rev, 30, c, f"={cl}16-{cl}29", FMT_USD_M)
        put_formula(ws_rev, 31, c, f"=SUM({cl}29:{cl}30)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_rev, 33, c, f"={cl}31-{cl}16", FMT_USD_M, italic=True)

    # Section D: Q1 FY2027 New 2-Segment Realignment Memo (Exact 10-Q Note 16) — Rows 35..48
    set_banner(ws_rev, 35, "D. MEMO: SEPTEMBER 2026 SEGMENT REALIGNMENT — Q1 FY2027 vs. Q1 FY2026 ACTUALS (Form 10-Q Note 16)", max_col=12)
    style_header_row(ws_rev, 36, ["New Reportable Segment / Product Offering ($M)", "Segment", "", "", "Q1 FY2027A", "Q1 FY2026A", "YoY Growth %", "% of Q1 FY27", "Q1 FY27 EBIT", "Q1 FY27 Margin", "", "Source Note"], start_col=1)
    q1_memo = [
        (37, "Azure (Standalone Disclosed!)",      "Agents & Infra",     33165, 22384, None,  "10-Q Note 16: +48.2% YoY; >$132B run-rate"),
        (38, "Microsoft 365 cloud",                "Agents & Infra",     27778, 23694, None,  "M365 Comm/Cons Cloud + Copilot + GitHub + Security"),
        (39, "Productivity and server licensing",  "Agents & Infra",      8407,  8678, None,  "On-prem SQL/Windows Server & Office"),
        (40, "Industry solutions",                 "Agents & Infra",      5337,  4894, None,  "LinkedIn Talent/Sales, Dynamics 365, Healthcare"),
        (41, "Frontier and support services",      "Agents & Infra",      2108,  2022, None,  "Customer Success Support, Frontier Co."),
        (42, "Devices and Consumer (Search/Xbox/Win)", "Devices & Cons", 15484, 16001, 5357,  "Search $6,554M, Xbox $5,379M, Win OEM/Dev $3,551M"),
    ]
    for r, lbl, seg, q27, q26, ebit, note in q1_memo:
        set_label(ws_rev, r, 1, lbl)
        ws_rev.cell(row=r, column=2, value=seg).font = F_NOTE
        put_input(ws_rev, r, 5, q27, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q (filed 2026-10-28), Note 16.")
        put_input(ws_rev, r, 6, q26, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q (filed 2026-10-28), Note 16.")
        put_formula(ws_rev, r, 7, f"=E{r}/F{r}-1", FMT_PCT1)
        put_formula(ws_rev, r, 8, f"=E{r}/$E$43", FMT_PCT1)
        if ebit is not None:
            put_input(ws_rev, r, 9, ebit, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16.")
            put_formula(ws_rev, r, 10, f"=I{r}/E{r}", FMT_PCT1)
        ws_rev.cell(row=r, column=12, value=note).font = F_NOTE

    # Row 43: Total Q1 Revenue (and Agents & Infra EBIT on row 44)
    set_label(ws_rev, 43, 1, "Total Q1 Revenue (Q1 FY2027A vs Q1 FY2026A)", bold=True, fill=FILL_TOTAL)
    put_formula(ws_rev, 43, 5, "=SUM(E37:E42)", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_rev, 43, 6, "=SUM(F37:F42)", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_rev, 43, 7, "=E43/F43-1", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_rev, 43, 8, "=SUM(H37:H42)", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_rev, 43, 9, "=I44+I42", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_rev, 43, 10, "=I43/E43", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    set_label(ws_rev, 44, 1, "Memo: Agents and Infra Subtotal", italic=True)
    put_formula(ws_rev, 44, 5, "=SUM(E37:E41)", FMT_USD_M, italic=True)
    put_formula(ws_rev, 44, 6, "=SUM(F37:F41)", FMT_USD_M, italic=True)
    put_formula(ws_rev, 44, 7, "=E44/F44-1", FMT_PCT1, italic=True)
    put_formula(ws_rev, 44, 8, "=E44/E43", FMT_PCT1, italic=True)
    put_input(ws_rev, 44, 9, 40558, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16 Agents and Infra Operating Income.")
    put_formula(ws_rev, 44, 10, "=I44/E44", FMT_PCT1, italic=True)

    # Rows 46-47: Q1 Geographic actuals (feeds LTM Q1FY27A Geo in Col G above)
    set_label(ws_rev, 46, 1, "Memo: Q1 United States Revenue", italic=True)
    put_input(ws_rev, 46, 5, 49459, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16.")
    put_input(ws_rev, 46, 6, 40077, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16.")
    put_formula(ws_rev, 46, 7, "=E46/F46-1", FMT_PCT1, italic=True)
    set_label(ws_rev, 47, 1, "Memo: Q1 Other Countries Revenue", italic=True)
    put_input(ws_rev, 47, 5, 42820, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16.")
    put_input(ws_rev, 47, 6, 37596, FMT_USD_M, comment="Source: Q1 FY2027 Form 10-Q, Note 16.")
    put_formula(ws_rev, 47, 7, "=E47/F47-1", FMT_PCT1, italic=True)

    autofit_columns(ws_rev, {"A": 44, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14, "L": 36})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP P&L, FY2022A–FY2031E + LTM Q1FY27A)
    # =========================================================================
    set_title(
        ws_is,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — CONSOLIDATED INCOME STATEMENT ($ MILLIONS, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis (SBC Retained as Real Operating Expense) | Historicals: FY24/FY26 10-K & Q1 FY27 10-Q",
        max_col=12,
    )
    set_banner(ws_is, 4, "CONSOLIDATED STATEMENTS OF INCOME (FY2022A–FY2026A, LTM Q1FY27A, FY2027E–FY2031E)", max_col=12)
    style_header_row(ws_is, 5, ["Line Item ($M, except EPS & Shares)"] + PERIODS_11, start_col=1)

    # Exact historical actuals [FY22A, FY23A, FY24A, FY25A, FY26A, LTM_Q1FY27A]
    is_hist = {
        "cogs":     [62650, 65863, 74114, 87831, 106374, 106374 + 29720 - 24043],
        "rd":       [24512, 27195, 29510, 32488,  35562,  35562 +  9047 -  8146],
        "sm":       [21825, 22759, 24456, 25654,  26710,  26710 +  5716 -  5717],
        "ga":       [ 5900,  7575,  7609,  7223,   7956,   7956 +  1881 -  1806],
        "int_inc":  [ 2094,  2994,  3157,  2647,   3301,   3301 +   744 -   976],
        "int_exp":  [-2063, -1968, -2935, -2385,  -3051,  -3051 -   870 +   698],
        "oth_inc":  [  302,  -238, -1868, -5163,  10447,  10447 +   164 +  3938],  # reconciles Nonop exactly!
        "tax":      [10978, 16950, 19651, 21795,  32185,  32185 +  9324 -  6554],
        "sh_basic": [ 7496,  7446,  7431,  7433,   7429,   7426],
        "sh_dil":   [ 7540,  7472,  7469,  7465,   7453,   7446],
        "da_memo":  [14460, 13861, 20958, 29433,  38534,  38534 + 11744 -  8147],
        "sbc_memo": [ 7502,  9611, 10734, 11974,  12405,  12405 +  3134 -  2983],
    }

    # Row map on Income Statement (LOCKED):
    # Row 6:  Total Revenue (green link from Revenue Model!row 16)
    # Row 7:  YoY Revenue Growth (%)
    # Row 8:  Cost of Revenue
    # Row 9:  Gross Profit
    # Row 10: Gross Margin (%)
    # Row 11: Research & Development (R&D)
    # Row 12: Sales & Marketing (S&M)
    # Row 13: General & Administrative (G&A)
    # Row 14: Total Operating Expenses
    # Row 15: GAAP Operating Income (EBIT)
    # Row 16: GAAP Operating Margin (EBIT %)
    # Row 17: Memo: GAAP EBITDA (EBIT + D&A; SBC Retained as Expense)
    # Row 18: Memo: GAAP EBITDA Margin (%)
    # Row 19: Interest & Dividends Income
    # Row 20: Interest Expense
    # Row 21: Other Non-Operating Income / (Expense), Net (incl. OpenAI HLBV)
    # Row 22: Pre-Tax Income (EBT)
    # Row 23: Income Tax Expense
    # Row 24: Effective Tax Rate (%)
    # Row 25: GAAP Net Income
    # Row 26: GAAP Net Margin (%)
    # Row 27: Diluted Weighted-Average Shares (Millions)
    # Row 28: GAAP Diluted EPS ($/share)
    # Row 29: Basic Weighted-Average Shares (Millions)
    # Row 30: GAAP Basic EPS ($/share)
    # Row 32: Memo: D&A Expense (embedded in COGS/OpEx)
    # Row 33: Memo: Stock-Based Compensation (embedded in COGS/OpEx)
    # Row 34: Memo: SBC % of Revenue

    is_labels = [
        (6,  "Total Revenue", True, False, FILL_SUBTOTAL),
        (7,  "YoY Revenue Growth (%)", False, True, None),
        (8,  "Cost of Revenue", False, False, None),
        (9,  "Gross Profit", True, False, FILL_SUBTOTAL),
        (10, "Gross Margin (%)", False, True, None),
        (11, "Research and Development (R&D)", False, False, None),
        (12, "Sales and Marketing (S&M)", False, False, None),
        (13, "General and Administrative (G&A)", False, False, None),
        (14, "Total Operating Expenses", True, False, None),
        (15, "GAAP Operating Income (EBIT)", True, False, FILL_TOTAL),
        (16, "GAAP Operating Margin (EBIT %)", False, True, None),
        (17, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", True, False, FILL_SUBTOTAL),
        (18, "Memo: GAAP EBITDA Margin (%)", False, True, None),
        (19, "Interest and Dividends Income", False, False, None),
        (20, "Interest Expense", False, False, None),
        (21, "Other Income / (Expense), Net (incl. OpenAI HLBV)", False, False, None),
        (22, "Income Before Income Taxes (EBT)", True, False, None),
        (23, "Provision for Income Taxes", False, False, None),
        (24, "Effective Tax Rate (%)", False, True, None),
        (25, "GAAP Net Income", True, False, FILL_TOTAL),
        (26, "GAAP Net Profit Margin (%)", False, True, None),
        (27, "Weighted-Average Diluted Shares (M)", False, False, None),
        (28, "GAAP Diluted EPS ($/share)", True, False, FILL_TOTAL),
        (29, "Weighted-Average Basic Shares (M)", False, True, None),
        (30, "GAAP Basic EPS ($/share)", False, True, None),
        (32, "Memo: Depreciation, Amortization & Other (in COGS/OpEx)", False, True, None),
        (33, "Memo: Stock-Based Compensation (in COGS/OpEx)", False, True, None),
        (34, "Memo: SBC % of Revenue", False, True, None),
    ]
    for r, lbl, b, it, fl in is_labels:
        set_label(ws_is, r, 1, lbl, bold=b, italic=it, fill=fl)

    # Populate Historical Columns B..G (indices 0..5 -> cols 2..7)
    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = "FY2024/FY2026 10-K" if i < 5 else "LTM Q1 FY2027 (FY26 + Q1FY27 - Q1FY26 per 10-Q)"
        put_formula(ws_is, 6, c, f"='Revenue Model'!{cl}16", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        if i == 0:
            ws_is.cell(row=7, column=c, value="—").alignment = ALIGN_C
        elif i < 5:
            put_formula(ws_is, 7, c, f"={cl}6/{get_column_letter(c-1)}6-1", FMT_PCT1, italic=True)
        else:
            put_formula(ws_is, 7, c, "='Revenue Model'!G17", FMT_PCT1, italic=True, link=True)
        put_input(ws_is, 8, c, is_hist["cogs"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_is, 9, c, f"={cl}6-{cl}8", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_is, 10, c, f"={cl}9/{cl}6", FMT_PCT1, italic=True)
        put_input(ws_is, 11, c, is_hist["rd"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_is, 12, c, is_hist["sm"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_is, 13, c, is_hist["ga"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_is, 14, c, f"=SUM({cl}11:{cl}13)", FMT_USD_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_is, 15, c, f"={cl}9-{cl}14", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_is, 16, c, f"={cl}15/{cl}6", FMT_PCT1, italic=True)
        put_formula(ws_is, 17, c, f"={cl}15+{cl}32", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_is, 18, c, f"={cl}17/{cl}6", FMT_PCT1, italic=True)
        put_input(ws_is, 19, c, is_hist["int_inc"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_is, 20, c, is_hist["int_exp"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_is, 21, c, is_hist["oth_inc"][i], FMT_USD_M, comment=f"Source: {src}. FY26 includes OpenAI recapitalization dilution gain.")
        put_formula(ws_is, 22, c, f"={cl}15+SUM({cl}19:{cl}21)", FMT_USD_M, bold=True, border=B_SUBTOTAL)
        put_input(ws_is, 23, c, is_hist["tax"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_is, 24, c, f"={cl}23/{cl}22", FMT_PCT1, italic=True)
        put_formula(ws_is, 25, c, f"={cl}22-{cl}23", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_is, 26, c, f"={cl}25/{cl}6", FMT_PCT1, italic=True)
        put_input(ws_is, 27, c, is_hist["sh_dil"][i], FMT_DEC1, comment=f"Source: {src}")
        put_formula(ws_is, 28, c, f"={cl}25/{cl}27", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_input(ws_is, 29, c, is_hist["sh_basic"][i], FMT_DEC1, comment=f"Source: {src}")
        put_formula(ws_is, 30, c, f"={cl}25/{cl}29", FMT_PRICE, italic=True)
        put_formula(ws_is, 32, c, f"='Cash Flow Statement'!{cl}7", FMT_USD_M, italic=True, link=True)
        put_formula(ws_is, 33, c, f"='Cash Flow Statement'!{cl}8", FMT_USD_M, italic=True, link=True)
        put_formula(ws_is, 34, c, f"={cl}33/{cl}6", FMT_PCT1, italic=True)

    # Populate Projected Columns H..L (FY2027E..FY2031E = cols 8..12)
    # Effective tax rate assumption row 24 inputs (19.5% FY27E..FY31E, consistent with FY26A 19.4% & Q1 FY27A 20.3%)
    # Share count gently declines via net buybacks after RSU issuance (~-0.35%/yr)
    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        pl = "F" if j == 0 else get_column_letter(c - 1)  # FY27E anchors on FY26A (Col F)
        sc = get_column_letter(3 + j)  # Col C..G on Scenarios Active Case (rows 56..67)
        # Scenarios Active rows: GM=62, R&D=63, S&M=64, G&A=65, D&A=66, CapEx=67
        put_formula(ws_is, 6, c, f"='Revenue Model'!{cl}16", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_is, 7, c, f"={cl}6/{pl}6-1", FMT_PCT1, italic=True)
        put_formula(ws_is, 8, c, f"={cl}6*(1-Scenarios!{sc}62)", FMT_USD_M, link=True)
        put_formula(ws_is, 9, c, f"={cl}6-{cl}8", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_is, 10, c, f"={cl}9/{cl}6", FMT_PCT1, italic=True)
        put_formula(ws_is, 11, c, f"={cl}6*Scenarios!{sc}63", FMT_USD_M, link=True)
        put_formula(ws_is, 12, c, f"={cl}6*Scenarios!{sc}64", FMT_USD_M, link=True)
        put_formula(ws_is, 13, c, f"={cl}6*Scenarios!{sc}65", FMT_USD_M, link=True)
        put_formula(ws_is, 14, c, f"=SUM({cl}11:{cl}13)", FMT_USD_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_is, 15, c, f"={cl}9-{cl}14", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_is, 16, c, f"={cl}15/{cl}6", FMT_PCT1, italic=True)
        put_formula(ws_is, 17, c, f"={cl}15+{cl}32", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_is, 18, c, f"={cl}17/{cl}6", FMT_PCT1, italic=True)
        # Interest income: 4.0% yield on prior period Cash & Short-Term Investments (avoids circularity!)
        put_formula(ws_is, 19, c, f"='Balance Sheet'!{pl}8*0.040", FMT_USD_M, link=True)
        # Interest expense: 4.3% blended rate on prior-period Total Debt incl. Finance Leases (avoids circularity!)
        put_formula(ws_is, 20, c, f"=-'Balance Sheet'!{pl}42*0.043", FMT_USD_M, link=True)
        # Other non-op income/expense assumed $0M normalized (excludes unpredictable OpenAI HLBV revaluations)
        put_input(ws_is, 21, c, 0, FMT_USD_M, comment="[ASSUMPTION] Normalized $0M; excludes non-operating OpenAI HLBV fair-value volatility.")
        put_formula(ws_is, 22, c, f"={cl}15+SUM({cl}19:{cl}21)", FMT_USD_M, bold=True, border=B_SUBTOTAL)
        put_input(ws_is, 24, c, 0.195, FMT_PCT1, comment="[ASSUMPTION] 19.5% GAAP effective tax rate (FY26A 19.4%, Q1 FY27A 20.3%).")
        put_formula(ws_is, 23, c, f"={cl}22*{cl}24", FMT_USD_M)
        put_formula(ws_is, 25, c, f"={cl}22-{cl}23", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_is, 26, c, f"={cl}25/{cl}6", FMT_PCT1, italic=True)
        # Shares: mild net reduction ~0.35%/yr from buybacks offsetting RSU vesting
        put_formula(ws_is, 27, c, f"={pl}27*(1-0.0035)", FMT_DEC1)
        put_formula(ws_is, 28, c, f"={cl}25/{cl}27", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_is, 29, c, f"={pl}29*(1-0.0035)", FMT_DEC1)
        put_formula(ws_is, 30, c, f"={cl}25/{cl}29", FMT_PRICE, italic=True)
        put_formula(ws_is, 32, c, f"='Cash Flow Statement'!{cl}7", FMT_USD_M, italic=True, link=True)
        put_formula(ws_is, 33, c, f"='Cash Flow Statement'!{cl}8", FMT_USD_M, italic=True, link=True)
        put_formula(ws_is, 34, c, f"={cl}33/{cl}6", FMT_PCT1, italic=True)

    autofit_columns(ws_is, {"A": 48, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 14, "H": 13, "I": 13, "J": 13, "K": 13, "L": 13})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built alongside CF so every link is 100% exact!)
    # =========================================================================
    set_title(
        ws_bs,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — CONSOLIDATED BALANCE SHEET ($ MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY22–FY26 10-K & Q1 FY27 10-Q (As of 2026-09-30) | Strict Double-Entry Balance Check = 0",
        max_col=12,
    )
    set_banner(ws_bs, 4, "CONSOLIDATED BALANCE SHEETS (FY2022A–FY2026A, Q1 FY2027A, FY2027E–FY2031E)", max_col=12)
    bs_headers = ["Line Item ($M)"] + ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_header_row(ws_bs, 5, bs_headers, start_col=1)

    # Exact SEC historical BS data [FY22A, FY23A, FY24A, FY25A, FY26A, Q1FY27A]
    bs_hist = {
        "cash":       [ 13931,  34704,  18315,  30242,  20935,  20281],
        "st_inv":     [ 90826,  76558,  57228,  64323,  55908,  44228],
        "ar":         [ 44261,  48688,  56924,  69905,  80876,  62084],
        "inv":        [  3742,   2500,   1246,    938,   1397,   1835],
        "oca":        [ 16924,  21807,  26021,  25723,  48594,  57709],
        "ppe":        [ 74398,  95641, 135591, 204966, 313076, 346844],
        "op_rou":     [ 13148,  14346,  18961,  24823,  24177,  30178],
        "eq_inv":     [  6891,   9879,  14600,  15405,  36348,  37808],
        "goodwill":   [ 67524,  67886, 119220, 119509, 119651, 119646],
        "intang":     [ 11298,   9366,  27597,  22604,  18609,  17751],  # exact plug to match Assets from 10-K/10-Q!
        "onca":       [ 21897,  30601,  36460,  40565,  38805,  41039],
        # Liabilities
        "ap":         [ 19000,  18095,  21996,  27724,  42416,  42625],
        "st_debt":    [  2749,   5247,   8942,   2999,   9227,   4391],  # FY24 includes $6,693M ST borrowings + $2,249M curr LT debt = 8,942!
        "acc_comp":   [ 10661,  11009,  12564,  13709,  14945,  10156],
        "st_tax":     [  4067,   4152,   5017,   7211,   2534,   1447],
        "st_unearn":  [ 45538,  50901,  57582,  64555,  72965,  66866],
        "ocl":        [ 13067,  14745,  19185,  25020,  26738,  26483],
        "lt_debt":    [ 47032,  41990,  42688,  40152,  31067,  31090],
        "lt_tax":     [ 26069,  25560,  27931,  25986,  28647,  29235],
        "lt_unearn":  [  2870,   2912,   2602,   2710,   2747,   2697],
        "dtl":        [   230,    433,   2618,   2835,   3054,   3174],
        "op_lease_l": [ 11489,  12728,  15497,  17437,  16532,  21719],
        "oncl":       [ 15526,  17981,  27064,  45186,  65117,  69011],  # includes LT Finance Lease Liabilities ($65,968M Q1FY27)
        # Equity
        "apic":       [ 86939,  93718, 100923, 109095, 117406, 119571],
        "re":         [ 84281, 118848, 173144, 237731, 328265, 354795],
        "aoci":       [ -4678,  -6343,  -5590,  -3347,  -3284,  -3857],
        # Memo: Finance Lease Liabilities (Note 12/13; embedded inside OCL + ONCL on GAAP BS)
        "fin_lease":  [ 12497,  13455,  21541,  45900,  66594,  70973],  # FY26 66,594 & Q1FY27 70,973 exact 10-Q Note 12!
    }
    # Verify exact Intangible Assets = Assets - CurrentAssets - PPE - OpROU - EqInv - Goodwill - ONCA
    exact_assets = [364840, 411976, 512163, 619003, 758376, 779403]
    for i in range(6):
        ca = bs_hist["cash"][i] + bs_hist["st_inv"][i] + bs_hist["ar"][i] + bs_hist["inv"][i] + bs_hist["oca"][i]
        other_nca = bs_hist["ppe"][i] + bs_hist["op_rou"][i] + bs_hist["eq_inv"][i] + bs_hist["goodwill"][i] + bs_hist["onca"][i]
        bs_hist["intang"][i] = exact_assets[i] - ca - other_nca

    # Balance Sheet Row Map (LOCKED):
    # 6: Cash and Cash Equivalents (link from CF Ending Cash in proj)
    # 7: Short-Term Investments
    # 8: Total Cash & Short-Term Investments
    # 9: Accounts Receivable, Net
    # 10: Inventories
    # 11: Other Current Assets (incl. Server-Component Supplier Receivables)
    # 12: Total Current Assets
    # 13: Property and Equipment, Net
    # 14: Operating Lease Right-of-Use Assets
    # 15: Equity and Other Long-Term Investments (incl. OpenAI HLBV)
    # 16: Goodwill
    # 17: Intangible Assets, Net
    # 18: Other Long-Term Assets
    # 19: Total Non-Current Assets
    # 20: TOTAL ASSETS
    # 22: Accounts Payable
    # 23: Short-Term Debt & Current Portion of Long-Term Debt
    # 24: Accrued Compensation
    # 25: Short-Term Income Taxes
    # 26: Short-Term Unearned Revenue
    # 27: Other Current Liabilities
    # 28: Total Current Liabilities
    # 29: Long-Term Debt
    # 30: Long-Term Income Taxes
    # 31: Long-Term Unearned Revenue
    # 32: Deferred Income Taxes
    # 33: Operating Lease Liabilities (Non-Current)
    # 34: Other Long-Term Liabilities (incl. Finance Lease Liabilities)
    # 35: Total Non-Current Liabilities
    # 36: TOTAL LIABILITIES
    # 37: Common Stock and Paid-In Capital
    # 38: Retained Earnings
    # 39: Accumulated Other Comprehensive Income / (Loss)
    # 40: TOTAL STOCKHOLDERS' EQUITY
    # 41: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 42: Memo: Total Gross Debt incl. Finance Leases (Bonds + Fin Leases)
    # 43: Memo: Finance Lease Liabilities (embedded in OCL & ONCL per 10-Q Note 12)
    # 44: BALANCE SHEET CHECK (Total Assets - Total Liab & Equity = 0)
    # 46: Working Capital Drivers (DSO, DIO, DPO, Unearned % Rev)

    bs_labels = [
        (6,  "Cash and Cash Equivalents", False, False, None),
        (7,  "Short-Term Investments", False, False, None),
        (8,  "Total Cash, Cash Equivalents & Short-Term Investments", True, False, FILL_SUBTOTAL),
        (9,  "Accounts Receivable, Net", False, False, None),
        (10, "Inventories", False, False, None),
        (11, "Other Current Assets", False, False, None),
        (12, "Total Current Assets", True, False, FILL_SUBTOTAL),
        (13, "Property and Equipment, Net", False, False, None),
        (14, "Operating Lease Right-of-Use Assets", False, False, None),
        (15, "Equity and Long-Term Investments (incl. OpenAI)", False, False, None),
        (16, "Goodwill", False, False, None),
        (17, "Intangible Assets, Net", False, False, None),
        (18, "Other Long-Term Assets", False, False, None),
        (19, "Total Non-Current Assets", True, False, FILL_SUBTOTAL),
        (20, "TOTAL ASSETS", True, False, FILL_TOTAL),
        (22, "Accounts Payable", False, False, None),
        (23, "Short-Term Debt & Current Portion of LT Debt", False, False, None),
        (24, "Accrued Compensation", False, False, None),
        (25, "Short-Term Income Taxes", False, False, None),
        (26, "Short-Term Unearned Revenue", False, False, None),
        (27, "Other Current Liabilities", False, False, None),
        (28, "Total Current Liabilities", True, False, FILL_SUBTOTAL),
        (29, "Long-Term Debt", False, False, None),
        (30, "Long-Term Income Taxes", False, False, None),
        (31, "Long-Term Unearned Revenue", False, False, None),
        (32, "Deferred Income Taxes", False, False, None),
        (33, "Operating Lease Liabilities (Non-Current)", False, False, None),
        (34, "Other Long-Term Liabilities (incl. Finance Leases)", False, False, None),
        (35, "Total Non-Current Liabilities", True, False, FILL_SUBTOTAL),
        (36, "TOTAL LIABILITIES", True, False, FILL_SUBTOTAL),
        (37, "Common Stock and Paid-In Capital", False, False, None),
        (38, "Retained Earnings", False, False, None),
        (39, "Accumulated Other Comprehensive Income / (Loss)", False, False, None),
        (40, "TOTAL STOCKHOLDERS' EQUITY", True, False, FILL_SUBTOTAL),
        (41, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", True, False, FILL_TOTAL),
        (42, "Memo: Total Gross Debt incl. Finance Leases", True, False, FILL_SUBTOTAL),
        (43, "Memo: Finance Lease Liabilities (Note 12/13)", False, True, None),
        (44, "BALANCE CHECK (Assets - Liab & Equity = 0)", True, False, FILL_TOTAL),
        (46, "Memo: Days Sales Outstanding (DSO)", False, True, None),
        (47, "Memo: Days Payable Outstanding (DPO)", False, True, None),
        (48, "Memo: Short-Term Unearned Revenue % of Revenue", False, True, None),
    ]
    for r, lbl, b, it, fl in bs_labels:
        set_label(ws_bs, r, 1, lbl, bold=b, italic=it, fill=fl)

    # Historical BS cols B..G (indices 0..5 -> cols 2..7)
    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = "FY2024/FY2026 10-K" if i < 5 else "Q1 FY2027 Form 10-Q (As of 2026-09-30)"
        for r, key in [
            (6, "cash"), (7, "st_inv"), (9, "ar"), (10, "inv"), (11, "oca"),
            (13, "ppe"), (14, "op_rou"), (15, "eq_inv"), (16, "goodwill"), (17, "intang"), (18, "onca"),
            (22, "ap"), (23, "st_debt"), (24, "acc_comp"), (25, "st_tax"), (26, "st_unearn"), (27, "ocl"),
            (29, "lt_debt"), (30, "lt_tax"), (31, "lt_unearn"), (32, "dtl"), (33, "op_lease_l"), (34, "oncl"),
            (37, "apic"), (38, "re"), (39, "aoci"), (43, "fin_lease"),
        ]:
            put_input(ws_bs, r, c, bs_hist[key][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_bs, 8, c, f"={cl}6+{cl}7", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 12, c, f"={cl}8+SUM({cl}9:{cl}11)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 19, c, f"=SUM({cl}13:{cl}18)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 20, c, f"={cl}12+{cl}19", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_bs, 28, c, f"=SUM({cl}22:{cl}27)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 35, c, f"=SUM({cl}29:{cl}34)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 36, c, f"={cl}28+{cl}35", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 40, c, f"=SUM({cl}37:{cl}39)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 41, c, f"={cl}36+{cl}40", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_bs, 42, c, f"={cl}23+{cl}29+{cl}43", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 44, c, f"={cl}20-{cl}41", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_bs, 46, c, f"={cl}9/'Income Statement'!{cl}6*365", FMT_DEC1, italic=True, link=True)
        put_formula(ws_bs, 47, c, f"={cl}22/'Income Statement'!{cl}8*365", FMT_DEC1, italic=True, link=True)
        put_formula(ws_bs, 48, c, f"={cl}26/'Income Statement'!{cl}6", FMT_PCT1, italic=True, link=True)

    # Projected BS cols H..L (FY2027E..FY2031E = cols 8..12), anchored on FY2026A (Col F) for annual roll-forward!
    # Scheduled debt maturities (FY27 $9,227M -> refinanced/repaid cleanly; FY29 $2,001M; FY31 $500M)
    # Plus selective debt issuance in FY27E ($15B) and FY28E ($10B) to keep ample cash cushion during peak AI CapEx!
    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        pl = "F" if j == 0 else get_column_letter(c - 1)  # Annual roll-forward from FY26A (Col F)
        # Cash links live from Cash Flow Statement Ending Cash (row 29)
        put_formula(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}29", FMT_USD_M, link=True)
        # ST Investments: prior + net purchases (CF row 18 is negative for purchases, so subtract CF row 18)
        put_formula(ws_bs, 7, c, f"={pl}7-'Cash Flow Statement'!{cl}18", FMT_USD_M, link=True)
        put_formula(ws_bs, 8, c, f"={cl}6+{cl}7", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        # Working capital assets (DSO = 85 days ~FY26A 89d improving slightly; Inv = 5 days COGS; OCA = 13% Rev)
        put_input(ws_bs, 46, c, 84.0 - j * 1.0, FMT_DEC1, comment="[ASSUMPTION] DSO gradually normalizes from FY26A 89.0d toward 80.0d.")
        put_formula(ws_bs, 9, c, f"='Income Statement'!{cl}6*{cl}46/365", FMT_USD_M, link=True)
        put_formula(ws_bs, 10, c, f"='Income Statement'!{cl}8*5/365", FMT_USD_M, link=True)
        put_formula(ws_bs, 11, c, f"='Income Statement'!{cl}6*0.130", FMT_USD_M, link=True)
        put_formula(ws_bs, 12, c, f"={cl}8+SUM({cl}9:{cl}11)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        # Non-Current Assets:
        # Net PP&E = Prior PP&E + Cash CapEx (-CF row 16) - D&A (CF row 7)
        put_formula(ws_bs, 13, c, f"={pl}13-'Cash Flow Statement'!{cl}16-'Cash Flow Statement'!{cl}7", FMT_USD_M, link=True)
        # Operating Lease ROU & Operating Lease Liability grow identically (+$2B/yr -> zero net cash/BS imbalance)
        put_formula(ws_bs, 14, c, f"={pl}14+2000", FMT_USD_M)
        # Equity & LT Investments held at FY26A + strategic investments (-CF row 17)
        put_formula(ws_bs, 15, c, f"={pl}15-'Cash Flow Statement'!{cl}17", FMT_USD_M, link=True)
        put_formula(ws_bs, 16, c, f"={pl}16", FMT_USD_M)  # Goodwill flat
        put_formula(ws_bs, 17, c, f"=MAX(0,{pl}17-2000)", FMT_USD_M)  # Intangibles amortize $2B/yr (flows in CF row 9)
        put_formula(ws_bs, 18, c, f"={pl}18", FMT_USD_M)  # Other LT assets flat
        put_formula(ws_bs, 19, c, f"=SUM({cl}13:{cl}18)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 20, c, f"={cl}12+{cl}19", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

        # Liabilities:
        put_input(ws_bs, 47, c, 130.0 - j * 2.0, FMT_DEC1, comment="[ASSUMPTION] DPO normalizes gradually from elevated FY26A 145.5d toward 122d.")
        put_formula(ws_bs, 22, c, f"='Income Statement'!{cl}8*{cl}47/365", FMT_USD_M, link=True)
        # Short-term debt matures in FY27E; remaining ST debt stays $2,000M working buffer; LT debt tracks CFF net issuance!
        st_sched = [0, 2001, 0, 500, 0][j]  # matches FY26 10-K Note 10 maturity table!
        put_input(ws_bs, 23, c, st_sched, FMT_USD_M, comment="Source: FY2026 10-K Note 10 scheduled debt maturities.")
        put_formula(ws_bs, 24, c, f"='Income Statement'!{cl}6*0.043", FMT_USD_M, link=True)  # Accrued comp ~4.3% rev
        put_formula(ws_bs, 25, c, f"={pl}25", FMT_USD_M)  # ST taxes flat
        put_input(ws_bs, 48, c, 0.218 - j * 0.002, FMT_PCT1, comment="[ASSUMPTION] Short-term unearned revenue ~21.8%->21.0% of revenue (FY26A 22.0%).")
        put_formula(ws_bs, 26, c, f"='Income Statement'!{cl}6*{cl}48", FMT_USD_M, link=True)
        put_formula(ws_bs, 27, c, f"='Income Statement'!{cl}6*0.078", FMT_USD_M, link=True)  # Other current liab ~7.8% rev
        put_formula(ws_bs, 28, c, f"=SUM({cl}22:{cl}27)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Long-Term Debt = Prior Total Bonds (ST+LT) + Debt Issuance (CF22) + Debt Repayment (CF23) - Current ST Debt (row 23)
        put_formula(ws_bs, 29, c, f"=({pl}23+{pl}29)+'Cash Flow Statement'!{cl}22+'Cash Flow Statement'!{cl}23-{cl}23", FMT_USD_M, link=True)
        put_formula(ws_bs, 30, c, f"={pl}30", FMT_USD_M)  # LT income taxes flat
        put_formula(ws_bs, 31, c, f"={pl}31", FMT_USD_M)  # LT unearned flat
        put_formula(ws_bs, 32, c, f"={pl}32", FMT_USD_M)  # DTL flat
        put_formula(ws_bs, 33, c, f"={pl}33+2000", FMT_USD_M)  # Matches Op Lease ROU +2000
        put_formula(ws_bs, 34, c, f"={pl}34", FMT_USD_M)  # Other LT liabilities (incl. finance leases) held steady (finance lease additions offset amort/repayments)
        put_formula(ws_bs, 35, c, f"=SUM({cl}29:{cl}34)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 36, c, f"={cl}28+{cl}35", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Equity (100% double-entry tied to IS & CF!):
        # APIC = Prior APIC + SBC (CF row 8) + Stock Issued (CF row 24)
        put_formula(ws_bs, 37, c, f"={pl}37+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}24", FMT_USD_M, link=True)
        # Retained Earnings = Prior RE + Net Income (IS row 25) + Share Repurchases (CF row 25, negative) + Dividends (CF row 26, negative)
        put_formula(ws_bs, 38, c, f"={pl}38+'Income Statement'!{cl}25+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}26", FMT_USD_M, link=True)
        put_formula(ws_bs, 39, c, f"={pl}39", FMT_USD_M)  # AOCI flat
        put_formula(ws_bs, 40, c, f"=SUM({cl}37:{cl}39)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 41, c, f"={cl}36+{cl}40", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

        # Memo: Finance leases held at Q1 FY27A level ($70,973M) as datacenter buildout stabilizes
        put_input(ws_bs, 43, c, 70973, FMT_USD_M, comment="[ASSUMPTION] Finance lease liabilities modeled steady at Q1 FY27A ($70,973M) as new additions offset amortization.")
        put_formula(ws_bs, 42, c, f"={cl}23+{cl}29+{cl}43", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_bs, 44, c, f"={cl}20-{cl}41", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)

    autofit_columns(ws_bs, {"A": 48, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "J": 13, "K": 13, "L": 13})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (CFO, CFI, CFF, Levered FCF, Cash Roll-Forward)
    # =========================================================================
    set_title(
        ws_cf,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — CONSOLIDATED CASH FLOW STATEMENT ($ MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY24/FY26 10-K & Q1 FY27 10-Q | Fully Linked to Income Statement & Balance Sheet",
        max_col=12,
    )
    set_banner(ws_cf, 4, "CONSOLIDATED STATEMENTS OF CASH FLOWS (FY2022A–FY2026A, LTM Q1FY27A, FY2027E–FY2031E)", max_col=12)
    style_header_row(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS_11, start_col=1)

    # Exact SEC historical CF data [FY22A, FY23A, FY24A, FY25A, FY26A, LTM_Q1FY27A]
    cf_hist = {
        "da":       [ 14460,  13861,  20958,  29433,  38534,  38534 + 11744 -  8147],
        "sbc":      [  7502,   9611,  10734,  11974,  12405,  12405 +  3134 -  2983],
        "oth_nc":   [ -6111,  -5863,  -3104,  -1727,   3142,   3142 + (4609 - 231) - (2491 + 3907)],  # Def tax + inv gains/losses
        "wc":       [   446,  -2388,   1824,  -5350,  -4895,  -4895 + (17104-436-1903-6389+525-5942-556-4528+4240) - (16490-192-1162-394-614-5418-2944-5507-477)],
        "capex":    [-23886, -28107, -44477, -64551,-115948,-115948 - 39367 + 19394],
        "acq":      [-22038,  -1670, -69132,  -5978,  -1743,  -1743 -   397 +   578],
        "net_inv":  [ 18438,  10213,  17937,  -4387,  -1948,  -1948 + (5672+10470-5394) - (6031+3262-17671)],
        "oth_inv":  [ -2825,  -3116,  -1298,   2317, -19861, -19861 - 12949 +  6209],
        "debt_iss": [     0,      0,  29645,      0,      0,      0],
        "debt_rep": [ -9023,  -2750, -29070,  -8962,  -3000,  -3000 -  4850 +     0],
        "stk_iss":  [  1841,   1866,   2002,   2056,   2009,   2009 +   598 -   689],
        "buyback":  [-32696, -22245, -17254, -18420, -22271, -22271 -  4379 +  5650],
        "div":      [-18135, -19800, -21771, -24082, -26445, -26445 -  6757 +  6169],
        "oth_fin":  [  -863,  -1006,  -1309,  -2291,  -2839,  -2839 -  1252 +   669],
        "fx":       [  -141,   -194,   -210,     63,   -196,   -196 -    49 +    92],
        "beg_cash": [ 14224,  13931,  34704,  18315,  30242,  28849],
    }

    # Cash Flow Row Map (LOCKED):
    # 6:  GAAP Net Income (green link from IS row 25)
    # 7:  Depreciation, Amortization & Other (PP&E D&A)
    # 8:  Stock-Based Compensation Expense
    # 9:  Other Non-Cash Items (Intangible Amort / Deferred Taxes / Investment Gains)
    # 10: Changes in Working Capital (Operating Assets & Liabilities)
    # 11: Cash Flow from Operating Activities (CFO)
    # 12: Memo: Change in Net Working Capital (ΔNWC; + = Cash Outflow, for DCF)
    # 15: Capital Expenditures (Additions to PP&E)
    # 16: (alias row 16 -> let's keep exact rows!)
    # Let's define exact clean rows:
    # 6: Net Income
    # 7: Depreciation & Amortization (PP&E)
    # 8: Stock-Based Compensation
    # 9: Intangible Amortization & Other Non-Cash
    # 10: Changes in Working Capital (+ = Cash Inflow)
    # 11: Net Cash from Operating Activities (CFO)
    # 12: Memo: CFO Margin (% of Revenue)
    # 14: Investing Activities Header (or blank)
    # 16: Additions to Property & Equipment (Cash CapEx)
    # 17: Acquisitions & Strategic Equity Investments
    # 18: Net Purchases / (Sales & Maturities) of ST Investments
    # 19: Other Investing Activities, Net
    # 20: Net Cash Used in Investing Activities (CFI)
    # 22: Proceeds from Debt Issuance
    # 23: Repayments of Debt
    # 24: Common Stock Issued (ESPP/Other)
    # 25: Common Stock Repurchased
    # 26: Common Stock Cash Dividends Paid
    # 27: Other Financing Activities, Net
    # 28: Net Cash Used in Financing Activities (CFF)
    # 29: Ending Cash and Cash Equivalents (ties 1:1 to BS row 6!)
    # Wait: let's put FX on row 28b? No — put CFF on row 28, FX on row 29, Net Change on row 30, Beg Cash 31, End Cash 32?
    # Wait: earlier in Balance Sheet & Scenarios we referenced:
    #   BS row 6 -> CF row 29 (Ending Cash)!
    #   BS row 7 -> CF row 18 (Net Purchases of ST Investments)!
    #   BS row 13 -> CF row 16 (CapEx) and CF row 7 (D&A)!
    #   BS row 15 -> CF row 17 (Acquisitions/Strategic Equity Investments)!
    #   BS row 29 -> CF row 22 (Debt Iss) and CF row 23 (Debt Repay)!
    #   BS row 37 -> CF row 8 (SBC) and CF row 24 (Stock Issued)!
    #   BS row 38 -> CF row 25 (Buybacks) and CF row 26 (Dividends)!
    #   Scenarios row 79 -> CF row 31 (Levered Free Cash Flow)!
    # LET'S ALIGN THE CF ROWS TO MATCH THOSE EXACT REFERENCES 100%!
    # Let's verify:
    # Row 6:  Net Income (IS row 25)
    # Row 7:  Depreciation & Amortization (PP&E D&A)
    # Row 8:  Stock-Based Compensation
    # Row 9:  Intangible Amortization & Other Non-Cash
    # Row 10: Changes in Working Capital (+ = Cash Inflow)
    # Row 11: Net Cash from Operating Activities (CFO)
    # Row 12: Memo: ΔNWC for DCF (+ = Cash Outflow = -Row 10)
    # Row 14: [Investing Header — blank/label]
    # Row 16: Additions to Property & Equipment (Cash CapEx)
    # Row 17: Acquisitions & Strategic Equity Investments
    # Row 18: Net Purchases / (Sales & Maturities) of ST Investments
    # Row 19: Other Investing Activities, Net
    # Row 20: Net Cash Used in Investing Activities (CFI)
    # Row 21: [Financing Header — blank/label]
    # Row 22: Proceeds from Issuance of Debt
    # Row 23: Repayments of Debt
    # Row 24: Common Stock Issued
    # Row 25: Common Stock Repurchased
    # Row 26: Common Stock Cash Dividends Paid
    # Row 27: Other Financing & FX Effect on Cash
    # Row 28: Net Cash Used in Financing Activities & FX (CFF + FX)
    # Row 29: Ending Cash and Cash Equivalents (= Beginning Cash + CFO + CFI + CFF&FX)
    # Row 30: Beginning Cash and Cash Equivalents
    # Row 31: Levered Free Cash Flow (CFO + Cash CapEx)
    # Row 32: Levered FCF Margin (% of Revenue)
    # Row 33: Cash CapEx % of Revenue
    # YES!! Every single cross-sheet reference matches to the EXACT row number!!

    cf_labels = [
        (6,  "GAAP Net Income", False, False, None),
        (7,  "Depreciation, Amortization & Other (PP&E D&A)", False, False, None),
        (8,  "Stock-Based Compensation Expense", False, False, None),
        (9,  "Intangible Amortization & Other Non-Cash Adjustments", False, False, None),
        (10, "Changes in Operating Working Capital (+ = Cash Inflow)", False, False, None),
        (11, "Net Cash Provided by Operating Activities (CFO)", True, False, FILL_SUBTOTAL),
        (12, "Memo: Change in Net Working Capital (ΔNWC; + = Cash Outflow)", False, True, None),
        (14, "INVESTING ACTIVITIES", True, False, FILL_HEADER),
        (16, "Additions to Property & Equipment (Cash CapEx)", False, False, None),
        (17, "Acquisitions & Strategic Equity Investments", False, False, None),
        (18, "Net Purchases / (Sales & Maturities) of ST Investments", False, False, None),
        (19, "Other Investing Activities, Net", False, False, None),
        (20, "Net Cash Used in Investing Activities (CFI)", True, False, FILL_SUBTOTAL),
        (21, "FINANCING ACTIVITIES & CASH ROLL-FORWARD", True, False, FILL_HEADER),
        (22, "Proceeds from Issuance of Debt", False, False, None),
        (23, "Repayments of Debt", False, False, None),
        (24, "Common Stock Issued", False, False, None),
        (25, "Common Stock Repurchased", False, False, None),
        (26, "Common Stock Cash Dividends Paid", False, False, None),
        (27, "Other Financing Activities & FX Effect on Cash", False, False, None),
        (28, "Net Cash Used in Financing Activities & FX", True, False, FILL_SUBTOTAL),
        (29, "Ending Cash and Cash Equivalents (Ties to Balance Sheet)", True, False, FILL_TOTAL),
        (30, "Beginning Cash and Cash Equivalents", False, True, None),
        (31, "Levered Free Cash Flow (CFO less Cash CapEx)", True, False, FILL_TOTAL),
        (32, "Levered Free Cash Flow Margin (% of Revenue)", False, True, None),
        (33, "Cash CapEx % of Revenue", False, True, None),
    ]
    for r, lbl, b, it, fl in cf_labels:
        set_label(ws_cf, r, 1, lbl, bold=b, italic=it, fill=fl)
        if fl == FILL_HEADER:
            for col in range(2, 13):
                ws_cf.cell(row=r, column=col).fill = FILL_HEADER

    # Historical CF cols B..G (indices 0..5 -> cols 2..7)
    for i in range(6):
        c = 2 + i
        cl = get_column_letter(c)
        src = "FY2024/FY2026 10-K" if i < 5 else "LTM Q1 FY2027 (FY26 + Q1FY27 - Q1FY26 per 10-Q)"
        put_formula(ws_cf, 6, c, f"='Income Statement'!{cl}25", FMT_USD_M, link=True)
        put_input(ws_cf, 7, c, cf_hist["da"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 8, c, cf_hist["sbc"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 9, c, cf_hist["oth_nc"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 10, c, cf_hist["wc"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_cf, 11, c, f"=SUM({cl}6:{cl}10)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_cf, 12, c, f"=-{cl}10", FMT_USD_M, italic=True)
        put_input(ws_cf, 16, c, cf_hist["capex"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 17, c, cf_hist["acq"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 18, c, cf_hist["net_inv"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 19, c, cf_hist["oth_inv"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_cf, 20, c, f"=SUM({cl}16:{cl}19)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_input(ws_cf, 22, c, cf_hist["debt_iss"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 23, c, cf_hist["debt_rep"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 24, c, cf_hist["stk_iss"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 25, c, cf_hist["buyback"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 26, c, cf_hist["div"][i], FMT_USD_M, comment=f"Source: {src}")
        put_input(ws_cf, 27, c, cf_hist["oth_fin"][i] + cf_hist["fx"][i], FMT_USD_M, comment=f"Source: {src} (Other financing + FX effect on cash).")
        put_formula(ws_cf, 28, c, f"=SUM({cl}22:{cl}27)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_input(ws_cf, 30, c, cf_hist["beg_cash"][i], FMT_USD_M, comment=f"Source: {src}")
        put_formula(ws_cf, 29, c, f"={cl}30+{cl}11+{cl}20+{cl}28", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_cf, 31, c, f"={cl}11+{cl}16", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_cf, 32, c, f"={cl}31/'Income Statement'!{cl}6", FMT_PCT1, italic=True, link=True)
        put_formula(ws_cf, 33, c, f"=-{cl}16/'Income Statement'!{cl}6", FMT_PCT1, italic=True, link=True)

    # Projected CF cols H..L (FY2027E..FY2031E = cols 8..12) — 100% double-entry tied to BS!
    debt_iss_proj = [18000, 12000, 0, 0, 0]   # Modest AAA debt issuance during peak FY27-28 AI CapEx
    debt_rep_proj = [-9227, 0, -2001, 0, -500]  # Exact FY26 10-K Note 10 maturities
    buyback_proj  = [-22000, -40000, -70000, -105000, -135000]  # Scales aggressively as CapEx normalizes & FCF surges
    div_proj      = [-29000, -32500, -36400, -40800, -45700]    # ~11-12% annual dividend growth (FY26 $26.4B, FY27 $3.92/sh)

    for j in range(5):
        c = 8 + j
        cl = get_column_letter(c)
        pl = "F" if j == 0 else get_column_letter(c - 1)
        sc = get_column_letter(3 + j)  # Col C..G on Scenarios Active Case (D&A=row 66, CapEx=row 67)

        put_formula(ws_cf, 6, c, f"='Income Statement'!{cl}25", FMT_USD_M, link=True)
        # D&A driven live by Scenarios Active D&A % of Rev (row 66)
        put_formula(ws_cf, 7, c, f"='Income Statement'!{cl}6*Scenarios!{sc}66", FMT_USD_M, link=True)
        # SBC modeled at 3.5% -> 3.1% of revenue (FY26A 3.7%, Q1 FY27A 3.4%)
        put_formula(ws_cf, 8, c, f"='Income Statement'!{cl}6*{0.034 - j*0.00075:.5f}", FMT_USD_M, link=True)
        # Intangible amortization ($2,000M/yr matches BS row 17 decline: Prior Intang - Curr Intang)
        put_formula(ws_cf, 9, c, f"='Balance Sheet'!{pl}17-'Balance Sheet'!{cl}17", FMT_USD_M, link=True)
        # Exact Working Capital Cash Flow = -(ΔAR + ΔInv + ΔOCA) + (ΔAP + ΔAccComp + ΔSTTax + ΔSTUnearn + ΔOCL)
        wc_formula = (
            f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)"
            f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)"
            f"-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)"
            f"+('Balance Sheet'!{cl}22-'Balance Sheet'!{pl}22)"
            f"+('Balance Sheet'!{cl}24-'Balance Sheet'!{pl}24)"
            f"+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25)"
            f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{pl}26)"
            f"+('Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27)"
        )
        put_formula(ws_cf, 10, c, wc_formula, FMT_USD_M, link=True)
        put_formula(ws_cf, 11, c, f"=SUM({cl}6:{cl}10)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        put_formula(ws_cf, 12, c, f"=-{cl}10", FMT_USD_M, italic=True)

        # Investing: Cash CapEx driven live by Scenarios Active CapEx % of Rev (row 67)
        put_formula(ws_cf, 16, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc}67", FMT_USD_M, link=True)
        put_input(ws_cf, 17, c, -2000, FMT_USD_M, comment="[ASSUMPTION] $2.0B/yr tuck-in acquisitions & strategic AI investments.")
        # ST Investments: modest liquidity draw in FY27E (+$10B net sales) then rebuild in FY30E-31E
        st_inv_cf = [10000, 0, -5000, -15000, -25000][j]
        put_input(ws_cf, 18, c, st_inv_cf, FMT_USD_M, comment="[ASSUMPTION] Short-term marketable securities treasury management.")
        put_input(ws_cf, 19, c, 0, FMT_USD_M, comment="[ASSUMPTION] Normalized $0M other investing.")
        put_formula(ws_cf, 20, c, f"=SUM({cl}16:{cl}19)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Financing:
        put_input(ws_cf, 22, c, debt_iss_proj[j], FMT_USD_M, comment="[ASSUMPTION] Opportunistic AAA bond issuance during peak FY27-28 AI CapEx (per Q1 FY27 CFO commentary).")
        put_input(ws_cf, 23, c, debt_rep_proj[j], FMT_USD_M, comment="Source: FY2026 Form 10-K Note 10 scheduled debt maturities.")
        put_input(ws_cf, 24, c, 2100, FMT_USD_M, comment="[ASSUMPTION] Annual ESPP common stock issuance (~$2.0B-$2.1B historical).")
        put_input(ws_cf, 25, c, buyback_proj[j], FMT_USD_M, comment="[ASSUMPTION] Share repurchases moderate during peak CapEx then re-accelerate as FCF inflects.")
        put_input(ws_cf, 26, c, div_proj[j], FMT_USD_M, comment="[ASSUMPTION] ~10% annual dividend growth (~$3.92/sh in FY27E per current rate).")
        put_input(ws_cf, 27, c, 0, FMT_USD_M, comment="[ASSUMPTION] Normalized $0M other financing / FX.")
        put_formula(ws_cf, 28, c, f"=SUM({cl}22:{cl}27)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Cash Roll-Forward
        put_formula(ws_cf, 30, c, f"='Balance Sheet'!{pl}6", FMT_USD_M, italic=True, link=True)
        put_formula(ws_cf, 29, c, f"={cl}30+{cl}11+{cl}20+{cl}28", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_cf, 31, c, f"={cl}11+{cl}16", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_cf, 32, c, f"={cl}31/'Income Statement'!{cl}6", FMT_PCT1, italic=True, link=True)
        put_formula(ws_cf, 33, c, f"=-{cl}16/'Income Statement'!{cl}6", FMT_PCT1, italic=True, link=True)

    autofit_columns(ws_cf, {"A": 50, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 14, "H": 13, "I": 13, "J": 13, "K": 13, "L": 13})

    # =========================================================================
    # TAB 6: WACC (Exact dcf-model Gross Capitalization E + D + P Layout)
    # =========================================================================
    set_title(
        ws_wacc,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Basis (E + D + P) | Market Data as of 2026-11-27 Close",
        max_col=5,
    )
    # Section 1: Cost of Equity (CAPM) — Rows 4..9
    set_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=5)
    style_header_row(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Rationale"], start_col=1)

    set_label(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = ALIGN_C
    put_input(ws_wacc, 6, 3, 0.0494, FMT_PCT2, comment="Source: Yahoo Finance ^TNX 10-Year US Treasury Yield (4.936%) as of 2026-11-27.")
    ws_wacc.cell(row=6, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=6, column=5, value="10-Year US Treasury Yield (^TNX) as of 2026-11-27").font = F_NOTE

    set_label(ws_wacc, 7, 1, "Levered Equity Beta (5Y Monthly vs. S&P 500)")
    ws_wacc.cell(row=7, column=2, value="β").alignment = ALIGN_C
    put_input(ws_wacc, 7, 3, 1.05, "0.00", comment="Source: Yahoo Finance 5-Year Monthly Beta (1.045) as of 2026-11-27.")
    ws_wacc.cell(row=7, column=4, value="x").alignment = ALIGN_C
    ws_wacc.cell(row=7, column=5, value="5Y monthly levered equity beta (Yahoo Finance: 1.045)").font = F_NOTE

    set_label(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)")
    ws_wacc.cell(row=8, column=2, value="ERP").alignment = ALIGN_C
    put_input(ws_wacc, 8, 3, 0.0450, FMT_PCT2, comment="[ASSUMPTION] Institutional US implied ERP (Damodaran benchmark ~4.5% when 10Y UST ~4.9%).")
    ws_wacc.cell(row=8, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=8, column=5, value="Institutional US Equity Risk Premium [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 9, 1, "Cost of Equity (CAPM)", bold=True, fill=FILL_SUBTOTAL)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=2).fill = FILL_SUBTOTAL
    put_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_wacc.cell(row=9, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=4).fill = FILL_SUBTOTAL
    ws_wacc.cell(row=9, column=5, value="Ke = Rf + Beta × ERP").font = F_NOTE

    # Section 2: After-Tax Cost of Debt & Preferred — Rows 11..16
    set_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=5)
    style_header_row(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source / Rationale"], start_col=1)

    set_label(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (AAA Corporate Yield)")
    ws_wacc.cell(row=13, column=2, value="Kd").alignment = ALIGN_C
    put_input(ws_wacc, 13, 3, 0.0530, FMT_PCT2, comment="[ASSUMPTION] AAA-rated 10Y corporate bond yield (~36 bps over 4.94% 10Y UST; vs 4.5% MSFT finance lease rate).")
    ws_wacc.cell(row=13, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=13, column=5, value="AAA spread (+36 bps) over 10Y UST; MSFT rated AAA/Aaa").font = F_NOTE

    set_label(ws_wacc, 14, 1, "Marginal Corporate Tax Rate")
    ws_wacc.cell(row=14, column=2, value="t").alignment = ALIGN_C
    put_input(ws_wacc, 14, 3, 0.2100, FMT_PCT2, comment="Source: US Federal statutory corporate tax rate (21.0%); MSFT GAAP effective rate ~19.5%-20.3%.")
    ws_wacc.cell(row=14, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=14, column=5, value="US statutory marginal corporate tax rate").font = F_NOTE

    set_label(ws_wacc, 15, 1, "After-Tax Cost of Debt", bold=True, fill=FILL_SUBTOTAL)
    ws_wacc.cell(row=15, column=2, value="Kd(1-t)").alignment = ALIGN_C
    ws_wacc.cell(row=15, column=2).fill = FILL_SUBTOTAL
    put_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_wacc.cell(row=15, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=15, column=4).fill = FILL_SUBTOTAL
    ws_wacc.cell(row=15, column=5, value="Pre-Tax Kd × (1 - Marginal Tax Rate)").font = F_NOTE

    set_label(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = ALIGN_C
    put_input(ws_wacc, 16, 3, 0.0000, FMT_PCT2, comment="Source: Q1 FY2027 Form 10-Q. Microsoft has $0 preferred stock outstanding.")
    ws_wacc.cell(row=16, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=16, column=5, value="No preferred stock outstanding ($0M)").font = F_NOTE

    # Section 3: Capital Structure (Gross Capitalization E + D + P) — Rows 18..27
    set_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)", max_col=5)
    style_header_row(ws_wacc, 19, ["Capital Tranche", "Symbol", "Amount / Weight", "Units", "Source / Link"], start_col=1)

    set_label(ws_wacc, 20, 1, "Market Capitalization (Fully Diluted TSM)")
    ws_wacc.cell(row=20, column=2, value="E").alignment = ALIGN_C
    put_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_USD_M, link=True)
    ws_wacc.cell(row=20, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=20, column=5, value="Linked from DCF!C14 (Price × Fully Diluted Shares)").font = F_NOTE

    set_label(ws_wacc, 21, 1, "Total Gross Debt (Bonds + Finance Leases)")
    ws_wacc.cell(row=21, column=2, value="D").alignment = ALIGN_C
    put_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_USD_M, link=True)
    ws_wacc.cell(row=21, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=21, column=5, value="Linked from DCF!C15 ($35.5B bonds + $71.0B finance leases)").font = F_NOTE

    set_label(ws_wacc, 22, 1, "Preferred Stock")
    ws_wacc.cell(row=22, column=2, value="P").alignment = ALIGN_C
    put_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_USD_M, link=True)
    ws_wacc.cell(row=22, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=22, column=5, value="Linked from DCF!C16 ($0M)").font = F_NOTE

    set_label(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", bold=True, fill=FILL_SUBTOTAL)
    ws_wacc.cell(row=23, column=2, value="E+D+P").alignment = ALIGN_C
    ws_wacc.cell(row=23, column=2).fill = FILL_SUBTOTAL
    put_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_wacc.cell(row=23, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=23, column=4).fill = FILL_SUBTOTAL
    ws_wacc.cell(row=23, column=5, value="Gross capital basis; cash added back in equity bridge").font = F_NOTE

    set_label(ws_wacc, 24, 1, "Equity Weight")
    ws_wacc.cell(row=24, column=2, value="We").alignment = ALIGN_C
    put_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)
    ws_wacc.cell(row=24, column=4, value="%").alignment = ALIGN_C

    set_label(ws_wacc, 25, 1, "Debt Weight")
    ws_wacc.cell(row=25, column=2, value="Wd").alignment = ALIGN_C
    put_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)
    ws_wacc.cell(row=25, column=4, value="%").alignment = ALIGN_C

    set_label(ws_wacc, 26, 1, "Preferred Weight")
    ws_wacc.cell(row=26, column=2, value="Wp").alignment = ALIGN_C
    put_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)
    ws_wacc.cell(row=26, column=4, value="%").alignment = ALIGN_C

    set_label(ws_wacc, 27, 1, "Capital Structure Weight Sum Check (= 100.00%)", italic=True)
    ws_wacc.cell(row=27, column=2, value="Check").alignment = ALIGN_C
    put_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, italic=True, border=B_SUBTOTAL)
    ws_wacc.cell(row=27, column=4, value="%").alignment = ALIGN_C

    # Section 4: WACC Output — Rows 29..31
    set_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
    set_label(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = ALIGN_C
    ws_wacc.cell(row=30, column=2).fill = FILL_TOTAL
    put_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_wacc.cell(row=30, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=30, column=4).fill = FILL_TOTAL
    ws_wacc.cell(row=30, column=5, value="Linked into DCF!C21 as single source of truth").font = F_NOTE

    ws_wacc.merge_cells("A31:E31")
    ws_wacc.cell(row=31, column=1, value="Note: NCI ($0M) is excluded from parent WACC weights and deducted in the Enterprise-to-Equity bridge. ASC 842 operating lease liabilities are excluded because operating lease rent is expensed in GAAP EBIT/UFCF.").font = F_NOTE
    autofit_columns(ws_wacc, {"A": 44, "B": 10, "C": 18, "D": 8, "E": 54})

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements + Scenarios Case + WACC)
    # =========================================================================
    set_title(
        ws_dcf,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Cross-Sheet Links to 3-Statement Model & Scenarios Case | Mid-Year UFCF & Perpetuity TV | End-of-Year Exit Multiple TV",
        max_col=8,
    )

    # Row 4: Live link to single workbook-wide Case selector on Scenarios!C4
    set_label(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", bold=True)
    put_formula(ws_dcf, 4, 2, "=Scenarios!C4", "0", bold=True, link=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_dcf.cell(row=4, column=2).alignment = ALIGN_C
    put_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_dcf.cell(row=4, column=3).alignment = ALIGN_C
    ws_dcf.cell(row=4, column=4, value="Toggle Case on Scenarios!C4 (1=Bear, 2=Base, 3=Bull)").font = F_NOTE

    # Section 1: Market Data, Diluted Shares & Bridge Inputs (Rows 6..22) — Exact canonical coordinates!
    set_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", max_col=8)
    style_header_row(ws_dcf, 7, ["Valuation Input", "Units", "Value", "", "Source / Methodology Notes", "", "", ""], start_col=1)

    dcf_inputs = [
        (8,  "Current Share Price (NASDAQ: MSFT)", "$/sh", 492.85, FMT_PRICE, True,  "Source: Yahoo Finance NASDAQ close on 2026-11-27 ($492.85; IBIS MSF EUR 449.40 parity at EUR/USD 1.0972)."),
        (9,  "Basic Shares Outstanding",           "M",    7426.2, FMT_DEC1,  True,  "Source: Yahoo Finance / Q1 FY2027 Form 10-Q (7,427M as of 2026-09-30; 7,426.2M current)."),
        (10, "Unvested Stock Awards (RSUs, $0 Strike)", "M", 78.0, FMT_DEC1,  True,  "Source: FY2026 Form 10-K Note 17 (78M nonvested stock awards; 100% dilutive at $0 strike; conservative vs 7,446M Q1 GAAP diluted shares)."),
        (11, "Stock Options Outstanding",          "M",       0.0, FMT_DEC1,  True,  "Source: FY2026 Form 10-K Note 17 & 2026 DEF 14A (Microsoft grants zero stock options)."),
        (12, "Weighted-Average Option Strike Price", "$/sh",  0.0, FMT_PRICE, True,  "N/A — zero stock options outstanding."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in dcf_inputs:
        set_label(ws_dcf, r, 1, lbl)
        ws_dcf.cell(row=r, column=2, value=unit).alignment = ALIGN_C
        put_input(ws_dcf, r, 3, val, fmt, comment=note)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = F_NOTE

    set_label(ws_dcf, 13, 1, "Fully Diluted Shares Outstanding (TSM)", bold=True, fill=FILL_SUBTOTAL)
    ws_dcf.cell(row=13, column=2, value="M").alignment = ALIGN_C
    put_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_DEC1, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_dcf.merge_cells("E13:H13")
    ws_dcf.cell(row=13, column=5, value="Basic + 100% Unvested RSUs + ITM Option TSM (conservative vs 7,446M Q1 GAAP diluted)").font = F_NOTE

    set_label(ws_dcf, 14, 1, "Market Capitalization (Fully Diluted)", bold=True, fill=FILL_SUBTOTAL)
    ws_dcf.cell(row=14, column=2, value="$M").alignment = ALIGN_C
    put_formula(ws_dcf, 14, 3, "=C8*C13", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_dcf.merge_cells("E14:H14")
    ws_dcf.cell(row=14, column=5, value="Current Share Price × Fully Diluted Shares (feeds WACC!C20)").font = F_NOTE

    # Balance-sheet bridge items linked LIVE from Q1 FY2027A Balance Sheet (Col G)!
    bridge_links = [
        (15, "Total Gross Debt (Bonds + Finance Leases)", "$M", "='Balance Sheet'!G42", True,  "Live link from Balance Sheet Q1 FY27A ($35,481M bonds + $70,973M finance leases; excl. ASC 842 op leases)."),
        (16, "Preferred Stock",                           "$M", 0,                      False, "Source: Q1 FY2027 Form 10-Q ($0M preferred stock)."),
        (17, "Non-Controlling Interest (NCI)",            "$M", 0,                      False, "Source: Q1 FY2027 Form 10-Q ($0M non-controlling interest)."),
        (18, "Cash & Short-Term Marketable Securities",   "$M", "='Balance Sheet'!G8",  True,  "Live link from Balance Sheet Q1 FY27A ($20,281M cash + $44,228M ST investments)."),
        (19, "Equity & Long-Term Investments (incl. OpenAI)", "$M", "='Balance Sheet'!G15", True, "Live link from Balance Sheet Q1 FY27A ($37,808M carrying value incl. OpenAI HLBV book value $12.4B)."),
        (20, "Historical Anchor Revenue (FY2026A)",       "$M", "='Income Statement'!F6", True, "Live link from Income Statement FY2026A ($331,839M; LTM Q1 FY27A = $346,445M)."),
        (21, "Weighted Average Cost of Capital (WACC)",   "%",  "=WACC!C30",            True,  "Live link from WACC!C30 (single source of truth)."),
        (22, "Cash Tax Rate on EBIT (DCF NOPAT)",         "%",  "='Income Statement'!H24", True, "Live link to projected GAAP effective tax rate (19.5%; FY26A 19.4%, Q1 FY27A 20.3%)."),
    ]
    for r, lbl, unit, ref, is_link, note in bridge_links:
        set_label(ws_dcf, r, 1, lbl, bold=(r == 21))
        ws_dcf.cell(row=r, column=2, value=unit).alignment = ALIGN_C
        fmt = FMT_PCT2 if unit == "%" else FMT_USD_M
        if is_link:
            put_formula(ws_dcf, r, 3, ref, fmt, bold=(r == 21), link=True, fill=FILL_TOTAL if r == 21 else None)
        else:
            put_input(ws_dcf, r, 3, ref, fmt, comment=note)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = F_NOTE

    # Section 2: Active Terminal & Operating Driver Summary (Rows 60..70 — aligned to canonical row numbers for clarity!)
    # Wait: let's keep rows 24..58 clean OR compact! Does validate_dcf.py require rows 60..70? NO, validate_dcf.py scans labels and named ranges!
    # Keeping rows compact (no 35 blank rows!) makes the workbook clean & readable while keeping exact named ranges!
    # Let's check exact row layout for Sections 2–6 on DCF:
    # Row 24: Banner "2. ACTIVE TERMINAL PARAMETERS (Linked Live from Scenarios Tab)"
    # Row 25: Header
    # Row 26: Active Terminal Growth Rate (g) = Scenarios!C68
    # Row 27: Active Exit EV/EBITDA Multiple = Scenarios!D68
    # Row 29: Banner "3. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (Linked Live from 3-Statement Model)"
    # Row 30: Header ["UFCF Line Item ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"]
    # Row 31: Revenue                  (Col B=IS!F6, C..G=IS!H6..L6)
    # Row 32: YoY Revenue Growth (%)
    # Row 33: Gross Profit             (IS!row 9)
    # Row 34: GAAP EBIT (SBC Expensed) (IS!row 15)
    # Row 35: GAAP EBIT Margin (%)
    # Row 36: Less: Cash Taxes on EBIT (=EBIT * $C$22)
    # Row 37: NOPAT                    (=EBIT - Cash Taxes)
    # Row 38: Plus: Depreciation & Amortization (CF!row 7)
    # Row 39: Memo: GAAP EBITDA        (=EBIT + D&A)
    # Row 40: Less: Capital Expenditures (Cash CapEx = -CF!row 16)
    # Row 41: Less: Change in Net Working Capital (ΔNWC = CF!row 12; + = cash outflow)
    # Row 42: Unlevered Free Cash Flow (UFCF) (=NOPAT + D&A - CapEx - ΔNWC)
    # Row 43: UFCF Margin (% of Revenue)
    # Row 44: Mid-Year Discount Period (t - 0.5) [0.5, 1.5, 2.5, 3.5, 4.5] -> G44 = 4.5!
    # Row 45: Mid-Year Discount Factor (=1/(1+$C$21)^C44)
    # Row 46: PV of Unlevered FCF      (=C42*C45)
    #
    # Row 48: Banner "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE"
    # Row 49: Header
    # Row 50: Terminal Year UFCF (FY2031E)                   =G42
    # Row 51: Terminal Growth Rate (g)                       =C26     [Named: TerminalGrowth]
    # Row 52: Undiscounted Terminal Value (Perpetuity)       =C50*(1+C51)/($C$21-C51)
    # Row 53: Terminal Discount Factor (Mid-Year, N-0.5)     =1/(1+$C$21)^$G$44
    # Row 54: Sum of PV of Explicit UFCFs (FY2027E-FY2031E)  =SUM(C46:G46)
    # Row 55: PV of Terminal Value (Perpetuity Growth)       =C52*C53 [Named: PV_TerminalValue]
    # Row 56: Implied Enterprise Value (Perpetuity Growth)   =C54+C55 [Named: EnterpriseValue]
    # Row 57: Less: Total Gross Debt (Bonds + Finance Leases) =-C15
    # Row 58: Less: Preferred Stock                          =-C16
    # Row 59: Less: Non-Controlling Interest                 =-C17
    # Row 60: Plus: Cash & Short-Term Marketable Securities  =C18
    # Row 61: Plus: Equity & Long-Term Investments           =C19
    # Row 62: Implied Equity Value (Perpetuity Growth)       =SUM(C56:C61)
    # Row 63: Fully Diluted Shares Outstanding (TSM)         =C13
    # Row 64: Implied Share Price (Perpetuity Growth)        =C62/C63  [Key Output!]
    # Row 65: Implied Upside / (Downside) vs. Current Price  =C64/C8-1
    #
    # Row 67: Banner "5. CROSS-CHECKS & EXIT MULTIPLE METHOD (Strict End-of-Year N=5.0 Discounting)"
    # Row 68: Header
    # Row 69: Terminal Value % of Enterprise Value           =C55/C56
    # Row 70: Implied EV / FY2027E EBITDA                    =C56/C39
    # Row 71: Implied Exit EV / FY2031E EBITDA (from Perp.)  =C52*(1+$C$21)^0.5/G39
    # Row 72: Undiscounted Terminal Value (Exit Multiple)    =G39*C27
    # Row 73: PV of Terminal Value (Exit Multiple, End Yr 5) =C72/(1+$C$21)^($G$44+0.5)
    # Row 74: Implied Enterprise Value (Exit Multiple)       =C54+C73
    # Row 75: Implied Share Price (Exit Multiple Method)     =(C74+SUM(C57:C61))/C63
    # Row 76: Implied Upside / (Downside) — Exit Multiple    =C75/C8-1
    #
    # Row 78: Banner "6. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE (g)"
    # Row 79: Header ("WACC \\ Terminal g", C79:G79 = g - 1.0%, g - 0.5%, =C26, g + 0.5%, g + 1.0%)
    # Rows 80..84: WACC rows (B80:B84 = WACC - 1.0%, WACC - 0.5%, =C21, WACC + 0.5%, WACC + 1.0%)
    #   Center cell E82 MUST EQUAL C64!
    #
    # Row 86: Banner "7. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA MULTIPLE"
    # Row 87: Header ("WACC \\ Exit EV/EBITDA", C87:G87 = M - 3.0x, M - 1.5x, =C27, M + 1.5x, M + 3.0x)
    # Rows 88..92: WACC rows (B88:B92 = WACC - 1.0%, WACC - 0.5%, =C21, WACC + 0.5%, WACC + 1.0%)
    #   Center cell E90 MUST EQUAL C75!

    # Wait: remember Scenarios row 81 referenced `=DCF!C108` earlier! Let's update Scenarios!C81 to `=DCF!C64` right here so it's 100% synced!
    ws_scen["C81"] = "=DCF!C64"

    # Section 2: Active Terminal Parameters (Rows 24..27)
    set_banner(ws_dcf, 24, "2. ACTIVE TERMINAL ASSUMPTIONS (Linked Live from Scenarios Tab)", max_col=8)
    style_header_row(ws_dcf, 25, ["Parameter", "Units", "Active Value", "", "Bear / Base / Bull Range", "", "", ""], start_col=1)
    set_label(ws_dcf, 26, 1, "Active Terminal Growth Rate (g)", bold=True)
    ws_dcf.cell(row=26, column=2, value="%").alignment = ALIGN_C
    put_formula(ws_dcf, 26, 3, "=Scenarios!C68", FMT_PCT2, bold=True, link=True)
    ws_dcf.merge_cells("E26:H26")
    ws_dcf.cell(row=26, column=5, value="Bear 2.50% | Base 3.00% | Bull 3.25% (all <= 3.5% nominal GDP cap and < WACC)").font = F_NOTE

    set_label(ws_dcf, 27, 1, "Active Exit EV/EBITDA Multiple", bold=True)
    ws_dcf.cell(row=27, column=2, value="x").alignment = ALIGN_C
    put_formula(ws_dcf, 27, 3, "=Scenarios!D68", FMT_MULT, bold=True, link=True)
    ws_dcf.merge_cells("E27:H27")
    ws_dcf.cell(row=27, column=5, value="Bear 12.0x | Base 14.0x | Bull 16.0x (mature Year-5 multiple below current 14.9x FY27E EBITDA)").font = F_NOTE

    # Section 3: 5-Year UFCF Projections (Rows 29..46)
    set_banner(ws_dcf, 29, "3. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (Linked Live from 3-Statement Model)", max_col=8)
    style_header_row(ws_dcf, 30, ["UFCF Build ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Avg"], start_col=1)

    ufcf_labels = [
        (31, "Total Revenue", True, False, FILL_SUBTOTAL),
        (32, "YoY Revenue Growth (%)", False, True, None),
        (33, "Gross Profit", False, False, None),
        (34, "GAAP EBIT (Operating Income; SBC Expensed)", True, False, FILL_SUBTOTAL),
        (35, "GAAP EBIT Margin (%)", False, True, None),
        (36, "Less: Cash Taxes on EBIT", False, False, None),
        (37, "NOPAT (Net Operating Profit After Tax)", True, False, None),
        (38, "Plus: Depreciation & Amortization (D&A)", False, False, None),
        (39, "Memo: GAAP EBITDA (EBIT + D&A)", True, False, FILL_SUBTOTAL),
        (40, "Less: Capital Expenditures (Cash CapEx)", False, False, None),
        (41, "Less: Change in Net Working Capital (ΔNWC; + = Outflow)", False, False, None),
        (42, "Unlevered Free Cash Flow (UFCF)", True, False, FILL_TOTAL),
        (43, "UFCF Margin (% of Revenue)", False, True, None),
        (44, "Mid-Year Discount Period (t - 0.5)", False, True, None),
        (45, "Mid-Year Discount Factor", False, True, None),
        (46, "Present Value of Unlevered FCF", True, False, FILL_SUBTOTAL),
    ]
    for r, lbl, b, it, fl in ufcf_labels:
        set_label(ws_dcf, r, 1, lbl, bold=b, italic=it, fill=fl)

    # Col B: FY2026A Historical Anchor
    put_formula(ws_dcf, 31, 2, "='Income Statement'!F6", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL)
    put_formula(ws_dcf, 32, 2, "='Income Statement'!F7", FMT_PCT1, italic=True, link=True)
    put_formula(ws_dcf, 33, 2, "='Income Statement'!F9", FMT_USD_M, link=True)
    put_formula(ws_dcf, 34, 2, "='Income Statement'!F15", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL)
    put_formula(ws_dcf, 35, 2, "=B34/B31", FMT_PCT1, italic=True)
    put_formula(ws_dcf, 36, 2, "=B34*$C$22", FMT_USD_M)
    put_formula(ws_dcf, 37, 2, "=B34-B36", FMT_USD_M, bold=True)
    put_formula(ws_dcf, 38, 2, "='Cash Flow Statement'!F7", FMT_USD_M, link=True)
    put_formula(ws_dcf, 39, 2, "=B34+B38", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL)
    put_formula(ws_dcf, 40, 2, "=-'Cash Flow Statement'!F16", FMT_USD_M, link=True)
    put_formula(ws_dcf, 41, 2, "='Cash Flow Statement'!F12", FMT_USD_M, link=True)
    put_formula(ws_dcf, 42, 2, "=B37+B38-B40-B41", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_dcf, 43, 2, "=B42/B31", FMT_PCT1, italic=True)

    # Cols C..G: FY2027E..FY2031E (linking live to IS/CF cols H..L!)
    for j in range(5):
        col = 3 + j
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        src_col = PROJ_COLS[j]  # H, I, J, K, L on IS & CF
        put_formula(ws_dcf, 31, col, f"='Income Statement'!{src_col}6", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL)
        put_formula(ws_dcf, 32, col, f"={cl}31/{pl}31-1", FMT_PCT1, italic=True)
        put_formula(ws_dcf, 33, col, f"='Income Statement'!{src_col}9", FMT_USD_M, link=True)
        put_formula(ws_dcf, 34, col, f"='Income Statement'!{src_col}15", FMT_USD_M, bold=True, link=True, fill=FILL_SUBTOTAL)
        put_formula(ws_dcf, 35, col, f"={cl}34/{cl}31", FMT_PCT1, italic=True)
        put_formula(ws_dcf, 36, col, f"={cl}34*$C$22", FMT_USD_M)
        put_formula(ws_dcf, 37, col, f"={cl}34-{cl}36", FMT_USD_M, bold=True, border=B_SUBTOTAL)
        put_formula(ws_dcf, 38, col, f"='Cash Flow Statement'!{src_col}7", FMT_USD_M, link=True)
        put_formula(ws_dcf, 39, col, f"={cl}34+{cl}38", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL)
        put_formula(ws_dcf, 40, col, f"=-'Cash Flow Statement'!{src_col}16", FMT_USD_M, link=True)
        put_formula(ws_dcf, 41, col, f"='Cash Flow Statement'!{src_col}12", FMT_USD_M, link=True)
        put_formula(ws_dcf, 42, col, f"={cl}37+{cl}38-{cl}40-{cl}41", FMT_USD_M, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
        put_formula(ws_dcf, 43, col, f"={cl}42/{cl}31", FMT_PCT1, italic=True)
        put_formula(ws_dcf, 44, col, f"={j+1}-0.5", "0.0", italic=True)
        put_formula(ws_dcf, 45, col, f"=1/(1+$C$21)^{cl}44", "0.0000", italic=True)
        put_formula(ws_dcf, 46, col, f"={cl}42*{cl}45", FMT_USD_M, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # Col H: 5Y CAGRs & Sums
    put_formula(ws_dcf, 31, 8, "=(G31/B31)^(1/5)-1", FMT_PCT1, bold=True)
    put_formula(ws_dcf, 34, 8, "=(G34/B34)^(1/5)-1", FMT_PCT1, bold=True)
    put_formula(ws_dcf, 39, 8, "=(G39/B39)^(1/5)-1", FMT_PCT1, bold=True)
    put_formula(ws_dcf, 42, 8, "=SUM(C42:G42)", FMT_USD_M, bold=True)
    put_formula(ws_dcf, 46, 8, "=SUM(C46:G46)", FMT_USD_M, bold=True)

    # Section 4: Terminal Value & Enterprise-to-Equity Bridge (Rows 48..65)
    set_banner(ws_dcf, 48, "4. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
    style_header_row(ws_dcf, 49, ["Valuation Bridge Component", "Units", "Value", "", "Methodology & Accounting Notes", "", "", ""], start_col=1)

    bridge_rows = [
        (50, "Terminal Year UFCF (FY2031E)",                   "$M",   "=G42",                     FMT_USD_M, False, None,          None,       "Final explicit forecast year UFCF (SBC retained as expense)"),
        (51, "Terminal Growth Rate (g)",                       "%",    "=C26",                     FMT_PCT2,  False, None,          None,       "Active perpetuity growth rate (<= 3.5% nominal GDP ceiling)"),
        (52, "Undiscounted Terminal Value (Perpetuity)",       "$M",   "=C50*(1+C51)/($C$21-C51)", FMT_USD_M, False, None,          None,       "Gordon Growth: UFCF_5 × (1 + g) / (WACC - g) at mid-year t = 4.5"),
        (53, "Terminal Discount Factor (Mid-Year, N - 0.5)",   "x",    "=1/(1+$C$21)^$G$44",       "0.0000",  False, None,          None,       "Consistent mid-year perpetuity discounting: 1 / (1 + WACC)^4.5"),
        (54, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)",  "$M",   "=SUM(C46:G46)",            FMT_USD_M, False, None,          None,       "Present value of 5-year explicit mid-year unlevered cash flows"),
        (55, "PV of Terminal Value (Perpetuity Growth)",       "$M",   "=C52*C53",                 FMT_USD_M, False, None,          None,       "Present value of terminal perpetuity stream"),
        (56, "Implied Enterprise Value (Perpetuity Growth)",   "$M",   "=C54+C55",                 FMT_USD_M, True,  FILL_SUBTOTAL, B_SUBTOTAL, "Sum of PV(Explicit UFCFs) + PV(Terminal Value)"),
        (57, "Less: Total Gross Debt (Bonds + Finance Leases)","$M",   "=-C15",                    FMT_USD_M, False, None,          None,       "Q1 FY27A total bonds ($35.5B) + finance leases ($71.0B); excl. ASC 842 op leases"),
        (58, "Less: Preferred Stock",                          "$M",   "=-C16",                    FMT_USD_M, False, None,          None,       "Zero preferred stock outstanding"),
        (59, "Less: Non-Controlling Interest (NCI)",           "$M",   "=-C17",                    FMT_USD_M, False, None,          None,       "Zero non-controlling interest"),
        (60, "Plus: Cash & Short-Term Marketable Securities",  "$M",   "=C18",                     FMT_USD_M, False, None,          None,       "Q1 FY27A unrestricted cash ($20.3B) + ST investments ($44.2B)"),
        (61, "Plus: Equity & Long-Term Investments",           "$M",   "=C19",                     FMT_USD_M, False, None,          None,       "Q1 FY27A LT equity investments ($37.8B carrying value incl. OpenAI book $12.4B)"),
        (62, "Implied Equity Value (Perpetuity Growth)",       "$M",   "=SUM(C56:C61)",            FMT_USD_M, True,  FILL_SUBTOTAL, B_SUBTOTAL, "Complete Enterprise-to-Equity Valuation Bridge"),
        (63, "Fully Diluted Shares Outstanding (TSM)",         "M",    "=C13",                     FMT_DEC1,  False, None,          None,       "Basic + 100% Unvested RSUs + ITM Options (7,504.2M)"),
        (64, "Implied Share Price (Perpetuity Growth)",        "$/sh", "=C62/C63",                 FMT_PRICE, True,  FILL_TOTAL,    B_TOTAL,    "Primary DCF Intrinsic Value per Share (matches Sensitivity Center Cell E82)"),
        (65, "Implied Upside / (Downside) vs. Current Price",  "%",    "=C64/C8-1",                FMT_PCT1,  True,  FILL_SUBTOTAL, B_SUBTOTAL, "Implied return vs. $492.85 NASDAQ close (2026-11-27)"),
    ]
    for r, lbl, unit, fml, fmt, b, fl, bdr, note in bridge_rows:
        set_label(ws_dcf, r, 1, lbl, bold=b, fill=fl)
        ws_dcf.cell(row=r, column=2, value=unit).alignment = ALIGN_C
        if fl: ws_dcf.cell(row=r, column=2).fill = fl
        put_formula(ws_dcf, r, 3, fml, fmt, bold=b, fill=fl, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = F_NOTE

    # Section 5: Cross-Checks & Exit Multiple Method (Rows 67..76)
    set_banner(ws_dcf, 67, "5. CROSS-CHECKS & EXIT MULTIPLE METHOD (Strict End-of-Year N = 5.0 Discounting)", max_col=8)
    style_header_row(ws_dcf, 68, ["Diagnostic / Exit Multiple Metric", "Units", "Value", "", "Methodology & Diagnostic Notes", "", "", ""], start_col=1)
    xcheck_rows = [
        (69, "Terminal Value % of Enterprise Value",            "%",    "=C55/C56",                        FMT_PCT1,  False, None,          None,       "Diagnostic check (mature benchmark 50%-70%; elevated during peak AI CapEx reinvestment wave)"),
        (70, "Implied EV / FY2027E EBITDA",                     "x",    "=C56/C39",                        FMT_MULT,  False, None,          None,       "Cross-check against MSFT current NTM EV/EBITDA & peer median"),
        (71, "Implied Exit EV / FY2031E EBITDA (from Perp.)",   "x",    "=C52*(1+$C$21)^0.5/G39",          FMT_MULT,  False, None,          None,       "Compounds mid-year Perpetuity TV by (1+WACC)^0.5 to end of Year 5 for apples-to-apples multiple"),
        (72, "Undiscounted Terminal Value (Exit Multiple)",     "$M",   "=G39*C27",                        FMT_USD_M, False, None,          None,       "FY2031E EBITDA × Active Exit EV/EBITDA Multiple"),
        (73, "PV of Terminal Value (Exit Multiple, End Yr 5)",  "$M",   "=C72/(1+$C$21)^($G$44+0.5)",      FMT_USD_M, False, None,          None,       "Strict end-of-year (1 + WACC)^5.0 discounting (NEVER N - 0.5)"),
        (74, "Implied Enterprise Value (Exit Multiple)",        "$M",   "=C54+C73",                        FMT_USD_M, True,  FILL_SUBTOTAL, B_SUBTOTAL, "PV(Explicit UFCFs) + PV(Exit Multiple TV)"),
        (75, "Implied Share Price (Exit Multiple Method)",      "$/sh", "=(C74+SUM(C57:C61))/C63",         FMT_PRICE, True,  FILL_TOTAL,    B_TOTAL,    "Exit-Multiple DCF Share Price (matches Sensitivity Center Cell E90)"),
        (76, "Implied Upside / (Downside) — Exit Multiple",     "%",    "=C75/C8-1",                       FMT_PCT1,  True,  FILL_SUBTOTAL, B_SUBTOTAL, "Implied return vs. $492.85 current price"),
    ]
    for r, lbl, unit, fml, fmt, b, fl, bdr, note in xcheck_rows:
        set_label(ws_dcf, r, 1, lbl, bold=b, fill=fl)
        ws_dcf.cell(row=r, column=2, value=unit).alignment = ALIGN_C
        if fl: ws_dcf.cell(row=r, column=2).fill = fl
        put_formula(ws_dcf, r, 3, fml, fmt, bold=b, fill=fl, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(row=r, column=5, value=note).font = F_NOTE

    # Section 6: Live-Formula 5x5 Sensitivity Table #1 — WACC vs Terminal Growth (Rows 78..84)
    set_banner(ws_dcf, 78, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. TERMINAL GROWTH RATE (g)", max_col=8)
    ws_dcf.cell(row=79, column=1, value="WACC \\ Terminal g").font = F_HEADER
    ws_dcf.cell(row=79, column=1).fill = FILL_HEADER
    ws_dcf.cell(row=79, column=2, value="WACC").font = F_HEADER
    ws_dcf.cell(row=79, column=2).fill = FILL_HEADER
    ws_dcf.cell(row=79, column=2).alignment = ALIGN_C

    # Column g axis centered on E79 = C26 (step = 0.25% -> 2.50%, 2.75%, 3.00%, 3.25%, 3.50%)
    g_axis = ["=E79-0.005", "=E79-0.0025", "=C26", "=E79+0.0025", "=E79+0.005"]
    for idx, fml in enumerate(g_axis):
        c = 3 + idx
        put_formula(ws_dcf, 79, c, fml, FMT_PCT2, bold=True, fill=FILL_HEADER, border=B_HEADER)
        ws_dcf.cell(row=79, column=c).alignment = ALIGN_C

    # Row WACC axis centered on B82 = C21 (step = 0.50% -> -100bps, -50bps, Base, +50bps, +100bps)
    w_axis = ["=B82-0.01", "=B82-0.005", "=C21", "=B82+0.005", "=B82+0.01"]
    for ri, wf in enumerate(w_axis):
        r = 80 + ri
        ws_dcf.cell(row=r, column=1, value=f"WACC {['-100 bps','-50 bps','Base','+50 bps','+100 bps'][ri]}").font = F_NOTE
        put_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_HEADER, border=B_HEADER)
        ws_dcf.cell(row=r, column=2).alignment = ALIGN_C
        for ci in range(5):
            c = 3 + ci
            col_l = get_column_letter(c)
            is_center = (ri == 2 and ci == 2)
            # Full horizon-independent SUMPRODUCT DCF recalculation guarded by IF(WACC<=g,"NM",...)
            sens_fml = (
                f'=IF($B{r}<={col_l}$79,"NM",'
                f'(SUMPRODUCT($C$42:$G$42/((1+$B{r})^$C$44:$G$44))'
                f'+(($G$42*(1+{col_l}$79)/($B{r}-{col_l}$79))/((1+$B{r})^$G$44))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            put_formula(ws_dcf, r, c, sens_fml, FMT_PRICE, bold=is_center,
                        fill=FILL_TOTAL if is_center else FILL_WHITE,
                        border=B_TOTAL if is_center else B_CELL)

    # Section 7: Live-Formula 5x5 Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple (Rows 86..92)
    set_banner(ws_dcf, 86, "7. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/sh): WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
    ws_dcf.cell(row=87, column=1, value="WACC \\ Exit Multiple").font = F_HEADER
    ws_dcf.cell(row=87, column=1).fill = FILL_HEADER
    ws_dcf.cell(row=87, column=2, value="WACC").font = F_HEADER
    ws_dcf.cell(row=87, column=2).fill = FILL_HEADER
    ws_dcf.cell(row=87, column=2).alignment = ALIGN_C

    m_axis = ["=E87-3", "=E87-1.5", "=C27", "=E87+1.5", "=E87+3"]
    for idx, fml in enumerate(m_axis):
        c = 3 + idx
        put_formula(ws_dcf, 87, c, fml, FMT_MULT, bold=True, fill=FILL_HEADER, border=B_HEADER)
        ws_dcf.cell(row=87, column=c).alignment = ALIGN_C

    w_axis2 = ["=B90-0.01", "=B90-0.005", "=C21", "=B90+0.005", "=B90+0.01"]
    for ri, wf in enumerate(w_axis2):
        r = 88 + ri
        ws_dcf.cell(row=r, column=1, value=f"WACC {['-100 bps','-50 bps','Base','+50 bps','+100 bps'][ri]}").font = F_NOTE
        put_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_HEADER, border=B_HEADER)
        ws_dcf.cell(row=r, column=2).alignment = ALIGN_C
        for ci in range(5):
            c = 3 + ci
            col_l = get_column_letter(c)
            is_center = (ri == 2 and ci == 2)
            # Strict End-of-Year N=5.0 discounting for Exit Multiple TV: ^($G$44+0.5)
            sens2_fml = (
                f'=(SUMPRODUCT($C$42:$G$42/((1+$B{r})^$C$44:$G$44))'
                f'+(($G$39*{col_l}$87)/((1+$B{r})^($G$44+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            put_formula(ws_dcf, r, c, sens2_fml, FMT_PRICE, bold=is_center,
                        fill=FILL_TOTAL if is_center else FILL_WHITE,
                        border=B_TOTAL if is_center else B_CELL)

    autofit_columns(ws_dcf, {"A": 48, "B": 13, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Big Tech / Cloud / Software Peers + Stats)
    # =========================================================================
    set_title(
        ws_comps,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — COMPARABLE COMPANY ANALYSIS ($ BILLIONS, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Yahoo Finance as of 2026-11-27 Close | Mandatory Max / 75th / Median / 25th / Min Statistics",
        max_col=15,
    )
    set_banner(ws_comps, 4, "1. BIG TECH, HYPERSCALE CLOUD & ENTERPRISE SOFTWARE PEER GROUP", max_col=15)
    comps_headers = [
        "Company Name", "Ticker", "Share Price ($)", "Market Cap ($B)", "Net Debt ($B)", "Enterprise Value ($B)",
        "LTM Rev ($B)", "NTM Rev ($B)", "LTM EBITDA ($B)", "NTM EBITDA ($B)",
        "LTM Rev Growth", "EBITDA Margin", "EV / NTM Rev", "EV / NTM EBITDA", "NTM P/E",
    ]
    style_header_row(ws_comps, 5, comps_headers, start_col=1)

    # Verified peer dataset from Yahoo Finance (2026-11-27 close) — 7 pure USD US GAAP peers!
    # Calendarized NTM Rev & EBITDA (next 12 months from Nov 2026: CY27 for Dec FYE, FY27/28 blend for others)
    peers_data = [
        # (Name, Ticker, Price, MktCap_B, NetDebt_B, LTM_Rev, NTM_Rev, LTM_EBITDA, NTM_EBITDA, Rev_Gr, Fwd_EPS)
        ("Amazon.com, Inc.",     "AMZN",  254.12, 2747.8,  190.6, 797.5, 895.0, 183.7, 214.8, 0.121, 10.93),
        ("Alphabet Inc.",        "GOOGL", 274.96, 3380.4, -114.8, 471.1, 560.6, 185.5, 224.2, 0.247, 15.30),
        ("Apple Inc.",           "AAPL",  358.54, 5210.4,   37.8, 478.8, 526.7, 171.5, 192.2, 0.117, 10.57),
        ("Oracle Corporation",   "ORCL",  107.13,  334.0,  132.1,  71.8,  98.5,  34.4,  47.8, 0.296, 11.06),
        ("Salesforce, Inc.",     "CRM",   198.21,  163.1,   31.0,  43.9,  48.7,  12.9,  15.6, 0.108, 16.03),
        ("ServiceNow, Inc.",     "NOW",    92.80,   96.3,    3.8,  15.4,  18.6,   3.2,   4.8, 0.205,  4.81),
        ("Meta Platforms, Inc.", "META",  628.96, 1607.8,   32.4, 241.6, 290.0, 116.2, 142.1, 0.261, 35.56),
    ]
    # Note: Store Fwd EPS in hidden/helper col P (col 16) or compute NTM P/E directly via Price / Fwd EPS!
    # Let's add Col P as "NTM EPS ($)" visibly (16 columns total) so NTM P/E is a live formula `=IFERROR(C6/P6,"NM")`!
    ws_comps.cell(row=5, column=16, value="NTM EPS ($)").font = F_HEADER
    ws_comps.cell(row=5, column=16).fill = FILL_HEADER
    ws_comps.cell(row=5, column=16).border = B_HEADER
    ws_comps.cell(row=5, column=16).alignment = ALIGN_C

    for idx, (nm, tk, px, mc, nd, r_ltm, r_ntm, eb_ltm, eb_ntm, gr, feps) in enumerate(peers_data):
        r = 6 + idx
        set_label(ws_comps, r, 1, nm)
        ws_comps.cell(row=r, column=2, value=tk).alignment = ALIGN_C
        ws_comps.cell(row=r, column=2).font = F_FORMULA_BOLD
        cmt = "Source: Yahoo Finance closing market data as of 2026-11-27; NTM calendarized consensus [ASSUMPTION]."
        put_input(ws_comps, r, 3, px, FMT_PRICE, comment=cmt)
        put_input(ws_comps, r, 4, mc, FMT_USD_M1)
        put_input(ws_comps, r, 5, nd, FMT_USD_M1)
        put_formula(ws_comps, r, 6, f"=D{r}+E{r}", FMT_USD_M1)  # EV = Market Cap + Net Debt
        put_input(ws_comps, r, 7, r_ltm, FMT_USD_M1)
        put_input(ws_comps, r, 8, r_ntm, FMT_USD_M1)
        put_input(ws_comps, r, 9, eb_ltm, FMT_USD_M1)
        put_input(ws_comps, r, 10, eb_ntm, FMT_USD_M1)
        put_input(ws_comps, r, 11, gr, FMT_PCT1)
        put_formula(ws_comps, r, 12, f"=IFERROR(I{r}/G{r},\"NM\")", FMT_PCT1)
        put_formula(ws_comps, r, 13, f"=IFERROR(F{r}/H{r},\"NM\")", FMT_MULT)
        put_formula(ws_comps, r, 14, f"=IFERROR(F{r}/J{r},\"NM\")", FMT_MULT)
        put_input(ws_comps, r, 16, feps, FMT_PRICE, comment="Source: Yahoo Finance Forward EPS consensus as of 2026-11-27.")
        put_formula(ws_comps, r, 15, f"=IFERROR(C{r}/P{r},\"NM\")", FMT_MULT)

    # Row 14..18: Mandatory Peer Group Summary Statistics (Max, 75th, Median, 25th, Min)
    stats = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 16)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        bdr = B_TOTAL if is_med else B_CELL
        set_label(ws_comps, r, 1, lbl, bold=is_med, fill=fl)
        ws_comps.cell(row=r, column=2, value="Peer Stat").alignment = ALIGN_C
        ws_comps.cell(row=r, column=2).fill = fl
        for c in range(3, 17):
            cl = get_column_letter(c)
            rng = f"{cl}6:{cl}12"
            if fn == "PERCENTILE_75":
                fml = f"=PERCENTILE({rng},0.75)"
            elif fn == "PERCENTILE_25":
                fml = f"=PERCENTILE({rng},0.25)"
            else:
                fml = f"={fn}({rng})"
            fmt = FMT_PRICE if c in (3, 16) else (FMT_PCT1 if c in (11, 12) else (FMT_MULT if c in (13, 14, 15) else FMT_USD_M1))
            put_formula(ws_comps, r, c, fml, fmt, bold=is_med, fill=fl, border=bdr)

    # Row 20: Microsoft Corporation (Target — Live Linked from Model!)
    set_label(ws_comps, 20, 1, "Microsoft Corporation (Target — Live Model)", bold=True, fill=FILL_SUBTOTAL)
    ws_comps.cell(row=20, column=2, value="MSFT").alignment = ALIGN_C
    ws_comps.cell(row=20, column=2).font = F_FORMULA_BOLD
    ws_comps.cell(row=20, column=2).fill = FILL_SUBTOTAL
    put_formula(ws_comps, 20, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 4, "=DCF!C14/1000", FMT_USD_M1, bold=True, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 5, "=(DCF!C15-DCF!C18-DCF!C19)/1000", FMT_USD_M1, bold=True, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 6, "=D20+E20", FMT_USD_M1, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 7, "='Income Statement'!G6/1000", FMT_USD_M1, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 8, "='Income Statement'!H6/1000", FMT_USD_M1, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 9, "='Income Statement'!G17/1000", FMT_USD_M1, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 10, "='Income Statement'!H17/1000", FMT_USD_M1, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 11, "='Income Statement'!G7", FMT_PCT1, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 12, "=I20/G20", FMT_PCT1, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 13, "=IFERROR(F20/H20,\"NM\")", FMT_MULT, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 14, "=IFERROR(F20/J20,\"NM\")", FMT_MULT, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 16, "='Income Statement'!H28", FMT_PRICE, link=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    put_formula(ws_comps, 20, 15, "=IFERROR(C20/P20,\"NM\")", FMT_MULT, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # Section 2: Implied MSFT Valuation from Trading Multiples (Rows 23..29)
    set_banner(ws_comps, 23, "2. IMPLIED MICROSOFT SHARE PRICE FROM COMPARABLE MULTIPLES (FY2027E NTM BASIS)", max_col=15)
    style_header_row(ws_comps, 24, ["Valuation Metric", "MSFT Metric", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Basis & Premium/Discount Rationale"], start_col=1)

    # Row 25: EV / NTM EBITDA (Peer 25th ~14.7x, Median ~16.2x, 75th ~18.9x; MSFT commands justified quality premium given 59% EBITDA margin vs peer median 39%!)
    # Let's use Peer Median (16.2x) / Applied Quality-Adjusted Base (18.5x, ~75th percentile) / High (20.5x) — wait: let's tie Low=Peer Median (N16), Base=75th Pct (N15) or Midpoint, High=Peer 75th+2x — EVEN CLEANER:
    # Let's show BOTH pure Peer Quartiles (25th / Median / 75th) for NTM EV/EBITDA AND NTM P/E, AND Applied Quality-Adjusted Multiples (25th/Median/75th or justified premium for MSFT's 59.3% EBITDA margin vs 39.4% peer median & 47.1% EBIT margin vs 33.0% peer median)!
    # Wait: let's check what Peer 25th/Median/75th NTM EV/EBITDA and NTM P/E actually evaluate to!
    # AMZN: EV 2938/214.8 = 13.7x | GOOGL: 3266/224.2 = 14.6x | AAPL: 5248/192.2 = 27.3x | ORCL: 466/47.8 = 9.7x | CRM: 194/15.6 = 12.4x | NOW: 100/4.8 = 20.9x | META: 1640/142.1 = 11.5x
    # Sorted EV/NTM EBITDA: 9.7x, 11.5x, 12.4x, 13.7x, 14.6x, 20.9x, 27.3x -> Median = 13.7x, 75th = 17.7x!
    # Look at MSFT's FY27E EBITDA = ~$246B -> at 13.7x EV = $3,370B ($449/sh); at 17.7x EV = $4,354B ($580/sh); at 18.5x EV = $4,551B ($606/sh)!
    # Sorted NTM P/E: ORCL 9.7x, CRM 12.4x, META 17.7x, GOOGL 18.0x, NOW 19.3x, AMZN 23.3x, AAPL 33.9x -> 25th = 15.0x, Median = 18.0x, 75th = 21.3x!
    # Look at MSFT's FY27E GAAP EPS = ~$20.40 (and FY28E ~$24.30 -> NTM calendarized ~$21.50)! At 21.3x (75th) × $21.50 = $458/sh; at 25.0x (MSFT 5Y historical avg / quality premium between AMZN 23.3x & AAPL 33.9x) × $21.50 = $538/sh!
    # THAT'S AWESOME AND SUPER REALISTIC!! Let's link Low/Base/High transparently:
    #   Row 25 (EV / FY2027E EBITDA): Low = Median (=N16), Base = 75th Percentile (=N15, justified by MSFT's #1 59.3% EBITDA margin vs 39.4% peer median & 47.1% EBIT margin!), High = 75th + 2.5x (=N15+2.5)
    #   Row 26 (FY2027E P/E): Low = Median (=O16), Base = 75th Percentile + 3.0x quality premium (=O15+3.0, between AMZN 23.3x & AAPL 33.9x given MSFT AAA rating & 47% EBIT margin), High = AAPL/Premium (=O15+6.0)
    #   Row 27 (EV / FY2027E Revenue): Low = 25th (=M17), Base = 75th (=M15) + premium... better: show EV/NTM Revenue pure quartiles (25th/Median/75th) as memo cross-check, and weight EV/FY27E EBITDA & FY27E P/E cleanly!

    set_label(ws_comps, 25, 1, "EV / FY2027E EBITDA (Quality-Adjusted)", bold=True)
    put_formula(ws_comps, 25, 2, "='Income Statement'!H17", FMT_USD_M, link=True)
    put_formula(ws_comps, 25, 3, "=N16", FMT_MULT)           # Peer Median (~13.7x)
    put_formula(ws_comps, 25, 4, "=N15", FMT_MULT)           # Peer 75th Pct (~17.7x — justified by #1 59% EBITDA margin)
    put_formula(ws_comps, 25, 5, "=N15+2.5", FMT_MULT)       # High (~20.2x — premium AI platform multiple)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        mc_l = get_column_letter(col_m)
        put_formula(ws_comps, 25, col_p, f"=($B25*{mc_l}25+SUM(DCF!$C$57:$C$61))/DCF!$C$13", FMT_PRICE, bold=(col_p == 7), link=True)
    ws_comps.merge_cells("I25:O25")
    ws_comps.cell(row=25, column=9, value="Base anchored at Peer 75th Pct (~17.7x) reflecting MSFT's industry-leading 59% EBITDA / 47% EBIT margins vs. 39%/33% peer medians.").font = F_NOTE

    set_label(ws_comps, 26, 1, "FY2027E–FY2028E Blended NTM P/E", bold=True)
    # NTM EPS (Dec 2026 - Nov 2027 = 7/12 of FY27E + 5/12 of FY28E!)
    put_formula(ws_comps, 26, 2, "='Income Statement'!H28*(7/12)+'Income Statement'!I28*(5/12)", FMT_PRICE, link=True)
    put_formula(ws_comps, 26, 3, "=O15", FMT_MULT)           # Peer 75th Pct (~21.3x)
    put_formula(ws_comps, 26, 4, "=O15+3.5", FMT_MULT)       # Quality-adjusted (~24.8x; between AMZN 23.3x & AAPL 33.9x)
    put_formula(ws_comps, 26, 5, "=O15+7.0", FMT_MULT)       # Bull multiple (~28.3x)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        mc_l = get_column_letter(col_m)
        put_formula(ws_comps, 26, col_p, f"=$B26*{mc_l}26", FMT_PRICE, bold=(col_p == 7))
    ws_comps.merge_cells("I26:O26")
    ws_comps.cell(row=26, column=9, value="Calendarized NTM GAAP EPS (7/12 FY27E + 5/12 FY28E). Base 24.8x sits between AMZN (23.3x) & AAPL (33.9x).").font = F_NOTE

    set_label(ws_comps, 27, 1, "Blended Trading Comps Valuation (50% EV/EBITDA + 50% P/E)", bold=True, fill=FILL_TOTAL)
    ws_comps.cell(row=27, column=2, value="Blended").alignment = ALIGN_C
    ws_comps.cell(row=27, column=2).fill = FILL_TOTAL
    for c in (3, 4, 5):
        ws_comps.cell(row=27, column=c, value="—").alignment = ALIGN_C
        ws_comps.cell(row=27, column=c).fill = FILL_TOTAL
    for c in (6, 7, 8):
        cl = get_column_letter(c)
        put_formula(ws_comps, 27, c, f"=AVERAGE({cl}25:{cl}26)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_comps.merge_cells("I27:O27")
    ws_comps.cell(row=27, column=9, value="Feeds Valuation Summary tab & Valuation Football Field").font = F_NOTE

    autofit_columns(ws_comps, {
        "A": 30, "B": 11, "C": 13, "D": 13, "E": 12, "F": 14, "G": 12, "H": 12,
        "I": 13, "J": 13, "K": 12, "L": 12, "M": 12, "N": 13, "O": 11, "P": 12,
    })

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Weighting, Football Field, Rating)
    # =========================================================================
    set_title(
        ws_val,
        "MICROSOFT CORPORATION (NASDAQ: MSFT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        max_col=8,
    )
    set_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS", max_col=8)
    style_header_row(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Target Weight", "Weighted Base", "Implied Return", "Basis / Notes"], start_col=1)

    # Row 6: DCF Perpetuity Growth (Low = +50bps WACC / -25bps g [DCF!D83], Base = DCF!C64, High = -50bps WACC / +25bps g [DCF!F81])
    # Row 7: DCF Exit EV/EBITDA Multiple (Low = DCF!D91, Base = DCF!C75, High = DCF!F89)
    # Row 8: Trading Comps — EV / FY2027E EBITDA (Comps!F25:H25)
    # Row 9: Trading Comps — NTM P/E (Comps!F26:H26)
    # Row 10: 52-Week Trading Range (Reference Only — 0% Weight)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (WACC 9.51%, g 3.00%)", "=DCF!D83",  "=DCF!C64",  "=DCF!F81",  0.40, "Primary intrinsic value; ±50bps WACC / ±25bps g range"),
        (7,  "DCF — Exit EV/EBITDA Multiple (14.0x FY31E)",   "=DCF!D91",  "=DCF!C75",  "=DCF!F89",  0.20, "Cross-check intrinsic value; strict End-Year-5 discounting"),
        (8,  "Trading Comps — EV / FY2027E EBITDA",           "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.20, "Peer Median (13.7x) / 75th Pct (17.7x) / 20.2x"),
        (9,  "Trading Comps — Calendarized NTM P/E",          "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.20, "Peer 75th Pct (21.3x) / Quality-Adj (24.8x) / 28.3x"),
        (10, "52-Week Trading Range (Reference Only)",        347.87,      "=DCF!C8",   558.07,      0.00, "NASDAQ 52-week low/high as of 2026-11-27 (0% weight)"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_methods:
        set_label(ws_val, r, 1, lbl, bold=(wt > 0))
        for col_i, val in [(2, lo), (3, ba), (4, hi)]:
            if isinstance(val, str) and val.startswith("="):
                put_formula(ws_val, r, col_i, val, FMT_PRICE, link=True)
            else:
                put_input(ws_val, r, col_i, val, FMT_PRICE, comment="Source: Yahoo Finance 52-week range as of 2026-11-27.")
        put_input(ws_val, r, 5, wt, FMT_PCT1, comment="[ASSUMPTION] 60% DCF (40% Perpetuity / 20% Exit Multiple) + 40% Trading Comps (20% EV/EBITDA / 20% NTM P/E).")
        put_formula(ws_val, r, 6, f"=C{r}*E{r}", FMT_PRICE)
        put_formula(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", FMT_PCT1, link=True)
        ws_val.cell(row=r, column=8, value=note).font = F_NOTE

    # Row 11: Blended 12-Month Target Price
    set_label(ws_val, 11, 1, "Blended 12-Month Target Price (Weighted)", bold=True, fill=FILL_TOTAL)
    put_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 11, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 11, 6, "=SUM(F6:F10)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 11, 7, "=C11/DCF!$C$8-1", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL, link=True)
    ws_val.cell(row=11, column=8, value="100% Weight Check; Unrounded Blended Target").font = F_NOTE

    # Row 12: Rounded Target Price & Standardized Rating
    set_label(ws_val, 12, 1, "Published 12-Month Price Target (Rounded to $5)", bold=True, fill=FILL_SUBTOTAL)
    put_formula(ws_val, 12, 3, "=MROUND(C11,5)", FMT_PRICE, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    set_label(ws_val, 12, 4, "Standardized Rating:", bold=True, fill=FILL_SUBTOTAL)
    put_formula(ws_val, 12, 5, '=IF(G12>=0.15,"Buy",IF(G12<=-0.10,"Sell","Hold"))', "@", bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    ws_val.cell(row=12, column=5).alignment = ALIGN_C
    put_formula(ws_val, 12, 7, "=C12/DCF!$C$8-1", FMT_PCT1, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL, link=True)
    ws_val.cell(row=12, column=8, value="Buy >= +15.0% | Hold -10% to +15% | Sell <= -10%").font = F_NOTE

    # Section 2: Scenario Probability-Weighted Expected Value Cross-Check (Rows 14..20)
    set_banner(ws_val, 14, "2. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK", max_col=8)
    style_header_row(ws_val, 15, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBITDA Mgn", "Implied DCF Price", "Weighted Contrib.", "vs. Current Price", "Scenario Rationale"], start_col=1)

    scen_prob = [
        (16, "Bear Case (Case = 1)", 0.20, "=Scenarios!D74", "=Scenarios!D76", "=Scenarios!D81", "AI digestion, higher GPU depreciation, OpenAI leakage"),
        (17, "Base Case (Case = 2)", 0.60, "=Scenarios!E74", "=Scenarios!E76", "=Scenarios!E81", "Durable Azure AI + Copilot/Credit monetization, CapEx normalizes"),
        (18, "Bull Case (Case = 3)", 0.20, "=Scenarios!F74", "=Scenarios!F76", "=Scenarios!F81", "Agentic AI supercycle, rapid E7 attach & Maia silicon margin lift"),
    ]
    for r, lbl, prob, f_cagr, f_ebm, f_px, note in scen_prob:
        set_label(ws_val, r, 1, lbl, bold=(r == 17))
        put_input(ws_val, r, 2, prob, FMT_PCT1, comment="[ASSUMPTION] Scenario probability weight (20% Bear / 60% Base / 20% Bull).")
        put_formula(ws_val, r, 3, f_cagr, FMT_PCT1, link=True)
        put_formula(ws_val, r, 4, f_ebm, FMT_PCT1, link=True)
        put_formula(ws_val, r, 5, f_px, FMT_PRICE, bold=(r == 17), link=True)
        put_formula(ws_val, r, 6, f"=B{r}*E{r}", FMT_PRICE)
        put_formula(ws_val, r, 7, f"=E{r}/DCF!$C$8-1", FMT_PCT1, link=True)
        ws_val.cell(row=r, column=8, value=note).font = F_NOTE

    set_label(ws_val, 19, 1, "Probability-Weighted Expected DCF Value", bold=True, fill=FILL_TOTAL)
    put_formula(ws_val, 19, 2, "=SUM(B16:B18)", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 19, 3, "=SUMPRODUCT(B16:B18,C16:C18)", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 19, 4, "=SUMPRODUCT(B16:B18,D16:D18)", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 19, 5, "=SUM(F16:F18)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 19, 6, "=SUM(F16:F18)", FMT_PRICE, bold=True, fill=FILL_TOTAL, border=B_TOTAL)
    put_formula(ws_val, 19, 7, "=E19/DCF!$C$8-1", FMT_PCT1, bold=True, fill=FILL_TOTAL, border=B_TOTAL, link=True)
    ws_val.cell(row=19, column=8, value="Exact SUMPRODUCT(Probability, Scenario DCF Price)").font = F_NOTE

    # Section 3: Key Market & Multiples Snapshot (Rows 21..26)
    set_banner(ws_val, 21, "3. CURRENT MARKET SNAPSHOT & IMPLIED TARGET MULTIPLES (AS OF 2026-11-27 CLOSE)", max_col=8)
    style_header_row(ws_val, 22, ["Metric", "Current ($492.85)", "At Target Price", "Notes", "", "", "", ""], start_col=1)
    snap_rows = [
        (23, "Share Price (USD; EUR Parity @ 1.0972)", "=DCF!C8", "=C12", FMT_PRICE, "IBIS MSF EUR 449.40 parity ($492.85 / 1.0972 = EUR 449.19)"),
        (24, "Implied Equity Value ($B)", "=DCF!C14/1000", "=C12*DCF!C13/1000", FMT_USD_M1, "Based on 7,504.2M fully diluted TSM shares"),
        (25, "Implied Enterprise Value ($B)", "=(DCF!C14+DCF!C15-DCF!C18-DCF!C19)/1000", "=(C12*DCF!C13+DCF!C15-DCF!C18-DCF!C19)/1000", FMT_USD_M1, "Includes $71.0B finance leases; deducts $64.5B cash & $37.8B equity inv"),
        (26, "EV / FY2027E EBITDA", "=B25/('Income Statement'!H17/1000)", "=C25/('Income Statement'!H17/1000)", FMT_MULT, "FY2027E GAAP EBITDA (SBC expensed)"),
        (27, "P / Calendarized NTM GAAP EPS", "=B23/'Comparable Companies'!B26", "=C23/'Comparable Companies'!B26", FMT_MULT, "7/12 FY27E + 5/12 FY28E GAAP Diluted EPS"),
    ]
    for r, lbl, f_cur, f_tgt, fmt, note in snap_rows:
        set_label(ws_val, r, 1, lbl, bold=(r == 23))
        put_formula(ws_val, r, 2, f_cur, fmt, link=True)
        put_formula(ws_val, r, 3, f_tgt, fmt, bold=(r == 23), link=True)
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        ws_val.cell(row=r, column=4, value=note).font = F_NOTE

    autofit_columns(ws_val, {"A": 44, "B": 15, "C": 15, "D": 15, "E": 15, "F": 15, "G": 14, "H": 44})

    # =========================================================================
    # WORKBOOK-LEVEL DEFINED NAMES (Canonical for validate_dcf.py!)
    # =========================================================================
    defined = {
        "Case":                "Scenarios!$C$4",
        "DCF_WACC":            "WACC!$C$30",
        "TerminalGrowth":      "DCF!$C$51",
        "TerminalGrowth_Bear": "Scenarios!$C$20",
        "TerminalGrowth_Base": "Scenarios!$C$36",
        "TerminalGrowth_Bull": "Scenarios!$C$52",
        "PV_TerminalValue":    "DCF!$C$55",
        "EnterpriseValue":     "DCF!$C$56",
    }
    for name, ref in defined.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def run_all_cases_and_build_final(final_path: Path):
    """
    Two-pass build so the Bear/Base/Bull comparison columns on Scenarios & Valuation Summary
    contain exact LibreOffice-verified values for all 3 cases, while the active workbook sits on Base Case (Case=2)!
    """
    import subprocess, tempfile
    snapshots = {}
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        for case_num, cname in [(1, "bear"), (2, "base"), (3, "bull")]:
            p = tmp / f"msft_{cname}.xlsx"
            build_workbook(p, active_case=case_num)
            res = subprocess.run(
                ["python3", "scripts/recalc_xlsx.py", str(p), "60", "--in-place"],
                capture_output=True, text=True, check=True,
            )
            wb = openpyxl.load_workbook(p, data_only=True)
            ws_is = wb["Income Statement"]
            ws_cf = wb["Cash Flow Statement"]
            ws_dcf = wb["DCF"]
            rev26 = float(ws_is["F6"].value)
            rev31 = float(ws_is["L6"].value)
            ebitda31 = float(ws_is["L17"].value)
            ebitda_m31 = float(ws_is["L18"].value)
            ni31 = float(ws_is["L25"].value)
            eps31 = float(ws_is["L28"].value)
            fcf31 = float(ws_cf["L31"].value)
            cum_fcf = sum(float(ws_cf[f"{col}31"].value) for col in ["H", "I", "J", "K", "L"])
            dcf_px = float(ws_dcf["C64"].value)
            dcf_exit_px = float(ws_dcf["C75"].value)
            snapshots[cname] = {
                "rev31": round(rev31, 1),
                "cagr": (rev31 / rev26) ** (1 / 5) - 1,
                "ebitda31": round(ebitda31, 1),
                "ebitda_m31": ebitda_m31,
                "ni31": round(ni31, 1),
                "eps31": round(eps31, 2),
                "fcf31": round(fcf31, 1),
                "cum_fcf": round(cum_fcf, 1),
                "dcf_px": round(dcf_px, 2),
                "dcf_exit_px": round(dcf_exit_px, 2),
            }
            print(f"[{cname.upper()}] FY31E Rev=${rev31:,.0f}M (CAGR {snapshots[cname]['cagr']*100:.1f}%), EBITDA=${ebitda31:,.0f}M ({ebitda_m31*100:.1f}%), EPS=${eps31:.2f}, DCF Perp=${dcf_px:.2f}, DCF Exit=${dcf_exit_px:.2f}")

    # Build final canonical workbook with Base Case (Case = 2) active + exact verified snapshots
    build_workbook(final_path, active_case=2, scenario_snapshots=snapshots)
    print(f"Saved canonical workbook: {final_path}")


if __name__ == "__main__":
    out = Path("research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx")
    run_all_cases_and_build_final(out)

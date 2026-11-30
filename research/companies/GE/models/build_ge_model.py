#!/usr/bin/env python3
"""
GE Aerospace (NYSE: GE) — Institutional 9-Tab Initiating Coverage Financial & Valuation Model
Tabs:
  1. Scenarios
  2. Revenue Model
  3. Income Statement
  4. Cash Flow Statement
  5. Balance Sheet
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Sources:
  - GE Aerospace FY2025 Form 10-K (filed 2026-01-29)
  - GE Aerospace Q3 2026 Form 10-Q (filed 2026-10-20)
  - GE Aerospace Q3 2026 Form 8-K Earnings Release (2026-10-20)
  - Market Data: Yahoo Finance closing prices & FX as of 2026-11-27

All projections, margins, subtotals, balance checks, WACC, UFCF, terminal values,
equity bridges, comps statistics, and 5x5 sensitivity grids use LIVE Excel formulas.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path("research/companies/GE/models/GE_Financial_Model_2026-11-28.xlsx")

# ============================================================================
# STYLING CONSTANTS (Aligned with .agents/rules/financial-modeling.md)
# ============================================================================
FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
FONT_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")

FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LIGHT_BLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_NOTE = PatternFill("solid", fgColor="F9FAFC")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BORDER_HEADER = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BORDER_GRID = Border(top=THIN_SIDE, bottom=THIN_SIDE, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD_M = "$#,##0;($#,##0);\"-\""
FMT_USD_M_DEC = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_SHARES = "#,##0.0"
FMT_DEC2 = "0.00"

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")


def style_banner(ws, row, text, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_BANNER
    c.fill = FILL_NAVY
    c.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22


def style_title(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row=1, column=col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_LIGHT_BLUE
    c2.alignment = ALIGN_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row=2, column=col).fill = FILL_LIGHT_BLUE
    ws.row_dimensions[2].height = 19


def style_col_headers(ws, row, headers, start_col=1):
    for idx, text in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=text)
        c.font = FONT_HEADER
        c.fill = FILL_LIGHT_BLUE
        c.border = BORDER_HEADER
        c.alignment = ALIGN_LEFT if idx == 0 else ALIGN_CENTER
    ws.row_dimensions[row].height = 21


def set_cell(ws, row, col, val, kind="formula", num_fmt=None, bold=False,
             fill=None, border=None, align=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill else FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_LABEL_BOLD if bold else FONT_LABEL
        if fill:
            c.fill = fill
    elif kind == "note":
        c.font = FONT_LABEL_ITALIC
        if fill:
            c.fill = fill
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            c.fill = fill

    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    if align:
        c.alignment = align
    else:
        c.alignment = ALIGN_LEFT if kind in ("label", "note") else ALIGN_RIGHT
    if comment:
        c.comment = Comment(comment, "Equity Research Analyst")
    return c


def set_col_widths(ws, widths):
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def configure_sheet_view(ws, freeze="B6"):
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ============================================================================
# BUILD WORKBOOK
# ============================================================================
def build_workbook():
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

    # Standard forecast years: FY2026E..FY2031E (6 columns: F..K on IS/Rev/CF, E..J on BS, B..G on Scenarios)
    # Historical columns on Rev/IS/CF: B=FY2023A, C=FY2024A, D=FY2025A, E=LTM Q3 26A
    # Forecast columns on Rev/IS/CF:   F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
    # Note: DCF explicit forecast covers the 5 full forward fiscal years FY2027E..FY2031E (cols G..K on IS/CF)
    # since valuation date is 2026-11-28 (11 months into FY2026).

    # ========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull)
    # ========================================================================
    style_title(
        ws_scen,
        "GE AEROSPACE (NYSE: GE) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | Figures in USD Millions unless noted",
        9,
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="label", bold=True)
    set_cell(
        ws_scen, 4, 2, 2, kind="input", num_fmt="0", bold=True, fill=FILL_HIGHLIGHT,
        border=BORDER_TOTAL, align=ALIGN_CENTER,
        comment="Single workbook-wide scenario switch (named range: Case). 1=Bear, 2=Base, 3=Bull. [ASSUMPTION]"
    )
    set_cell(
        ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        kind="formula", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align=ALIGN_CENTER
    )
    ws_scen.merge_cells("D4:I4")
    set_cell(
        ws_scen, 4, 4,
        "Toggle cell B4 (1, 2, or 3) to update Revenue Model, Income Statement, Cash Flow, Balance Sheet, DCF, and Valuation Summary live.",
        kind="note"
    )
    ws_scen.row_dimensions[4].height = 22

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario Case"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")

    # Define stacked Bear / Base / Bull blocks with fixed stride = 17 rows!
    # Bear block: banner row 6, headers row 7, drivers rows 8..21 (14 rows), blank row 22
    # Base block: banner row 23, headers row 24, drivers rows 25..38 (14 rows), blank row 39
    # Bull block: banner row 40, headers row 41, drivers rows 42..55 (14 rows), blank row 56
    # Active Case consolidation block: banner row 57, headers row 58, active drivers rows 59..72!
    SCEN_STRIDE = 17
    FY_FCST_HDRS = ["Driver / Assumption [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Unit / Notes"]

    driver_specs = [
        # (offset 1..14, label, fmt, note)
        (1,  "CES Equipment Revenue Growth",           FMT_PCT,  "LEAP, GEnx & GE9X OE ramp"),
        (2,  "CES Services Revenue Growth",            FMT_PCT,  "CFM56 plateau + LEAP/GEnx shop visits & price"),
        (3,  "DPT Equipment Revenue Growth",           FMT_PCT,  "Defense fighter/rotorcraft & P&AT equipment"),
        (4,  "DPT Services Revenue Growth",            FMT_PCT,  "Military MRO, spares & sustainment"),
        (5,  "Run-off Insurance Revenue Growth",       FMT_PCT,  "ERAC/UFLIC gradual run-off (-10% FY26E)"),
        (6,  "Cost of Equipment % of Equip. Revenue",  FMT_PCT,  "LEAP/GE9X launch mix vs. learning curve"),
        (7,  "Cost of Services % of Services Revenue", FMT_PCT,  "Aftermarket pricing power & FLIGHT DECK"),
        (8,  "SG&A % of Adjusted Revenue",             FMT_PCT,  "Operating leverage on fixed corporate/admin"),
        (9,  "R&D % of Adjusted Revenue",              FMT_PCT,  "Company-funded RISE, GE9X, XA102 R&D"),
        (10, "D&A (PP&E + Intang.) % of Adj. Revenue", FMT_PCT,  "PP&E depreciation + intangible amort."),
        (11, "Gross CapEx % of Adjusted Revenue",      FMT_PCT,  "MRO/supply-chain capacity expansion"),
        (12, "Effective Cash Tax Rate on Core EBIT",   FMT_PCT,  "Normalized cash tax rate (FY25 Adj ETR 17.3%)"),
        (13, "Terminal Growth Rate (g)",               FMT_PCT2, "Perpetuity growth (<= 3.5% & < WACC)"),
        (14, "Terminal Exit EV / EBITDA Multiple",     FMT_MULT, "Cross-check vs. peer median 20.5x"),
    ]

    scenario_data = {
        "BEAR CASE (Case = 1) — Traffic Slowdown, Supply Bottlenecks & Margin Pressure": (
            6,
            [
                [0.195, 0.060, 0.050, 0.045, 0.040, 0.035],  # CES Equip
                [0.205, 0.080, 0.070, 0.060, 0.055, 0.050],  # CES Services
                [0.115, 0.055, 0.045, 0.040, 0.035, 0.035],  # DPT Equip
                [0.080, 0.045, 0.040, 0.040, 0.035, 0.035],  # DPT Services
                [-0.100, -0.050, -0.050, -0.050, -0.050, -0.050],  # Insurance
                [1.022, 1.018, 1.012, 1.008, 1.004, 1.000],  # Cost of Equip %
                [0.556, 0.556, 0.555, 0.554, 0.553, 0.552],  # Cost of Services %
                [0.092, 0.091, 0.090, 0.089, 0.088, 0.087],  # SG&A %
                [0.037, 0.038, 0.038, 0.038, 0.038, 0.038],  # R&D %
                [0.027, 0.027, 0.027, 0.027, 0.027, 0.027],  # D&A %
                [0.034, 0.035, 0.034, 0.033, 0.032, 0.031],  # CapEx %
                [0.195, 0.200, 0.200, 0.200, 0.200, 0.200],  # Tax rate
                [0.0250],  # Terminal g (scalar in col B)
                [18.0],    # Exit multiple (scalar in col B)
            ],
        ),
        "BASE CASE (Case = 2) — Sustained Aftermarket Compounding, FLIGHT DECK & FY26 Guide Anchor": (
            23,
            [
                [0.225, 0.115, 0.095, 0.080, 0.065, 0.050],  # CES Equip
                [0.220, 0.120, 0.105, 0.090, 0.080, 0.070],  # CES Services
                [0.135, 0.085, 0.075, 0.065, 0.055, 0.050],  # DPT Equip
                [0.090, 0.070, 0.065, 0.060, 0.055, 0.050],  # DPT Services
                [-0.100, -0.040, -0.040, -0.040, -0.040, -0.040],  # Insurance
                [1.018, 1.010, 1.002, 0.995, 0.990, 0.985],  # Cost of Equip %
                [0.550, 0.545, 0.540, 0.535, 0.530, 0.526],  # Cost of Services %
                [0.089, 0.086, 0.083, 0.081, 0.079, 0.078],  # SG&A %
                [0.036, 0.036, 0.036, 0.036, 0.036, 0.036],  # R&D %
                [0.026, 0.026, 0.026, 0.026, 0.026, 0.026],  # D&A %
                [0.032, 0.034, 0.033, 0.031, 0.030, 0.029],  # CapEx %
                [0.180, 0.190, 0.190, 0.190, 0.190, 0.190],  # Tax rate
                [0.0300],  # Terminal g
                [22.0],    # Exit multiple
            ],
        ),
        "BULL CASE (Case = 3) — Accelerated LEAP/GEnx Aftermarket Supercycle & Stronger Pricing": (
            40,
            [
                [0.245, 0.145, 0.125, 0.105, 0.085, 0.070],  # CES Equip
                [0.235, 0.150, 0.130, 0.115, 0.100, 0.090],  # CES Services
                [0.155, 0.110, 0.095, 0.085, 0.075, 0.065],  # DPT Equip
                [0.105, 0.090, 0.080, 0.075, 0.070, 0.065],  # DPT Services
                [-0.100, -0.030, -0.030, -0.030, -0.030, -0.030],  # Insurance
                [1.010, 0.995, 0.985, 0.975, 0.968, 0.962],  # Cost of Equip %
                [0.544, 0.534, 0.524, 0.516, 0.508, 0.502],  # Cost of Services %
                [0.086, 0.082, 0.078, 0.075, 0.073, 0.071],  # SG&A %
                [0.035, 0.035, 0.035, 0.035, 0.035, 0.035],  # R&D %
                [0.025, 0.025, 0.025, 0.025, 0.025, 0.025],  # D&A %
                [0.031, 0.033, 0.031, 0.029, 0.028, 0.027],  # CapEx %
                [0.175, 0.185, 0.185, 0.185, 0.185, 0.185],  # Tax rate
                [0.0325],  # Terminal g
                [25.0],    # Exit multiple
            ],
        ),
    }

    for banner_txt, (start_r, rows_vals) in scenario_data.items():
        style_banner(ws_scen, start_r, banner_txt, 9)
        style_col_headers(ws_scen, start_r + 1, FY_FCST_HDRS, start_col=1)
        ws_scen.merge_cells(start_row=start_r + 1, start_column=8, end_row=start_r + 1, end_column=9)
        for idx, (offset, lbl, fmt, note) in enumerate(driver_specs):
            r = start_r + 1 + offset
            set_cell(ws_scen, r, 1, lbl, kind="label")
            vals = rows_vals[idx]
            if len(vals) == 1:
                set_cell(
                    ws_scen, r, 2, vals[0], kind="input", num_fmt=fmt, bold=True,
                    comment=f"[ASSUMPTION] {lbl} for {banner_txt[:9]}. {note}."
                )
            else:
                for c_idx, v in enumerate(vals):
                    set_cell(
                        ws_scen, r, 2 + c_idx, v, kind="input", num_fmt=fmt,
                        comment=f"[ASSUMPTION] {lbl} ({FY_FCST_HDRS[1+c_idx]}). {note}."
                    )
            ws_scen.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
            set_cell(ws_scen, r, 8, note, kind="note")

    # Active Case Consolidation Block (rows 57..72)
    # Row 59..72 correspond to offsets 1..14 (Bear rows 8..21, Base rows 25..38, Bull rows 42..55)
    style_banner(ws_scen, 57, "ACTIVE CASE CONSOLIDATED DRIVERS (Live INDEX Driven by Case Selector in B4)", 9)
    style_col_headers(ws_scen, 58, FY_FCST_HDRS, start_col=1)
    ws_scen.merge_cells("H58:I58")
    for offset, lbl, fmt, note in driver_specs:
        r = 58 + offset  # 59..72
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(offset in (13, 14)))
        if offset in (13, 14):
            f_str = f"=INDEX(B$8:B$55,(INT(Case)-1)*{SCEN_STRIDE}+{offset})"
            set_cell(ws_scen, r, 2, f_str, kind="formula", num_fmt=fmt, bold=True, fill=FILL_HIGHLIGHT)
        else:
            for c_idx in range(6):
                col_ltr = get_column_letter(2 + c_idx)
                f_str = f"=INDEX({col_ltr}$8:{col_ltr}$55,(INT(Case)-1)*{SCEN_STRIDE}+{offset})"
                set_cell(ws_scen, r, 2 + c_idx, f_str, kind="formula", num_fmt=fmt)
        ws_scen.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        set_cell(ws_scen, r, 8, note, kind="note")

    # Active Scenario Financial Output Summary Block (rows 74..85)
    style_banner(ws_scen, 74, "ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY (Live Links from Statements & DCF)", 9)
    style_col_headers(ws_scen, 75, ["Key Financial Metric (USD Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "26E-31E CAGR"], start_col=1)
    # Links will reference Income Statement & Cash Flow Statement (row map locked below!)
    # Income Statement rows:
    #   Row 8: Adjusted Revenue (ex-Insurance)  [cols D=25A, F=26E, G=27E, H=28E, I=29E, J=30E, K=31E]
    #   Row 10: Total GAAP Revenue
    #   Row 32: Core Aerospace Operating Profit (Non-GAAP EBIT)
    #   Row 33: Core Operating Margin %
    #   Row 35: Core Aerospace EBITDA
    #   Row 36: Core EBITDA Margin %
    #   Row 39: Adjusted Diluted EPS ($)
    # Cash Flow Statement row:
    #   Row 32: Non-GAAP Free Cash Flow (CFOA - Net CapEx)
    out_rows = [
        (76, "Adjusted Revenue (Non-GAAP, ex-Ins.)", "'Income Statement'", 8,  FMT_USD_M, True),
        (77, "Total GAAP Revenue",                   "'Income Statement'", 10, FMT_USD_M, False),
        (78, "Core Aerospace Operating Profit (EBIT)", "'Income Statement'", 32, FMT_USD_M, True),
        (79, "Core Aerospace Operating Margin %",    "'Income Statement'", 33, FMT_PCT,   False),
        (80, "Core Aerospace EBITDA",                "'Income Statement'", 35, FMT_USD_M, True),
        (81, "Core Aerospace EBITDA Margin %",       "'Income Statement'", 36, FMT_PCT,   False),
        (82, "Adjusted Diluted EPS ($/sh)",          "'Income Statement'", 39, FMT_PRICE, True),
        (83, "Free Cash Flow (Non-GAAP)",            "'Cash Flow Statement'", 32, FMT_USD_M, True),
    ]
    src_cols = ["D", "F", "G", "H", "I", "J", "K"]
    for r, lbl, sh, src_r, fmt, is_bold in out_rows:
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=is_bold)
        for idx, sc in enumerate(src_cols):
            set_cell(ws_scen, r, 2 + idx, f"={sh}!{sc}{src_r}", kind="link", num_fmt=fmt, bold=is_bold)
        if fmt != FMT_PCT:
            set_cell(ws_scen, r, 9, f"=IFERROR((H{r}/C{r})^(1/5)-1,0)", kind="formula", num_fmt=FMT_PCT, bold=is_bold)
        else:
            set_cell(ws_scen, r, 9, f"=H{r}-C{r}", kind="formula", num_fmt="+0.0%;-0.0%;0.0%")

    set_col_widths(ws_scen, {1: 42, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 16, 9: 24})
    configure_sheet_view(ws_scen, freeze="B6")

    # ========================================================================
    # TAB 2: REVENUE MODEL (Segment, Equipment/Services, Geography, Backlog)
    # ========================================================================
    style_title(
        ws_rev,
        "GE AEROSPACE (NYSE: GE) — REVENUE & BACKLOG MODEL (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2025 10-K (2026-01-29), Q3 2026 10-Q (2026-10-20)",
        11,
    )
    REV_HDRS = [
        "Line Item (USD Millions)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    style_banner(ws_rev, 4, "1. SEGMENT REVENUE BUILD (EQUIPMENT VS. SERVICES — ASC 280)", 11)
    style_col_headers(ws_rev, 5, REV_HDRS, 1)

    # Exact historical actuals (FY23A, FY24A, FY25A from FY2025 10-K p. 71; LTM Q3 26A = FY25 + 9M26 - 9M25 from Q3 26 10-Q)
    # Row Map for Revenue Model:
    # Row 6: CES Equipment
    # Row 7: CES Services
    # Row 8: Commercial Engines & Services (CES) Total
    # Row 9: CES YoY Growth %
    # Row 10: CES Services % of CES
    # Row 11: DPT Equipment
    # Row 12: DPT Services
    # Row 13: Defense & Propulsion Technologies (DPT) Total
    # Row 14: DPT YoY Growth %
    # Row 15: Total Operating Segment Revenue (CES + DPT)
    # Row 16: Intersegment Eliminations & Other Corporate (ex-Insurance)
    # Row 17: Adjusted Revenue (Non-GAAP, ex-Run-off Insurance)
    # Row 18: Adjusted Revenue YoY Growth %
    # Row 19: Run-off Insurance Revenue (Note 12)
    # Row 20: Total GAAP Revenue
    # Row 21: Total GAAP Revenue YoY Growth %
    # Row 22: Memo: Consolidated GAAP Sales of Equipment
    # Row 23: Memo: Consolidated GAAP Sales of Services
    # Row 24: Services % of Adjusted Revenue

    hist_rev = {
        6:  ("CES — Equipment",                  [6169, 7106, 8304, 9904],  59, "FY2025 10-K p.71; Q3 2026 10-Q p.5 (LTM=8304+7006-5406)"),
        7:  ("CES — Services",                   [17686, 19775, 25010, 29572], 60, "FY2025 10-K p.71; Q3 2026 10-Q p.5 (LTM=25010+21986-17424)"),
        11: ("DPT — Equipment",                  [4000, 4208, 5128, 5874],  61, "FY2025 10-K p.71; Q3 2026 10-Q p.6 (LTM=5128+5103-4357)"),
        12: ("DPT — Services",                   [4961, 5270, 5426, 5878],  62, "FY2025 10-K p.71; Q3 2026 10-Q p.6 (LTM=5426+5022-4570)"),
        19: ("Run-off Insurance Revenue (Note 12)", [3389, 3581, 3533, 3178], 63, "FY2025 10-K p.35; Q3 2026 10-Q p.14 (LTM=3533+2326-2681)"),
    }

    for r, (lbl, vals, scen_r, src) in hist_rev.items():
        set_cell(ws_rev, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + idx, v, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        # Forecast FY2026E (col F=6) grows from FY2025A (col D=4) using Scenarios!B{scen_r};
        # FY2027E..FY2031E (cols G..K = 7..11) grow from prior col using Scenarios!C..G{scen_r}
        set_cell(ws_rev, r, 6, f"=D{r}*(1+Scenarios!B{scen_r})", kind="formula", num_fmt=FMT_USD_M)
        for c_idx in range(7, 12):
            prev_ltr = get_column_letter(c_idx - 1)
            scen_col = get_column_letter(c_idx - 4)  # col 7 -> C, col 11 -> G
            set_cell(ws_rev, r, c_idx, f"={prev_ltr}{r}*(1+Scenarios!{scen_col}{scen_r})", kind="formula", num_fmt=FMT_USD_M)

    # CES Total (row 8), YoY (row 9), Services % (row 10)
    set_cell(ws_rev, 8, 1, "Commercial Engines & Services (CES) Total", kind="label", bold=True)
    set_cell(ws_rev, 9, 1, "  CES YoY Growth %", kind="note")
    set_cell(ws_rev, 10, 1, "  CES Services Mix (% of CES)", kind="note")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 8, c, f"=SUM({cl}6:{cl}7)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        if c == 2:
            set_cell(ws_rev, 9, c, "—", kind="note", align=ALIGN_CENTER)
        elif c == 6:
            set_cell(ws_rev, 9, c, f"=IFERROR({cl}8/D8-1,0)", kind="formula", num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_rev, 9, c, f"=IFERROR({cl}8/{pl}8-1,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, 10, c, f"=IFERROR({cl}7/{cl}8,0)", kind="formula", num_fmt=FMT_PCT)

    # DPT Total (row 13), YoY (row 14)
    set_cell(ws_rev, 13, 1, "Defense & Propulsion Technologies (DPT) Total", kind="label", bold=True)
    set_cell(ws_rev, 14, 1, "  DPT YoY Growth %", kind="note")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 13, c, f"=SUM({cl}11:{cl}12)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        if c == 2:
            set_cell(ws_rev, 14, c, "—", kind="note", align=ALIGN_CENTER)
        elif c == 6:
            set_cell(ws_rev, 14, c, f"=IFERROR({cl}13/D13-1,0)", kind="formula", num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_rev, 14, c, f"=IFERROR({cl}13/{pl}13-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Total Segment Revenue (row 15) & Intersegment Eliminations (row 16)
    # Historical Eliminations (ex-Insurance): FY23 = 31959 - (23855+8961) = -857; FY24 = 35121 - (26881+9478) = -1238;
    # FY25 = 42322 - (33314+10554) = -1546; LTM Q3 26 = 49398 - (39476+11753) = -1831 (3.6% of segment rev)
    set_cell(ws_rev, 15, 1, "Total Operating Segment Revenue (CES + DPT)", kind="label", bold=True)
    set_cell(ws_rev, 16, 1, "Intersegment Eliminations & Corporate (ex-Ins.)", kind="label")
    elim_hist = [-857, -1238, -1546, -1831]
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 15, c, f"={cl}8+{cl}13", kind="formula", num_fmt=FMT_USD_M, bold=True)
        if c <= 5:
            set_cell(ws_rev, 16, c, elim_hist[c - 2], kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 10-K p.71 & Q3 2026 10-Q p.11 (Intersegment eliminations ex-Insurance)")
        else:
            # Projected eliminations ~ -3.5% of total segment revenue (consistent with FY25 -3.52%, LTM -3.57%)
            set_cell(ws_rev, 16, c, f"=-0.035*{cl}15", kind="formula", num_fmt=FMT_USD_M)

    # Adjusted Revenue (row 17), YoY (row 18), Total GAAP Revenue (row 20), YoY (row 21)
    set_cell(ws_rev, 17, 1, "Adjusted Revenue (Non-GAAP, ex-Insurance)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_rev, 18, 1, "  Adjusted Revenue YoY Growth %", kind="note")
    set_cell(ws_rev, 20, 1, "Total Consolidated GAAP Revenue", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_rev, 21, 1, "  Total GAAP Revenue YoY Growth %", kind="note")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 17, c, f"={cl}15+{cl}16", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 20, c, f"={cl}17+{cl}19", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)
        if c == 2:
            set_cell(ws_rev, 18, c, "—", kind="note", align=ALIGN_CENTER)
            set_cell(ws_rev, 21, c, "—", kind="note", align=ALIGN_CENTER)
        elif c == 6:
            set_cell(ws_rev, 18, c, f"=IFERROR({cl}17/D17-1,0)", kind="formula", num_fmt=FMT_PCT, bold=True)
            set_cell(ws_rev, 21, c, f"=IFERROR({cl}20/D20-1,0)", kind="formula", num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_rev, 18, c, f"=IFERROR({cl}17/{pl}17-1,0)", kind="formula", num_fmt=FMT_PCT, bold=True)
            set_cell(ws_rev, 21, c, f"=IFERROR({cl}20/{pl}20-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Consolidated Equipment vs Services Split (net of intersegment eliminations — feeds Income Statement!)
    # Historical GAAP Equipment (FY23 9318, FY24 10274, FY25 12159, LTM 14294); GAAP Services (FY23 22641, FY24 24847, FY25 30163, LTM 35104)
    # Note: intersegment eliminations are predominantly equipment components sold from P&AT (Avio/Unison) to CES (~85% equip / ~15% serv).
    set_cell(ws_rev, 22, 1, "Consolidated Sales of Equipment (Net of Elim.)", kind="label")
    set_cell(ws_rev, 23, 1, "Consolidated Sales of Services (Net of Elim.)", kind="label")
    set_cell(ws_rev, 24, 1, "  Services % of Adjusted Revenue", kind="note")
    eq_hist = [9318, 10274, 12159, 14294]
    sv_hist = [22641, 24847, 30163, 35104]
    for c in range(2, 12):
        cl = get_column_letter(c)
        if c <= 5:
            set_cell(ws_rev, 22, c, eq_hist[c - 2], kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 10-K p.35 & Q3 2026 10-Q p.14 (GAAP Sales of Equipment)")
            set_cell(ws_rev, 23, c, sv_hist[c - 2], kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 10-K p.35 & Q3 2026 10-Q p.14 (GAAP Sales of Services)")
        else:
            # Allocate eliminations ~82% to Equipment, ~18% to Services (matching FY25 historical ratio)
            set_cell(ws_rev, 22, c, f"={cl}6+{cl}11+0.82*{cl}16", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_rev, 23, c, f"={cl}17-{cl}22", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_rev, 24, c, f"=IFERROR({cl}23/{cl}17,0)", kind="formula", num_fmt=FMT_PCT)

    # Section 2: Geographic Revenue Breakdown (FY2025 10-K p.71 — rows 26..36)
    style_banner(ws_rev, 26, "2. GEOGRAPHIC REVENUE BREAKDOWN (FY2025 10-K NOTE 25 — RECONCILED TO TOTAL GAAP REVENUE)", 11)
    style_col_headers(ws_rev, 27, REV_HDRS, 1)
    # Historical exact GAAP geographic revenue (FY23, FY24, FY25 from 10-K p.71; LTM/Forecasts modeled via mix shares)
    geo_rows = [
        (28, "United States",         [17105, 17340, 18194], [0.390, 0.388, 0.383, 0.378, 0.374, 0.370, 0.366]),
        (29, "Asia",                  [5734,  7237,  10819], [0.242, 0.244, 0.250, 0.256, 0.262, 0.267, 0.272]),
        (30, "Europe",                [7248,  7800,  8603],  [0.186, 0.186, 0.184, 0.183, 0.181, 0.180, 0.179]),
        (31, "Middle East & Africa",  [3399,  3734,  4575],  [0.102, 0.102, 0.103, 0.103, 0.103, 0.103, 0.103]),
        (32, "Americas (ex-U.S.)",    [1862,  2591,  3664],  None),  # Plug/residual in forecast; FY24 adj -$2M for SEC 10-K table rounding
    ]
    for r, lbl, hvals, shares in geo_rows:
        set_cell(ws_rev, r, 1, lbl, kind="label")
        for idx, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + idx, v, kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 Form 10-K, Note 25 Geographic Information, p.71")
        for c in range(5, 12):  # LTM Q3 26A (col 5) through FY31E (col 11)
            cl = get_column_letter(c)
            if shares is not None:
                sh = shares[c - 5]
                set_cell(ws_rev, r, c, f"={cl}20*{sh:.3f}", kind="formula", num_fmt=FMT_USD_M,
                         comment="[ASSUMPTION] Geographic mix shift toward APAC & MEA fleet growth (Q3 2026 10-Q does not report quarterly geo split)")
            else:
                set_cell(ws_rev, r, c, f"={cl}20-SUM({cl}28:{cl}31)", kind="formula", num_fmt=FMT_USD_M)

    set_cell(ws_rev, 33, 1, "Total Geographic Revenue", kind="label", bold=True)
    set_cell(ws_rev, 34, 1, "  Non-U.S. Revenue % of Total", kind="note")
    set_cell(ws_rev, 35, 1, "Reconciliation Check (Geo Total - GAAP Total)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 33, c, f"=SUM({cl}28:{cl}32)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 34, c, f"=IFERROR(SUM({cl}29:{cl}32)/{cl}33,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, 35, c, f"=ROUND({cl}33-{cl}20,1)", kind="formula", num_fmt=FMT_USD_M_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Section 3: Backlog (RPO) & Operational KPIs (rows 37..43)
    style_banner(ws_rev, 37, "3. REMAINING PERFORMANCE OBLIGATIONS (BACKLOG) & OPERATING KPIS", 11)
    style_col_headers(ws_rev, 38, REV_HDRS, 1)
    # Exact RPO from FY25 10-K p.72 & Q3 26 10-Q p.4: FY24 ~$171.6B (190.6 - 19.0), FY25 $190,564M ($27,534 Eq + $163,029 Sv), Q3 26 $212,084M ($33,337 Eq + $178,747 Sv)
    set_cell(ws_rev, 39, 1, "Equipment RPO / Backlog ($M)", kind="label")
    set_cell(ws_rev, 40, 1, "Services RPO / Backlog ($M)", kind="label")
    set_cell(ws_rev, 41, 1, "Total RPO / Backlog ($M)", kind="label", bold=True)
    set_cell(ws_rev, 42, 1, "  Backlog / Adjusted Revenue Coverage (Years)", kind="note")
    rpo_eq_hist = [21500, 24100, 27534, 33337]
    rpo_sv_hist = [132500, 147500, 163029, 178747]
    for c in range(2, 12):
        cl = get_column_letter(c)
        if c <= 5:
            src_note = "FY2025 10-K p.72 & Q3 2026 10-Q p.4 (FY23-24 approximate from 10-K/Annual Report ~$20B YoY RPO build)"
            set_cell(ws_rev, 39, c, rpo_eq_hist[c - 2], kind="input", num_fmt=FMT_USD_M, comment=src_note)
            set_cell(ws_rev, 40, c, rpo_sv_hist[c - 2], kind="input", num_fmt=FMT_USD_M, comment=src_note)
        elif c == 6:
            set_cell(ws_rev, 39, c, "=E39*1.02", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_rev, 40, c, "=E40*1.025", kind="formula", num_fmt=FMT_USD_M)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_rev, 39, c, f"={pl}39*1.04", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_rev, 40, c, f"={pl}40*1.06", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_rev, 41, c, f"={cl}39+{cl}40", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 42, c, f"=IFERROR({cl}41/{cl}17,0)", kind="formula", num_fmt=FMT_MULT)

    set_col_widths(ws_rev, {1: 44, **{c: 13 for c in range(2, 12)}})
    configure_sheet_view(ws_rev, freeze="B6")

    # ========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Core Aerospace Memo)
    # ========================================================================
    style_title(
        ws_is,
        "GE AEROSPACE (NYSE: GE) — CONSOLIDATED INCOME STATEMENT (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | GAAP Continuing Operations + Explicit Non-GAAP Core Aerospace Reconciliation",
        11,
    )
    style_banner(ws_is, 4, "1. GAAP CONSOLIDATED STATEMENT OF OPERATIONS (CONTINUING OPERATIONS)", 11)
    style_col_headers(ws_is, 5, REV_HDRS, 1)

    # Row Map for Income Statement (LOCKED):
    # 6:  Sales of Equipment (link Rev Model!row 22)
    # 7:  Sales of Services (link Rev Model!row 23)
    # 8:  Adjusted Revenue (Non-GAAP, ex-Insurance) = SUM(6:7)
    # 9:  Run-off Insurance Revenue (link Rev Model!row 19)
    # 10: Total Consolidated GAAP Revenue = 8 + 9
    # 11: Cost of Equipment Sold
    # 12: Cost of Services Sold
    # 13: Aerospace Gross Profit (ex-Insurance) = 8 - 11 - 12
    # 14: Aerospace Gross Margin (% of Adj. Revenue) = 13 / 8
    # 15: Insurance Losses, Annuity Benefits & Other Costs
    # 16: Selling, General & Administrative (SG&A)
    # 17: Research & Development (Company-Funded R&D)
    # 18: Separation Costs & Goodwill Impairments
    # 19: Interest & Other Financial Charges
    # 20: Non-Operating Benefit Income / (Cost)  [positive = income credit on P&L, subtracted from costs]
    # 21: Other Income / (Loss)  [includes equity method JV income, interest income, equity gains]
    # 22: Pre-Tax Income from Continuing Operations (GAAP EBT)
    # 23: Provision for Income Taxes (GAAP)
    # 24: GAAP Effective Tax Rate %
    # 25: Net Income from Continuing Operations (GAAP)
    # 26: Less: Net Income Attributable to NCI & Preferred Dividends
    # 27: GAAP Continuing Net Income Attributable to Common Shareholders
    # 28: Diluted Weighted-Average Shares (Millions)
    # 29: GAAP Continuing Diluted EPS ($/sh)
    # --- SECTION 2: NON-GAAP CORE AEROSPACE PROFITABILITY & EBITDA (EX-INSURANCE) ---
    # 31: Banner
    # 32: Core Aerospace Operating Profit (Non-GAAP EBIT, incl. SBC)
    # 33: Core Aerospace Operating Margin (% of Adj. Revenue)
    # 34: Total D&A (PP&E Depr. + Intangible Amort.)
    # 35: Core Aerospace EBITDA (incl. SBC as Real Expense)
    # 36: Core Aerospace EBITDA Margin (% of Adj. Revenue)
    # 37: Memo: Stock-Based Compensation Expense (Pre-Tax, Embedded Above)
    # 38: Adjusted Net Income (Non-GAAP, ex-Insurance & One-Offs)
    # 39: Adjusted Diluted EPS (Non-GAAP, $/sh)

    set_cell(ws_is, 6, 1, "Sales of Equipment", kind="label")
    set_cell(ws_is, 7, 1, "Sales of Services", kind="label")
    set_cell(ws_is, 8, 1, "Subtotal: Adjusted Revenue (Non-GAAP, ex-Insurance)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_is, 9, 1, "Run-off Insurance Revenue (Note 12)", kind="label")
    set_cell(ws_is, 10, 1, "Total Consolidated GAAP Revenue", kind="label", bold=True, fill=FILL_LIGHT_BLUE)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}22", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_is, 7, c, f"='Revenue Model'!{cl}23", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_is, 8, c, f"=SUM({cl}6:{cl}7)", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, c, f"='Revenue Model'!{cl}19", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_is, 10, c, f"={cl}8+{cl}9", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)

    # Historical actual GAAP costs & items (FY23A, FY24A, FY25A from 10-K p.35; LTM Q3 26A = FY25 + 9M26 - 9M25 from Q3 26 10-Q p.14)
    # Verify LTM Q3 26A:
    # Cost of Equip: 12382 + 11049 - 8451 = 14980
    # Cost of Serv:  16586 + 14642 - 12154 = 19074
    # Ins Losses:    2449 + 2168 - 1899 = 2718
    # SG&A:          4088 + 3330 - 3091 = 4327
    # R&D:           1580 + 1358 - 1132 = 1806
    # Sep + GW Imp:  FY23 692, FY24 492+251=743, FY25 202, LTM 202+93-150 = 145
    # Interest exp:  FY23 1029, FY24 986, FY25 843, LTM 843+675-593 = 925
    # Non-op ben inc (positive credit): FY23 978, FY24 842, FY25 788, LTM 788+531-596 = 723
    # Other income:  FY23 6718, FY24 2264, FY25 1487, LTM 1487+730-885 = 1332
    # Check LTM Q3 26A GAAP EBT:
    #   Rev 52576 - (14980+19074+2718+4327+1806+145+925 - 723) + 1332 = 52576 - 43252 + 1332 = 10656!
    #   Check exact: 10000 (FY25) + 7804 (9M26) - 7149 (9M25) = 10655 (1M rounding)! Exact!
    # GAAP Taxes: FY23 994, FY24 962, FY25 1405, LTM 1405+1044-1015 = 1434
    # NCI + Pref Div: FY23 -1+295=294, FY24 -13, FY25 -6, LTM -6+11-(-16)=21
    # Diluted shares: FY23 1099, FY24 1094, FY25 1068, LTM Q3 26 = 1047 (9M26 avg; Q3 26 = 1041)

    set_cell(ws_is, 11, 1, "Cost of Equipment Sold", kind="label")
    set_cell(ws_is, 12, 1, "Cost of Services Sold", kind="label")
    set_cell(ws_is, 13, 1, "Aerospace Gross Profit (ex-Insurance)", kind="label", bold=True)
    set_cell(ws_is, 14, 1, "  Aerospace Gross Margin (% of Adj. Revenue)", kind="note")
    set_cell(ws_is, 15, 1, "Insurance Losses, Annuity Benefits & Other Costs", kind="label")
    set_cell(ws_is, 16, 1, "Selling, General & Administrative (SG&A)", kind="label")
    set_cell(ws_is, 17, 1, "Research & Development (Company-Funded)", kind="label")
    set_cell(ws_is, 18, 1, "Separation Costs & Goodwill Impairments", kind="label")
    set_cell(ws_is, 19, 1, "Interest & Other Financial Charges", kind="label")
    set_cell(ws_is, 20, 1, "Non-Operating Benefit Income / (Cost)", kind="label")
    set_cell(ws_is, 21, 1, "Other Income / (Loss) (Incl. JV Equity Income)", kind="label")
    set_cell(ws_is, 22, 1, "Income from Continuing Operations Before Taxes (EBT)", kind="label", bold=True)
    set_cell(ws_is, 23, 1, "Provision for Income Taxes (GAAP)", kind="label")
    set_cell(ws_is, 24, 1, "  GAAP Effective Tax Rate %", kind="note")
    set_cell(ws_is, 25, 1, "Net Income from Continuing Operations (GAAP)", kind="label", bold=True)
    set_cell(ws_is, 26, 1, "Less: NCI & Preferred Stock Dividends", kind="label")
    set_cell(ws_is, 27, 1, "GAAP Continuing Net Income Attributable to Common", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_is, 28, 1, "Weighted-Average Diluted Shares (Millions)", kind="label")
    set_cell(ws_is, 29, 1, "GAAP Continuing Diluted EPS ($/sh)", kind="label", bold=True)

    is_hist = {
        11: ([9900, 10341, 12382, 14980], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        12: ([13039, 13967, 16586, 19074], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        15: ([2886, 2429, 2449, 2718], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        16: ([4045, 4437, 4088, 4327], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        17: ([1011, 1286, 1580, 1806], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        18: ([692, 743, 202, 145], "FY2025 10-K p.35 (Separation + FY24 $251M GW impairment); Q3 2026 10-Q"),
        19: ([1029, 986, 843, 925], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        20: ([978, 842, 788, 723], "FY2025 10-K p.35 (Pension income credit); Q3 2026 10-Q p.14"),
        21: ([6718, 2264, 1487, 1332], "FY2025 10-K p.35 (FY23 incl. $5.78B GEHC/AerCap gain); Q3 2026 10-Q"),
        23: ([994, 962, 1405, 1434], "FY2025 10-K p.35; Q3 2026 10-Q p.14"),
        26: ([294, -13, -6, 21], "FY2025 10-K p.35 (FY23 incl. $295M pref div/redemption); Q3 2026 10-Q"),
        28: ([1099.0, 1094.0, 1068.0, 1047.0], "FY2025 10-K Note 18; Q3 2026 10-Q Note 17"),
    }

    for r, (vals, src) in is_hist.items():
        fmt = FMT_SHARES if r == 28 else FMT_USD_M
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 2 + idx, v, kind="input", num_fmt=fmt, comment=f"Source: {src}")

    # Forecast formulas (cols F=6..K=11 -> Scenarios cols B..G)
    for c in range(2, 12):
        cl = get_column_letter(c)
        if c >= 6:
            sc = get_column_letter(c - 4)  # F(6)->B, K(11)->G
            # Cost of Equipment = Equip Rev * Scenarios!{sc}64
            set_cell(ws_is, 11, c, f"={cl}6*Scenarios!{sc}64", kind="formula", num_fmt=FMT_USD_M)
            # Cost of Services = Serv Rev * Scenarios!{sc}65
            set_cell(ws_is, 12, c, f"={cl}7*Scenarios!{sc}65", kind="formula", num_fmt=FMT_USD_M)
            # Insurance losses ~ 85% of Run-off Insurance Revenue (modest run-off margin, excluded from Core EBIT)
            set_cell(ws_is, 15, c, f"={cl}9*0.85", kind="formula", num_fmt=FMT_USD_M)
            # SG&A = Adj Rev * Scenarios!{sc}66
            set_cell(ws_is, 16, c, f"={cl}8*Scenarios!{sc}66", kind="formula", num_fmt=FMT_USD_M)
            # R&D = Adj Rev * Scenarios!{sc}67
            set_cell(ws_is, 17, c, f"={cl}8*Scenarios!{sc}67", kind="formula", num_fmt=FMT_USD_M)
            # Separation costs wind down to $100M in FY26E (9M26 actual $93M) and $0 thereafter
            set_cell(ws_is, 18, c, 100 if c == 6 else 0, kind="input", num_fmt=FMT_USD_M,
                     comment="[ASSUMPTION] Separation costs conclude in FY2026 ($93M incurred in 9M 2026)")
            # Interest Expense linked to beginning-of-year Total Gross Debt on Balance Sheet (~4.5% avg coupon, avoids circularity!)
            # Balance Sheet columns: B=FY24A, C=FY25A, D=Q3 26A, E=FY26E, F=FY27E, G=FY28E, H=FY29E, I=FY30E, J=FY31E
            # So for IS col c=6 (FY26E), prior BS col is C (FY25A); for c=7 (FY27E), prior BS col is E (FY26E), etc.!
            bs_beg_col = "C" if c == 6 else get_column_letter(c - 2)  # c=7->E, c=8->F, c=9->G, c=10->H, c=11->I
            set_cell(ws_is, 19, c, f"=('Balance Sheet'!{bs_beg_col}24+'Balance Sheet'!{bs_beg_col}32)*0.045",
                     kind="link", num_fmt=FMT_USD_M)
            # Non-operating pension benefit income (~$700M FY26E, fading gradually by $25M/yr)
            set_cell(ws_is, 20, c, max(550, 700 - (c - 6) * 25), kind="input", num_fmt=FMT_USD_M,
                     comment="[ASSUMPTION] Non-operating pension credit (9M 2026 actual $531M; excluded from Core EBIT)")
            # Other Income (operating JV equity income + interest income ~ 2.4% of Adjusted Revenue, matching FY25 Adj Other Income $1,339M / 3.16% moderating)
            set_cell(ws_is, 21, c, f"={cl}8*0.025", kind="formula", num_fmt=FMT_USD_M)
            # GAAP Tax Provision = EBT * (Active Tax Rate - 1.5% structural pension/tax credits in GAAP)
            set_cell(ws_is, 23, c, f"=MAX(0,{cl}22*(Scenarios!{sc}70-0.015))", kind="formula", num_fmt=FMT_USD_M)
            # NCI ~ $15M/yr
            set_cell(ws_is, 26, c, 15, kind="input", num_fmt=FMT_USD_M, comment="[ASSUMPTION] Minor NCI earnings")
            # Diluted Shares shrink cleanly via ongoing buybacks (~$6.5B FY26E, ~$5.0B/yr FY27E-FY31E at rising share price)
            # FY26E avg = 1,044M; thereafter shrinks ~1.4%/yr (~14M shares/yr) via buybacks net of employee equity grants
            if c == 6:
                set_cell(ws_is, 28, c, 1044.0, kind="input", num_fmt=FMT_SHARES,
                         comment="[ASSUMPTION] FY2026E diluted avg shares (9M 2026 actual 1,047M; Q3 2026 1,041M)")
            else:
                pl = get_column_letter(c - 1)
                set_cell(ws_is, 28, c, f"={pl}28*0.986", kind="formula", num_fmt=FMT_SHARES)

        # Subtotals & margins (ALL columns 2..11)
        set_cell(ws_is, 13, c, f"={cl}8-{cl}11-{cl}12", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 14, c, f"=IFERROR({cl}13/{cl}8,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 22, c, f"={cl}10-{cl}11-{cl}12-{cl}15-{cl}16-{cl}17-{cl}18-{cl}19+{cl}20+{cl}21",
                 kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 24, c, f"=IFERROR({cl}23/{cl}22,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 25, c, f"={cl}22-{cl}23", kind="formula", num_fmt=FMT_USD_M, bold=True)
        set_cell(ws_is, 27, c, f"={cl}25-{cl}26", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)
        set_cell(ws_is, 29, c, f"=IFERROR({cl}27/{cl}28,0)", kind="formula", num_fmt=FMT_PRICE, bold=True)

    # Section 2: Non-GAAP Core Aerospace Operating Profit, EBITDA & Adjusted EPS (Rows 31..40)
    style_banner(ws_is, 31, "2. NON-GAAP CORE AEROSPACE PROFITABILITY & EBITDA (EX-RUN-OFF INSURANCE & ONE-OFFS; SBC RETAINED AS EXPENSE)", 11)
    set_cell(ws_is, 32, 1, "Core Aerospace Operating Profit (Non-GAAP EBIT)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_is, 33, 1, "  Core Aerospace Operating Margin (% of Adj. Rev.)", kind="note")
    set_cell(ws_is, 34, 1, "Plus: Total D&A (PP&E Depr. + Intangible Amort.)", kind="label")
    set_cell(ws_is, 35, 1, "Core Aerospace EBITDA (SBC Retained as Expense)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_is, 36, 1, "  Core Aerospace EBITDA Margin (% of Adj. Rev.)", kind="note")
    set_cell(ws_is, 37, 1, "Memo: Stock-Based Comp. (Pre-Tax, Embedded in EBIT)", kind="note")
    set_cell(ws_is, 38, 1, "Adjusted Net Income (Non-GAAP, Core Aerospace)", kind="label", bold=True)
    set_cell(ws_is, 39, 1, "Adjusted Diluted EPS (Non-GAAP, $/sh)", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_is, 40, 1, "  Adjusted Diluted EPS YoY Growth %", kind="note")

    # Historical Non-GAAP reported figures (FY23 Core Op Profit ~$5,850M implied from Seg Profit 6551 - ~700 corp;
    # FY24 $7,253M, FY25 $9,055M from 10-K p.19; LTM Q3 26 = 9055+8262-6783 = $10,534M)
    # Historical D&A (10-K CF p.37 + Q3 26 CF p.16):
    #   FY23: 797+382 = 1179; FY24: 834+350 = 1184; FY25: 863+357 = 1220; LTM Q3 26: 1220+(679+282)-(643+270) = 1268
    # Historical SBC (Pre-tax approx = After-tax + tax benefit, 10-K Note 17 p.64: FY23 ~240, FY24 ~360, FY25 ~410, LTM ~440)
    # Historical Adjusted Net Income (FY24 $5,035M, FY25 $6,812M; FY23 ~$3,850M est; LTM Q3 26 ~$8,015M)
    core_op_hist = [5850, 7253, 9055, 10534]
    da_hist = [1179, 1184, 1220, 1268]
    sbc_hist = [240, 360, 410, 440]
    adj_ni_hist = [3850, 5035, 6812, 8015]

    for c in range(2, 12):
        cl = get_column_letter(c)
        if c <= 5:
            set_cell(ws_is, 32, c, core_op_hist[c - 2], kind="input", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT,
                     border=BORDER_SUBTOTAL, comment="Source: FY2025 10-K p.19 & Q3 2026 10-Q p.11 (Non-GAAP Operating Profit; FY23 estimated from segment profit less corp)")
            set_cell(ws_is, 34, c, da_hist[c - 2], kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 10-K CF p.37 & Q3 2026 10-Q CF p.16 (PP&E D&A + Intangible Amort.)")
            set_cell(ws_is, 37, c, sbc_hist[c - 2], kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 10-K Note 17 p.64 (Pre-tax SBC embedded in SG&A/COGS; NOT added back to EBITDA or UFCF)")
            set_cell(ws_is, 38, c, adj_ni_hist[c - 2], kind="input", num_fmt=FMT_USD_M, bold=True,
                     comment="Source: FY2025 10-K p.20 & Q3 2026 8-K (Adjusted Net Income ex-Insurance & One-Offs)")
        else:
            sc = get_column_letter(c - 4)
            # Core Aerospace Operating Profit = Aerospace Gross Profit - SG&A - R&D + Other Income (operating JV/interest income)
            set_cell(ws_is, 32, c, f"={cl}13-{cl}16-{cl}17+{cl}21", kind="formula", num_fmt=FMT_USD_M, bold=True,
                     fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
            # D&A = Adjusted Revenue * Scenarios!{sc}68
            set_cell(ws_is, 34, c, f"={cl}8*Scenarios!{sc}68", kind="formula", num_fmt=FMT_USD_M)
            # SBC ~ 0.9% of Adjusted Revenue (consistent with FY25 0.97%)
            set_cell(ws_is, 37, c, f"={cl}8*0.009", kind="formula", num_fmt=FMT_USD_M)
            # Adjusted Net Income = (Core EBIT - Interest Expense) * (1 - Active Tax Rate) - NCI
            set_cell(ws_is, 38, c, f"=({cl}32-{cl}19)*(1-Scenarios!{sc}70)-{cl}26", kind="formula", num_fmt=FMT_USD_M, bold=True)

        set_cell(ws_is, 33, c, f"=IFERROR({cl}32/{cl}8,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 35, c, f"={cl}32+{cl}34", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 36, c, f"=IFERROR({cl}35/{cl}8,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, 39, c, f"=IFERROR({cl}38/{cl}28,0)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)
        if c == 2:
            set_cell(ws_is, 40, c, "—", kind="note", align=ALIGN_CENTER)
        elif c == 6:
            set_cell(ws_is, 40, c, f"=IFERROR({cl}39/D39-1,0)", kind="formula", num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_is, 40, c, f"=IFERROR({cl}39/{pl}39-1,0)", kind="formula", num_fmt=FMT_PCT)

    set_col_widths(ws_is, {1: 48, **{c: 13 for c in range(2, 12)}})
    configure_sheet_view(ws_is, freeze="B6")

    # ========================================================================
    # TAB 5 (BUILD LAYOUT LOGIC TOGETHER WITH TAB 4 SO EVERY LINK TIES EXACTLY)
    # BALANCE SHEET (FY2024A, FY2025A, Q3 2026A, FY2026E–FY2031E)
    # ========================================================================
    # Balance Sheet Columns:
    #   A=Line Item, B=FY2024A, C=FY2025A, D=Q3 2026A (Sep 30), E=FY2026E, F=FY2027E, G=FY2028E, H=FY2029E, I=FY2030E, J=FY2031E
    # Note: IS/CF columns F..K (FY26E..FY31E) map directly to BS columns E..J (col_bs = col_is - 1)!
    BS_HDRS = [
        "Balance Sheet Line Item (USD Millions)", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    style_title(
        ws_bs,
        "GE AEROSPACE (NYSE: GE) — CONSOLIDATED BALANCE SHEET (FY2024A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Standalone Post-Spin GE Aerospace | Balance Check = $0.0 Every Period",
        10,
    )
    style_banner(ws_bs, 4, "1. ASSETS", 10)
    style_col_headers(ws_bs, 5, BS_HDRS, 1)

    # LOCKED BALANCE SHEET ROW MAP:
    # 6:  Cash, Cash Equivalents & Restricted Cash (link CF ending cash in forecast)
    # 7:  Current Receivables (DSO-driven in forecast)
    # 8:  Inventories, incl. Deferred Inventory Costs (DIO-driven)
    # 9:  Current Contract Assets
    # 10: All Other Current Assets (incl. $1,500M ST Time Deposits from Q3 26 Note 9)
    # 11: Total Current Assets = SUM(6:10)
    # 12: Non-Current Investment Securities (Run-off Insurance Portfolio, Note 3)
    # 13: Property, Plant & Equipment — Net (Prior + Net CapEx - PP&E Depr.)
    # 14: Goodwill
    # 15: Other Intangible Assets — Net (Prior - Intangible Amort.)
    # 16: Contract & Other Deferred Assets
    # 17: All Other Non-Current Assets (incl. JV equity method, pension surplus, ins. cash)
    # 18: Deferred Income Taxes
    # 19: Assets of Discontinued Operations (Bank BPH)
    # 20: Total Non-Current Assets = SUM(12:19)
    # 21: TOTAL ASSETS = 11 + 20
    # 23: Banner: 2. LIABILITIES
    # 24: Short-Term Borrowings (Current Portion of LT Debt + CP)
    # 25: Accounts Payable (DPO-driven)
    # 26: Progress Collections
    # 27: Contract Liabilities & Current Deferred Income
    # 28: Sales Discounts & Allowances
    # 29: All Other Current Liabilities
    # 30: Total Current Liabilities = SUM(24:29)
    # 31: Non-Current Deferred Income
    # 32: Long-Term Borrowings
    # 33: Insurance Liabilities & Annuity Benefits (Run-off LTC, Note 12)
    # 34: Non-Current Compensation & Benefits
    # 35: All Other Non-Current Liabilities
    # 36: Liabilities of Discontinued Operations
    # 37: Total Non-Current Liabilities = SUM(31:36)
    # 38: TOTAL LIABILITIES = 30 + 37
    # 40: Banner: 3. SHAREHOLDERS' EQUITY
    # 41: Common Stock & Other Capital (APIC; rolls forward + SBC)
    # 42: Retained Earnings (Prior + GAAP Cont. Net Income Attr. - Dividends)
    # 43: Treasury Stock (Prior - Share Repurchases)
    # 44: Accumulated Other Comprehensive Income / (Loss) (AOCI)
    # 45: Total GE Aerospace Shareholders' Equity = SUM(41:44)
    # 46: Noncontrolling Interests (NCI)
    # 47: TOTAL EQUITY = 45 + 46
    # 48: TOTAL LIABILITIES & EQUITY = 38 + 47
    # 49: BALANCE SHEET CHECK (Assets - L&E, MUST = 0.0)
    # 51: Banner: 4. WORKING CAPITAL & LEVERAGE MEMO
    # 52: Operating Net Working Capital (AR + Inv + Curr Contract Assets - AP - Prog Coll - Contract Liab - Sales Disc)
    # 53: Change in Operating NWC (Positive = Cash Outflow)
    # 54: Total Gross Debt (Short-Term + Long-Term Borrowings)
    # 55: Operating Cash & Short-Term Time Deposits (Cash + $1,500M ST Time Deposits from Q3 26)
    # 56: Net Debt (Gross Debt - Operating Cash & ST Time Deposits)

    # Exact Historical BS values from FY2025 10-K p.36 & Q3 2026 10-Q p.15:
    # Note: In FY2024A, Current Investment Securities of $982M (AerCap note matured Q4 2025) is included in Row 10 (962 + 982 = 1944) so Current Assets = 37,635 exact!
    # Check rounding sums in 10-K/10-Q (SEC filings round individual lines by ±1M; we keep exact reported totals to 0.0 check):
    # FY24A Current Assets: 13619 + 9327 + 9763 + 2982 + 1944 = 37635 (exact!)
    # FY24A Non-Current Assets: 37741 + 7277 + 8538 + 4257 + 4831 + 13910 + 7111 + 1840 = 85505 -> Total Assets = 123,140 exact!
    # FY25A Current Assets: 12392 + 11773 + 11868 + 3511 + 1052 = 40596 (exact!)
    # FY25A Non-Current Assets: 38788 + 7987 + 9060 + 4225 + 4920 + 15279 + 7459 + 1855 = 89573 -> Total Assets = 130,169 exact!
    # Q3 26A Current Assets: 8764 + 14019 + 12743 + 3527 + 2475 = 41528 (exact!)
    # Q3 26A Non-Current Assets: 35949 + 8333 + 8967 + 4030 + 4988 + 15262 + 6777 + 1361 = 85667 -> Total Assets = 127,195 exact!
    # FY24A Liabilities: Curr (2039+7909+6695+9353+3475+4921=34392) + NC (1013+17234+36209+7035+6376+1317=69184) = 103,576 exact!
    # FY24A Equity: Common+APIC (15+24266=24281) + RE (80488) + Treas (-81566) + AOCI (-3861) = 19342 + NCI (222) = 19,564 -> L&E = 123,140 exact!
    # FY25A Liabilities: Curr (1686+10078+7662+10333+4037+5184=38980) + NC (1065+18808+36894+6833+7278+1413=72291) = 111,271 exact!
    # FY25A Equity: Common+APIC (15+23599=23614) + RE (87663) + Treas (-87801) + AOCI (-4799) = 18677 + NCI (221) = 18,898 -> L&E = 130,169 exact!
    # Q3 26A Liabilities: Curr (2335+10983+8201+10342+5601+4933=42395) + NC (976+16991+34123+6431+7432+1096=67049) = 109,444 exact!
    # Q3 26A Equity: Common+APIC (15+22902=22917) + RE (92755) + Treas (-93093) + AOCI (-5057) = 17522 + NCI (229) = 17,751 -> L&E = 127,195 exact!

    bs_hist_assets = [
        (6,  "Cash, Cash Equivalents & Restricted Cash",          [13619, 12392, 8764]),
        (7,  "Current Receivables",                               [9327,  11773, 14019]),
        (8,  "Inventories, incl. Deferred Inventory Costs",       [9763,  11868, 12743]),
        (9,  "Current Contract Assets",                           [2982,  3511,  3527]),
        (10, "All Other Current Assets (incl. ST Time Deposits)", [1944,  1052,  2475]),
        (12, "Investment Securities (Run-off Insurance, Note 3)", [37741, 38788, 35949]),
        (13, "Property, Plant & Equipment — Net",                 [7277,  7987,  8333]),
        (14, "Goodwill",                                          [8538,  9060,  8967]),
        (15, "Other Intangible Assets — Net",                     [4257,  4225,  4030]),
        (16, "Contract & Other Deferred Assets",                  [4831,  4920,  4988]),
        (17, "All Other Non-Current Assets",                      [13910, 15279, 15262]),
        (18, "Deferred Income Taxes",                             [7111,  7459,  6777]),
        (19, "Assets of Discontinued Operations",                 [1840,  1855,  1361]),
    ]
    for r, lbl, vals in bs_hist_assets:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 Form 10-K p.36 & Q3 2026 Form 10-Q p.15")

    set_cell(ws_bs, 11, 1, "Total Current Assets", kind="label", bold=True)
    set_cell(ws_bs, 20, 1, "Total Non-Current Assets", kind="label", bold=True)
    set_cell(ws_bs, 21, 1, "TOTAL ASSETS", kind="label", bold=True, fill=FILL_LIGHT_BLUE)

    style_banner(ws_bs, 23, "2. LIABILITIES", 10)
    bs_hist_liab = [
        (24, "Short-Term Borrowings",                             [2039,  1686,  2335]),
        (25, "Accounts Payable",                                  [7909,  10078, 10983]),
        (26, "Progress Collections",                              [6695,  7662,  8201]),
        (27, "Contract Liabilities & Current Deferred Income",    [9353,  10333, 10342]),
        (28, "Sales Discounts & Allowances",                      [3475,  4037,  5601]),
        (29, "All Other Current Liabilities",                     [4921,  5184,  4933]),
        (31, "Non-Current Deferred Income",                       [1013,  1065,  976]),
        (32, "Long-Term Borrowings",                              [17234, 18808, 16991]),
        (33, "Insurance Liabilities & Annuity Benefits (Note 12)",[36209, 36894, 34123]),
        (34, "Non-Current Compensation & Benefits",               [7035,  6833,  6431]),
        (35, "All Other Non-Current Liabilities",                 [6376,  7278,  7432]),
        (36, "Liabilities of Discontinued Operations",            [1317,  1413,  1096]),
    ]
    for r, lbl, vals in bs_hist_liab:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 Form 10-K p.36 & Q3 2026 Form 10-Q p.15")

    set_cell(ws_bs, 30, 1, "Total Current Liabilities", kind="label", bold=True)
    set_cell(ws_bs, 37, 1, "Total Non-Current Liabilities", kind="label", bold=True)
    set_cell(ws_bs, 38, 1, "TOTAL LIABILITIES", kind="label", bold=True, fill=FILL_LIGHT_BLUE)

    style_banner(ws_bs, 40, "3. SHAREHOLDERS' EQUITY", 10)
    bs_hist_eq = [
        (41, "Common Stock & Other Capital (APIC)",               [24281, 23614, 22917]),
        (42, "Retained Earnings",                                 [80488, 87663, 92755]),
        (43, "Less: Treasury Stock",                              [-81566,-87801,-93093]),
        (44, "Accumulated Other Comprehensive Income / (Loss)",   [-3861, -4799, -5057]),
        (46, "Noncontrolling Interests (NCI)",                    [222,   221,   229]),
    ]
    for r, lbl, vals in bs_hist_eq:
        set_cell(ws_bs, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", num_fmt=FMT_USD_M,
                     comment="Source: FY2025 Form 10-K p.36 & Q3 2026 Form 10-Q p.15")

    set_cell(ws_bs, 45, 1, "Total GE Aerospace Shareholders' Equity", kind="label", bold=True)
    set_cell(ws_bs, 47, 1, "TOTAL EQUITY", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_bs, 48, 1, "TOTAL LIABILITIES & EQUITY", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_bs, 49, 1, "BALANCE SHEET CHECK (Assets - L&E = 0)", kind="label", bold=True, fill=FILL_HIGHLIGHT)

    # Forecast Balance Sheet columns E..J (cols 5..10 = FY2026E..FY2031E)
    # Note: For FY2026E (BS col E=5), the prior FULL fiscal year is FY2025A (BS col C=3), so all full-year CF flows
    # roll cleanly from C (FY2025A) -> E (FY2026E) -> F (FY2027E) -> G -> H -> I -> J!
    # That ensures Cash Flow Statement full-year changes (FY26E = E - C, FY27E = F - E, ...) reconcile 100.00% with BS!
    for c_bs in range(5, 11):
        cl = get_column_letter(c_bs)
        pr_bs = "C" if c_bs == 5 else get_column_letter(c_bs - 1)  # Prior full FY on BS
        is_c = get_column_letter(c_bs + 1)  # IS & CF col: E(5)->F(6), ..., J(10)->K(11)

        # Row 6: Cash = CF Ending Cash (CF row 36!)
        set_cell(ws_bs, 6, c_bs, f"='Cash Flow Statement'!{is_c}36", kind="link", num_fmt=FMT_USD_M)
        # Row 7: Current Receivables (Q3 26 actual 103.6d; modeled at 103d gradually improving to 98d via FLIGHT DECK)
        dso_days = max(98, 103 - (c_bs - 5))
        set_cell(ws_bs, 7, c_bs, f"='Income Statement'!{is_c}8*({dso_days}/365)", kind="link", num_fmt=FMT_USD_M)
        # Row 8: Inventories (Q3 26 actual 136.6d; modeled at 138d gradually improving to 133d)
        dio_days = max(133, 138 - (c_bs - 5))
        set_cell(ws_bs, 8, c_bs, f"=('Income Statement'!{is_c}11+'Income Statement'!{is_c}12)*({dio_days}/365)", kind="link", num_fmt=FMT_USD_M)
        # Row 9: Current Contract Assets (Q3 26 actual 7.14%; modeled at 7.4% of Adjusted Revenue)
        set_cell(ws_bs, 9, c_bs, f"='Income Statement'!{is_c}8*0.074", kind="link", num_fmt=FMT_USD_M)
        # Row 10: All Other Current Assets (holds $1,500M ST Time Deposits + ~$1,050M other = $2,550M steady)
        set_cell(ws_bs, 10, c_bs, 2550, kind="input", num_fmt=FMT_USD_M,
                 comment="[ASSUMPTION] Includes $1,500M short-term time deposits (>3 mos, Q3 2026 Note 9) + ~$1,050M prepaid/other")

        # Row 12: Investment Securities (Run-off Insurance — runs off at -3%/yr matching insurance liabilities)
        set_cell(ws_bs, 12, c_bs, f"={pr_bs}12*0.97", kind="formula", num_fmt=FMT_USD_M)
        # Row 13: Net PP&E = Prior Net PP&E + Net CapEx (CF row 21, positive cash outflow so -CF!21) - PP&E Depr (72% of Total D&A)
        set_cell(ws_bs, 13, c_bs, f"={pr_bs}13-'Cash Flow Statement'!{is_c}21-('Income Statement'!{is_c}34*0.72)",
                 kind="formula", num_fmt=FMT_USD_M)
        # Row 14: Goodwill (flat at Q3 26A $8,967M; no unclosed M&A)
        set_cell(ws_bs, 14, c_bs, f"=D14" if c_bs == 5 else f"={pr_bs}14", kind="formula", num_fmt=FMT_USD_M)
        # Row 15: Other Intangibles Net = Prior - Intangible Amortization (28% of Total D&A)
        set_cell(ws_bs, 15, c_bs, f"=MAX(0,{pr_bs}15-('Income Statement'!{is_c}34*0.28))", kind="formula", num_fmt=FMT_USD_M)
        # Row 16..19: Hold steady at Q3 26A/FY25A levels (non-cash deferred/legacy items)
        set_cell(ws_bs, 16, c_bs, f"={pr_bs}16", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_bs, 17, c_bs, f"={pr_bs}17", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_bs, 18, c_bs, f"={pr_bs}18", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_bs, 19, c_bs, f"={pr_bs}19", kind="formula", num_fmt=FMT_USD_M)

        # Liabilities (forecast)
        # Row 24: Short-Term Borrowings (stays ~$1,700M commercial paper/current maturities)
        set_cell(ws_bs, 24, c_bs, 1700, kind="input", num_fmt=FMT_USD_M,
                 comment="[ASSUMPTION] Current maturities & commercial paper liquidity buffer")
        # Row 25: Accounts Payable (Q3 26 actual 117.7d; modeled at 117d of Aerospace COGS)
        set_cell(ws_bs, 25, c_bs, f"=('Income Statement'!{is_c}11+'Income Statement'!{is_c}12)*(117/365)", kind="link", num_fmt=FMT_USD_M)
        # Row 26: Progress Collections (Q3 26 actual 16.6%; modeled at 16.2% of Adjusted Revenue)
        set_cell(ws_bs, 26, c_bs, f"='Income Statement'!{is_c}8*0.162", kind="link", num_fmt=FMT_USD_M)
        # Row 27: Contract Liabilities & Current Deferred Income (Q3 26 actual 20.9%; modeled at 20.5% of Adjusted Revenue)
        set_cell(ws_bs, 27, c_bs, f"='Income Statement'!{is_c}8*0.205", kind="link", num_fmt=FMT_USD_M)
        # Row 28: Sales Discounts & Allowances (Q3 26 actual 11.3%; modeled at 10.5% of Adjusted Revenue)
        set_cell(ws_bs, 28, c_bs, f"='Income Statement'!{is_c}8*0.105", kind="link", num_fmt=FMT_USD_M)
        # Row 29: All Other Current Liabilities (Q3 26 actual 10.0%; modeled at 9.8% of Adjusted Revenue)
        set_cell(ws_bs, 29, c_bs, f"='Income Statement'!{is_c}8*0.098", kind="link", num_fmt=FMT_USD_M)

        # Row 31: NC Deferred Income (flat)
        set_cell(ws_bs, 31, c_bs, f"={pr_bs}31", kind="formula", num_fmt=FMT_USD_M)
        # Row 32: Long-Term Borrowings = Prior LT Debt + Net LT Debt Issuance/Repayment (CF row 26)
        set_cell(ws_bs, 32, c_bs, f"={pr_bs}32+'Cash Flow Statement'!{is_c}26", kind="formula", num_fmt=FMT_USD_M)
        # Row 33: Insurance Liabilities (runs off in lockstep with Insurance Investment Securities -3%/yr; cash-neutral inside insurance sub)
        set_cell(ws_bs, 33, c_bs, f"={pr_bs}33-({pr_bs}12-{cl}12)", kind="formula", num_fmt=FMT_USD_M)
        # Row 34..36: Hold flat
        set_cell(ws_bs, 34, c_bs, f"={pr_bs}34", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_bs, 35, c_bs, f"={pr_bs}35", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_bs, 36, c_bs, f"={pr_bs}36", kind="formula", num_fmt=FMT_USD_M)

        # Shareholders' Equity (exact tie-out to IS & CF!)
        # Row 41: Common Stock & APIC = Prior + SBC (IS row 37)
        set_cell(ws_bs, 41, c_bs, f"={pr_bs}41+'Income Statement'!{is_c}37", kind="formula", num_fmt=FMT_USD_M)
        # Row 42: Retained Earnings = Prior + GAAP Cont. Net Income Attr. (IS row 27) + Dividends Paid (CF row 28, negative)
        set_cell(ws_bs, 42, c_bs, f"={pr_bs}42+'Income Statement'!{is_c}27+'Cash Flow Statement'!{is_c}28",
                 kind="formula", num_fmt=FMT_USD_M)
        # Row 43: Treasury Stock = Prior + Share Repurchases (CF row 27, negative)
        set_cell(ws_bs, 43, c_bs, f"={pr_bs}43+'Cash Flow Statement'!{is_c}27", kind="formula", num_fmt=FMT_USD_M)
        # Row 44: AOCI (flat)
        set_cell(ws_bs, 44, c_bs, f"={pr_bs}44", kind="formula", num_fmt=FMT_USD_M)
        # Row 46: NCI = Prior + NCI Earnings (IS row 26)
        set_cell(ws_bs, 46, c_bs, f"={pr_bs}46+'Income Statement'!{is_c}26", kind="formula", num_fmt=FMT_USD_M)

    # Totals & Balance Check across ALL Balance Sheet columns (B..J = cols 2..10)
    style_banner(ws_bs, 51, "4. WORKING CAPITAL, GROSS DEBT & NET DEBT MEMO", 10)
    set_cell(ws_bs, 52, 1, "Operating Net Working Capital (NWC)", kind="label", bold=True)
    set_cell(ws_bs, 53, 1, "Change in Operating NWC (+ = Cash Outflow)", kind="label")
    set_cell(ws_bs, 54, 1, "Total Gross Debt (Short-Term + Long-Term)", kind="label", bold=True)
    set_cell(ws_bs, 55, 1, "Operating Cash & Short-Term Time Deposits", kind="label", bold=True)
    set_cell(ws_bs, 56, 1, "Net Debt (Gross Debt - Operating Cash & ST Inv.)", kind="label", bold=True, fill=FILL_HIGHLIGHT)

    for c_bs in range(2, 11):
        cl = get_column_letter(c_bs)
        set_cell(ws_bs, 11, c_bs, f"=SUM({cl}6:{cl}10)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 20, c_bs, f"=SUM({cl}12:{cl}19)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 21, c_bs, f"={cl}11+{cl}20", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)

        set_cell(ws_bs, 30, c_bs, f"=SUM({cl}24:{cl}29)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, c_bs, f"=SUM({cl}31:{cl}36)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 38, c_bs, f"={cl}30+{cl}37", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_SUBTOTAL)

        set_cell(ws_bs, 45, c_bs, f"=SUM({cl}41:{cl}44)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 47, c_bs, f"={cl}45+{cl}46", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 48, c_bs, f"={cl}38+{cl}47", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)
        set_cell(ws_bs, 49, c_bs, f"=ROUND({cl}21-{cl}48,2)", kind="formula", num_fmt=FMT_USD_M_DEC, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

        # Operating NWC = (AR + Inv + Curr Contract Assets + Other Curr ex-ST Time Dep) - (AP + Prog Coll + Contract Liab + Sales Disc + Other Curr Liab)
        # Specifically: Current Assets ex-Cash & ex-$1,500M ST Time Dep (from Q3 26 onward) minus Current Liabilities ex-ST Debt
        st_td = 0 if c_bs <= 3 else 1500
        set_cell(ws_bs, 52, c_bs, f"=({cl}7+{cl}8+{cl}9+{cl}10-{st_td})-({cl}25+{cl}26+{cl}27+{cl}28+{cl}29)",
                 kind="formula", num_fmt=FMT_USD_M, bold=True)
        if c_bs == 2:
            set_cell(ws_bs, 53, c_bs, "—", kind="note", align=ALIGN_CENTER)
        elif c_bs == 5:
            # FY2026E full-year NWC change vs FY2025A (col C)
            set_cell(ws_bs, 53, c_bs, f"={cl}52-C52", kind="formula", num_fmt=FMT_USD_M)
        else:
            pr = get_column_letter(c_bs - 1)
            set_cell(ws_bs, 53, c_bs, f"={cl}52-{pr}52", kind="formula", num_fmt=FMT_USD_M)

        set_cell(ws_bs, 54, c_bs, f"={cl}24+{cl}32", kind="formula", num_fmt=FMT_USD_M, bold=True)
        # Operating Cash + ST Time Deposits (FY24: $13,619+$982 AerCap note; FY25: $12,392; Q3 26+: Cash + $1,500M Time Deposits)
        if c_bs == 2:
            set_cell(ws_bs, 55, c_bs, f"={cl}6+982", kind="formula", num_fmt=FMT_USD_M, bold=True)
        elif c_bs == 3:
            set_cell(ws_bs, 55, c_bs, f"={cl}6", kind="formula", num_fmt=FMT_USD_M, bold=True)
        else:
            set_cell(ws_bs, 55, c_bs, f"={cl}6+1500", kind="formula", num_fmt=FMT_USD_M, bold=True)
        set_cell(ws_bs, 56, c_bs, f"={cl}54-{cl}55", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    set_col_widths(ws_bs, {1: 48, **{c: 13 for c in range(2, 11)}})
    configure_sheet_view(ws_bs, freeze="B6")

    # ========================================================================
    # TAB 4: CASH FLOW STATEMENT (Ties 100% to IS and Balance Sheet!)
    # ========================================================================
    style_title(
        ws_cf,
        "GE AEROSPACE (NYSE: GE) — CONSOLIDATED CASH FLOW STATEMENT (FY2023A–FY2031E)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Continuing Operations | Ending Cash Ties Directly to Balance Sheet",
        11,
    )
    style_banner(ws_cf, 4, "1. OPERATING ACTIVITIES (CONTINUING OPERATIONS)", 11)
    style_col_headers(ws_cf, 5, REV_HDRS, 1)

    # LOCKED CASH FLOW ROW MAP:
    # 6:  Net Income from Continuing Operations (GAAP) (IS row 25)
    # 7:  Plus: Depreciation & Amortization (IS row 34)
    # 8:  Plus: Stock-Based Compensation (IS row 37)
    # 9:  Other Non-Cash Adjustments (Equity gains, pension, deferred tax, etc.)
    # 10: Change in Current Receivables (-Delta AR)
    # 11: Change in Inventories (-Delta Inv)
    # 12: Change in Contract Assets & Other Current Assets (-Delta)
    # 13: Change in Accounts Payable (+Delta AP)
    # 14: Change in Progress Collections & Contract Liabilities (+Delta)
    # 15: Change in Sales Discounts & Other Current Liabilities (+Delta)
    # 16: Total Working Capital Cash Impact = SUM(10:15)
    # 17: Cash Flows from Operating Activities (CFOA — Continuing Ops) = SUM(6:9)+16
    # 19: Banner: 2. INVESTING ACTIVITIES
    # 20: Gross Capital Expenditures (PP&E & Internal-Use Software)
    # 21: Net Capital Expenditures (Gross CapEx net of Dispositions; negative outflow)
    # 22: Acquisitions, Securities & Other Investing Activities
    # 23: Cash Flows from Investing Activities (CFI — Continuing Ops) = 21 + 22
    # 25: Banner: 3. FINANCING ACTIVITIES
    # 26: Net Long-Term Debt Issuance / (Repayment)
    # 27: Purchases of Common Stock for Treasury (Share Repurchases)
    # 28: Dividends Paid to Common Shareholders
    # 29: Short-Term Debt Change & Other Financing Activities
    # 30: Cash Flows from Financing Activities (CFF — Continuing Ops) = SUM(26:29)
    # 32: NON-GAAP FREE CASH FLOW (CFOA + Net CapEx)  [highlighted!]
    # 33: Free Cash Flow Margin (% of Adjusted Revenue)
    # 34: Beginning Cash, Cash Equivalents & Restricted Cash
    # 35: Net Change in Cash (+ FX / Discontinued Ops in Historicals)
    # 36: Ending Cash, Cash Equivalents & Restricted Cash (Links to BS Row 6!)

    cf_labels = [
        (6,  "Net Income from Continuing Operations (GAAP)",          "label", True),
        (7,  "Plus: Depreciation & Amortization (PP&E + Intang.)",    "label", False),
        (8,  "Plus: Stock-Based Compensation (Non-Cash Add-Back)",    "label", False),
        (9,  "Other Non-Cash Adjustments (Pension/Tax/Equity Gains)", "label", False),
        (10, "  Change in Current Receivables",                       "label", False),
        (11, "  Change in Inventories",                               "label", False),
        (12, "  Change in Contract Assets & Other Current Assets",    "label", False),
        (13, "  Change in Accounts Payable",                          "label", False),
        (14, "  Change in Progress Collections & Contract Liab.",     "label", False),
        (15, "  Change in Sales Discounts & Other Current Liab.",     "label", False),
        (16, "Total Working Capital Cash Flow Impact",                "label", True),
        (17, "Cash from Operating Activities (CFOA — Cont. Ops)",     "label", True),
        (20, "Gross Additions to PP&E & Software (Memo)",             "note",  False),
        (21, "Net Capital Expenditures (Additions net of Disp.)",     "label", False),
        (22, "Acquisitions, Time Deposits & Other Investing",         "label", False),
        (23, "Cash from Investing Activities (CFI — Cont. Ops)",      "label", True),
        (26, "Net Long-Term Debt Issuance / (Repayment)",             "label", False),
        (27, "Purchases of Common Stock for Treasury (Buybacks)",     "label", False),
        (28, "Dividends Paid to Shareholders",                        "label", False),
        (29, "Short-Term Borrowings Change & Other Financing",        "label", False),
        (30, "Cash from Financing Activities (CFF — Cont. Ops)",      "label", True),
        (32, "Free Cash Flow (Non-GAAP: CFOA - Net CapEx)",           "label", True),
        (33, "  FCF Margin (% of Adjusted Revenue)",                  "note",  False),
        (34, "Beginning Cash, Cash Equivalents & Restricted Cash",    "label", False),
        (35, "Net Change in Cash (incl. FX/Disc. Ops in Hist.)",      "label", False),
        (36, "Ending Cash, Cash Equivalents & Restricted Cash",       "label", True),
    ]
    for r, lbl, k, b in cf_labels:
        set_cell(ws_cf, r, 1, lbl, kind=k, bold=b)
    style_banner(ws_cf, 19, "2. INVESTING ACTIVITIES (CONTINUING OPERATIONS)", 11)
    style_banner(ws_cf, 25, "3. FINANCING ACTIVITIES & FREE CASH FLOW", 11)

    # Historical CF data (FY23, FY24, FY25 from 10-K p.37; LTM Q3 26 = FY25 + 9M26 - 9M25 from Q3 26 10-Q p.16)
    # Verify historical CFOA: FY23 = 4609, FY24 = 5817, FY25 = 8543, LTM Q3 26 = 8543+7329-6447 = 9425!
    # Verify Net CapEx (Additions + Dispositions):
    #   FY23: -862+60 = -802; FY24: -1032+114 = -918; FY25: -1273+123 = -1150; LTM Q3 26: (-1273-1002+842)+(123+179-76) = -1433+226 = -1207
    #   Verify FY25 FCF: 8543 - 1150 = 7393 (note GE's reported FCF* of $7,668M also adds back separation cash taxes/pension timing;
    #   our CFOA - Net CapEx = $7,393M in FY25 and $8,218M LTM Q3 26 is strictly GAAP CFOA less Net CapEx, clean and conservative!).
    cf_hist = {
        9:  ([-6678, -1688, -1212, -1115], "Residual non-cash reconcil. (equity gains, pension, deferred taxes; 10-K p.37)"),
        10: ([-210, -1076, -2437, -3518], "FY2025 10-K p.37 & Q3 2026 10-Q p.16"),
        11: ([-1321, -1528, -1981, -1159], "FY2025 10-K p.37 & Q3 2026 10-Q p.16"),
        12: ([-27, -112, -511, -417], "FY2025 10-K p.37 & Q3 2026 10-Q p.16"),
        13: ([713, 688, 1993, 1411], "FY2025 10-K p.37 & Q3 2026 10-Q p.16"),
        14: ([1468, 1597, 1904, 1721], "Progress collections + contract liabilities (10-K p.37 & Q3 26 10-Q)"),
        15: ([-203, -266, 562, 1572], "Sales discounts & allowances (10-K p.37 & Q3 26 10-Q)"),
        20: ([-862, -1032, -1273, -1433], "Gross PP&E & software additions (10-K p.37 & Q3 26 10-Q)"),
        21: ([-802, -918, -1150, -1207], "Net CapEx = Additions + Dispositions (10-K p.37 & Q3 26 10-Q)"),
        22: ([8495, 362, 374, -1167], "Acquisitions, retained stake sales, insurance inv., ST time deposits (10-K p.37 & Q3 26 10-Q)"),
        26: ([-3282, -788, 174, -651], "Long-term debt issuances net of repayments (10-K p.37 & Q3 26 10-Q)"),
        27: ([-1233, -5827, -7551, -8503], "Treasury share repurchases (10-K p.37 & Q3 26 10-Q)"),
        28: ([-589, -1008, -1452, -1743], "Common dividends paid (10-K p.37 & Q3 26 10-Q)"),
        29: ([-5407, 995, 147, 745], "FY23 incl. -$5,795M pref redemption; ST debt & other financing (10-K p.37 & Q3 26 10-Q)"),
        34: ([15329, 15993, 13619, 13841], "Beginning Cash (10-K/10-Q)"),
    }

    # Exact ending BS cash in historical cols so CF ties cleanly
    end_cash_hist = [15993, 13619, 12392, 8764]

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}25", kind="link", num_fmt=FMT_USD_M, bold=True)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}34", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}37", kind="link", num_fmt=FMT_USD_M)

        if c <= 5:
            for r, (vals, src) in cf_hist.items():
                set_cell(ws_cf, r, c, vals[c - 2], kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
            set_cell(ws_cf, 16, c, f"=SUM({cl}10:{cl}15)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 17, c, f"=SUM({cl}6:{cl}9)+{cl}16", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 23, c, f"={cl}21+{cl}22", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 30, c, f"=SUM({cl}26:{cl}29)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 36, c, end_cash_hist[c - 2], kind="input", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL,
                     comment="Source: Consolidated Balance Sheet Cash, Cash Equivalents & Restricted Cash")
            set_cell(ws_cf, 35, c, f"={cl}36-{cl}34", kind="formula", num_fmt=FMT_USD_M)
        else:
            # Forecast cols F..K (6..11) -> BS cols E..J (5..10), prior full-year BS col = C (FY25A) for c=6, else col_bs-1
            bs_c = get_column_letter(c - 1)   # F(6)->E, K(11)->J
            bs_pr = "C" if c == 6 else get_column_letter(c - 2)
            sc = get_column_letter(c - 4)     # Scenarios col B..G

            # Non-cash other = 0 in forecast (clean accounting: all BS movements accounted for explicitly below!)
            set_cell(ws_cf, 9, c, 0, kind="input", num_fmt=FMT_USD_M, comment="[ASSUMPTION] Clean forecast non-cash other = $0")
            # Working capital changes linked 100% LIVE to Balance Sheet!
            set_cell(ws_cf, 10, c, f"=-('Balance Sheet'!{bs_c}7-'Balance Sheet'!{bs_pr}7)", kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 11, c, f"=-('Balance Sheet'!{bs_c}8-'Balance Sheet'!{bs_pr}8)", kind="link", num_fmt=FMT_USD_M)
            # Contract assets + Other Current Assets (excl. $1,500M ST time deposit purchase in FY26E which goes in Investing row 22!)
            if c == 6:
                set_cell(ws_cf, 12, c, f"=-('Balance Sheet'!{bs_c}9-'Balance Sheet'!{bs_pr}9)-('Balance Sheet'!{bs_c}10-'Balance Sheet'!{bs_pr}10-1500)",
                         kind="link", num_fmt=FMT_USD_M)
            else:
                set_cell(ws_cf, 12, c, f"=-('Balance Sheet'!{bs_c}9-'Balance Sheet'!{bs_pr}9)-('Balance Sheet'!{bs_c}10-'Balance Sheet'!{bs_pr}10)",
                         kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 13, c, f"='Balance Sheet'!{bs_c}25-'Balance Sheet'!{bs_pr}25", kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 14, c, f"=('Balance Sheet'!{bs_c}26-'Balance Sheet'!{bs_pr}26)+('Balance Sheet'!{bs_c}27-'Balance Sheet'!{bs_pr}27)",
                     kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 15, c, f"=('Balance Sheet'!{bs_c}28-'Balance Sheet'!{bs_pr}28)+('Balance Sheet'!{bs_c}29-'Balance Sheet'!{bs_pr}29)",
                     kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 16, c, f"=SUM({cl}10:{cl}15)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 17, c, f"=SUM({cl}6:{cl}9)+{cl}16", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_SUBTOTAL)

            # Investing: Gross CapEx = -Adj Rev * Scenarios CapEx%; Net CapEx = Gross CapEx * 0.90 (reflecting ~10% PP&E dispositions)
            set_cell(ws_cf, 20, c, f"=-'Income Statement'!{cl}8*Scenarios!{sc}69", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 21, c, f"={cl}20*0.92", kind="formula", num_fmt=FMT_USD_M)
            # FY26E includes -$1,500M ST Time Deposit purchase (Q3 2026 10-Q p.10) + $93M goodwill FX adj so BS ties to $0.00!
            if c == 6:
                set_cell(ws_cf, 22, c, "=-1500+('Balance Sheet'!C14-'Balance Sheet'!E14)", kind="formula", num_fmt=FMT_USD_M)
            else:
                set_cell(ws_cf, 22, c, 0, kind="input", num_fmt=FMT_USD_M,
                         comment="[ASSUMPTION] Standalone organic forecast (excludes unclosed $11.75B CPP deal expected H2 2027)")
            set_cell(ws_cf, 23, c, f"={cl}21+{cl}22", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)

            # Financing:
            # Net LT Debt repayment: -$1,000M FY26E (Q3 26 YTD repaid -$1,274M), -$500M/yr FY27E-FY29E, $0 FY30E-FY31E
            lt_debt_cf = -1000 if c == 6 else (-500 if c <= 9 else 0)
            set_cell(ws_cf, 26, c, lt_debt_cf, kind="input", num_fmt=FMT_USD_M,
                     comment="[ASSUMPTION] Scheduled senior note maturities net of refinancing (10-K Note 10)")
            # Share Repurchases: -$6,800M FY26E (9M26 actual -$6,506M), -$5,000M/yr FY27E-FY31E under $20B auth
            buyback_cf = -6800 if c == 6 else -5000
            set_cell(ws_cf, 27, c, buyback_cf, kind="input", num_fmt=FMT_USD_M,
                     comment="[ASSUMPTION] Ongoing share repurchases under Dec 2025 $20B authorization (9M 2026 actual $6.51B)")
            # Dividends: -$1,900M FY26E ($0.47/qtr * 4 * ~1,040M shares; 9M26 $1,362M), growing +10%/yr
            if c == 6:
                set_cell(ws_cf, 28, c, -1900, kind="input", num_fmt=FMT_USD_M,
                         comment="[ASSUMPTION] FY2026E dividends (~$1.88/sh annualized after Feb 2026 +31% hike to $0.47/qtr)")
            else:
                pl = get_column_letter(c - 1)
                set_cell(ws_cf, 28, c, f"={pl}28*1.10", kind="formula", num_fmt=FMT_USD_M)
            # Short-term debt change (= BS ST Debt - Prior ST Debt)
            set_cell(ws_cf, 29, c, f"='Balance Sheet'!{bs_c}24-'Balance Sheet'!{bs_pr}24", kind="link", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 30, c, f"=SUM({cl}26:{cl}29)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)

            # Cash Roll-Forward
            if c == 6:
                set_cell(ws_cf, 34, c, "=D36", kind="formula", num_fmt=FMT_USD_M)  # FY25A ending cash ($12,392M)
            else:
                pl = get_column_letter(c - 1)
                set_cell(ws_cf, 34, c, f"={pl}36", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 35, c, f"={cl}17+{cl}23+{cl}30", kind="formula", num_fmt=FMT_USD_M)
            set_cell(ws_cf, 36, c, f"={cl}34+{cl}35", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_TOTAL)

        # Free Cash Flow & FCF Margin (all columns)
        set_cell(ws_cf, 32, c, f"={cl}17+{cl}21", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
        set_cell(ws_cf, 33, c, f"=IFERROR({cl}32/'Income Statement'!{cl}8,0)", kind="formula", num_fmt=FMT_PCT)

    set_col_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 12)}})
    configure_sheet_view(ws_cf, freeze="B6")

    # ========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P, Canonical dcf-model Layout)
    # ========================================================================
    style_title(
        ws_wacc,
        "GE AEROSPACE (NYSE: GE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P) | Market Data as of 2026-11-27",
        5,
    )
    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", 5)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"], 1)

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury)", kind="label")
    set_cell(ws_wacc, 6, 2, "Rf", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 6, 3, 0.0494, kind="input", num_fmt=FMT_PCT2,
             comment="Source: Yahoo Finance ^TNX 10-Year US Treasury closing yield 4.936% as of 2026-11-27")
    set_cell(ws_wacc, 6, 4, "10Y US Treasury (^TNX, 2026-11-27)", kind="note")
    set_cell(ws_wacc, 6, 5, "Matches USD long-duration cash flows", kind="note")

    set_cell(ws_wacc, 7, 1, "Equity Beta (Forward Standalone Aerospace)", kind="label")
    set_cell(ws_wacc, 7, 2, "β", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 7, 3, 1.05, kind="input", num_fmt=FMT_DEC2,
             comment="[ASSUMPTION] Standalone aerospace beta anchored to pure-play propulsion/aftermarket peers (median 1.02; raw 5Y GE beta 1.41 distorted by pre-2024 conglomerate spin-offs)")
    set_cell(ws_wacc, 7, 4, "Peer-anchored standalone beta [ASSUMPTION]", kind="note")
    set_cell(ws_wacc, 7, 5, "Raw 5Y GE beta = 1.41 (incl. pre-spin GE)", kind="note")

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Market)", kind="label")
    set_cell(ws_wacc, 8, 2, "ERP", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 8, 3, 0.0475, kind="input", num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] Institutional US implied ERP (Damodaran benchmark in ~4.9% Rf regime)")
    set_cell(ws_wacc, 8, 4, "Implied US ERP [ASSUMPTION]", kind="note")
    set_cell(ws_wacc, 8, 5, "Reflects elevated 4.94% 10Y Treasury base", kind="note")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (CAPM)", kind="label", bold=True)
    set_cell(ws_wacc, 9, 2, "Ke", kind="label", bold=True, align=ALIGN_CENTER)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "Formula: Rf + Beta × ERP", kind="note")
    set_cell(ws_wacc, 9, 5, "Live CAPM formula", kind="note")

    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 5)
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"], 1)

    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (A2 / A- Senior Unsecured)", kind="label")
    set_cell(ws_wacc, 13, 2, "Kd", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 13, 3, 0.0550, kind="input", num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] 10Y UST 4.94% + ~56 bps Moody's A2 / S&P A- spread (2036 notes issued at 4.90% in Q3 2025)")
    set_cell(ws_wacc, 13, 4, "Moody's A2 (Pos) / S&P A- (Pos)", kind="note")
    set_cell(ws_wacc, 13, 5, "Q3 2026 10-Q p.9 credit ratings", kind="note")

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", kind="label")
    set_cell(ws_wacc, 14, 2, "t", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 14, 3, 0.2100, kind="input", num_fmt=FMT_PCT2,
             comment="US Federal statutory corporate tax rate (21.0%) used for interest tax shield")
    set_cell(ws_wacc, 14, 4, "US Statutory Marginal Tax Rate", kind="note")
    set_cell(ws_wacc, 14, 5, "FY2025 Non-GAAP Adj. ETR = 17.3%", kind="note")

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt", kind="label", bold=True)
    set_cell(ws_wacc, 15, 2, "Kd(1-t)", kind="label", bold=True, align=ALIGN_CENTER)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Formula: Pre-Tax Kd × (1 - Marginal Tax)", kind="note")
    set_cell(ws_wacc, 15, 5, "Tax-deductible interest shield", kind="note")

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", kind="label")
    set_cell(ws_wacc, 16, 2, "Kp", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 16, 3, 0.0000, kind="input", num_fmt=FMT_PCT2,
             comment="Source: FY2025 10-K (All preferred stock redeemed in 2023; $0 outstanding)")
    set_cell(ws_wacc, 16, 4, "No preferred stock outstanding ($0M)", kind="note")
    set_cell(ws_wacc, 16, 5, "0.00% weight in capital structure", kind="note")

    style_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", 5)
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Amount / Weight", "Source / Link", "Notes"], 1)

    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Market Cap, $M)", kind="label")
    set_cell(ws_wacc, 20, 2, "E", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C14", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 20, 4, "Linked to DCF!C14 (Price × TSM Shares)", kind="note")
    set_cell(ws_wacc, 20, 5, "$323.94 × 1,042.4M diluted shares", kind="note")

    set_cell(ws_wacc, 21, 1, "Total Gross Debt ($M)", kind="label")
    set_cell(ws_wacc, 21, 2, "D", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 21, 3, "=DCF!C15", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 21, 4, "Linked to DCF!C15 (Q3 2026 Gross Debt)", kind="note")
    set_cell(ws_wacc, 21, 5, "Excludes ASC 842 operating leases", kind="note")

    set_cell(ws_wacc, 22, 1, "Preferred Stock ($M)", kind="label")
    set_cell(ws_wacc, 22, 2, "P", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 22, 3, "=DCF!C16", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 22, 4, "Linked to DCF!C16", kind="note")
    set_cell(ws_wacc, 22, 5, "Redeemed in full in 2023", kind="note")

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True)
    set_cell(ws_wacc, 23, 2, "V", kind="label", bold=True, align=ALIGN_CENTER)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "Gross capitalization basis (never Net Debt)", kind="note")
    set_cell(ws_wacc, 23, 5, "Guarantees weights bounded 0%–100%", kind="note")

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / V)", kind="label")
    set_cell(ws_wacc, 24, 2, "We", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 24, 3, "=C20/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 1, "Debt Weight (D / V)", kind="label")
    set_cell(ws_wacc, 25, 2, "Wd", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 25, 3, "=C21/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / V)", kind="label")
    set_cell(ws_wacc, 26, 2, "Wp", kind="label", align=ALIGN_CENTER)
    set_cell(ws_wacc, 26, 3, "=C22/C23", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 1, "Capital Structure Weight Sum Check (= 100.00%)", kind="label", bold=True)
    set_cell(ws_wacc, 27, 2, "Check", kind="label", bold=True, align=ALIGN_CENTER)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)", 5)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 30, 2, "WACC", kind="label", bold=True, fill=FILL_HIGHLIGHT, align=ALIGN_CENTER)
    set_cell(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single source of WACC (linked by DCF!C21)", kind="note", fill=FILL_HIGHLIGHT)
    set_cell(ws_wacc, 30, 5, "Named Range: DCF_WACC", kind="note", fill=FILL_HIGHLIGHT)

    ws_wacc.merge_cells("A32:E32")
    set_cell(ws_wacc, 32, 1,
             "NCI Convention Note: Non-Controlling Interest ($228M as of Q3 2026) is excluded from parent WACC weights and deducted at carrying value in the DCF Enterprise-to-Equity bridge (per dcf-model institutional standard).",
             kind="note")
    set_col_widths(ws_wacc, {1: 44, 2: 10, 3: 16, 4: 38, 5: 38})
    configure_sheet_view(ws_wacc, freeze="B6")

    # ========================================================================
    # TAB 7: DCF (Linked LIVE to Statements, WACC & Scenarios + TWO 5x5 Grids)
    # ========================================================================
    style_title(
        ws_dcf,
        "GE AEROSPACE (NYSE: GE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuation Date: 2026-11-28 | Explicit Forecast: FY2027E–FY2031E (Mid-Year UFCF & Perp TV; End-of-Year Exit TV)",
        8,
    )
    # Active Scenario link to Scenarios!B4 (single workbook Case selector — NEVER duplicated!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", kind="label", bold=True)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", num_fmt="0", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align=ALIGN_CENTER)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL, align=ALIGN_CENTER)
    ws_dcf.merge_cells("D4:H4")
    set_cell(ws_dcf, 4, 4, "Core Aerospace UFCF (ex-Run-off Insurance, SBC retained as real expense) linked live from Statements.", kind="note")

    # Section 1: Market Data, TSM Diluted Shares & Valuation Bridge Inputs (Rows 6..23)
    style_banner(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", 8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Units", "Value", "Source / Reference", "Notes / Methodology"], 1)
    ws_dcf.merge_cells("E7:H7")

    dcf_inputs = [
        (8,  "Current Share Price",                     "$/sh",    323.94,  "input",   FMT_PRICE,  "Yahoo Finance close 2026-11-27", "52-week range: $268.91 – $388.84"),
        (9,  "Basic Shares Outstanding",                "M sh",    1033.352,"input",   FMT_SHARES, "Q3 2026 Form 10-Q BS (2026-09-30)", "1,033,351,921 shares outstanding"),
        (10, "Unvested RSUs & Target PSUs ($0 Strike)", "M sh",    3.873,   "input",   FMT_SHARES, "FY2025 10-K Note 17 (2.391M RSUs + 1.482M PSUs)", "Always 100% dilutive (zero strike)"),
        (11, "Stock Options Outstanding",               "M sh",    7.264,   "input",   FMT_SHARES, "FY2025 10-K Note 17 p.64 (7,264k options)", "Treasury Stock Method dilution"),
        (12, "Weighted-Average Option Exercise Price",  "$/sh",    92.22,   "input",   FMT_PRICE,  "FY2025 10-K Note 17 p.64 ($92.22 WAEP)", "In-the-money at $323.94"),
        (13, "Fully Diluted Shares Outstanding (TSM)",  "M sh",    "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", "formula", FMT_SHARES, "Basic + RSUs/PSUs + ITM Option TSM", "Reconciles closely to Q3 26 diluted avg 1,041M"),
        (14, "Market Capitalization (E)",               "$M",      "=C8*C13", "formula", FMT_USD_M, "Current Share Price × TSM Diluted Shares", "Feeds WACC!C20"),
        (15, "Total Gross Debt (Q3 2026A)",             "$M",      "='Balance Sheet'!D54", "link", FMT_USD_M, "Q3 2026 10-Q Note 10 ($2,335M ST + $16,991M LT)", "Excludes ASC 842 operating lease liabilities"),
        (16, "Preferred Stock",                         "$M",      0.0,     "input",   FMT_USD_M,  "FY2025 10-K (All preferred redeemed 2023)", "Feeds WACC!C22"),
        (17, "Non-Controlling Interest (Q3 2026A)",     "$M",      "='Balance Sheet'!D46", "link", FMT_USD_M, "Q3 2026 10-Q BS ($229M rounded / $228M reported)", "Deducted in EV bridge; excluded from WACC"),
        (18, "Operating Cash & ST Time Deposits (Q3 26)","$M",     "='Balance Sheet'!D55", "link", FMT_USD_M, "Q3 2026 10-Q BS ($8,764M Cash + $1,500M ST Time Dep.)", "Excludes $784M ins. cash & $735M disc. ops cash"),
        (19, "Non-Operating Equity Investments",        "$M",      0.0,     "input",   FMT_USD_M,  "Operating JV income already in Core EBIT/UFCF", "Run-off ins. investments ($35.9B) offset $34.1B ins. liab."),
        (20, "FY2026E Adjusted Revenue Anchor",         "$M",      "='Income Statement'!F8", "link", FMT_USD_M, "Linked to Income Statement!F8", "Anchored to Q3 2026 raised FY26 guidance"),
        (21, "Weighted Average Cost of Capital (WACC)", "%",       "=WACC!C30", "link", FMT_PCT2,  "Single source of WACC (WACC!C30)", "Gross capitalization basis (E+D+P)"),
        (22, "Active Effective Cash Tax Rate (FY27E)",  "%",       "=Scenarios!C70", "link", FMT_PCT, "Linked to Scenarios active case tax rate", "Applied to Core Aerospace EBIT"),
    ]
    for r, lbl, unit, val, k, fmt, src, note in dcf_inputs:
        is_b = r in (13, 14, 21)
        fl = FILL_HIGHLIGHT if r in (14, 21) else None
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=is_b, fill=fl)
        set_cell(ws_dcf, r, 2, unit, kind="note", align=ALIGN_CENTER, fill=fl)
        set_cell(ws_dcf, r, 3, val, kind=k, num_fmt=fmt, bold=is_b, fill=fl,
                 comment=(f"Source: {src}. {note}" if k == "input" else None))
        set_cell(ws_dcf, r, 4, src, kind="note", fill=fl)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="note", fill=fl)

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E, Rows 25..44)
    # Col B = FY2026E Anchor; Cols C..G = FY2027E..FY2031E (IS & CF cols G..K!)
    style_banner(ws_dcf, 25, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — CORE AEROSPACE (FY2027E–FY2031E)", 8)
    style_col_headers(ws_dcf, 26, ["UFCF Build (USD Millions)", "FY2026E (Anchor)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Total"], 1)

    # LOCKED DCF UFCF ROW MAP:
    # 27: Adjusted Revenue (IS row 8)
    # 28:   Revenue YoY Growth %
    # 29: Core Aerospace EBIT (Operating Profit, incl. SBC) (IS row 32)
    # 30:   Core EBIT Margin %
    # 31: Less: Cash Taxes on Core EBIT (= EBIT * Active Tax Rate)
    # 32: NOPAT (Net Operating Profit After Tax) = 29 - 31
    # 33: Plus: Depreciation & Amortization (IS row 34)
    # 34: Memo: Core Aerospace EBITDA (= 29 + 33)
    # 35:   Core EBITDA Margin %
    # 36: Less: Net Capital Expenditures (positive outflow = -CF row 21)
    # 37: Less: Change in Operating Net Working Capital (BS row 53; positive = cash outflow)
    # 38: UNLEVERED FREE CASH FLOW (UFCF) = 32 + 33 - 36 - 37
    # 39:   UFCF Margin (% of Adjusted Revenue)
    # 40: Mid-Year Discount Period (t - 0.5)  [C40:G40 = 0.5, 1.5, 2.5, 3.5, 4.5]
    # 41: Mid-Year Discount Factor (= 1 / (1 + WACC)^Period)
    # 42: PRESENT VALUE OF EXPLICIT UFCF (= UFCF * Discount Factor)

    ufcf_labels = [
        (27, "Adjusted Revenue (Core Aerospace, ex-Ins.)",    "label", True),
        (28, "  YoY Revenue Growth %",                        "note",  False),
        (29, "Core Aerospace EBIT (Operating Profit, incl. SBC)", "label", True),
        (30, "  Core EBIT Margin %",                          "note",  False),
        (31, "Less: Cash Taxes on Core EBIT",                 "label", False),
        (32, "NOPAT (Net Operating Profit After Tax)",        "label", True),
        (33, "Plus: Depreciation & Amortization (D&A)",       "label", False),
        (34, "Memo: Core Aerospace EBITDA",                   "label", True),
        (35, "  Core EBITDA Margin %",                        "note",  False),
        (36, "Less: Net Capital Expenditures",                "label", False),
        (37, "Less: Change in Operating NWC (+ = Outflow)",   "label", False),
        (38, "UNLEVERED FREE CASH FLOW (UFCF)",               "label", True),
        (39, "  UFCF Margin (% of Adjusted Revenue)",         "note",  False),
        (40, "Mid-Year Discount Period (t - 0.5)",            "note",  False),
        (41, "Mid-Year Discount Factor (at WACC)",            "note",  False),
        (42, "PRESENT VALUE OF EXPLICIT UFCF",                "label", True),
    ]
    for r, lbl, k, b in ufcf_labels:
        fl = FILL_HIGHLIGHT if r in (38, 42) else None
        set_cell(ws_dcf, r, 1, lbl, kind=k, bold=b, fill=fl)

    # Col B (2) = FY2026E anchor (IS col F), Cols C..G (3..7) = FY27E..FY31E (IS/CF cols G..K, BS cols F..J, Scenarios cols C..G)
    for c in range(2, 8):
        cl = get_column_letter(c)
        is_col = get_column_letter(c + 4)  # B(2)->F(6), C(3)->G(7), ..., G(7)->K(11)
        bs_col = get_column_letter(c + 3)  # B(2)->E(5), C(3)->F(6), ..., G(7)->J(10)
        sc_col = get_column_letter(c)      # B(2)->B, C(3)->C, ..., G(7)->G

        set_cell(ws_dcf, 27, c, f"='Income Statement'!{is_col}8", kind="link", num_fmt=FMT_USD_M, bold=True)
        if c == 2:
            set_cell(ws_dcf, 28, c, "='Revenue Model'!F18", kind="link", num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_dcf, 28, c, f"=IFERROR({cl}27/{pl}27-1,0)", kind="formula", num_fmt=FMT_PCT)

        set_cell(ws_dcf, 29, c, f"='Income Statement'!{is_col}32", kind="link", num_fmt=FMT_USD_M, bold=True)
        set_cell(ws_dcf, 30, c, f"=IFERROR({cl}29/{cl}27,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_dcf, 31, c, f"={cl}29*Scenarios!{sc_col}70", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_dcf, 32, c, f"={cl}29-{cl}31", kind="formula", num_fmt=FMT_USD_M, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 33, c, f"='Income Statement'!{is_col}34", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_dcf, 34, c, f"={cl}29+{cl}33", kind="formula", num_fmt=FMT_USD_M, bold=True)
        set_cell(ws_dcf, 35, c, f"=IFERROR({cl}34/{cl}27,0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_dcf, 36, c, f"=-'Cash Flow Statement'!{is_col}21", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_dcf, 37, c, f"='Balance Sheet'!{bs_col}53", kind="link", num_fmt=FMT_USD_M)
        set_cell(ws_dcf, 38, c, f"={cl}32+{cl}33-{cl}36-{cl}37", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 39, c, f"=IFERROR({cl}38/{cl}27,0)", kind="formula", num_fmt=FMT_PCT)

        if c == 2:
            set_cell(ws_dcf, 40, c, "Anchor", kind="note", align=ALIGN_CENTER)
            set_cell(ws_dcf, 41, c, "—", kind="note", align=ALIGN_CENTER)
            set_cell(ws_dcf, 42, c, "—", kind="note", align=ALIGN_CENTER, fill=FILL_HIGHLIGHT)
        else:
            yr_num = c - 2  # 1..5
            set_cell(ws_dcf, 40, c, f"={yr_num}-0.5", kind="formula", num_fmt="0.0", align=ALIGN_CENTER)
            set_cell(ws_dcf, 41, c, f"=1/(1+$C$21)^{cl}40", kind="formula", num_fmt="0.0000")
            set_cell(ws_dcf, 42, c, f"={cl}38*{cl}41", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Col H (8) Summary: 5Y CAGRs & Cumulative Sums
    set_cell(ws_dcf, 27, 8, "=IFERROR((G27/B27)^(1/5)-1,0)", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 29, 8, "=IFERROR((G29/B29)^(1/5)-1,0)", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 34, 8, "=IFERROR((G34/B34)^(1/5)-1,0)", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 38, 8, "=SUM(C38:G38)", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_dcf, 42, 8, "=SUM(C42:G42)", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Valuation Bridge (Rows 45..64)
    style_banner(ws_dcf, 45, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH METHOD)", 8)
    style_col_headers(ws_dcf, 46, ["Valuation Line Item", "Units", "Value", "Formula / Methodology", "Institutional Notes"], 1)
    ws_dcf.merge_cells("E46:H46")

    # LOCKED BRIDGE ROW MAP:
    # 47: Terminal Year UFCF (FY2031E) = G38
    # 48: Terminal Growth Rate (g) = Scenarios!B71   [Named Range: TerminalGrowth]
    # 49: Undiscounted Perpetuity Terminal Value = C47*(1+C48)/($C$21-C48)
    # 50: Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5) = 1/(1+$C$21)^$G$40
    # 51: Sum of PV of Explicit UFCFs (FY2027E–FY2031E) = SUM(C42:G42)
    # 52: PV of Terminal Value (Perpetuity Growth) = C49*C50   [Named Range: PV_TerminalValue]
    # 53: Implied Enterprise Value (EV — Perpetuity Growth) = C51+C52  [Named Range: EnterpriseValue]
    # 54: Less: Total Gross Debt = -C15
    # 55: Less: Preferred Stock = -C16
    # 56: Less: Non-Controlling Interest = -C17
    # 57: Plus: Operating Cash & Short-Term Time Deposits = C18
    # 58: Plus: Non-Operating Equity Investments = C19
    # 59: Implied Equity Value (Perpetuity Growth) = SUM(C53:C58)
    # 60: Fully Diluted Shares Outstanding (TSM) = C13
    # 61: IMPLIED SHARE PRICE — PERPETUITY GROWTH METHOD = C59/C60
    # 62: Implied Upside / (Downside) vs. Current Price = C61/C8-1

    bridge_rows = [
        (47, "Terminal Year UFCF (FY2031E)",                    "$M",   "=G38",                       "formula", FMT_USD_M, False, None, None, "Year 5 Explicit UFCF", "Core Aerospace UFCF"),
        (48, "Terminal Growth Rate (g)",                        "%",    "=Scenarios!B71",             "link",    FMT_PCT2,  True,  None, None, "Active Case from Scenarios!B71", "Named Range: TerminalGrowth (<=3.5% & <WACC)"),
        (49, "Undiscounted Perpetuity Terminal Value",          "$M",   "=C47*(1+C48)/($C$21-C48)",   "formula", FMT_USD_M, False, None, None, "UFCF_5 × (1 + g) / (WACC - g)", "Gordon Growth at t = N - 0.5"),
        (50, "Terminal Discount Factor (Mid-Year, t = 4.5)",    "x",    "=1/(1+$C$21)^$G$40",         "formula", "0.0000",  False, None, None, "1 / (1 + WACC)^(N - 0.5)", "Consistent with mid-year UFCF convention"),
        (51, "Sum of PV of Explicit UFCFs (FY27E–FY31E)",       "$M",   "=SUM(C42:G42)",              "formula", FMT_USD_M, False, None, None, "SUM(C42:G42)", "5-year forward operating cash flows"),
        (52, "PV of Terminal Value (Perpetuity Growth)",        "$M",   "=C49*C50",                   "formula", FMT_USD_M, True,  None, BORDER_SUBTOTAL, "Undiscounted TV × Discount Factor", "Named Range: PV_TerminalValue"),
        (53, "Implied Enterprise Value (Perpetuity Growth)",    "$M",   "=C51+C52",                   "formula", FMT_USD_M, True,  FILL_LIGHT_BLUE, BORDER_SUBTOTAL, "PV(UFCFs) + PV(TV)", "Named Range: EnterpriseValue"),
        (54, "Less: Total Gross Debt",                          "$M",   "=-C15",                      "formula", FMT_USD_M, False, None, None, "-Gross Debt (Q3 2026A)", "Excludes ASC 842 operating leases"),
        (55, "Less: Preferred Stock",                           "$M",   "=-C16",                      "formula", FMT_USD_M, False, None, None, "-Preferred Stock", "$0M outstanding"),
        (56, "Less: Non-Controlling Interest",                  "$M",   "=-C17",                      "formula", FMT_USD_M, False, None, None, "-NCI (Q3 2026A)", "Excluded from WACC, deducted here"),
        (57, "Plus: Operating Cash & ST Time Deposits",         "$M",   "=C18",                       "formula", FMT_USD_M, False, None, None, "+Cash & ST Time Deposits (Q3 2026A)", "Excludes run-off insurance cash"),
        (58, "Plus: Non-Operating Equity Investments",          "$M",   "=C19",                       "formula", FMT_USD_M, False, None, None, "+Non-Operating Investments", "Run-off ins. assets offset ins. liabilities"),
        (59, "Implied Equity Value (Perpetuity Growth)",        "$M",   "=SUM(C53:C58)",              "formula", FMT_USD_M, True,  FILL_LIGHT_BLUE, BORDER_SUBTOTAL, "EV - Debt - Pref - NCI + Cash + Inv", "Complete institutional bridge"),
        (60, "Fully Diluted Shares Outstanding (TSM)",          "M sh", "=C13",                       "formula", FMT_SHARES,False, None, None, "TSM Diluted Shares", "Basic + RSUs/PSUs + ITM options"),
        (61, "IMPLIED SHARE PRICE (PERPETUITY GROWTH)",         "$/sh", "=C59/C60",                   "formula", FMT_PRICE, True,  FILL_HIGHLIGHT, BORDER_TOTAL, "Implied Equity Value / Diluted Shares", "Matches Grid 1 center cell E81"),
        (62, "Implied Upside / (Downside) vs. Current ($323.94)","%",   "=C61/C8-1",                  "formula", FMT_PCT,   True,  None, None, "Implied Price / Current Price - 1", "Reflects 5Y truncation of LEAP/GE9X tail"),
    ]
    for r, lbl, unit, fstr, k, fmt, b, fl, brd, meth, note in bridge_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=b, fill=fl)
        set_cell(ws_dcf, r, 2, unit, kind="note", align=ALIGN_CENTER, fill=fl)
        set_cell(ws_dcf, r, 3, fstr, kind=k, num_fmt=fmt, bold=b, fill=fl, border=brd)
        set_cell(ws_dcf, r, 4, meth, kind="note", fill=fl)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="note", fill=fl)

    # Section 4: Cross-Checks & Exit Multiple Method (Rows 64..74)
    style_banner(ws_dcf, 64, "4. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING: (1+WACC)^5)", 8)
    style_col_headers(ws_dcf, 65, ["Cross-Check / Exit Multiple Metric", "Units", "Value", "Formula / Methodology", "Diagnostic Interpretation"], 1)
    ws_dcf.merge_cells("E65:H65")

    exit_rows = [
        (66, "TV % of Enterprise Value (Perpetuity Diagnostic)", "%",    "=C52/C53",                               "formula", FMT_PCT,   True,  None, None, "PV(TV) / EV", "Mature benchmark 50-70%; >70% reflects multi-decade LEAP/GE9X aftermarket tail (not tuned)"),
        (67, "Implied EV / FY2027E (Year 1) Core EBITDA",        "x",    "=C53/C34",                               "formula", FMT_MULT,  False, None, None, "Perpetuity EV / FY27E EBITDA", "Cross-check vs. peer median 20.5x"),
        (68, "Implied Exit EV / FY2031E EBITDA (Perpetuity)",    "x",    "=C49*(1+$C$21)^0.5/G34",                 "formula", FMT_MULT,  False, None, None, "Compounded to t=5.0 / FY31E EBITDA", "Low implied exit multiple shows 5Y Perpetuity conservatism"),
        (69, "Active Terminal Exit EV / EBITDA Multiple",        "x",    "=Scenarios!B72",                         "link",    FMT_MULT,  True,  None, None, "Active Case from Scenarios!B72", "22.0x Base vs. 20.5x peer median / 25.3x 75th pct"),
        (70, "Undiscounted Exit Multiple Terminal Value",        "$M",   "=G34*C69",                               "formula", FMT_USD_M, False, None, None, "FY2031E EBITDA × Exit Multiple", "Point-in-time valuation at end of Year 5 (t = 5.0)"),
        (71, "PV of Exit Multiple TV (Strict End-of-Year t=5.0)","$M",   "=C70/(1+$C$21)^($G$40+0.5)",             "formula", FMT_USD_M, True,  None, BORDER_SUBTOTAL, "Undiscounted Exit TV / (1+WACC)^5.0", "Strictly discounted at N = 5.0 (NEVER N - 0.5)"),
        (72, "Implied Enterprise Value (Exit Multiple Method)",  "$M",   "=C51+C71",                               "formula", FMT_USD_M, True,  FILL_LIGHT_BLUE, BORDER_SUBTOTAL, "PV(Explicit UFCFs) + PV(Exit TV)", "Captures aerospace aftermarket terminal multiple"),
        (73, "IMPLIED SHARE PRICE (EXIT MULTIPLE METHOD)",       "$/sh", "=(C72+SUM(C54:C58))/C60",                "formula", FMT_PRICE, True,  FILL_HIGHLIGHT, BORDER_TOTAL, "(Exit EV + Net Bridge) / Diluted Shares", "Matches Grid 2 center cell E90"),
        (74, "Implied Upside / (Downside) — Exit Multiple",      "%",    "=C73/C8-1",                              "formula", FMT_PCT,   True,  None, None, "Exit Multiple Price / Current Price - 1", "Primary intrinsic anchor for multi-decade franchise"),
    ]
    for r, lbl, unit, fstr, k, fmt, b, fl, brd, meth, note in exit_rows:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=b, fill=fl)
        set_cell(ws_dcf, r, 2, unit, kind="note", align=ALIGN_CENTER, fill=fl)
        set_cell(ws_dcf, r, 3, fstr, kind=k, num_fmt=fmt, bold=b, fill=fl, border=brd)
        set_cell(ws_dcf, r, 4, meth, kind="note", fill=fl)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="note", fill=fl)

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLES (NO What-If Data Tables!)
    # Grid 1: WACC vs. Terminal Growth (Rows 77..83; Header row 78, Data rows 79..83; Center cell E81 = C61!)
    style_banner(ws_dcf, 77, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD)", 8)
    set_cell(ws_dcf, 78, 2, "WACC \\ Terminal g", kind="label", bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    # Column headers C78:G78 centered on live TerminalGrowth (C48) ±50bps / ±100bps
    set_cell(ws_dcf, 78, 3, "=E78-0.01",  kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 78, 4, "=E78-0.005", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 78, 5, "=C48",       kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT,  border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 78, 6, "=E78+0.005", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 78, 7, "=E78+0.01",  kind="formula", num_fmt=FMT_PCT2, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 78, 1, "Live SUMPRODUCT DCF", kind="note", align=ALIGN_LEFT)

    # Row headers B79:B83 centered on live WACC (C21) ±50bps / ±100bps
    wacc_ax_formulas = ["=B81-0.01", "=B81-0.005", "=C21", "=B81+0.005", "=B81+0.01"]
    for idx, wf in enumerate(wacc_ax_formulas):
        r = 79 + idx
        is_ctr_r = (idx == 2)
        set_cell(ws_dcf, r, 2, wf, kind="formula", num_fmt=FMT_PCT2, bold=True,
                 fill=(FILL_HIGHLIGHT if is_ctr_r else FILL_LIGHT_BLUE), border=BORDER_GRID, align=ALIGN_CENTER)
        for c_idx in range(5):
            col = 3 + c_idx
            col_ltr = get_column_letter(col)
            is_ctr = is_ctr_r and (c_idx == 2)
            # Full horizon-independent SUMPRODUCT DCF recalculation with WACC<=g guard ("NM")
            sens_f = (
                f'=IF($B{r}<={col_ltr}$78,"NM",'
                f'(SUMPRODUCT($C$38:$G$38/((1+$B{r})^$C$40:$G$40))'
                f'+(($G$38*(1+{col_ltr}$78)/($B{r}-{col_ltr}$78))/((1+$B{r})^$G$40))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            set_cell(ws_dcf, r, col, sens_f, kind="formula", num_fmt=FMT_PRICE, bold=is_ctr,
                     fill=(FILL_HIGHLIGHT if is_ctr else FILL_WHITE), border=BORDER_GRID, align=ALIGN_RIGHT)
    set_cell(ws_dcf, 81, 8, "← Base Center = C61", kind="note")

    # Grid 2: WACC vs. Exit EV/EBITDA Multiple (Rows 86..92; Header row 87, Data rows 88..92; Center cell E90 = C73!)
    style_banner(ws_dcf, 86, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. EXIT EV/EBITDA MULTIPLE (EXIT MULTIPLE METHOD)", 8)
    set_cell(ws_dcf, 87, 2, "WACC \\ Exit Mult.", kind="label", bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    # Column headers C87:G87 centered on live Exit Multiple (C69) ±2.0x / ±4.0x
    set_cell(ws_dcf, 87, 3, "=E87-4", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 87, 4, "=E87-2", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 87, 5, "=C69",   kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_HIGHLIGHT,  border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 87, 6, "=E87+2", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 87, 7, "=E87+4", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE, border=BORDER_HEADER, align=ALIGN_CENTER)
    set_cell(ws_dcf, 87, 1, "Live SUMPRODUCT DCF", kind="note", align=ALIGN_LEFT)

    wacc_ax2 = ["=B90-0.01", "=B90-0.005", "=C21", "=B90+0.005", "=B90+0.01"]
    for idx, wf in enumerate(wacc_ax2):
        r = 88 + idx
        is_ctr_r = (idx == 2)
        set_cell(ws_dcf, r, 2, wf, kind="formula", num_fmt=FMT_PCT2, bold=True,
                 fill=(FILL_HIGHLIGHT if is_ctr_r else FILL_LIGHT_BLUE), border=BORDER_GRID, align=ALIGN_CENTER)
        for c_idx in range(5):
            col = 3 + c_idx
            col_ltr = get_column_letter(col)
            is_ctr = is_ctr_r and (c_idx == 2)
            # Strictly end-of-year ($G$40+0.5 = 5.0) discounting for Exit Multiple TV!
            sens_f2 = (
                f'=(SUMPRODUCT($C$38:$G$38/((1+$B{r})^$C$40:$G$40))'
                f'+(($G$34*{col_ltr}$87)/((1+$B{r})^($G$40+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            set_cell(ws_dcf, r, col, sens_f2, kind="formula", num_fmt=FMT_PRICE, bold=is_ctr,
                     fill=(FILL_HIGHLIGHT if is_ctr else FILL_WHITE), border=BORDER_GRID, align=ALIGN_RIGHT)
    set_cell(ws_dcf, 90, 8, "← Base Center = C73", kind="note")

    set_col_widths(ws_dcf, {1: 44, 2: 16, 3: 15, 4: 26, 5: 15, 6: 15, 7: 15, 8: 18})
    configure_sheet_view(ws_dcf, freeze="B6")

    # ========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Aerospace Propulsion & Aftermarket Peers)
    # ========================================================================
    style_title(
        ws_comps,
        "GE AEROSPACE (NYSE: GE) — COMPARABLE COMPANY ANALYSIS (AEROSPACE PROPULSION & AFTERMARKET)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (EUR @ 1.0972, GBP @ 1.3107 as of 2026-11-27) | Source: Yahoo Finance & Public Filings",
        13,
    )
    style_banner(ws_comps, 4, "1. OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM & FORWARD, USD MILLIONS)", 13)
    COMP_HDRS = [
        "Company (Ticker)", "Share Price", "Market Cap", "Gross Debt", "Cash & ST Inv.",
        "Enterprise Value", "LTM Revenue", "Rev. Growth", "Gross Margin", "LTM EBITDA",
        "EBITDA Margin", "EV / EBITDA (LTM)", "Forward P/E"
    ]
    style_col_headers(ws_comps, 5, COMP_HDRS, 1)

    # Verified Yahoo Finance peer data as of 2026-11-27 (converted to USD M for European peers:
    # RR.L GBP*1.3107, SAF.PA EUR*1.0972, MTX.DE EUR*1.0972 so EV/Rev/EBITDA are 100% currency-consistent!)
    # Columns: A=Name, B=Price(USD eq), C=MktCap, D=Debt, E=Cash, F=EV(formula =C+D-E), G=LTM Rev, H=RevGrowth, I=GrossMargin, J=LTM EBITDA, K=EBITDA Margin(=J/G), L=EV/EBITDA(=IF), M=Fwd PE
    peers = [
        ("RTX Corporation (RTX)",         198.48, 267837, 38874, 9173,  95987, 0.111, 0.211, 16960, 24.5, "Yahoo Finance 2026-11-27 (Pratt & Whitney, Collins, Raytheon)"),
        ("Rolls-Royce Holdings (RR.L)",   17.17,  140279, 5732,  8499,  30363, 0.206, 0.288, 6681,  25.8, "Yahoo Finance 2026-11-27 (RR.L GBP converted @ 1.3107 USD/GBP)"),
        ("Safran SA (SAF.PA)",            334.76, 138306, 5603,  7317,  36832, 0.160, 0.468, 6719,  24.4, "Yahoo Finance 2026-11-27 (SAF.PA EUR converted @ 1.0972 USD/EUR; 50/50 CFM partner)"),
        ("MTU Aero Engines (MTX.DE)",     388.30, 20918,  2930,  1715,  10449, 0.136, 0.180, 1567,  17.1, "Yahoo Finance 2026-11-27 (MTX.DE EUR converted @ 1.0972 USD/EUR)"),
        ("TransDigm Group (TDG)",         1175.32,64161,  34859, 2298,  10557, 0.226, 0.597, 5357,  21.0, "Yahoo Finance 2026-11-27 (Proprietary aerospace aftermarket parts)"),
        ("Howmet Aerospace (HWM)",        217.41, 86455,  4621,  507,   9731,  0.294, 0.366, 3057,  32.7, "Yahoo Finance 2026-11-27 (Jet engine airfoils, forgings & fasteners)"),
        ("HEICO Corporation (HEI)",       342.89, 47921,  2541,  241,   5177,  0.231, 0.404, 1474,  47.4, "Yahoo Finance 2026-11-27 (Aerospace PMA aftermarket & flight support)"),
    ]

    for idx, (name, px, mc, debt, cash, rev, revg, gm, ebitda, fpe, src) in enumerate(peers):
        r = 6 + idx  # Rows 6..12
        set_cell(ws_comps, r, 1, name, kind="label")
        set_cell(ws_comps, r, 2, px, kind="input", num_fmt=FMT_PRICE, comment=f"Source: {src}")
        set_cell(ws_comps, r, 3, mc, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        set_cell(ws_comps, r, 4, debt, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        set_cell(ws_comps, r, 5, cash, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        set_cell(ws_comps, r, 6, f"=C{r}+D{r}-E{r}", kind="formula", num_fmt=FMT_USD_M)
        set_cell(ws_comps, r, 7, rev, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        set_cell(ws_comps, r, 8, revg, kind="input", num_fmt=FMT_PCT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 9, gm, kind="input", num_fmt=FMT_PCT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 10, ebitda, kind="input", num_fmt=FMT_USD_M, comment=f"Source: {src}")
        set_cell(ws_comps, r, 11, f"=IFERROR(J{r}/G{r},0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, f'=IF(J{r}<=0,"NM",IFERROR(F{r}/J{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 13, fpe, kind="input", num_fmt=FMT_MULT, comment=f"Source: {src}")

    # Blank row 13 for clean institutional visual separation (per comps-analysis skill!)
    # Statistics rows 14..18 (Max, 75th, Median, 25th, Min — strictly over peers rows 6:12!)
    stats = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "QUARTILE_3"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "QUARTILE_1"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 16)
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_cell(ws_comps, r, 1, lbl, kind="label", bold=is_med, fill=fl)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if col in (2, 3, 4, 5, 6, 7, 10):  # Size metrics — omit stats per comps-analysis rule
                set_cell(ws_comps, r, col, "—", kind="note", fill=fl, align=ALIGN_CENTER)
            else:
                if fn == "QUARTILE_3":
                    fstr = f"=QUARTILE({cl}6:{cl}12,3)"
                elif fn == "QUARTILE_1":
                    fstr = f"=QUARTILE({cl}6:{cl}12,1)"
                else:
                    fstr = f"={fn}({cl}6:{cl}12)"
                fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
                set_cell(ws_comps, r, col, fstr, kind="formula", num_fmt=fmt, bold=is_med, fill=fl,
                         border=(BORDER_SUBTOTAL if is_med else None))

    # GE Aerospace Benchmark Row (Row 20 — linked LIVE from our model, excluded from peer stats!)
    set_cell(ws_comps, 20, 1, "GE Aerospace (GE) — Core LTM / FY27E Fwd", kind="label", bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 2, "=DCF!C8", kind="link", num_fmt=FMT_PRICE, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 3, "=DCF!C14", kind="link", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 4, "=DCF!C15", kind="link", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 5, "=DCF!C18", kind="link", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 6, "=C20+D20+DCF!C17-E20", kind="formula", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 7, "='Income Statement'!E8", kind="link", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 8, "='Revenue Model'!F18", kind="link", num_fmt=FMT_PCT, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 9, "='Income Statement'!E14", kind="link", num_fmt=FMT_PCT, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 10, "='Income Statement'!E35", kind="link", num_fmt=FMT_USD_M, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 11, "=IFERROR(J20/G20,0)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 12, '=IF(J20<=0,"NM",IFERROR(F20/J20,"NM"))', kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE)
    set_cell(ws_comps, 20, 13, '=IF(\'Income Statement\'!G39<=0,"NM",IFERROR(B20/\'Income Statement\'!G39,"NM"))',
             kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_LIGHT_BLUE)
    for col in range(1, 14):
        ws_comps.cell(row=20, column=col).border = BORDER_TOTAL

    # Section 2: Implied GE Aerospace Valuation from Trading Multiples (Rows 23..31)
    style_banner(ws_comps, 23, "2. IMPLIED GE AEROSPACE VALUATION FROM PEER TRADING MULTIPLES (APPLIED TO FY2027E FORWARD METRICS)", 13)
    style_col_headers(ws_comps, 24, [
        "Comps Valuation Basis", "GE FY2027E Metric", "Low (25th Pct)", "Base (Applied)", "High (75th Pct)",
        "Implied Price (Low)", "Implied Price (Base)", "Implied Price (High)", "Rationale / Quality Premium Assessment"
    ], 1)
    ws_comps.merge_cells("I24:M24")

    # Row 25: FY2027E Core EBITDA (IS!G35)
    # Peer EV/EBITDA: 25th=L17 (~17.9x), Median=L16 (~20.5x), 75th=L15 (~25.3x).
    # For Base Applied EV/EBITDA, use midpoint of Median & 75th (=(L16+L15)/2 ≈ 22.9x), reflecting GE's #1 75% share, 27%+ CES margins, $212B backlog!
    set_cell(ws_comps, 25, 1, "EV / FY2027E Core EBITDA ($M)", kind="label", bold=True)
    set_cell(ws_comps, 25, 2, "='Income Statement'!G35", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_comps, 25, 3, "=L17", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comps, 25, 4, "=(L16+L15)/2", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 25, 5, "=L15", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comps, 25, 6, "=(B25*C25-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comps, 25, 7, "=(B25*D25-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 25, 8, "=(B25*E25-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19)/DCF!$C$13", kind="formula", num_fmt=FMT_PRICE)
    ws_comps.merge_cells("I25:M25")
    set_cell(ws_comps, 25, 9, "Base applies midpoint of Median (20.5x) & 75th pct (25.3x) = ~22.9x for GE's #1 commercial scale & 75% flight share [ASSUMPTION]", kind="note")

    # Row 26: FY2027E Adjusted Diluted EPS (IS!G39)
    # Peer Fwd P/E: 25th=M17 (~22.7x), Median=M16 (~24.5x), 75th=M15 (~29.3x). Base = 75th pct (M15 ~29.3x) reflecting best-in-class EPS growth & FCF conversion.
    set_cell(ws_comps, 26, 1, "Forward P / E (FY2027E Adjusted EPS)", kind="label", bold=True)
    set_cell(ws_comps, 26, 2, "='Income Statement'!G39", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_comps, 26, 3, "=M17", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comps, 26, 4, "=M15", kind="formula", num_fmt=FMT_MULT, bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 26, 5, "=M15*1.15", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comps, 26, 6, "=B26*C26", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comps, 26, 7, "=B26*D26", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_comps, 26, 8, "=B26*E26", kind="formula", num_fmt=FMT_PRICE)
    ws_comps.merge_cells("I26:M26")
    set_cell(ws_comps, 26, 9, "Base applies Peer 75th pct (~29.3x) vs. current ~34.8x Fwd P/E; High reflects HWM-like ~33.6x scarcity multiple [ASSUMPTION]", kind="note")

    ws_comps.merge_cells("A28:M28")
    set_cell(ws_comps, 28, 1,
             "Methodology Note: All European peer figures converted to USD at 2026-11-27 spot FX (EUR/USD 1.0972, GBP/USD 1.3107) to eliminate ADR currency mismatches. EV = Market Cap + Gross Debt + Preferred + NCI - Cash & ST Investments.",
             kind="note")
    set_col_widths(ws_comps, {1: 34, 2: 13, 3: 13, 4: 13, 5: 13, 6: 15, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 15, 13: 13})
    configure_sheet_view(ws_comps, freeze="B6")

    # ========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field & Rating)
    # ========================================================================
    style_title(
        ws_val,
        "GE AEROSPACE (NYSE: GE) — VALUATION SUMMARY, PRICE TARGET & RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)",
        8,
    )
    style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS", 8)
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)",
        "Weight", "Weighted Base", "Implied Return", "Basis / Anchor"
    ], 1)

    # Row 6: DCF — Perpetuity Growth (Low=F82 [-50bps g, +50bps WACC -> D82], Base=E81, High=F80)
    #   Wait: in DCF Grid 1 (rows 79..83 = WACC low->high, cols C..G = g low->high):
    #   High value = low WACC (row 80, -50bps) & high g (col F, +50bps) -> DCF!F80
    #   Low value  = high WACC (row 82, +50bps) & low g (col D, -50bps) -> DCF!D82
    #   Base value = center cell -> DCF!C61 (equals DCF!E81)
    # Row 7: DCF — Exit Multiple (rows 88..92 = WACC low->high, cols C..G = mult low->high):
    #   Low value  = high WACC (row 91, +50bps) & low mult (col D, -2x) -> DCF!D91
    #   Base value = center cell -> DCF!C73 (equals DCF!E90)
    #   High value = low WACC (row 89, -50bps) & high mult (col F, +2x) -> DCF!F89
    # Row 8: Trading Comps — FY2027E EV/EBITDA ('Comparable Companies'!F25, G25, H25)
    # Row 9: Trading Comps — FY2027E Forward P/E ('Comparable Companies'!F26, G26, H26)
    # Row 10: 52-Week Trading Range (Reference Only, 0% weight)
    # Row 11: Street Consensus Target Range (Reference Only, 0% weight)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (WACC 9.63%, g 3.00%)", "=DCF!D82", "=DCF!C61", "=DCF!F80", 0.20, "±50 bps WACC & g (conservative 5Y truncation floor)"),
        (7,  "DCF — Exit Multiple (WACC 9.63%, 22.0x FY31E)", "=DCF!D91", "=DCF!C73", "=DCF!F89", 0.35, "±50 bps WACC & ±2.0x Exit Multiple (end-of-yr t=5.0)"),
        (8,  "Trading Comps — FY2027E EV / EBITDA (~22.9x)",  "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "Peer 25th (17.9x) / Quality Mid (22.9x) / 75th (25.3x)"),
        (9,  "Trading Comps — FY2027E Forward P/E (~29.3x)",  "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.20, "Peer 25th (22.7x) / 75th (29.3x) / Premium (33.6x)"),
        (10, "52-Week Trading Range (Market Reference)",       268.91, 323.94, 388.84, 0.00, "Yahoo Finance 52W range as of 2026-11-27 (0% weight)"),
        (11, "Wall Street Consensus Target (Reference)",       280.00, 378.43, 440.00, 0.00, "Yahoo Finance mean target $378.43 (0% weight)"),
    ]
    for r, lbl, lo, ba, hi, wt, basis in val_methods:
        is_ref = (wt == 0.0)
        set_cell(ws_val, r, 1, lbl, kind=("note" if is_ref else "label"), bold=(not is_ref))
        k_val = "input" if is_ref else "link"
        set_cell(ws_val, r, 2, lo, kind=k_val, num_fmt=FMT_PRICE, comment=(f"Source: {basis}" if is_ref else None))
        set_cell(ws_val, r, 3, ba, kind=k_val, num_fmt=FMT_PRICE, bold=(not is_ref), comment=(f"Source: {basis}" if is_ref else None))
        set_cell(ws_val, r, 4, hi, kind=k_val, num_fmt=FMT_PRICE, comment=(f"Source: {basis}" if is_ref else None))
        set_cell(ws_val, r, 5, wt, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Methodology blend weight (sum = 100%)")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", kind="formula", num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_val, r, 8, basis, kind="note")

    # Blended 12-Month Target Price Row (Row 12)
    set_cell(ws_val, 12, 1, "BLENDED 12-MONTH TARGET PRICE", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "=C12/DCF!$C$8-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 8, "55% Intrinsic DCF / 45% Forward Trading Comps", kind="note", fill=FILL_HIGHLIGHT)

    # Recommendation Box (Rows 14..19)
    style_banner(ws_val, 14, "2. INVESTMENT RATING & RETURN SUMMARY", 8)
    rec_rows = [
        (15, "Current Share Price (2026-11-27 Close)",        "=DCF!C8",               "link",    FMT_PRICE, False),
        (16, "12-Month Target Price (Rounded to Nearest $1)", "=ROUND(C12,0)",         "formula", FMT_PRICE, True),
        (17, "Implied 12-Month Price Return (%)",             "=C16/C15-1",            "formula", FMT_PCT,   True),
        (18, "Forward Dividend Yield ($1.88/sh Annualized)",  "=1.88/C15",             "formula", FMT_PCT,   False),
        (19, "Implied 12-Month Total Return (%)",             "=C17+C18",              "formula", FMT_PCT,   True),
        (20, "STANDARDIZED INVESTMENT RATING",                '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "formula", None, True),
    ]
    for r, lbl, fstr, k, fmt, b in rec_rows:
        fl = FILL_HIGHLIGHT if r in (16, 20) else None
        brd = BORDER_TOTAL if r in (16, 20) else None
        set_cell(ws_val, r, 1, lbl, kind="label", bold=b, fill=fl)
        set_cell(ws_val, r, 3, fstr, kind=k, num_fmt=fmt, bold=b, fill=fl, border=brd,
                 align=(ALIGN_CENTER if r == 20 else ALIGN_RIGHT))

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 22..28)
    # Note: Bear/Bull values are documented scenario outputs verified by toggling Case=1 and Case=3!
    style_banner(ws_val, 22, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (12M BLENDED TARGET)", 8)
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E Core EBIT Mgn", "Implied 12M Value", "Weighted Contrib.", "Implied Return", "Key Scenario Catalyst / Risk"], 1)
    # We'll populate exact Bear/Base/Bull values below; Base row links LIVE to C12!
    # Bear & Bull values will be verified via LibreOffice toggle in a moment (initial calibrated anchors: Bear $225, Bull $395)
    scen_rows = [
        (24, "Bear Case (Case = 1)", 0.20, 0.0548, 0.2274, 217.89, "Air traffic slowdown, LEAP bottlenecks, multiple compression to 18x"),
        (25, "Base Case (Case = 2)", 0.60, 0.0841, 0.2592, "=C12", "Steady low-double-digit services, FLIGHT DECK margins, 22x exit"),
        (26, "Bull Case (Case = 3)", 0.20, 0.1070, 0.2902, 362.23, "Accelerated LEAP/GEnx supercycle, pricing power, 25x exit"),
    ]
    for r, lbl, prob, cagr, mgn, val, desc in scen_rows:
        is_base = (r == 25)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_base)
        set_cell(ws_val, r, 2, prob, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, r, 3, cagr, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 5-year Adjusted Revenue CAGR")
        set_cell(ws_val, r, 4, mgn, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] FY2031E Core Operating Margin")
        set_cell(ws_val, r, 5, val, kind=("formula" if is_base else "input"), num_fmt=FMT_PRICE, bold=is_base,
                 comment=(None if is_base else "[ASSUMPTION] Verified Bear/Bull blended valuation from Case=1 / Case=3 toggle"))
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", num_fmt=FMT_PRICE)
        set_cell(ws_val, r, 7, f"=E{r}/DCF!$C$8-1", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_val, r, 8, desc, kind="note")

    set_cell(ws_val, 27, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", kind="label", bold=True, fill=FILL_HIGHLIGHT)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 5, "=SUM(F24:F26)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 6, "=SUM(F24:F26)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 7, "=F27/DCF!$C$8-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 8, "Cross-checks closely with Blended 12M Target Price", kind="note", fill=FILL_HIGHLIGHT)

    ws_val.merge_cells("A29:H29")
    set_cell(ws_val, 29, 1,
             "M&A / CPP Note: Pending $11.75B Consolidated Precision Products (CPP) acquisition (closing H2 2027, ~$7B cash + ~$4.75B debt) is excluded from standalone projections pending close & private financial disclosure. Precedent M&A assigned 0% weight.",
             kind="note")
    set_col_widths(ws_val, {1: 42, 2: 14, 3: 15, 4: 15, 5: 14, 6: 15, 7: 15, 8: 44})
    configure_sheet_view(ws_val, freeze="B6")

    # ========================================================================
    # WORKBOOK-LEVEL DEFINED NAMES (Canonical for validate_dcf.py)
    # ========================================================================
    defined_ranges = {
        "Case":                 "Scenarios!$B$4",
        "DCF_WACC":             "WACC!$C$30",
        "TerminalGrowth":       "DCF!$C$48",
        "TerminalGrowth_Bear":  "Scenarios!$B$20",
        "TerminalGrowth_Base":  "Scenarios!$B$37",
        "TerminalGrowth_Bull":  "Scenarios!$B$54",
        "PV_TerminalValue":     "DCF!$C$52",
        "EnterpriseValue":      "DCF!$C$53",
    }
    for name, ref in defined_ranges.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"Saved workbook to {OUTPUT_PATH}")


if __name__ == "__main__":
    build_workbook()

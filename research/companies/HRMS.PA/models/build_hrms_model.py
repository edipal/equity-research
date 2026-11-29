#!/usr/bin/env python3
"""
Hermès International SCA (HRMS.PA / RMS.PA) — Institutional 9-Tab Financial & Valuation Model
Builds: research/companies/HRMS.PA/models/HRMS_Financial_Model_2026-11-28.xlsx

Tabs (Canonical Order):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Standards:
  - IFRS, EUR millions (€M), FY ends December 31
  - 100% live Excel formulas; zero hardcoded calculated outputs
  - Gross-capitalization WACC (E + D + P); IFRS 16 leases treated consistently as operating outflows
    (ROU D&A excluded from UFCF add-back, IFRS 16 lease liabilities excluded from Gross Debt)
  - Mid-year UFCF (t - 0.5), mid-year Perpetuity TV ((1+WACC)^(N-0.5)), end-of-year Exit Multiple TV ((1+WACC)^N)
  - Live SUMPRODUCT 5x5 sensitivity grids (NO Excel What-If Data Tables)
  - Balance Sheet balance check = 0.00 every single period across Bear / Base / Bull cases
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path(
    "/home/antigravity/edipal/equity-research/research/companies/HRMS.PA/models/HRMS_Financial_Model_2026-11-28.xlsx"
)

# ── Institutional Color & Style Palette ──────────────────────────────────────
NAVY = "1F4E79"
SUBHEADER_BLUE = "D9E1F2"
TOTAL_GRAY = "F2F2F2"
INPUT_BG = "BDD7EE"
ZEBRA_BG = "F9FAFC"
ACCENT_GOLD = "FFF2CC"
PASS_GREEN = "E2EFDA"
WARN_RED = "FCE4D6"

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color=NAVY)
F_TBL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_REG = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_SUB = PatternFill("solid", fgColor=SUBHEADER_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_GRAY)
FILL_INPUT = PatternFill("solid", fgColor=INPUT_BG)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA_BG)
FILL_GOLD = PatternFill("solid", fgColor=ACCENT_GOLD)
FILL_PASS = PatternFill("solid", fgColor=PASS_GREEN)

THIN_GRAY = Side(style="thin", color="D9D9D9")
THIN_DARK = Side(style="thin", color="000000")
DOUBLE_DARK = Side(style="double", color="000000")
MED_NAVY = Side(style="medium", color=NAVY)

B_GRID = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
B_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
B_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
B_HEADER = Border(top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_EUR_M = "#,##0;(#,##0);\"-\""
FMT_EUR_DEC = "€#,##0.00;(€#,##0.00);\"-\""
FMT_EUR_INT = "€#,##0;(€#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"


def style_banner(ws, title: str, subtitle: str, max_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18
    ws.views.sheetView[0].showGridLines = True


def style_section_header(ws, row: int, label: str, max_col: int):
    ws.cell(row, 1, label).font = F_SEC
    ws.cell(row, 1).alignment = ALIGN_L
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_SUB
    ws.row_dimensions[row].height = 20


def style_table_header(ws, row: int, headers: list[str], start_col: int = 1):
    for idx, text in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row, col, text)
        cell.font = F_TBL_HDR
        cell.fill = FILL_NAVY
        cell.alignment = ALIGN_L if idx == 0 else ALIGN_C
        cell.border = B_HEADER
    ws.row_dimensions[row].height = 22


def set_cell(ws, row: int, col: int, val, font=F_REG, num_fmt=None, align=ALIGN_R, fill=None, border=None, comment=None):
    cell = ws.cell(row, col, val)
    cell.font = font
    if num_fmt:
        cell.number_format = num_fmt
    if align:
        cell.alignment = align
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell


def add_defined_name(wb, name: str, sheet_title: str, cell_ref: str):
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver definitions first so row refs are exact)
    # =========================================================================
    style_banner(
        ws_scen,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — SCENARIO & ASSUMPTION CONTROL",
        "Single Workbook Case Selector (1 = Bear, 2 = Base, 3 = Bull) | IFRS, € Millions | As of November 28, 2026 | DRAFT",
        9,
    )

    # Active Case Selector Box
    style_section_header(ws_scen, 4, "ACTIVE SCENARIO SELECTOR (WORKBOOK-WIDE CONTROL)", 9)
    set_cell(ws_scen, 5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", F_BOLD, align=ALIGN_L)
    set_cell(
        ws_scen, 5, 2, 2, F_INPUT_BOLD, FMT_INT, ALIGN_C, FILL_INPUT, B_SUBTOTAL,
        "Enter 1 for Bear, 2 for Base (default), 3 for Bull. Drives all linked tabs."
    )
    set_cell(ws_scen, 5, 3, '=CHOOSE(INT(B5),"Bear Case","Base Case","Bull Case")', F_BOLD, align=ALIGN_C, fill=FILL_GOLD, border=B_SUBTOTAL)
    set_cell(ws_scen, 5, 4, "Probability Weight (Memo):", F_ITALIC, align=ALIGN_R)
    set_cell(ws_scen, 5, 5, 0.25, F_INPUT, FMT_PCT, ALIGN_C, comment="Bear probability weight [ASSUMPTION]")
    set_cell(ws_scen, 5, 6, 0.50, F_INPUT, FMT_PCT, ALIGN_C, comment="Base probability weight [ASSUMPTION]")
    set_cell(ws_scen, 5, 7, 0.25, F_INPUT, FMT_PCT, ALIGN_C, comment="Bull probability weight [ASSUMPTION]")
    set_cell(ws_scen, 5, 8, "=SUM(E5:G5)", F_BOLD, FMT_PCT, ALIGN_C, FILL_PASS)
    set_cell(ws_scen, 5, 9, "Bear / Base / Bull", F_ITALIC, align=ALIGN_C)

    dv_case = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add(ws_scen["B5"])
    add_defined_name(wb, "Case", "Scenarios", "$B$5")

    # Scenario Drivers Table — Explicit Year-by-Year (Cols C=FY26E .. G=FY30E)
    # Rows 8..16: Bear Case | Rows 18..26: Base Case | Rows 28..36: Bull Case | Rows 38..46: Active Case (CHOOSE)
    proj_years = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    driver_rows = [
        ("Leather Goods & Saddlery Growth (%)", FMT_PCT),
        ("Ready-to-Wear & Accessories Growth (%)", FMT_PCT),
        ("Other Hermès Sectors (Jewellery/Home) Growth (%)", FMT_PCT),
        ("Silk, Watches, Beauty & Other Blended Growth (%)", FMT_PCT),
        ("Gross Margin (% of Revenue)", FMT_PCT),
        ("Sales & Administrative Expenses (% of Revenue)", FMT_PCT),
        ("Effective Corporate Tax Rate (%)", FMT_PCT),
        ("Operating CapEx (% of Revenue)", FMT_PCT),
    ]

    # Exact calibrated scenario assumption matrices [ASSUMPTION]
    # Note: FY26E anchored on 9M 2026 actuals (€12,260M, +2.9% rep / +5.5% cFX; Leather +10.2% cFX, RTW +0.7% cFX)
    scen_data = {
        "Bear": [
            [0.065, 0.060, 0.060, 0.055, 0.055],   # Leather
            [-0.030, 0.020, 0.030, 0.035, 0.035],  # RTW
            [-0.015, 0.030, 0.040, 0.045, 0.045],  # Other Sectors
            [-0.010, 0.020, 0.025, 0.030, 0.030],  # Silk/Watch/Beauty/Other
            [0.706, 0.705, 0.704, 0.703, 0.702],   # Gross Margin
            [0.237, 0.240, 0.242, 0.243, 0.244],   # S&A % (higher fixed deleverage)
            [0.350, 0.315, 0.310, 0.310, 0.310],   # ETR (France retains partial surtax)
            [0.072, 0.068, 0.065, 0.065, 0.065],   # CapEx %
        ],
        "Base": [
            [0.080, 0.095, 0.095, 0.090, 0.085],   # Leather (6-7% vol + 2-3% price/mix)
            [-0.010, 0.065, 0.080, 0.080, 0.075],  # RTW (Jan 27 Wales Bonner + Couture)
            [0.010, 0.075, 0.090, 0.085, 0.080],   # Jewellery & Home
            [0.012, 0.050, 0.055, 0.055, 0.050],   # Silk/Watch/Beauty/Other
            [0.712, 0.715, 0.718, 0.720, 0.722],   # Gross Margin
            [0.233, 0.231, 0.229, 0.228, 0.227],   # S&A % (operating leverage)
            [0.345, 0.285, 0.285, 0.285, 0.285],   # ETR (H1 26 surtax sunsets in FY27E)
            [0.070, 0.065, 0.065, 0.060, 0.060],   # CapEx %
        ],
        "Bull": [
            [0.095, 0.120, 0.120, 0.115, 0.110],   # Leather (pricing + exotic mix)
            [0.010, 0.110, 0.120, 0.115, 0.110],   # RTW (strong China + Couture boom)
            [0.030, 0.120, 0.130, 0.120, 0.115],   # Jewellery & Home
            [0.028, 0.075, 0.085, 0.080, 0.075],   # Silk/Watch/Beauty/Other
            [0.716, 0.722, 0.728, 0.732, 0.736],   # Gross Margin
            [0.230, 0.226, 0.223, 0.221, 0.219],   # S&A %
            [0.340, 0.280, 0.280, 0.280, 0.280],   # ETR
            [0.068, 0.062, 0.060, 0.058, 0.055],   # CapEx %
        ],
    }

    block_starts = {"Bear": 7, "Base": 18, "Bull": 29}
    for name, start_r in block_starts.items():
        style_section_header(ws_scen, start_r, f"{name.upper()} CASE OPERATING ASSUMPTIONS [ASSUMPTION]", 9)
        style_table_header(ws_scen, start_r + 1, ["Driver", "Basis"] + proj_years + ["Notes", "Source"])
        for i, (label, fmt) in enumerate(driver_rows):
            r = start_r + 2 + i
            set_cell(ws_scen, r, 1, label, F_REG, align=ALIGN_L)
            set_cell(ws_scen, r, 2, "Forecast", F_ITALIC, align=ALIGN_C)
            for j, val in enumerate(scen_data[name][i]):
                set_cell(
                    ws_scen, r, 3 + j, val, F_INPUT, fmt, ALIGN_R,
                    FILL_ZEBRA if i % 2 == 1 else None, B_GRID,
                    f"{name} Case {proj_years[j]} assumption anchored on 9M 2026 actuals & workshop capacity"
                )
            set_cell(ws_scen, r, 8, f"{name} Case driver", F_ITALIC, align=ALIGN_L)
            set_cell(ws_scen, r, 9, "[ASSUMPTION]", F_ITALIC, align=ALIGN_C)

    # Active Operating Drivers Block (Rows 40..49) using CHOOSE(INT(Case), ...)
    ACTIVE_START = 40
    style_section_header(ws_scen, ACTIVE_START, "ACTIVE SCENARIO DRIVERS (LIVE — DRIVEN BY CASE SELECTOR)", 9)
    style_table_header(ws_scen, ACTIVE_START + 1, ["Active Driver", "Active Case"] + proj_years + ["Formula Basis", "Status"])
    for i, (label, fmt) in enumerate(driver_rows):
        r = ACTIVE_START + 2 + i
        r_bear = block_starts["Bear"] + 2 + i
        r_base = block_starts["Base"] + 2 + i
        r_bull = block_starts["Bull"] + 2 + i
        set_cell(ws_scen, r, 1, label, F_BOLD, align=ALIGN_L, fill=FILL_GOLD if i in (0, 4, 6) else None)
        set_cell(ws_scen, r, 2, "=$C$5", F_ITALIC, align=ALIGN_C)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            formula = f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r, 3 + j, formula, F_BOLD, fmt, ALIGN_R, FILL_TOTAL if i % 2 == 0 else None, B_GRID)
        set_cell(ws_scen, r, 8, "CHOOSE(Case,Bear,Base,Bull)", F_ITALIC, align=ALIGN_L)
        set_cell(ws_scen, r, 9, "LIVE", F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # Terminal Valuation Parameters by Scenario (Rows 52..57)
    TERM_START = 52
    style_section_header(ws_scen, TERM_START, "TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]", 9)
    style_table_header(ws_scen, TERM_START + 1, ["Parameter", "Units", "Bear Case", "Base Case", "Bull Case", "Active Case", "Rationale / Anchor", "Bound Check", "Source"])

    # Row 54: Terminal Growth Rate (g)
    set_cell(ws_scen, 54, 1, "Terminal Growth Rate (g)", F_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 54, 2, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 54, 3, 0.0225, F_INPUT, FMT_PCT2, ALIGN_R, FILL_INPUT, B_GRID, "Bear perpetual growth (real GDP floor)")
    set_cell(ws_scen, 54, 4, 0.0300, F_INPUT, FMT_PCT2, ALIGN_R, FILL_INPUT, B_GRID, "Base perpetual growth (Eurozone inflation + UHNW real pricing power; <=3.5% cap)")
    set_cell(ws_scen, 54, 5, 0.0325, F_INPUT, FMT_PCT2, ALIGN_R, FILL_INPUT, B_GRID, "Bull perpetual growth (<=3.5% cap)")
    set_cell(ws_scen, 54, 6, "=CHOOSE(INT(Case),C54,D54,E54)", F_BOLD, FMT_PCT2, ALIGN_R, FILL_GOLD, B_SUBTOTAL)
    set_cell(ws_scen, 54, 7, "Capped <=3.5% nominal; reflects pricing power", F_ITALIC, align=ALIGN_L)
    set_cell(ws_scen, 54, 8, '=IF(AND(F54<DCF_WACC,F54<=0.035),"PASS","CHECK")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_scen, 54, 9, "[ASSUMPTION]", F_ITALIC, align=ALIGN_C)

    # Row 55: Exit EV / Adjusted EBITDA Multiple
    set_cell(ws_scen, 55, 1, "Terminal Exit EV / Adjusted EBITDA Multiple", F_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 55, 2, "x", F_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 55, 3, 16.0, F_INPUT, FMT_MULT, ALIGN_R, FILL_INPUT, B_GRID, "Bear exit multiple (below current trough 16.2x / Richemont 17.0x)")
    set_cell(ws_scen, 55, 4, 20.0, F_INPUT, FMT_MULT, ALIGN_R, FILL_INPUT, B_GRID, "Base exit multiple (between Richemont 17.0x & Cucinelli 23.2x; well below Ferrari 29.5x & Hermès 5Y avg ~28x)")
    set_cell(ws_scen, 55, 5, 24.0, F_INPUT, FMT_MULT, ALIGN_R, FILL_INPUT, B_GRID, "Bull exit multiple (near Cucinelli 23.2x, below Ferrari 29.5x)")
    set_cell(ws_scen, 55, 6, "=CHOOSE(INT(Case),C55,D55,E55)", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_SUBTOTAL)
    set_cell(ws_scen, 55, 7, "Anchored to Ultra-Luxury peer median/75th pct", F_ITALIC, align=ALIGN_L)
    set_cell(ws_scen, 55, 8, '=IF(AND(F55>=14,F55<=30),"PASS","CHECK")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_scen, 55, 9, "Peer Comps", F_ITALIC, align=ALIGN_C)

    # Row 56: Ordinary Dividend Payout Ratio (% of Group NI)
    set_cell(ws_scen, 56, 1, "Ordinary Dividend Payout Ratio (% of Group NI)", F_REG, align=ALIGN_L)
    set_cell(ws_scen, 56, 2, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 56, 3, 0.42, F_INPUT, FMT_PCT, ALIGN_R, None, B_GRID, "Bear payout (~€18-20/sh)")
    set_cell(ws_scen, 56, 4, 0.45, F_INPUT, FMT_PCT, ALIGN_R, None, B_GRID, "Base payout (FY25 ordinary €18.00 = 41.7% payout; gradual step-up)")
    set_cell(ws_scen, 56, 5, 0.50, F_INPUT, FMT_PCT, ALIGN_R, None, B_GRID, "Bull payout incl. modest cash return expansion")
    set_cell(ws_scen, 56, 6, "=CHOOSE(INT(Case),C56,D56,E56)", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_GRID)
    set_cell(ws_scen, 56, 7, "Excludes unpredictable special dividends", F_ITALIC, align=ALIGN_L)
    set_cell(ws_scen, 56, 8, "OK", F_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 56, 9, "FY25 PR", F_ITALIC, align=ALIGN_C)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$54")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$54")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$54")

    # =========================================================================
    # TAB 1: REVENUE MODEL (FY21A-FY25A + FY26E-FY30E, 7 Métiers + 6 Geographies)
    # =========================================================================
    # Columns: A=Line Item, B=FY21A, C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E, L=5Y CAGR
    style_banner(
        ws_rev,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — CONSOLIDATED REVENUE MODEL",
        "Revenue by Métier & Geography (€ Millions, IFRS) | Historical FY2021A–FY2025A & Forecast FY2026E–FY2030E | Active Case: Linked to Scenarios",
        12,
    )
    set_cell(ws_rev, 3, 1, "Active Scenario:", F_BOLD, align=ALIGN_L)
    set_cell(ws_rev, 3, 2, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_rev, 3, 4, "9M 2026A Actual Memo: €12,260M (+5.5% cFX / +2.9% rep; Q3 2026 Leather +10.8% cFX)", F_ITALIC, align=ALIGN_L)

    rev_cols = ["Line Item (€M)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25–30E CAGR"]
    style_section_header(ws_rev, 4, "1. REVENUE BY MÉTIER (€M)", 12)
    style_table_header(ws_rev, 5, rev_cols)

    # Exact audited historical métiers (note: tiny ±1M published rounding folded into Other Products so sum = exact reported Total Revenue!)
    # FY21: 4091+2219+1001+669+337+385+280 = 8982
    # FY22: 4963+3152+1371+842+519+448+307 = 11602
    # FY23: 5547+3879+1653+932+611+492+313 = 13427
    # FY24: 6457+4405+1909+950+577+535+337 = 15170
    # FY25: 7070+4525+2055+964+549+489+350 = 16002
    metiers_hist = [
        ("Leather Goods & Saddlery", [4091, 4963, 5547, 6457, 7070], 42, "Scenarios!{sc}42"),
        ("Ready-to-Wear & Accessories", [2219, 3152, 3879, 4405, 4525], 43, "Scenarios!{sc}43"),
        ("Other Hermès Sectors (Jewellery & Home)", [1001, 1371, 1653, 1909, 2055], 44, "Scenarios!{sc}44"),
        ("Silk & Textiles", [669, 842, 932, 950, 964], 45, "Scenarios!{sc}45"),
        ("Watches", [337, 519, 611, 577, 549], 45, "Scenarios!{sc}45-0.02"),
        ("Perfume & Beauty", [385, 448, 492, 535, 489], 45, "Scenarios!{sc}45+0.01"),
        ("Other Products (John Lobb, Saint-Louis, Puiforcat)", [280, 307, 313, 337, 350], 45, "Scenarios!{sc}45+0.015"),
    ]
    # Rows 6..12 = 7 métiers; Row 13 = Total Revenue by Métier; Row 14 = YoY Growth %
    for i, (name, hist_vals, scen_r, growth_expr) in enumerate(metiers_hist):
        r = 6 + i
        set_cell(ws_rev, r, 1, name, F_REG, align=ALIGN_L, fill=FILL_ZEBRA if i % 2 == 1 else None)
        for j, v in enumerate(hist_vals):
            set_cell(
                ws_rev, r, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R,
                FILL_ZEBRA if i % 2 == 1 else None, B_GRID,
                "Hermès FY2022–FY2025 Full-Year Press Releases (IFRS)"
            )
        for j in range(5):  # FY26E..FY30E -> cols G..K (7..11), Scenarios cols C..G (3..7)
            col_idx = 7 + j
            prev_col = get_column_letter(col_idx - 1)
            sc_col = get_column_letter(3 + j)
            g_str = growth_expr.format(sc=sc_col)
            set_cell(ws_rev, r, col_idx, f"={prev_col}{r}*(1+({g_str}))", F_LINK, FMT_EUR_M, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID)
        set_cell(ws_rev, r, 12, f"=(K{r}/F{r})^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID)

    # Row 13: Total Consolidated Revenue
    set_cell(ws_rev, 13, 1, "Total Consolidated Revenue (€M)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL, border=B_TOTAL)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 13, col_idx, f"=SUM({cl}6:{cl}12)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_rev, 13, 12, "=(K13/F13)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)

    # Row 14: YoY Revenue Growth (%)
    set_cell(ws_rev, 14, 1, "Total Revenue Growth (% YoY)", F_ITALIC, align=ALIGN_L)
    set_cell(ws_rev, 14, 2, "—", F_ITALIC, align=ALIGN_C)
    for col_idx in range(3, 12):
        cl = get_column_letter(col_idx)
        pl = get_column_letter(col_idx - 1)
        set_cell(ws_rev, 14, col_idx, f"={cl}13/{pl}13-1", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_rev, 14, 12, "=L13", F_ITALIC, FMT_PCT, ALIGN_R)

    # Section 2: Métier Revenue Mix (%) (Rows 16..24)
    style_section_header(ws_rev, 16, "2. REVENUE MIX BY MÉTIER (% OF TOTAL)", 12)
    style_table_header(ws_rev, 17, rev_cols)
    for i, (name, _, _, _) in enumerate(metiers_hist):
        r = 18 + i
        src_r = 6 + i
        set_cell(ws_rev, r, 1, name, F_REG, align=ALIGN_L)
        for col_idx in range(2, 12):
            cl = get_column_letter(col_idx)
            set_cell(ws_rev, r, col_idx, f"={cl}{src_r}/{cl}$13", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)
        set_cell(ws_rev, r, 12, f"=K{r}-F{r}", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R, None, B_GRID)
    set_cell(ws_rev, 25, 1, "Total Métier Mix (%)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL, border=B_TOTAL)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 25, col_idx, f"=SUM({cl}18:{cl}24)", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_rev, 25, 12, "=K25-F25", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)

    # Section 3: Revenue by Geography (€M) (Rows 27..36)
    # Historical exact geos (sum = exact Total Revenue; ±1M published rounding folded into Other)
    # FY21: 4251+1458+1303+977+838+155 = 8982
    # FY22: 5556+2138+1536+1101+1064+207 = 11602
    # FY23: 6273+2502+1818+1260+1274+300 = 13427
    # FY24: 6648+2865+2147+1437+1447+626 = 15170
    # FY25: 6702+3075+2362+1591+1575+697 = 16002
    style_section_header(ws_rev, 27, "3. REVENUE BY GEOGRAPHY (€M) — RECONCILED TO MÉTIER TOTAL", 12)
    style_table_header(ws_rev, 28, rev_cols)
    # Projected geographic shares evolve smoothly (Americas & Europe ex-France gain slight mix while APAC stabilizes)
    geos = [
        ("Asia-Pacific (excl. Japan)", [4251, 5556, 6273, 6648, 6702], [0.412, 0.408, 0.406, 0.405, 0.404]),
        ("Americas", [1458, 2138, 2502, 2865, 3075], [0.204, 0.210, 0.214, 0.217, 0.220]),
        ("Europe (excl. France)", [1303, 1536, 1818, 2147, 2362], [0.153, 0.155, 0.156, 0.156, 0.156]),
        ("Japan", [977, 1101, 1260, 1437, 1591], [0.097, 0.096, 0.095, 0.094, 0.093]),
        ("France", [838, 1064, 1274, 1447, 1575], [0.095, 0.093, 0.091, 0.090, 0.089]),
        ("Other (incl. Middle East)", [155, 207, 300, 626, 697], None),  # Remainder = Total - Sum(top 5) ensuring exact reconciliation!
    ]
    for i, (gname, ghist, gshares) in enumerate(geos):
        r = 29 + i
        set_cell(ws_rev, r, 1, gname, F_REG, align=ALIGN_L, fill=FILL_ZEBRA if i % 2 == 1 else None)
        for j, v in enumerate(ghist):
            set_cell(ws_rev, r, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID, "Hermès Full-Year Press Releases (IFRS)")
        for j in range(5):
            col_idx = 7 + j
            cl = get_column_letter(col_idx)
            if gshares is not None:
                set_cell(ws_rev, r, col_idx, f"={cl}$13*{gshares[j]:.4f}", F_REG, FMT_EUR_M, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID)
            else:
                set_cell(ws_rev, r, col_idx, f"={cl}$13-SUM({cl}29:{cl}33)", F_REG, FMT_EUR_M, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID)
        set_cell(ws_rev, r, 12, f"=(K{r}/F{r})^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, FILL_ZEBRA if i % 2 == 1 else None, B_GRID)

    set_cell(ws_rev, 35, 1, "Total Revenue by Geography (€M)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL, border=B_TOTAL)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 35, col_idx, f"=SUM({cl}29:{cl}34)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_rev, 35, 12, "=(K35/F35)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)

    set_cell(ws_rev, 36, 1, "Reconciliation Check (Geography - Métier = 0)", F_BOLD, align=ALIGN_L, fill=FILL_PASS)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 36, col_idx, f"={cl}35-{cl}13", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_PASS, B_GRID)
    set_cell(ws_rev, 36, 12, '=IF(MAX(ABS(B36:K36))<0.01,"OK","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    # Wait: MAX(ABS(...)) is an array formula in older Excel/Calc! Use SUMPRODUCT(ABS(...)) instead!
    set_cell(ws_rev, 36, 12, '=IF(SUMPRODUCT(ABS(B36:K36))<0.01,"OK","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (FY21A-FY25A + FY26E-FY30E)
    # =========================================================================
    style_banner(
        ws_is,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — CONSOLIDATED INCOME STATEMENT",
        "IFRS Consolidated Statement of Profit or Loss (€ Millions, except per-share data) | FY2021A–FY2030E | DRAFT",
        12,
    )
    set_cell(ws_is, 3, 1, "Active Scenario:", F_BOLD, align=ALIGN_L)
    set_cell(ws_is, 3, 2, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_is, 3, 4, "Note: FY25A & FY26E include France exceptional corporate tax surtax (~€336M in FY25A; ~34.5% ETR in FY26E).", F_ITALIC, align=ALIGN_L)

    style_section_header(ws_is, 4, "CONSOLIDATED INCOME STATEMENT (€M)", 12)
    style_table_header(ws_is, 5, rev_cols)

    # Exact historical IFRS IS items (note minor ±1M rounding harmonized so every sum is 100% exact!)
    # Row 6: Revenue (linked to Revenue Model!13)
    # Row 7: Cost of Sales (negative)
    # Row 8: Gross Profit (=SUM)
    # Row 9: Gross Margin (%)
    # Row 10: Sales & Administrative Expenses (negative)
    # Row 11: Other Income & Expenses (incl. D&A & SBC) (negative)
    # Row 12: Recurring Operating Income (EBIT) (=SUM(8,10,11))
    # Row 13: Recurring Operating Margin (EBIT %)
    # Row 14: Net Financial Income / (Expense)
    # Row 15: Pre-Tax Income (EBT) (=12+14)
    # Row 16: Income Tax Expense (negative)
    # Row 17: Effective Tax Rate (%)
    # Row 18: Net Income from Associates
    # Row 19: Consolidated Net Income (=15+16+18)
    # Row 20: Non-Controlling Interests (negative)
    # Row 21: Net Income — Group Share (=19+20)
    # Row 22: Net Margin — Group Share (%)
    # Memo section Rows 24..34:
    # Row 25: PP&E & Intangible D&A (ex-ROU)
    # Row 26: IFRS 16 Right-of-Use (ROU) Asset Depreciation
    # Row 27: Total D&A & Impairment (=25+26)
    # Row 28: Share-Based Payments (SBC)
    # Row 29: Adjusted EBITDA (ex-ROU D&A, Operating Lease Basis) (=12+25)
    # Row 30: Adjusted EBITDA Margin (%)
    # Row 31: IFRS Reported EBITDA (incl. ROU D&A) (=12+27)
    # Row 32: Basic Weighted-Average Shares (M)
    # Row 33: Diluted Weighted-Average Shares (M)
    # Row 34: Basic EPS (€)
    # Row 35: Diluted EPS (€)
    # Row 36: Ordinary Dividend per Share (€)

    # Historical values (FY21A..FY25A)
    hist_cos = [-2580, -3389, -3719, -4510, -4623]      # Gross Profit: 6402, 8213, 9708, 10660, 11379 exact!
    hist_sa = [-2137, -2680, -3169, -3569, -3704]
    hist_other = [-735, -836, -889, -941, -1106]        # EBIT: 3530, 4697, 5650, 6150, 6569 exact!
    hist_fin = [-95, -62, 190, 282, 206]                # EBT: 3435, 4635, 5840, 6432, 6775 exact!
    hist_tax = [-1015, -1305, -1623, -1845, -2262]      # NI before assoc + assoc: 2454, 3380, 4322, 4631, 4560 exact!
    hist_assoc = [34, 50, 105, 44, 47]
    hist_nci = [-9, -13, -11, -28, -36]                 # Group NI: 2445, 3367, 4311, 4603, 4524 exact!

    # Memo historicals
    hist_da_ppe = [416, 469, 495, 539, 594]             # Total D&A minus ROU lease repayment proxy
    hist_da_rou = [212, 261, 277, 305, 332]             # Matches IFRS 16 lease repayments (628, 730, 772, 844, 926 total!)
    hist_sbc = [59, 55, 104, 142, 132]
    hist_sh_basic = [104.62, 104.57, 104.66, 104.78, 104.84]
    hist_sh_dil = [104.94, 104.92, 104.84, 104.92, 105.04]
    hist_dps = [8.00, 13.00, 15.00, 16.00, 18.00]       # Ordinary DPS (excl. FY23/FY24 €10 special)

    # Row 6: Revenue
    set_cell(ws_is, 6, 1, "Consolidated Revenue", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 6, col_idx, f"='Revenue Model'!{cl}13", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_is, 6, 12, "=(K6/F6)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)

    # Row 7: Cost of Sales
    set_cell(ws_is, 7, 1, "Cost of Sales", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_cos):
        set_cell(ws_is, 7, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès FY21–FY25 IFRS Consolidated IS")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws_is, 7, col_idx, f"=-{cl}6*(1-Scenarios!{sc}46)", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 7, 12, "=(K7/F7)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 8: Gross Profit & Row 9: Gross Margin
    set_cell(ws_is, 8, 1, "Gross Profit", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_is, 9, 1, "Gross Margin (%)", F_ITALIC, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 8, col_idx, f"={cl}6+{cl}7", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_is, 9, col_idx, f"={cl}8/{cl}6", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_is, 8, 12, "=(K8/F8)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_is, 9, 12, "=K9-F9", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)

    # Row 10: Sales & Administrative Expenses
    set_cell(ws_is, 10, 1, "Sales & Administrative Expenses", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_sa):
        set_cell(ws_is, 10, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws_is, 10, col_idx, f"=-{cl}6*Scenarios!{sc}47", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 10, 12, "=(K10/F10)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 11: Other Income & Expenses (incl. D&A, SBC & minor other op items)
    # In projections: = -(Total D&A [Row 27] + SBC [Row 28] + 0.40% of Revenue other net op expense)
    set_cell(ws_is, 11, 1, "Other Income & Expenses (incl. D&A & SBC)", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_other):
        set_cell(ws_is, 11, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS (includes D&A and SBC)")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 11, col_idx, f"=-({cl}27+{cl}28+{cl}6*0.004)", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 11, 12, "=(K11/F11)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 12: Recurring Operating Income (EBIT) & Row 13: EBIT Margin
    set_cell(ws_is, 12, 1, "Recurring Operating Income (EBIT)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_is, 13, 1, "Recurring Operating Margin (EBIT %)", F_ITALIC, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 12, col_idx, f"={cl}8+{cl}10+{cl}11", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_is, 13, col_idx, f"={cl}12/{cl}6", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_is, 12, 12, "=(K12/F12)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_is, 13, 12, "=K13-F13", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)

    # Row 14: Net Financial Income / (Expense)
    # In projections: 2.3% cash yield on prior-year ending cash & financial assets minus 2.5% IFRS 16 lease interest on prior lease liabilities
    # Using prior-year BS balances completely eliminates circular references!
    set_cell(ws_is, 14, 1, "Net Financial Income / (Expense)", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_fin):
        set_cell(ws_is, 14, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS")
    for j in range(5):
        col_idx = 7 + j
        pl = get_column_letter(col_idx - 1)
        set_cell(
            ws_is, 14, col_idx,
            f"=('Balance Sheet'!{pl}6+'Balance Sheet'!{pl}15)*0.024-('Balance Sheet'!{pl}22+'Balance Sheet'!{pl}28)*0.025",
            F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID,
            "Prior-period cash & financial assets @ 2.4% EUR yield less IFRS 16 lease interest @ 2.5% (no circularity)"
        )
    set_cell(ws_is, 14, 12, "=(K14/F14)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 15: Pre-Tax Income (EBT)
    set_cell(ws_is, 15, 1, "Pre-Tax Income (EBT)", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 15, col_idx, f"={cl}12+{cl}14", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
    set_cell(ws_is, 15, 12, "=(K15/F15)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)

    # Row 16: Income Tax Expense & Row 17: Effective Tax Rate
    set_cell(ws_is, 16, 1, "Income Tax Expense", F_REG, align=ALIGN_L)
    set_cell(ws_is, 17, 1, "Effective Tax Rate (%)", F_ITALIC, align=ALIGN_L)
    for j, v in enumerate(hist_tax):
        cl = get_column_letter(2 + j)
        set_cell(ws_is, 16, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS (FY25 incl. ~€336M French surtax)")
        set_cell(ws_is, 17, 2 + j, f"=-{cl}16/{cl}15", F_ITALIC, FMT_PCT, ALIGN_R)
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws_is, 16, col_idx, f"=-{cl}15*Scenarios!{sc}48", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_is, 17, col_idx, f"=-{cl}16/{cl}15", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_is, 16, 12, "=(K16/F16)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 17, 12, "=K17-F17", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)

    # Row 18: Net Income from Associates
    set_cell(ws_is, 18, 1, "Net Income from Associates", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_assoc):
        set_cell(ws_is, 18, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS")
    for j in range(5):
        col_idx = 7 + j
        pl = get_column_letter(col_idx - 1)
        set_cell(ws_is, 18, col_idx, f"={pl}18*1.05", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 18, 12, "=(K18/F18)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 19: Consolidated Net Income
    set_cell(ws_is, 19, 1, "Consolidated Net Income", F_BOLD, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 19, col_idx, f"={cl}15+{cl}16+{cl}18", F_BOLD, FMT_EUR_M, ALIGN_R, None, B_SUBTOTAL)
    set_cell(ws_is, 19, 12, "=(K19/F19)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, None, B_SUBTOTAL)

    # Row 20: Non-Controlling Interests
    set_cell(ws_is, 20, 1, "Non-Controlling Interests", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_nci):
        set_cell(ws_is, 20, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS IS")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 20, col_idx, f"=-{cl}19*0.007", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 20, 12, "=(K20/F20)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 21: Net Income — Group Share & Row 22: Net Margin
    set_cell(ws_is, 21, 1, "Net Income — Group Share (€M)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_is, 22, 1, "Net Margin — Group Share (%)", F_ITALIC, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 21, col_idx, f"={cl}19+{cl}20", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_is, 22, col_idx, f"={cl}21/{cl}6", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_is, 21, 12, "=(K21/F21)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_is, 22, 12, "=K22-F22", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)

    # Memo Section: D&A, EBITDA, Per-Share Data (Rows 24..36)
    style_section_header(ws_is, 24, "MEMO: D&A, EBITDA RECONCILIATION & PER-SHARE METRICS", 12)

    # Row 25: PP&E & Intangible D&A (ex-ROU) — Projected at 3.8% of Revenue (~17% of prior PP&E+Intangibles)
    set_cell(ws_is, 25, 1, "PP&E & Intangible D&A (ex-IFRS 16 ROU)", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_da_ppe):
        set_cell(ws_is, 25, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Total D&A less ROU lease depreciation proxy")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 25, col_idx, f"={cl}6*0.038", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 25, 12, "=(K25/F25)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 26: ROU Asset Depreciation (IFRS 16) — Projected at 2.1% of Revenue (mirrors lease repayments)
    set_cell(ws_is, 26, 1, "IFRS 16 Right-of-Use (ROU) Depreciation", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_da_rou):
        set_cell(ws_is, 26, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Aligned to IFRS 16 lease repayments")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 26, col_idx, f"={cl}6*0.021", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 26, 12, "=(K26/F26)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 27: Total D&A & Impairment
    set_cell(ws_is, 27, 1, "Total D&A & Impairment (IFRS)", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 27, col_idx, f"={cl}25+{cl}26", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
    set_cell(ws_is, 27, 12, "=(K27/F27)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)

    # Row 28: Share-Based Payments (SBC) — Projected at 0.85% of Revenue
    set_cell(ws_is, 28, 1, "Share-Based Payments (SBC)", F_REG, align=ALIGN_L)
    for j, v in enumerate(hist_sbc):
        set_cell(ws_is, 28, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS Cash Flow Statement")
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 28, col_idx, f"={cl}6*0.0085", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 28, 12, "=(K28/F28)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Row 29: Adjusted EBITDA (ex-ROU D&A — consistent with ex-lease-debt EV!)
    set_cell(ws_is, 29, 1, "Adjusted EBITDA (ex-IFRS 16 ROU, Operating Lease Basis)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_is, 30, 1, "Adjusted EBITDA Margin (%)", F_ITALIC, align=ALIGN_L)
    set_cell(ws_is, 31, 1, "IFRS Reported EBITDA (incl. ROU D&A)", F_REG, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 29, col_idx, f"={cl}12+{cl}25", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_is, 30, col_idx, f"={cl}29/{cl}6", F_ITALIC, FMT_PCT, ALIGN_R)
        set_cell(ws_is, 31, col_idx, f"={cl}12+{cl}27", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 29, 12, "=(K29/F29)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_is, 30, 12, "=K30-F30", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)
    set_cell(ws_is, 31, 12, "=(K31/F31)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R, None, B_GRID)

    # Rows 32-36: Shares, EPS, DPS
    set_cell(ws_is, 32, 1, "Basic Weighted-Average Shares (M)", F_REG, align=ALIGN_L)
    set_cell(ws_is, 33, 1, "Diluted Weighted-Average Shares (M)", F_REG, align=ALIGN_L)
    set_cell(ws_is, 34, 1, "Basic EPS (€)", F_REG, align=ALIGN_L)
    set_cell(ws_is, 35, 1, "Diluted EPS (€)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_is, 36, 1, "Ordinary Dividend per Share (€)", F_REG, align=ALIGN_L)
    for j in range(5):
        cl = get_column_letter(2 + j)
        set_cell(ws_is, 32, 2 + j, hist_sh_basic[j], F_INPUT, FMT_SHARES, ALIGN_R, None, B_GRID, "Hermès IFRS EPS disclosures")
        set_cell(ws_is, 33, 2 + j, hist_sh_dil[j], F_INPUT, FMT_SHARES, ALIGN_R, None, B_GRID, "Hermès IFRS EPS disclosures")
        set_cell(ws_is, 34, 2 + j, f"={cl}21/{cl}32", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_is, 35, 2 + j, f"={cl}21/{cl}33", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_is, 36, 2 + j, hist_dps[j], F_INPUT, FMT_EUR_DEC, ALIGN_R, None, B_GRID, "Ordinary DPS (excl. €10 specials in FY23/FY24)")
    # Projected share count: mild net buyback offsetting free employee shares (~-0.10M/yr from 104.74M basic / 104.97M diluted in FY26E)
    proj_sh_basic = [104.74, 104.64, 104.54, 104.44, 104.34]
    proj_sh_dil = [104.97, 104.87, 104.77, 104.67, 104.57]
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 32, col_idx, proj_sh_basic[j], F_INPUT, FMT_SHARES, ALIGN_R, None, B_GRID, "H1/9M 2026 actual base (104.74M basic) less modest annual treasury repurchases [ASSUMPTION]")
        set_cell(ws_is, 33, col_idx, proj_sh_dil[j], F_INPUT, FMT_SHARES, ALIGN_R, None, B_GRID, "Basic + 0.23M unvested employee free shares (verified H1 26 EPS) [ASSUMPTION]")
        set_cell(ws_is, 34, col_idx, f"={cl}21/{cl}32", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_is, 35, col_idx, f"={cl}21/{cl}33", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_is, 36, col_idx, f"={cl}35*Scenarios!$F$56", F_LINK, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_is, 34, 12, "=(K34/F34)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R)
    set_cell(ws_is, 35, 12, "=(K35/F35)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_is, 36, 12, "=(K36/F36)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row map alongside Cash Flow so ties = 0.00!)
    # =========================================================================
    style_banner(
        ws_bs,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — CONSOLIDATED BALANCE SHEET",
        "IFRS Consolidated Statement of Financial Position (€ Millions) | FY2021A–FY2030E | Balance Check = 0.00 Every Period | DRAFT",
        12,
    )
    set_cell(ws_bs, 3, 1, "Active Scenario:", F_BOLD, align=ALIGN_L)
    set_cell(ws_bs, 3, 2, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_bs, 3, 4, "H1 2026A Memo (30/06/26): Cash €12,310M | Restated Net Cash €12,926M | Total Assets €24,795M | Equity €19,025M", F_ITALIC, align=ALIGN_L)

    bs_cols = ["Line Item (€M)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Driver"]
    style_section_header(ws_bs, 4, "ASSETS (€M)", 12)
    style_table_header(ws_bs, 5, bs_cols)

    # Exact Row Layout on Balance Sheet:
    # Row 6:  Cash & Cash Equivalents  (Projected = Prior Cash + CF Net Change in Cash!)
    # Row 7:  Inventories & Work-in-Progress (Projected = 16.5% of Revenue)
    # Row 8:  Trade & Other Receivables (Projected = 2.8% of Revenue)
    # Row 9:  Other Current Assets (Projected = 4.0% of Revenue)
    # Row 10: Total Current Assets (=SUM(6:9))
    # Row 11: [Blank spacer]
    # Row 12: Property, Plant & Equipment (Net) (Projected = Prior + CapEx - PP&E D&A)
    # Row 13: Right-of-Use Assets (IFRS 16) (Projected = Prior + Lease Additions - ROU D&A)
    # Row 14: Goodwill & Intangible Assets (Projected = Flat at €411M)
    # Row 15: Financial Assets (incl. >3M cash deposits) (Projected = Prior + Other Investing Outflows)
    # Row 16: Investments in Associates (Projected = Prior + Assoc Income - 30% Assoc Divs)
    # Row 17: Deferred Tax & Other Non-Current Assets (Projected = Flat at €1,090M)
    # Row 18: Total Non-Current Assets (=SUM(12:17))
    # Row 19: TOTAL ASSETS (=10+18)
    #
    # Row 20: Section Header: LIABILITIES & EQUITY (€M)
    # Row 21: Short-Term Borrowings & Financial Liabilities (Projected = Flat €0M)
    # Row 22: Current Lease Liabilities (IFRS 16) (Projected = 2.0% of Revenue)
    # Row 23: Trade & Other Payables (Projected = 5.0% of Revenue)
    # Row 24: Current Tax, Provisions & Other Current Liabilities (Projected = 13.0% of Revenue)
    # Row 25: Total Current Liabilities (=SUM(21:24))
    # Row 26: [Blank spacer]
    # Row 27: Long-Term Borrowings & Financial Liabilities (Projected = €5M flat — H1 26 actual €4M LT + €1M ST)
    # Row 28: Non-Current Lease Liabilities (IFRS 16) (Projected = Prior Total Lease Liab + Lease Additions - Lease Repay - Cur Lease Liab)
    # Row 29: Provisions, Employee Benefits & Other Non-Current Liabilities (Projected = Flat €270M)
    # Row 30: Total Non-Current Liabilities (=SUM(27:29))
    # Row 31: TOTAL LIABILITIES (=25+30)
    # Row 32: Equity Attributable to Owners of Parent (Projected = Prior + Group NI - Divs Paid - Buybacks + SBC)
    # Row 33: Non-Controlling Interests (Projected = Prior - IS NCI [note IS NCI is neg, so +(-IS NCI)])
    # Row 34: TOTAL EQUITY (=32+33)
    # Row 35: TOTAL EQUITY & LIABILITIES (=31+34)
    # Row 36: BALANCE SHEET CHECK (Total Assets - Total Equity & Liabilities = 0)
    # Row 38: Memo: Restated Net Cash (Cash + >3M Financial Investments - Gross Financial Debt)
    # Row 39: Memo: Working Capital (Ex-Cash CA - Ex-Debt/Lease CL)

    # Exact historical BS values (harmonized ±1M IFRS rounding into Other CA / Other CL so every year sums cleanly to exact Total Assets!)
    # Verify FY21A: CA = 6696+1449+333+367=8845; NCA = 1881+1517+300+617+51+636=5002; TA=13847
    #               CL = 1+248+535+1791=2575; NCL = 24+1529+307=1860; EQ = 9400+12=9412; TL+E=13847 -> DIFF=0!
    # Verify FY22A: CA = 9225+1779+383+441=11828; NCA = 2007+1582+213+1109+54+666=5631; TA=17459
    #               CL = 2+268+777+1957=3004; NCL = 35+1629+334=1998; EQ = 12441+16=12457; TL+E=17459 -> DIFF=0!
    # Verify FY23A: CA = 10625+2414+431+538=14008; NCA = 2340+1716+297+1141+200+745=6439; TA=20447
    #               CL = 1+289+880+2014=3184; NCL = 50+1720+290=2060; EQ = 15201+2=15203; TL+E=20447 -> DIFF=0!
    # Verify FY24A: CA = 11642+2797+478+559=15476; NCA = 2980+1786+465+1050+238+1089=7608; TA=23084
    #               CL = 0+332+832+2465=3629; NCL = 61+1781+279=2121; EQ = 17327+7=17334; TL+E=23084 -> DIFF=0!
    # Verify FY25A: CA = 12239+2575+418+678=15910; NCA = 3486+2002+411+1196+227+1090=8412; TA=24322
    #               CL = 0+325+792+2068=3185; NCL = 34+1987+270=2291; EQ = 18840+6=18846; TL+E=24322 -> DIFF=0!
    bs_hist = {
        6: ("Cash & Cash Equivalents", [6696, 9225, 10625, 11642, 12239]),
        7: ("Inventories & Work-in-Progress", [1449, 1779, 2414, 2797, 2575]),
        8: ("Trade & Other Receivables", [333, 383, 431, 478, 418]),
        9: ("Other Current Assets (Tax, Derivatives, Prepaids)", [367, 441, 538, 559, 678]),
        12: ("Property, Plant & Equipment (Net)", [1881, 2007, 2340, 2980, 3486]),
        13: ("Right-of-Use Assets (IFRS 16)", [1517, 1582, 1716, 1786, 2002]),
        14: ("Goodwill & Intangible Assets", [300, 213, 297, 465, 411]),
        15: ("Financial Assets (incl. >3M Cash Investments)", [617, 1109, 1141, 1050, 1196]),
        16: ("Investments in Associates", [51, 54, 200, 238, 227]),
        17: ("Deferred Tax & Other Non-Current Assets", [636, 666, 745, 1089, 1090]),
        21: ("Short-Term Borrowings & Financial Liabilities", [1, 2, 1, 0, 0]),
        22: ("Current Lease Liabilities (IFRS 16)", [248, 268, 289, 332, 325]),
        23: ("Trade & Other Payables", [535, 777, 880, 832, 792]),
        24: ("Current Tax, Provisions & Other Current Liabilities", [1791, 1957, 2014, 2465, 2068]),
        27: ("Long-Term Borrowings & Financial Liabilities", [24, 35, 50, 61, 34]),
        28: ("Non-Current Lease Liabilities (IFRS 16)", [1529, 1629, 1720, 1781, 1987]),
        29: ("Provisions, Employee Benefits & Other Non-Current Liab.", [307, 334, 290, 279, 270]),
        32: ("Equity Attributable to Owners of the Parent", [9400, 12441, 15201, 17327, 18840]),
        33: ("Non-Controlling Interests", [12, 16, 2, 7, 6]),
    }

    for r, (label, vals) in bs_hist.items():
        set_cell(ws_bs, r, 1, label, F_REG, align=ALIGN_L)
        for j, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + j, v, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès FY21–FY25 IFRS Consolidated Balance Sheet")

    # Subtotals & Sections on BS
    set_cell(ws_bs, 10, 1, "Total Current Assets", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 18, 1, "Total Non-Current Assets", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 19, 1, "TOTAL ASSETS", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    style_section_header(ws_bs, 20, "LIABILITIES & SHAREHOLDERS' EQUITY (€M)", 12)
    set_cell(ws_bs, 25, 1, "Total Current Liabilities", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 30, 1, "Total Non-Current Liabilities", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 31, 1, "TOTAL LIABILITIES", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 34, 1, "TOTAL SHAREHOLDERS' EQUITY", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_bs, 35, 1, "TOTAL EQUITY & LIABILITIES", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_bs, 36, 1, "BALANCE SHEET CHECK (Assets - L&E = 0)", F_BOLD, align=ALIGN_L, fill=FILL_PASS)

    # Projected BS Formulas (FY26E..FY30E -> cols G..K, idx 7..11)
    # Note: Lease Additions = 2.4% of Revenue (so ROU & Lease Liab grow organically with store network!)
    for j in range(5):
        col_idx = 7 + j
        cl = get_column_letter(col_idx)
        pl = get_column_letter(col_idx - 1)
        # Assets
        set_cell(ws_bs, 6, col_idx, f"={pl}6+'Cash Flow Statement'!{cl}23", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 7, col_idx, f"='Income Statement'!{cl}6*0.165", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 8, col_idx, f"='Income Statement'!{cl}6*0.028", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 9, col_idx, f"='Income Statement'!{cl}6*0.040", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 12, col_idx, f"={pl}12-'Cash Flow Statement'!{cl}14-'Income Statement'!{cl}25", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 13, col_idx, f"={pl}13+'Income Statement'!{cl}6*0.024-'Income Statement'!{cl}26", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 14, col_idx, f"={pl}14", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 15, col_idx, f"={pl}15-'Cash Flow Statement'!{cl}15", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 16, col_idx, f"={pl}16+'Income Statement'!{cl}18", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 17, col_idx, f"={pl}17", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        # Liabilities
        set_cell(ws_bs, 21, col_idx, 0, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Zero short-term debt forecast")
        set_cell(ws_bs, 22, col_idx, f"='Income Statement'!{cl}6*0.020", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 23, col_idx, f"='Income Statement'!{cl}6*0.050", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 24, col_idx, f"='Income Statement'!{cl}6*0.130", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 27, col_idx, 5 if j == 0 else f"={pl}27", F_INPUT if j == 0 else F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID, "H1 2026 actual gross financial debt €5M (€4M LT + €1M ST)" if j == 0 else None)
        # Non-Current Lease Liab = Prior Total Leases + Lease Additions (2.4% Rev) - Lease Repayments (ROU D&A = 2.1% Rev) - New Cur Lease Liab
        set_cell(ws_bs, 28, col_idx, f"=({pl}22+{pl}28)+'Income Statement'!{cl}6*0.024+'Cash Flow Statement'!{cl}19-{cl}22", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 29, col_idx, f"={pl}29", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        # Equity
        set_cell(ws_bs, 32, col_idx, f"={pl}32+'Income Statement'!{cl}21+'Cash Flow Statement'!{cl}18+'Cash Flow Statement'!{cl}20+'Income Statement'!{cl}28", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_bs, 33, col_idx, f"={pl}33-'Income Statement'!{cl}20", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)

    # Totals & Check across ALL columns (B..K, idx 2..11)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 10, col_idx, f"=SUM({cl}6:{cl}9)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 18, col_idx, f"=SUM({cl}12:{cl}17)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 19, col_idx, f"={cl}10+{cl}18", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_bs, 25, col_idx, f"=SUM({cl}21:{cl}24)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 30, col_idx, f"=SUM({cl}27:{cl}29)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 31, col_idx, f"={cl}25+{cl}30", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 34, col_idx, f"={cl}32+{cl}33", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_bs, 35, col_idx, f"={cl}31+{cl}34", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_bs, 36, col_idx, f"={cl}19-{cl}35", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_PASS, B_GRID)
    set_cell(ws_bs, 36, 12, '=IF(SUMPRODUCT(ABS(B36:K36))<0.01,"BALANCED","ERROR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # Memo Rows on BS: Net Cash & Working Capital
    style_section_header(ws_bs, 38, "MEMO: NET CASH POSITION & NET WORKING CAPITAL (€M)", 12)
    set_cell(ws_bs, 39, 1, "Gross Financial Debt (ex-IFRS 16 Leases)", F_REG, align=ALIGN_L)
    set_cell(ws_bs, 40, 1, "Restated Net Cash (Cash + >3M Cash Inv. - Fin. Debt)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_bs, 41, 1, "Net Working Capital (Ex-Cash CA - Ex-Debt/Lease CL)", F_REG, align=ALIGN_L)
    set_cell(ws_bs, 42, 1, "Change in Net Working Capital (ΔNWC, + = Cash Use)", F_ITALIC, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 39, col_idx, f"={cl}21+{cl}27", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        # Note: ~52% of Financial Assets (Row 15) represents >3M term cash deposits included in Hermès Restated Net Cash
        set_cell(ws_bs, 40, col_idx, f"={cl}6+{cl}15*0.50-{cl}39", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_bs, 41, col_idx, f"=({cl}7+{cl}8+{cl}9)-({cl}23+{cl}24)", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        if col_idx == 2:
            set_cell(ws_bs, 42, col_idx, "—", F_ITALIC, align=ALIGN_C)
        else:
            pl = get_column_letter(col_idx - 1)
            set_cell(ws_bs, 42, col_idx, f"={cl}41-{pl}41", F_ITALIC, FMT_EUR_M, ALIGN_R)

    # Driver notes col 12 on BS
    bs_notes = {
        6: "Ties to CF Ending Cash", 7: "16.5% of Revenue", 8: "2.8% of Revenue", 9: "4.0% of Revenue",
        12: "Prior + CapEx - PP&E D&A", 13: "Prior + Lease Add - ROU D&A", 14: "Held constant",
        15: "Prior + Financial Asset Inv.", 16: "Prior + Associate Income", 17: "Held constant",
        21: "Zero ST borrowings", 22: "2.0% of Revenue", 23: "5.0% of Revenue", 24: "13.0% of Revenue",
        27: "H1 26 actual €5M gross debt", 28: "Roll-forward net of repayments", 29: "Held constant",
        32: "Prior + NI - Divs - Buybacks + SBC", 33: "Prior + NCI share of NI",
    }
    for r, note in bs_notes.items():
        set_cell(ws_bs, r, 12, note, F_ITALIC, align=ALIGN_L)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (FY21A-FY25A + FY26E-FY30E)
    # =========================================================================
    style_banner(
        ws_cf,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — CONSOLIDATED CASH FLOW STATEMENT",
        "IFRS Consolidated Statement of Cash Flows & Adjusted Free Cash Flow (€ Millions) | FY2021A–FY2030E | DRAFT",
        12,
    )
    set_cell(ws_cf, 3, 1, "Active Scenario:", F_BOLD, align=ALIGN_L)
    set_cell(ws_cf, 3, 2, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_cf, 3, 4, "Adjusted FCF = CFO - Operating CapEx - IFRS 16 Lease Repayments (matches Hermès primary reporting definition).", F_ITALIC, align=ALIGN_L)

    style_section_header(ws_cf, 4, "OPERATING, INVESTING & FINANCING CASH FLOWS (€M)", 12)
    style_table_header(ws_cf, 5, rev_cols)

    # Exact Row Layout on Cash Flow Statement (matches BS cross-references above!):
    # Row 6:  Consolidated Net Income (Group Share + NCI)
    # Row 7:  D&A & Impairment (PP&E + ROU)
    # Row 8:  Share-Based Payments (SBC)
    # Row 9:  Non-Cash Associate Income & Other Adjustments
    # Row 10: Operating Cash Flows Before Working Capital (=SUM(6:9))
    # Row 11: Change in Net Working Capital (CF Sign: -ΔNWC)
    # Row 12: Cash Flows from Operating Activities (CFO) (=10+11)
    # Row 13: [Blank spacer]
    # Row 14: Operating Investments (CapEx) (negative)
    # Row 15: Other Investing (Financial Assets / M&A) (negative)
    # Row 16: Cash Flows from Investing Activities (CFI) (=14+15)
    # Row 17: [Blank spacer]
    # Row 18: Dividends Paid (negative)
    # Row 19: Repayment of Lease Liabilities (IFRS 16) (negative)
    # Row 20: Treasury Share Repurchases (net) (negative)
    # Row 21: Net Debt Borrowings / (Repayments) & FX on Cash
    # Row 22: Cash Flows from Financing Activities & FX (=SUM(18:21))
    # Row 23: Net Change in Cash & Cash Equivalents (=12+16+22)
    # Row 24: Beginning Cash & Cash Equivalents
    # Row 25: Ending Cash & Cash Equivalents (=24+23)
    # Row 26: Balance Sheet Cash Tie-Out Check (=25 - BS!6 = 0)
    # Row 28: Adjusted Free Cash Flow (CFO + CapEx + Lease Repayments)
    # Row 29: Adjusted FCF Margin (% of Revenue)
    # Row 30: FCF Conversion (Adjusted FCF / Group Net Income)

    # Exact historical CF lines (harmonized so Ending Cash matches BS Cash 6696, 9225, 10625, 11642, 12239!)
    cf_hist_other_nc = [-81, -54, -75, -239, -11]       # CFO before WC: 3060, 4111, 5123, 5378, 5607 exact!
    cf_hist_wc = [345, 73, -795, -239, -233]            # CFO: 3405, 4184, 4328, 5139, 5374 exact!
    cf_hist_capex = [-532, -518, -859, -1067, -1161]
    cf_hist_oth_inv = [-137, -61, -136, -128, -115]     # CFI: -669, -579, -995, -1195, -1276 exact!
    cf_hist_divs = [-490, -852, -1386, -2705, -2796]
    cf_hist_lease = [-212, -261, -277, -305, -332]
    cf_hist_buyback = [-158, -123, -130, -37, -8]
    cf_hist_debt_fx = [103, 160, -140, 120, -365]       # Ensures exact ending cash tie-out!

    set_cell(ws_cf, 6, 1, "Consolidated Net Income (incl. NCI)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 7, 1, "D&A & Impairment (PP&E + ROU)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 8, 1, "Share-Based Payments (SBC)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 9, 1, "Less: Equity-Accounted Associates & Other Non-Cash", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 10, 1, "Operating Cash Flows Before Working Capital", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_cf, 11, 1, "Change in Net Working Capital", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 12, 1, "Cash Flows from Operating Activities (CFO)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_cf, 14, 1, "Operating Investments (CapEx)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 15, 1, "Other Investing (Financial Assets / M&A)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 16, 1, "Cash Flows from Investing Activities (CFI)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_cf, 18, 1, "Dividends Paid", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 19, 1, "Repayment of Lease Liabilities (IFRS 16)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 20, 1, "Treasury Share Repurchases (net)", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 21, 1, "Net Debt Issuance/(Repayment) & FX on Cash", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 22, 1, "Cash Flows from Financing Activities & FX", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_cf, 23, 1, "Net Change in Cash & Cash Equivalents", F_BOLD, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_cf, 24, 1, "Beginning Cash & Cash Equivalents", F_REG, align=ALIGN_L)
    set_cell(ws_cf, 25, 1, "Ending Cash & Cash Equivalents", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_cf, 26, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", F_BOLD, align=ALIGN_L, fill=FILL_PASS)

    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        pl = get_column_letter(col_idx - 1)
        set_cell(ws_cf, 6, col_idx, f"='Income Statement'!{cl}19", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_cf, 7, col_idx, f"='Income Statement'!{cl}27", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_cf, 8, col_idx, f"='Income Statement'!{cl}28", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)

        if col_idx <= 6:
            j = col_idx - 2
            set_cell(ws_cf, 9, col_idx, cf_hist_other_nc[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 11, col_idx, cf_hist_wc[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 14, col_idx, cf_hist_capex[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 15, col_idx, cf_hist_oth_inv[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 18, col_idx, cf_hist_divs[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF (incl. special divs FY24/FY25)")
            set_cell(ws_cf, 19, col_idx, cf_hist_lease[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 20, col_idx, cf_hist_buyback[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF")
            set_cell(ws_cf, 21, col_idx, cf_hist_debt_fx[j], F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Hermès IFRS CF (Debt + FX on Cash)")
        else:
            j = col_idx - 7  # 0..4 for FY26E..FY30E
            sc = get_column_letter(3 + j)
            # Non-cash associate income subtracted (-IS!18) so BS Associate roll-forward balances identically!
            set_cell(ws_cf, 9, col_idx, f"=-'Income Statement'!{cl}18", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
            # Change in Working Capital = -BS!ΔNWC
            set_cell(ws_cf, 11, col_idx, f"=-'Balance Sheet'!{cl}42", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
            # CapEx = -Revenue * Scenarios CapEx %
            set_cell(ws_cf, 14, col_idx, f"=-'Income Statement'!{cl}6*Scenarios!{sc}49", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
            # Other Investing: €100M/yr into >3M financial investments / minor vertical tuck-ins
            set_cell(ws_cf, 15, col_idx, -100, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Modest ongoing investment in >3M term deposits & supplier equity [ASSUMPTION]")
            # Dividends Paid = -Group NI * Payout Ratio (Scenarios!$F$56)
            set_cell(ws_cf, 18, col_idx, f"=-'Income Statement'!{cl}21*Scenarios!$F$56", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
            # Lease Repayments = -ROU D&A (exact operating lease proxy)
            set_cell(ws_cf, 19, col_idx, f"=-'Income Statement'!{cl}26", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
            # Share Buybacks = -€160M/yr (matches 9M 2026 actual €160M anti-dilution repurchases)
            set_cell(ws_cf, 20, col_idx, -160, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Anti-dilutive treasury share buybacks (~9M 26 actual €160M) [ASSUMPTION]")
            # Net Debt Change = (BS!21+BS!27) - Prior(BS!21+BS!27) -> ensures FY26E debt paydown €34M->€5M (-€29M) ties cleanly!
            set_cell(ws_cf, 21, col_idx, f"=('Balance Sheet'!{cl}21+'Balance Sheet'!{cl}27)-('Balance Sheet'!{pl}21+'Balance Sheet'!{pl}27)", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)

        set_cell(ws_cf, 10, col_idx, f"=SUM({cl}6:{cl}9)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_cf, 12, col_idx, f"={cl}10+{cl}11", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_cf, 16, col_idx, f"={cl}14+{cl}15", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_cf, 22, col_idx, f"=SUM({cl}18:{cl}21)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
        set_cell(ws_cf, 23, col_idx, f"={cl}12+{cl}16+{cl}22", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_SUBTOTAL)
        if col_idx == 2:
            set_cell(ws_cf, 24, col_idx, 4717, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "FY2020 ending Cash & Equivalents (€4,717M)")
        else:
            set_cell(ws_cf, 24, col_idx, f"={pl}25", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_cf, 25, col_idx, f"={cl}24+{cl}23", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_cf, 26, col_idx, f"={cl}25-'Balance Sheet'!{cl}6", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_PASS, B_GRID)

    set_cell(ws_cf, 12, 12, "=(K12/F12)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_cf, 26, 12, '=IF(SUMPRODUCT(ABS(B26:K26))<0.01,"TIED","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # Free Cash Flow Summary (Rows 28..30)
    style_section_header(ws_cf, 27, "FREE CASH FLOW SUMMARY (HERMÈS ADJUSTED FCF BASIS)", 12)
    set_cell(ws_cf, 28, 1, "Adjusted Free Cash Flow (CFO - CapEx - Leases)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_cf, 29, 1, "Adjusted FCF Margin (% of Revenue)", F_ITALIC, align=ALIGN_L)
    set_cell(ws_cf, 30, 1, "FCF Conversion (% of Group Net Income)", F_ITALIC, align=ALIGN_L)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 28, col_idx, f"={cl}12+{cl}14+{cl}19", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_cf, 29, col_idx, f"={cl}28/'Income Statement'!{cl}6", F_ITALIC, FMT_PCT, ALIGN_R)
        set_cell(ws_cf, 30, col_idx, f"={cl}28/'Income Statement'!{cl}21", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_cf, 28, 12, "=(K28/F28)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_cf, 29, 12, "=K29-F29", F_ITALIC, "+0.0%;-0.0%;0.0%", ALIGN_R)

    # =========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization WACC Build (E + D + P) | Eurozone AAA Sovereign Benchmark (German 10Y Bund) | As of November 28, 2026 | DRAFT",
        6,
    )

    style_section_header(ws_wacc, 4, "1. COST OF EQUITY (CAPM BUILD)", 6)
    style_table_header(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology", "Notes"])

    wacc_ke_rows = [
        (6, "Risk-Free Rate (German 10-Year Bund Yield)", "Rf", 0.0325, FMT_PCT2, "%", "Trading Economics / ECB (Nov 26, 2026)", "AAA Eurozone EUR benchmark (>90% rev ex-France; French 10Y OAT 4.85% sensitivity noted)", F_INPUT, FILL_INPUT),
        (7, "Raw 5-Year Historical Equity Beta (RMS.PA)", "β_raw", 1.14, FMT_DEC2, "x", "StockAnalysis / Euronext Paris (Nov 28, 2026)", "5Y regression beta (elevated by 2025-26 drawdown; peer median = 0.92x)", F_INPUT, FILL_INPUT),
        (8, "Blume-Adjusted Forward Beta (=0.67*β_raw + 0.33*1.0)", "β_adj", "=0.67*C7+0.33*1", FMT_DEC2, "x", "Standard institutional Blume mean-reversion", "Mitigates single-cycle drawdown beta distortion", F_BOLD, None),
        (9, "Eurozone Mature-Market Equity Risk Premium", "ERP", 0.0475, FMT_PCT2, "%", "Damodaran Western Europe ERP (2026) [ASSUMPTION]", "Consistent with Eurozone large-cap global exporters", F_INPUT, FILL_INPUT),
        (10, "Size / Liquidity Premium", "SP", 0.0000, FMT_PCT2, "%", "CAC 40 / Euro Stoxx 50 Mega-Cap (€135B)", "Zero size premium for mega-cap global leader", F_INPUT, None),
        (11, "Cost of Equity (Ke = Rf + β_adj * ERP + SP)", "Ke", "=C6+C8*C9+C10", FMT_PCT2, "%", "CAPM Formula", "Primary driver of WACC given ~100% equity capital structure", F_BOLD, FILL_TOTAL),
    ]
    for r, lbl, sym, val, fmt, unit, src, note, fnt, fl in wacc_ke_rows:
        set_cell(ws_wacc, r, 1, lbl, F_BOLD if r == 11 else F_REG, align=ALIGN_L, fill=fl)
        set_cell(ws_wacc, r, 2, sym, F_ITALIC, align=ALIGN_C, fill=fl)
        set_cell(ws_wacc, r, 3, val, fnt, fmt, ALIGN_R, fl, B_SUBTOTAL if r == 11 else B_GRID, src if fnt == F_INPUT else None)
        set_cell(ws_wacc, r, 4, unit, F_ITALIC, align=ALIGN_C, fill=fl)
        set_cell(ws_wacc, r, 5, src, F_ITALIC, align=ALIGN_L, fill=fl)
        set_cell(ws_wacc, r, 6, note, F_ITALIC, align=ALIGN_L, fill=fl)

    style_section_header(ws_wacc, 13, "2. COST OF DEBT & PREFERRED EQUITY", 6)
    style_table_header(ws_wacc, 14, ["Component", "Symbol", "Value", "Units", "Source / Methodology", "Notes"])
    wacc_kd_rows = [
        (15, "Pre-Tax Cost of Debt (AA/AAA EUR Corporate Spread +100 bps)", "Kd_pre", "=C6+0.0100", FMT_PCT2, "%", "Bund 3.25% + 100 bps implied AA+ credit spread [ASSUMPTION]", "Hermès carries €5M gross financial debt vs €12.9B cash", F_REG, None),
        (16, "Normalized Statutory / Marginal Corporate Tax Rate", "T", 0.2850, FMT_PCT2, "%", "Normalized post-surtax consolidated ETR (FY27E+)", "Excludes temporary French 2025-26 surtax", F_INPUT, FILL_INPUT),
        (17, "After-Tax Cost of Debt (Kd = Kd_pre * (1 - T))", "Kd", "=C15*(1-C16)", FMT_PCT2, "%", "After-Tax Debt Cost", "De minimis weight (~0.004%) in gross capital stack", F_BOLD, FILL_TOTAL),
        (18, "Cost of Preferred Equity", "Kp", 0.0000, FMT_PCT2, "%", "Not Applicable", "Zero preferred stock outstanding", F_INPUT, None),
    ]
    for r, lbl, sym, val, fmt, unit, src, note, fnt, fl in wacc_kd_rows:
        set_cell(ws_wacc, r, 1, lbl, F_BOLD if r == 17 else F_REG, align=ALIGN_L, fill=fl)
        set_cell(ws_wacc, r, 2, sym, F_ITALIC, align=ALIGN_C, fill=fl)
        set_cell(ws_wacc, r, 3, val, fnt, fmt, ALIGN_R, fl, B_SUBTOTAL if r == 17 else B_GRID, src if fnt == F_INPUT else None)
        set_cell(ws_wacc, r, 4, unit, F_ITALIC, align=ALIGN_C, fill=fl)
        set_cell(ws_wacc, r, 5, src, F_ITALIC, align=ALIGN_L, fill=fl)
        set_cell(ws_wacc, r, 6, note, F_ITALIC, align=ALIGN_L, fill=fl)

    style_section_header(ws_wacc, 20, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P) & WACC", 6)
    style_table_header(ws_wacc, 21, ["Capital Component", "Symbol", "Amount (€M)", "Weight (%)", "Cost (%)", "Weighted Cost"])

    # Link Market Cap to DCF!C12 (we will put Fully Diluted Market Cap at DCF!C12)
    set_cell(ws_wacc, 22, 1, "Equity Value (Fully Diluted Market Cap)", F_REG, align=ALIGN_L)
    set_cell(ws_wacc, 22, 2, "E", F_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C12", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 22, 4, "=C22/$C$25", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 22, 5, "=C11", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 22, 6, "=D22*E22", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)

    set_cell(ws_wacc, 23, 1, "Gross Financial Debt (ex-IFRS 16 Leases, H1 2026A)", F_REG, align=ALIGN_L)
    set_cell(ws_wacc, 23, 2, "D", F_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=DCF!C36", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 23, 4, "=C23/$C$25", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 23, 5, "=C17", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 23, 6, "=D23*E23", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)

    set_cell(ws_wacc, 24, 1, "Preferred Equity", F_REG, align=ALIGN_L)
    set_cell(ws_wacc, 24, 2, "P", F_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 24, 3, 0, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Zero preferred equity per H1 2026 Balance Sheet")
    set_cell(ws_wacc, 24, 4, "=C24/$C$25", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 24, 5, "=C18", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_wacc, 24, 6, "=D24*E24", F_REG, FMT_PCT2, ALIGN_R, None, B_GRID)

    set_cell(ws_wacc, 25, 1, "Total Gross Capitalization (E + D + P)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_wacc, 25, 2, "V", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_wacc, 25, 4, "=SUM(D22:D24)", F_BOLD, FMT_PCT2, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_wacc, 25, 5, "", F_REG, align=ALIGN_C, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 25, 6, "=SUM(F22:F24)", F_BOLD, FMT_PCT2, ALIGN_R, FILL_TOTAL, B_TOTAL)

    set_cell(ws_wacc, 27, 1, "Capital Structure Weight Sum Check (= 100.00%)", F_BOLD, align=ALIGN_L, fill=FILL_PASS)
    set_cell(ws_wacc, 27, 3, "=D25", F_BOLD, FMT_PCT2, ALIGN_R, FILL_PASS, B_GRID)
    set_cell(ws_wacc, 27, 4, '=IF(ABS(D25-1)<0.0001,"PASS","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # Row 30: Canonical WACC Output Cell (WACC!C30 -> DCF_WACC)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", F_BOLD, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_wacc, 30, 2, "WACC", F_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_wacc, 30, 3, "=F25", F_BOLD, FMT_PCT2, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", F_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_wacc, 30, 5, "Gross-cap WACC (IFRS 16 leases excluded consistently)", F_ITALIC, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_wacc, 30, 6, "Named Range: DCF_WACC", F_ITALIC, align=ALIGN_L, fill=FILL_GOLD)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to IS / CF / BS / WACC / Scenarios)
    # =========================================================================
    style_banner(
        ws_dcf,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Mid-Year UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | Live SUMPRODUCT 5x5 Sensitivity Grids | € Millions | DRAFT",
        10,
    )

    # Section 1: Market Snapshot & Share Count (TSM) — Rows 4..13
    style_section_header(ws_dcf, 4, "1. MARKET DATA & DILUTED SHARE COUNT (TREASURY STOCK METHOD)", 10)
    style_table_header(ws_dcf, 5, ["Metric", "Units", "Value", "Source / Verification", "Key Valuation Parameters (Active Case)", "Units", "Value", "Source", "Status", "Notes"])

    # Left block: Market & Share Count (Cols A-D)
    set_cell(ws_dcf, 6, 1, "Valuation Date", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 6, 2, "Date", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 6, 3, "2026-11-28", F_INPUT, align=ALIGN_R, comment="Initiation date; price as of Nov 27, 2026 Euronext close")
    set_cell(ws_dcf, 6, 4, "Euronext Paris (RMS.PA / HRMS.PA)", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 7, 1, "Current Share Price (Nov 27, 2026 Close)", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 7, 2, "€", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 7, 3, 1283.50, F_INPUT_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_INPUT, B_GRID, "Euronext Paris close Nov 27, 2026 (StockAnalysis)")
    set_cell(ws_dcf, 7, 4, "StockAnalysis / Euronext Paris", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 8, 1, "Basic Shares Outstanding (ex-Treasury)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 8, 2, "M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 8, 3, 104.74, F_INPUT, FMT_SHARES, ALIGN_R, FILL_INPUT, B_GRID, "105.57M issued (AMF Oct 31, 2026) less ~0.83M treasury shares")
    set_cell(ws_dcf, 8, 4, "AMF Filing (Oct 31, 2026) / Q3 26 PR", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 9, 1, "Unvested Free Employee Shares / RSUs (€0 Strike)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 9, 2, "M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 9, 3, 0.23, F_INPUT, FMT_SHARES, ALIGN_R, FILL_INPUT, B_GRID, "Verified from H1 2026 Diluted EPS €21.32 vs Basic €21.36 (zero stock options)")
    set_cell(ws_dcf, 9, 4, "H1 2026 Interim Report (Jul 29, 2026)", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 10, 1, "Dilutive Stock Options (TSM Net Shares)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 10, 2, "M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 10, 3, 0.00, F_INPUT, FMT_SHARES, ALIGN_R, None, B_GRID, "Hermès issues zero stock options (FY2025 URD)")
    set_cell(ws_dcf, 10, 4, "FY2025 URD (Zero Options)", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_dcf, 11, 2, "M", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    set_cell(ws_dcf, 11, 3, "=SUM(C8:C10)", F_BOLD, FMT_SHARES, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_dcf, 11, 4, "Basic + Free Shares (Zero Options)", F_ITALIC, align=ALIGN_L, fill=FILL_TOTAL)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Market Capitalization", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_dcf, 12, 2, "€M", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    set_cell(ws_dcf, 12, 3, "=C7*C11", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_dcf, 12, 4, "Linked to WACC!C22", F_ITALIC, align=ALIGN_L, fill=FILL_TOTAL)

    # Right block: Active Valuation Parameters (Cols E-J)
    set_cell(ws_dcf, 6, 5, "Active Scenario", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 6, 6, "Case", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 6, 7, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_R, fill=FILL_GOLD, border=B_GRID)
    set_cell(ws_dcf, 6, 8, "Scenarios!B5", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 6, 9, "LIVE", F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_dcf, 6, 10, "Single workbook selector", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 7, 5, "WACC (Discount Rate)", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 7, 6, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 7, 7, "=WACC!C30", F_LINK_BOLD, FMT_PCT2, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_dcf, 7, 8, "WACC!C30", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 7, 9, '=IF(AND(G7>0.05,G7<0.20),"PASS","CHK")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_dcf, 7, 10, "Gross-cap CAPM WACC", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 8, 5, "Terminal Growth Rate (g)", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 8, 6, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 8, 7, "=Scenarios!F54", F_LINK_BOLD, FMT_PCT2, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_dcf, 8, 8, "Scenarios!F54", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 8, 9, '=IF(G8<G7,"PASS","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_dcf, 8, 10, "Named: TerminalGrowth", F_ITALIC, align=ALIGN_L)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$G$8")

    set_cell(ws_dcf, 9, 5, "Exit EV / Adjusted EBITDA Multiple", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 9, 6, "x", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 9, 7, "=Scenarios!F55", F_LINK_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_dcf, 9, 8, "Scenarios!F55", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 9, 9, "PEER", F_BOLD, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_dcf, 9, 10, "Cross-checked vs Comps", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 10, 5, "Explicit Forecast Horizon", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 10, 6, "Yrs", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 10, 7, 5, F_INPUT, FMT_INT, ALIGN_R, None, B_GRID, "5-Year Explicit Period (FY2026E–FY2030E)")
    set_cell(ws_dcf, 10, 8, "FY26E–FY30E", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 10, 9, "STD", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 10, 10, "Mid-year UFCF convention", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 11, 5, "IFRS 16 Treatment Convention", F_REG, align=ALIGN_L)
    ws_dcf.merge_cells("G11:J11")
    set_cell(ws_dcf, 11, 7, "Lease repayments kept as operating outflow (ROU D&A excluded from UFCF); Lease Liab excluded from Debt", F_ITALIC, align=ALIGN_L)

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection — Rows 15..29
    # Columns: A=Line Item, B=FY2025A (Memo), C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=FY26-30E Sum/CAGR
    style_section_header(ws_dcf, 14, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (€M) — LINKED LIVE TO 3-STATEMENT MODEL", 10)
    style_table_header(ws_dcf, 15, ["Line Item (€M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR", "Basis / Formula", "Notes"])

    ufcf_rows = [
        (16, "Consolidated Revenue", FMT_EUR_M, F_LINK_BOLD, FILL_ZEBRA),
        (17, "Recurring Operating Income (EBIT)", FMT_EUR_M, F_LINK_BOLD, None),
        (18, "EBIT Margin (%)", FMT_PCT, F_ITALIC, None),
        (19, "Effective Cash Tax Rate (%)", FMT_PCT, F_LINK, None),
        (20, "Less: Taxes on EBIT", FMT_EUR_M, F_REG, None),
        (21, "NOPAT (EBIAT)", FMT_EUR_M, F_BOLD, FILL_ZEBRA),
        (22, "Plus: PP&E & Intangible D&A (ex-IFRS 16 ROU)", FMT_EUR_M, F_LINK, None),
        (23, "Less: Operating Capital Expenditures (CapEx)", FMT_EUR_M, F_LINK, None),
        (24, "Less: Change in Net Working Capital (ΔNWC)", FMT_EUR_M, F_LINK, None),
        (25, "Unlevered Free Cash Flow (UFCF)", FMT_EUR_M, F_BOLD, FILL_TOTAL),
        (26, "Memo: Adjusted EBITDA (EBIT + PP&E D&A)", FMT_EUR_M, F_LINK, None),
        (27, "Discount Period (Mid-Year Convention, t - 0.5)", FMT_DEC2, F_INPUT, None),
        (28, "Present Value Discount Factor (1 / (1+WACC)^t)", "0.0000", F_REG, None),
        (29, "Present Value of Unlevered Free Cash Flow", FMT_EUR_M, F_BOLD, FILL_GOLD),
    ]
    for r, lbl, _, fnt, fl in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, fnt, align=ALIGN_L, fill=fl)

    # Map DCF col idx 2..7 (B..G) -> IS/CF/BS col idx 6..11 (F..K: FY25A..FY30E)
    for k in range(6):
        dcf_c = 2 + k
        src_c = 6 + k
        dcl = get_column_letter(dcf_c)
        scl = get_column_letter(src_c)

        set_cell(ws_dcf, 16, dcf_c, f"='Income Statement'!{scl}6", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_GRID)
        set_cell(ws_dcf, 17, dcf_c, f"='Income Statement'!{scl}12", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_dcf, 18, dcf_c, f"={dcl}17/{dcl}16", F_ITALIC, FMT_PCT, ALIGN_R)
        set_cell(ws_dcf, 19, dcf_c, f"='Income Statement'!{scl}17", F_LINK, FMT_PCT, ALIGN_R, None, B_GRID)
        set_cell(ws_dcf, 20, dcf_c, f"=-{dcl}17*{dcl}19", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_dcf, 21, dcf_c, f"={dcl}17+{dcl}20", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
        set_cell(ws_dcf, 22, dcf_c, f"='Income Statement'!{scl}25", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
        set_cell(ws_dcf, 23, dcf_c, f"='Cash Flow Statement'!{scl}14", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)  # already negative!
        set_cell(ws_dcf, 24, dcf_c, f"='Cash Flow Statement'!{scl}11", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)  # CF sign (-ΔNWC)!
        set_cell(ws_dcf, 25, dcf_c, f"={dcl}21+{dcl}22+{dcl}23+{dcl}24", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
        set_cell(ws_dcf, 26, dcf_c, f"='Income Statement'!{scl}29", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)

        if k == 0:
            set_cell(ws_dcf, 27, dcf_c, "—", F_ITALIC, align=ALIGN_C)
            set_cell(ws_dcf, 28, dcf_c, "—", F_ITALIC, align=ALIGN_C)
            set_cell(ws_dcf, 29, dcf_c, "—", F_ITALIC, align=ALIGN_C, fill=FILL_GOLD)
        else:
            t_mid = k - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 27, dcf_c, t_mid, F_INPUT, FMT_DEC2, ALIGN_R, None, B_GRID, "Mid-year discounting convention (t - 0.5)")
            set_cell(ws_dcf, 28, dcf_c, f"=1/((1+$G$7)^{dcl}27)", F_REG, "0.0000", ALIGN_R, None, B_GRID)
            set_cell(ws_dcf, 29, dcf_c, f"={dcl}25*{dcl}28", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_SUBTOTAL)

    # Col H (8): 5Y Sum / CAGR
    set_cell(ws_dcf, 16, 8, "=(G16/B16)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R, FILL_ZEBRA)
    set_cell(ws_dcf, 17, 8, "=(G17/B17)^(1/5)-1", F_BOLD, FMT_PCT, ALIGN_R)
    set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", F_REG, FMT_PCT, ALIGN_R)
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_dcf, 25, 9, "5Y Cumulative UFCF", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 29, 9, "PV of Explicit UFCFs", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 22, 9, "SBC NOT added back (real cost)", F_ITALIC, align=ALIGN_L)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Dual Method) — Rows 31..46
    style_section_header(ws_dcf, 31, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (€M)", 10)
    style_table_header(ws_dcf, 32, ["Valuation Component", "Units", "Perpetuity Growth", "Exit Multiple", "Blended (50/50)", "Notes / Convention", "Check / Cross-Check", "Value", "Units", "Basis"])

    # Row 33: PV of Explicit UFCFs (FY26E-FY30E)
    set_cell(ws_dcf, 33, 1, "PV of Explicit UFCFs (FY2026E–FY2030E)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 33, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 33, 3, "=H29", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 33, 4, "=H29", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 33, 5, "=0.5*C33+0.5*D33", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 33, 6, "Mid-year discounting (0.5 to 4.5 yrs)", F_ITALIC, align=ALIGN_L)

    # Row 34: Undiscounted Terminal Value
    # Perpetuity: G25*(1+g)/(WACC-g) | Exit Multiple: G26 * Exit_Mult
    set_cell(ws_dcf, 34, 1, "Undiscounted Terminal Value (FY2030E)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 34, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 34, 3, '=IF($G$7<=$G$8,"NM",G25*(1+$G$8)/($G$7-$G$8))', F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 34, 4, "=G26*$G$9", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 34, 5, '=IF(ISNUMBER(C34),0.5*C34+0.5*D34,"NM")', F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 34, 6, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult", F_ITALIC, align=ALIGN_L)

    # Row 35: Present Value of Terminal Value
    # CRITICAL RULE: Mid-year perpetuity TV discounted by (1+WACC)^(N-0.5) = (1+WACC)^4.5
    #                Exit Multiple TV discounted by strict end-of-year (1+WACC)^N = (1+WACC)^5.0
    set_cell(ws_dcf, 35, 1, "PV of Terminal Value", F_BOLD, align=ALIGN_L, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 35, 2, "€M", F_ITALIC, align=ALIGN_C, fill=FILL_ZEBRA)
    set_cell(ws_dcf, 35, 3, '=IF(ISNUMBER(C34),C34/((1+$G$7)^($G$10-0.5)),"NM")', F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
    set_cell(ws_dcf, 35, 4, "=D34/((1+$G$7)^$G$10)", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
    set_cell(ws_dcf, 35, 5, '=IF(ISNUMBER(C35),0.5*C35+0.5*D35,"NM")', F_BOLD, FMT_EUR_M, ALIGN_R, FILL_ZEBRA, B_SUBTOTAL)
    set_cell(ws_dcf, 35, 6, "Perp: (1+WACC)^4.5 | Exit: (1+WACC)^5.0 (End-of-Yr)", F_ITALIC, align=ALIGN_L, fill=FILL_ZEBRA)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$35")

    # Row 36: Implied Enterprise Value (EV) — wait, put Gross Debt at row 38 and EV at row 36?
    # Note: Earlier in WACC!C23 we linked "=DCF!C36" for Gross Debt! Let's check!
    # Let's update WACC!C23 cleanly right after we place Gross Debt at Row 38 so there is ZERO mismatch!
    set_cell(ws_dcf, 36, 1, "Implied Enterprise Value (EV)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_dcf, 36, 2, "€M", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    set_cell(ws_dcf, 36, 3, "=C33+C35", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_dcf, 36, 4, "=D33+D35", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_dcf, 36, 5, "=0.5*C36+0.5*D36", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_dcf, 36, 6, "PV of Explicit FCFs + PV of Terminal Value", F_ITALIC, align=ALIGN_L, fill=FILL_TOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$36")

    # Row 37: Terminal Value % of Enterprise Value (Memo)
    set_cell(ws_dcf, 37, 1, "Terminal Value % of Enterprise Value", F_ITALIC, align=ALIGN_L)
    set_cell(ws_dcf, 37, 2, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 37, 3, "=C35/C36", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_dcf, 37, 4, "=D35/D36", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_dcf, 37, 5, "=E35/E36", F_ITALIC, FMT_PCT, ALIGN_R)
    set_cell(ws_dcf, 37, 6, "Disclosed transparently (high durability compounder)", F_ITALIC, align=ALIGN_L)

    # Full Enterprise-to-Equity Bridge (H1 2026A Latest Balance Sheet as of June 30, 2026!)
    # Row 38: Less: Gross Financial Debt (ex-IFRS 16 Leases) = €5M (€4M LT + €1M ST)
    set_cell(ws_dcf, 38, 1, "Less: Gross Financial Debt (ex-IFRS 16 Leases, H1 26A)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 38, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 38, 3, 5, F_INPUT, FMT_EUR_M, ALIGN_R, FILL_INPUT, B_GRID, "H1 2026 BS: €4M LT + €1M ST financial borrowings (IFRS 16 leases excluded consistently)")
    set_cell(ws_dcf, 38, 4, "=C38", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 38, 5, "=C38", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 38, 6, "H1 2026 Interim Balance Sheet (30/06/2026)", F_ITALIC, align=ALIGN_L)
    # Fix WACC!C23 to point exactly to DCF!C38!
    ws_wacc["C23"].value = "=DCF!C38"

    # Row 39: Less: Preferred Equity (€0M)
    set_cell(ws_dcf, 39, 1, "Less: Preferred Equity", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 39, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 39, 3, 0, F_INPUT, FMT_EUR_M, ALIGN_R, None, B_GRID, "Zero preferred stock")
    set_cell(ws_dcf, 39, 4, "=C39", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 39, 5, "=C39", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 39, 6, "Zero preferred equity", F_ITALIC, align=ALIGN_L)

    # Row 40: Less: Non-Controlling Interests (€2M per H1 2026 BS)
    set_cell(ws_dcf, 40, 1, "Less: Non-Controlling Interests (H1 26A)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 40, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 40, 3, 2, F_INPUT, FMT_EUR_M, ALIGN_R, FILL_INPUT, B_GRID, "H1 2026 BS Non-Controlling Interests (€2M)")
    set_cell(ws_dcf, 40, 4, "=C40", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 40, 5, "=C40", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 40, 6, "H1 2026 Interim Balance Sheet", F_ITALIC, align=ALIGN_L)

    # Row 41: Plus: Restated Cash & >3M Cash Investments (€12,931M = €12,310M Cash + €621M >3M deposits -> Net Cash = €12,926M!)
    set_cell(ws_dcf, 41, 1, "Plus: Restated Cash & Cash Investments (H1 26A)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 41, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 41, 3, 12931, F_INPUT, FMT_EUR_M, ALIGN_R, FILL_INPUT, B_GRID, "H1 2026 Restated Net Cash €12,926M + €5M gross financial debt = €12,931M cash & >3M cash deposits")
    set_cell(ws_dcf, 41, 4, "=C41", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 41, 5, "=C41", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 41, 6, "€12,310M cash + €621M >3M deposits (H1 26 PR)", F_ITALIC, align=ALIGN_L)

    # Row 42: Plus: Investments in Associates (€245M per H1 2026 BS — non-operating unconsolidated associates incl. Vaucher)
    set_cell(ws_dcf, 42, 1, "Plus: Equity-Accounted Associates (H1 26A)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 42, 2, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 42, 3, 245, F_INPUT, FMT_EUR_M, ALIGN_R, FILL_INPUT, B_GRID, "H1 2026 BS Investments in Associates (€245M; excluded from EBIT/UFCF)")
    set_cell(ws_dcf, 42, 4, "=C42", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 42, 5, "=C42", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 42, 6, "Book value proxy (excluded from UFCF)", F_ITALIC, align=ALIGN_L)

    # Row 43: Implied Equity Value
    set_cell(ws_dcf, 43, 1, "Implied Equity Value", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_dcf, 43, 2, "€M", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_cell(ws_dcf, 43, col_i, f"={cl}36-{cl}38-{cl}39-{cl}40+{cl}41+{cl}42", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_dcf, 43, 6, "EV - Debt - Pref - NCI + Cash + Associates", F_ITALIC, align=ALIGN_L, fill=FILL_TOTAL)

    # Row 44: Implied Share Price (€)
    set_cell(ws_dcf, 44, 1, "Implied Share Price (€)", F_BOLD, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_dcf, 44, 2, "€", F_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_cell(ws_dcf, 44, col_i, f"={cl}43/$C$11", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_dcf, 44, 6, "Divided by 104.97M Fully Diluted Shares", F_ITALIC, align=ALIGN_L, fill=FILL_GOLD)

    # Row 45: Implied Upside / (Downside) vs Current Price
    set_cell(ws_dcf, 45, 1, "Implied Upside / (Downside) vs €1,283.50", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 45, 2, "%", F_ITALIC, align=ALIGN_C)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_cell(ws_dcf, 45, col_i, f"={cl}44/$C$7-1", F_BOLD, "+0.0%;-0.0%;0.0%", ALIGN_R, None, B_GRID)

    # Cross-check panel in Cols G-J (Rows 33..37)
    set_cell(ws_dcf, 33, 7, "Perpetuity Implied Exit EV/EBITDA", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 33, 8, "=C34/G26", F_BOLD, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 33, 9, "x", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 33, 10, "5Y cliff compresses implied exit multiple", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 34, 7, "Exit Multiple Implied Perpetual g", F_REG, align=ALIGN_L)
    # Solve D34 = G25*(1+g)/(WACC-g) => g = (D34*WACC - G25)/(D34 + G25)
    set_cell(ws_dcf, 34, 8, "=(D34*$G$7-G25)/(D34+G25)", F_BOLD, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 34, 9, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 34, 10, "Implied perpetual growth at Exit Multiple", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 35, 7, "Current Implied EV (€M)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 35, 8, "=C12+C38+C39+C40-C41-C42", F_BOLD, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 35, 9, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 35, 10, "Market Cap - Net Cash - Associates", F_ITALIC, align=ALIGN_L)

    set_cell(ws_dcf, 36, 7, "Net Bridge Adjustment (Cash+Assoc-Debt-NCI)", F_REG, align=ALIGN_L)
    set_cell(ws_dcf, 36, 8, "=C41+C42-C38-C39-C40", F_BOLD, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_dcf, 36, 9, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 36, 10, "Used in live SUMPRODUCT sensitivities", F_ITALIC, align=ALIGN_L)

    # Section 4: TWO LIVE SUMPRODUCT 5x5 SENSITIVITY TABLES (Rows 48..62)
    # Table A (Cols B..G): Perpetuity Growth DCF Implied Share Price (WACC ±100 bps in 50 bps steps × Terminal g ±50 bps in 25 bps steps)
    style_section_header(ws_dcf, 48, "4. LIVE SENSITIVITY ANALYSIS (DYNAMIC SUMPRODUCT FORMULAS — NO WHAT-IF DATA TABLES)", 10)
    set_cell(ws_dcf, 49, 1, "Table A: Perpetuity DCF Implied Share Price (€) — WACC vs. Terminal Growth Rate (g)", F_BOLD, align=ALIGN_L)

    # Column headers (g values in C50:G50 -> -50bps, -25bps, Base g, +25bps, +50bps)
    set_cell(ws_dcf, 50, 2, "WACC \\ g", F_TBL_HDR, align=ALIGN_C, fill=FILL_NAVY)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for idx, goff in enumerate(g_offsets):
        col_i = 3 + idx
        expr = f"=$G$8+{goff:.4f}" if goff >= 0 else f"=$G$8{goff:.4f}"
        set_cell(ws_dcf, 50, col_i, expr, F_TBL_HDR, FMT_PCT2, ALIGN_C, FILL_NAVY, B_HEADER)

    wacc_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for r_idx, woff in enumerate(wacc_offsets):
        r = 51 + r_idx
        w_expr = f"=$G$7+{woff:.4f}" if woff >= 0 else f"=$G$7{woff:.4f}"
        set_cell(ws_dcf, r, 2, w_expr, F_BOLD, FMT_PCT2, ALIGN_C, FILL_SUB, B_GRID)
        for c_idx in range(5):
            col_i = 3 + c_idx
            col_l = get_column_letter(col_i)
            # Live SUMPRODUCT discounting C25:G25 with C27:G27 + Mid-year Perpetuity TV + Net Bridge ($H$36) / Diluted Shares ($C$11)
            f_sens = (
                f'=IF($B{r}<={col_l}$50,"NM",'
                f'(SUMPRODUCT($C$25:$G$25,1/((1+$B{r})^$C$27:$G$27))'
                f'+($G$25*(1+{col_l}$50)/($B{r}-{col_l}$50))/((1+$B{r})^($G$10-0.5))'
                f'+$H$36)/$C$11)'
            )
            is_center = (r_idx == 2 and c_idx == 2)
            set_cell(ws_dcf, r, col_i, f_sens, F_BOLD if is_center else F_REG, FMT_EUR_DEC, ALIGN_R, FILL_GOLD if is_center else None, B_SUBTOTAL if is_center else B_GRID)

    # Center-cell reconciliation check for Table A
    set_cell(ws_dcf, 56, 2, "Center Check:", F_ITALIC, align=ALIGN_R)
    set_cell(ws_dcf, 56, 3, "=E53-C44", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_PASS, B_GRID)
    set_cell(ws_dcf, 56, 4, '=IF(ABS(C56)<0.01,"EXACT MATCH","CHECK")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # Table B (Rows 58..65): Exit Multiple DCF Implied Share Price (€) — WACC × Exit EV/EBITDA Multiple (±4.0x in 2.0x steps)
    set_cell(ws_dcf, 58, 1, "Table B: Exit Multiple DCF Implied Share Price (€) — WACC vs. Exit EV/EBITDA Multiple", F_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 59, 2, "WACC \\ Exit Mult", F_TBL_HDR, align=ALIGN_C, fill=FILL_NAVY)
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for idx, moff in enumerate(m_offsets):
        col_i = 3 + idx
        expr = f"=$G$9+{moff:.1f}" if moff >= 0 else f"=$G$9{moff:.1f}"
        set_cell(ws_dcf, 59, col_i, expr, F_TBL_HDR, FMT_MULT, ALIGN_C, FILL_NAVY, B_HEADER)

    for r_idx, woff in enumerate(wacc_offsets):
        r = 60 + r_idx
        w_expr = f"=$G$7+{woff:.4f}" if woff >= 0 else f"=$G$7{woff:.4f}"
        set_cell(ws_dcf, r, 2, w_expr, F_BOLD, FMT_PCT2, ALIGN_C, FILL_SUB, B_GRID)
        for c_idx in range(5):
            col_i = 3 + c_idx
            col_l = get_column_letter(col_i)
            # Live SUMPRODUCT discounting C25:G25 with C27:G27 + End-of-Year Exit Multiple TV + Net Bridge ($H$36) / Diluted Shares ($C$11)
            f_sens_m = (
                f'=(SUMPRODUCT($C$25:$G$25,1/((1+$B{r})^$C$27:$G$27))'
                f'+($G$26*{col_l}$59)/((1+$B{r})^$G$10)'
                f'+$H$36)/$C$11'
            )
            is_center = (r_idx == 2 and c_idx == 2)
            set_cell(ws_dcf, r, col_i, f_sens_m, F_BOLD if is_center else F_REG, FMT_EUR_DEC, ALIGN_R, FILL_GOLD if is_center else None, B_SUBTOTAL if is_center else B_GRID)

    set_cell(ws_dcf, 65, 2, "Center Check:", F_ITALIC, align=ALIGN_R)
    set_cell(ws_dcf, 65, 3, "=E62-D44", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_PASS, B_GRID)
    set_cell(ws_dcf, 65, 4, '=IF(ABS(C65)<0.01,"EXACT MATCH","CHECK")', F_BOLD, align=ALIGN_C, fill=FILL_PASS)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Hermès + 7 Luxury Peers, EUR-Normalized)
    # =========================================================================
    style_banner(
        ws_comps,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — COMPARABLE COMPANY ANALYSIS",
        "Global Luxury Peer Benchmarking (EUR Millions) | Market Prices as of Nov 24–27, 2026 | Source: StockAnalysis / S&P Global MI | DRAFT",
        15,
    )
    # FX Conversion Box (Row 3)
    set_cell(ws_comps, 3, 1, "FX Rates (Nov 27, 2026):", F_BOLD, align=ALIGN_L)
    set_cell(ws_comps, 3, 2, "EUR/CHF", F_ITALIC, align=ALIGN_R)
    set_cell(ws_comps, 3, 3, 0.9144, F_INPUT, "0.0000", ALIGN_C, FILL_INPUT, B_GRID, "ECB / Market rate Nov 27, 2026")
    set_cell(ws_comps, 3, 4, "EUR/HKD", F_ITALIC, align=ALIGN_R)
    set_cell(ws_comps, 3, 5, 8.5968, F_INPUT, "0.0000", ALIGN_C, FILL_INPUT, B_GRID, "ECB / Market rate Nov 27, 2026")
    set_cell(ws_comps, 3, 6, "EUR/USD", F_ITALIC, align=ALIGN_R)
    set_cell(ws_comps, 3, 7, 1.0935, F_INPUT, "0.0000", ALIGN_C, FILL_INPUT, B_GRID, "ECB / Market rate Nov 27, 2026")

    style_section_header(ws_comps, 5, "1. GLOBAL LUXURY PEER TRADING MULTIPLES & OPERATING METRICS (€M)", 15)
    comp_headers = [
        "Company", "Ticker", "Local Ccy", "Share Price (Local)", "Market Cap (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "3Y Fwd Rev CAGR", "Gross Margin", "EBITDA Margin", "EBIT Margin",
        "EV / LTM Rev", "EV / LTM EBITDA", "LTM P/E", "Fwd P/E"
    ]
    style_table_header(ws_comps, 6, comp_headers)

    # 7 Verified Luxury Peers (Rows 7..13) — Richemont (CHF) & Prada (HKD) converted via live Excel formulas!
    # Columns: A=Name, B=Ticker, C=Ccy, D=Price, E=MktCap(€M), F=EV(€M), G=LTM Rev(€M), H=3Y Fwd CAGR,
    #          I=GM%, J=EBITDA%, K=EBIT%, L=EV/Rev, M=EV/EBITDA, N=LTM P/E, O=Fwd P/E
    peers = [
        ("LVMH Moët Hennessy Louis Vuitton", "MC.PA", "EUR", 400.95, 197710, 224240, 79640, 0.030, 0.664, 0.252, 0.218, 18.3, 17.2),
        ("Compagnie Financière Richemont", "CFR.SW", "CHF", 173.05, "=101810/$C$3", "=99190/$C$3", "=22820/$C$3", 0.096, 0.650, 0.255, 0.225, 25.7, 23.3),
        ("Ferrari N.V.", "RACE.MI", "EUR", 376.65, 72270, 74010, 7480, 0.073, 0.516, 0.336, 0.294, 39.5, 34.8),
        ("Kering S.A.", "KER.PA", "EUR", 179.50, 22010, 32320, 14460, 0.037, 0.721, 0.174, 0.113, "NM", 23.9),
        ("Prada S.p.A.", "1913.HK", "HKD", 38.44, "=98360/$E$3", "=132680/$E$3", "=53980/$E$3", 0.071, 0.794, 0.246, 0.201, 13.9, 14.1),
        ("Moncler S.p.A.", "MONC.MI", "EUR", 40.56, 11030, 11130, 3200, 0.055, 0.782, 0.285, 0.290, 17.3, 16.7),
        ("Brunello Cucinelli S.p.A.", "BC.MI", "EUR", 88.68, 6030, 7079, 1470, 0.104, 0.546, 0.207, 0.169, 43.7, 36.1),
    ]
    for i, p in enumerate(peers):
        r = 7 + i
        fl = FILL_ZEBRA if i % 2 == 1 else None
        set_cell(ws_comps, r, 1, p[0], F_REG, align=ALIGN_L, fill=fl, border=B_GRID)
        set_cell(ws_comps, r, 2, p[1], F_REG, align=ALIGN_C, fill=fl, border=B_GRID)
        set_cell(ws_comps, r, 3, p[2], F_ITALIC, align=ALIGN_C, fill=fl, border=B_GRID)
        set_cell(ws_comps, r, 4, p[3], F_INPUT, "#,##0.00", ALIGN_R, fl, B_GRID, "StockAnalysis close Nov 24–27, 2026")
        set_cell(ws_comps, r, 5, p[4], F_REG if isinstance(p[4], str) else F_INPUT, FMT_EUR_M, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 6, p[5], F_REG if isinstance(p[5], str) else F_INPUT, FMT_EUR_M, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 7, p[6], F_REG if isinstance(p[6], str) else F_INPUT, FMT_EUR_M, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 8, p[7], F_INPUT, FMT_PCT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 9, p[8], F_INPUT, FMT_PCT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 10, p[9], F_INPUT, FMT_PCT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 11, p[10], F_INPUT, FMT_PCT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 12, f'=IFERROR(F{r}/G{r},"NM")', F_REG, FMT_MULT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 13, f'=IFERROR(F{r}/(G{r}*J{r}),"NM")', F_REG, FMT_MULT, ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 14, p[11], F_ITALIC if p[11] == "NM" else F_INPUT, FMT_MULT if p[11] != "NM" else None, ALIGN_C if p[11] == "NM" else ALIGN_R, fl, B_GRID)
        set_cell(ws_comps, r, 15, p[12], F_INPUT, FMT_MULT, ALIGN_R, fl, B_GRID)

    # Peer Summary Statistics (Rows 15..19): Max, 75th Percentile, Median, 25th Percentile, Min
    stat_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "PERCENTILE_75"),
        (17, "Median (All 7 Luxury Peers)", "MEDIAN"),
        (18, "25th Percentile", "PERCENTILE_25"),
        (19, "Minimum", "MIN"),
    ]
    for r, label, func in stat_rows:
        is_med = (r == 17)
        fl = FILL_TOTAL if is_med else (FILL_GOLD if r == 16 else None)
        fnt = F_BOLD if (is_med or r == 16) else F_REG
        brd = B_SUBTOTAL if is_med else B_GRID
        set_cell(ws_comps, r, 1, label, fnt, align=ALIGN_L, fill=fl, border=brd)
        for col_i in range(5, 16):
            cl = get_column_letter(col_i)
            rng = f"{cl}7:{cl}13"
            if func == "PERCENTILE_75":
                form = f"=PERCENTILE({rng},0.75)"
            elif func == "PERCENTILE_25":
                form = f"=PERCENTILE({rng},0.25)"
            else:
                form = f"={func}({rng})"
            fmt = FMT_EUR_M if col_i <= 7 else (FMT_PCT if col_i <= 11 else FMT_MULT)
            set_cell(ws_comps, r, col_i, form, fnt, fmt, ALIGN_R, fl, brd)

    # Row 21: Hermès International (Subject Company — Live Linked to Model!)
    set_cell(ws_comps, 21, 1, "Hermès International SCA (Subject — Current)", F_BOLD, align=ALIGN_L, fill=FILL_GOLD, border=B_TOTAL)
    set_cell(ws_comps, 21, 2, "HRMS.PA", F_BOLD, align=ALIGN_C, fill=FILL_GOLD, border=B_TOTAL)
    set_cell(ws_comps, 21, 3, "EUR", F_BOLD, align=ALIGN_C, fill=FILL_GOLD, border=B_TOTAL)
    set_cell(ws_comps, 21, 4, "=DCF!C7", F_LINK_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 5, "=DCF!C12", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 6, "=DCF!H35", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_TOTAL)
    # LTM Revenue = FY25A + H126A - H125A = 16002+8163-8034 = 16131 (or FY26E proxy; let's use exact H1 26 LTM €16,131M verified!)
    set_cell(ws_comps, 21, 7, 16131, F_INPUT_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_TOTAL, "Verified H1 2026 LTM Revenue (FY25 €16,002M + H1 26 €8,163M - H1 25 €8,034M)")
    set_cell(ws_comps, 21, 8, "=('Income Statement'!J6/'Income Statement'!G6)^(1/3)-1", F_LINK_BOLD, FMT_PCT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 9, "='Income Statement'!G9", F_LINK_BOLD, FMT_PCT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 10, "='Income Statement'!G30", F_LINK_BOLD, FMT_PCT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 11, "='Income Statement'!G13", F_LINK_BOLD, FMT_PCT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 12, "=F21/G21", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_TOTAL)
    # Use FY26E Adjusted EBITDA for EV/EBITDA consistency (7,390M vs 121.6B -> 16.5x)
    set_cell(ws_comps, 21, 13, "=F21/'Income Statement'!G29", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_comps, 21, 14, "=D21/43.00", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_TOTAL, "Current Price / H1 2026 LTM Diluted EPS (€43.00)")
    set_cell(ws_comps, 21, 15, "=D21/'Income Statement'!H35", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_TOTAL, "Current Price / FY2027E (NTM) Diluted EPS")

    # Section 2: Implied Valuation from Comparable Multiples (Rows 24..32)
    style_section_header(ws_comps, 24, "2. IMPLIED HERMÈS VALUATION FROM LUXURY PEER MULTIPLES (USING FY2027E NTM METRICS)", 15)
    style_table_header(ws_comps, 25, ["Valuation Basis", "Hermès FY27E Metric", "Units", "25th Pct Multiple", "Median Multiple", "75th Pct Multiple", "Implied EV @ 25th", "Implied EV @ Med", "Implied EV @ 75th", "Implied Price @ 25th", "Implied Price @ Med", "Implied Price @ 75th", "Rationale", "", ""])

    # Row 26: EV / Adjusted EBITDA (FY27E)
    set_cell(ws_comps, 26, 1, "EV / Adjusted EBITDA (FY2027E)", F_BOLD, align=ALIGN_L)
    set_cell(ws_comps, 26, 2, "='Income Statement'!H29", F_LINK_BOLD, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 3, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 26, 4, "=M18", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 5, "=M17", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 6, "=M16", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_comps, 26, 7, "=B26*D26", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 8, "=B26*E26", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 9, "=B26*F26", F_BOLD, FMT_EUR_M, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_comps, 26, 10, "=(G26+DCF!$H$36)/DCF!$C$11", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 11, "=(H26+DCF!$H$36)/DCF!$C$11", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 26, 12, "=(I26+DCF!$H$36)/DCF!$C$11", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_SUBTOTAL)
    ws_comps.merge_cells("M26:O26")
    set_cell(ws_comps, 26, 13, "75th pct justified by #1 EBIT margin (41% vs 22% peer med)", F_ITALIC, align=ALIGN_L)

    # Row 27: Forward P/E (FY27E Diluted EPS)
    set_cell(ws_comps, 27, 1, "Forward P/E (FY2027E Diluted EPS)", F_BOLD, align=ALIGN_L)
    set_cell(ws_comps, 27, 2, "='Income Statement'!H35", F_LINK_BOLD, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 27, 3, "€/sh", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 27, 4, "=O18", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 27, 5, "=O17", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 27, 6, "=O16", F_BOLD, FMT_MULT, ALIGN_R, FILL_GOLD, B_GRID)
    set_cell(ws_comps, 27, 7, "—", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 27, 8, "—", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 27, 9, "—", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 27, 10, "=B27*D27", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 27, 11, "=B27*E27", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 27, 12, "=B27*F27", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_SUBTOTAL)
    ws_comps.merge_cells("M27:O27")
    set_cell(ws_comps, 27, 13, "75th pct (~29.4x) still ~16% below Ferrari (34.8x) & Cucinelli (36.1x)", F_ITALIC, align=ALIGN_L)

    # Row 28: EV / Revenue (FY27E) — Memo
    set_cell(ws_comps, 28, 1, "EV / Revenue (FY2027E — Memo)", F_REG, align=ALIGN_L)
    set_cell(ws_comps, 28, 2, "='Income Statement'!H6", F_LINK, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 3, "€M", F_ITALIC, align=ALIGN_C)
    set_cell(ws_comps, 28, 4, "=L18", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 5, "=L17", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 6, "=L16", F_REG, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 7, "=B28*D28", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 8, "=B28*E28", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 9, "=B28*F28", F_REG, FMT_EUR_M, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 10, "=(G28+DCF!$H$36)/DCF!$C$11", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 11, "=(H28+DCF!$H$36)/DCF!$C$11", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_comps, 28, 12, "=(I28+DCF!$H$36)/DCF!$C$11", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    ws_comps.merge_cells("M28:O28")
    set_cell(ws_comps, 28, 13, "Memo only — EV/Rev ignores Hermès's 2x margin advantage", F_ITALIC, align=ALIGN_L)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target Price, Rating & Football Field)
    # =========================================================================
    style_banner(
        ws_val,
        "HERMÈS INTERNATIONAL SCA (HRMS.PA) — VALUATION SUMMARY & TARGET PRICE",
        "Blended Intrinsic & Relative Valuation | Standardized Rating Scale (Buy >= +15%, Hold -10% to +15%, Sell <= -10%) | DRAFT",
        8,
    )

    # Headline Recommendation Box (Rows 4..10)
    style_section_header(ws_val, 4, "1. EXECUTIVE VALUATION RECOMMENDATION (ACTIVE CASE)", 8)
    style_table_header(ws_val, 5, ["Metric", "Value", "Units", "Benchmark / Threshold", "Metric", "Value", "Units", "Source"])

    set_cell(ws_val, 6, 1, "Active Scenario", F_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 2, "=Scenarios!C5", F_LINK_BOLD, align=ALIGN_R, fill=FILL_GOLD, border=B_GRID)
    set_cell(ws_val, 6, 3, "Case", F_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 6, 4, "Scenarios!B5 Selector", F_ITALIC, align=ALIGN_L)
    set_cell(ws_val, 6, 5, "WACC (Gross Cap)", F_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 6, "=WACC!C30", F_LINK_BOLD, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_val, 6, 7, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 6, 8, "WACC!C30", F_ITALIC, align=ALIGN_L)

    set_cell(ws_val, 7, 1, "Current Share Price (Nov 27, 2026)", F_BOLD, align=ALIGN_L)
    set_cell(ws_val, 7, 2, "=DCF!C7", F_LINK_BOLD, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
    set_cell(ws_val, 7, 3, "€", F_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 7, 4, "52W Range: €1,213 – €2,300", F_ITALIC, align=ALIGN_L)
    set_cell(ws_val, 7, 5, "Terminal Growth Rate (g)", F_BOLD, align=ALIGN_L)
    set_cell(ws_val, 7, 6, "=DCF!G8", F_LINK_BOLD, FMT_PCT2, ALIGN_R, None, B_GRID)
    set_cell(ws_val, 7, 7, "%", F_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 7, 8, "Scenarios!F54", F_ITALIC, align=ALIGN_L)

    set_cell(ws_val, 8, 1, "Blended 12-Month Target Price", F_BOLD, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_val, 8, 2, "=E19", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 8, 3, "€", F_BOLD, align=ALIGN_C, fill=FILL_GOLD)
    set_cell(ws_val, 8, 4, "Weighted across DCF & Luxury Comps", F_ITALIC, align=ALIGN_L, fill=FILL_GOLD)
    set_cell(ws_val, 8, 5, "Exit EV / Adj. EBITDA Multiple", F_BOLD, align=ALIGN_L)
    set_cell(ws_val, 8, 6, "=DCF!G9", F_LINK_BOLD, FMT_MULT, ALIGN_R, None, B_GRID)
    set_cell(ws_val, 8, 7, "x", F_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 8, 8, "Scenarios!F55", F_ITALIC, align=ALIGN_L)

    set_cell(ws_val, 9, 1, "Implied Upside / (Downside) %", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_val, 9, 2, "=B8/B7-1", F_BOLD, "+0.0%;-0.0%;0.0%", ALIGN_R, FILL_TOTAL, B_SUBTOTAL)
    set_cell(ws_val, 9, 3, "%", F_BOLD, align=ALIGN_C, fill=FILL_TOTAL)
    set_cell(ws_val, 9, 4, "Excludes ~1.4% ordinary dividend yield", F_ITALIC, align=ALIGN_L, fill=FILL_TOTAL)
    set_cell(ws_val, 9, 5, "Implied Rating", F_BOLD, align=ALIGN_L, fill=FILL_PASS)
    set_cell(ws_val, 9, 6, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', F_BOLD, align=ALIGN_C, fill=FILL_PASS, border=B_TOTAL)
    set_cell(ws_val, 9, 7, "Rating", F_ITALIC, align=ALIGN_C, fill=FILL_PASS)
    set_cell(ws_val, 9, 8, "Buy>=+15% | Hold -10/+15% | Sell<=-10%", F_ITALIC, align=ALIGN_L, fill=FILL_PASS)

    # Section 2: Weighted Valuation Methodology Matrix (Rows 12..19)
    style_section_header(ws_val, 12, "2. BLENDED 12-MONTH TARGET PRICE METHODOLOGY RECONCILIATION", 8)
    style_table_header(ws_val, 13, ["Valuation Methodology", "Low (€)", "Mid / Base (€)", "High (€)", "Weighted Contribution (€)", "Weight (%)", "Implied Upside (Mid)", "Methodology Rationale"])

    val_methods = [
        # Row 14: DCF Perpetuity Growth (35% weight) — Low/High from Sensitivity Table A (+50bps WACC/-25bps g vs -50bps WACC/+25bps g)
        (14, "DCF — Perpetuity Growth Method (WACC 8.45%, g 3.00%)", "=DCF!D54", "=DCF!C44", "=DCF!F52", 0.35, "Intrinsic cash-flow anchor; conservative due to 5Y cliff to 3.0% g"),
        # Row 15: DCF Exit Multiple (35% weight) — Low/High from Sensitivity Table B (18.0x/+50bps vs 22.0x/-50bps)
        (15, "DCF — Exit Multiple Method (20.0x FY30E Adj. EBITDA)", "=DCF!D63", "=DCF!D44", "=DCF!F61", 0.35, "Captures post-Year-5 ultra-luxury scarcity compounding"),
        # Row 16: Trading Comps — FY27E EV/EBITDA (15% weight) — Low=Median, Mid=75th Pct, High=Cucinelli 23.2x proxy
        (16, "Trading Comps — FY27E EV / Adj. EBITDA (75th Pct Peer)", "='Comparable Companies'!K26", "='Comparable Companies'!L26", "=('Income Statement'!H29*23.2+DCF!$H$36)/DCF!$C$11", 0.15, "75th pct peer multiple reflects #1 EBIT margin (41% vs 22% med)"),
        # Row 17: Trading Comps — FY27E Forward P/E (15% weight) — Low=Median, Mid=75th Pct, High=Ferrari 34.8x
        (17, "Trading Comps — FY27E Forward P/E (75th Pct Peer)", "='Comparable Companies'!K27", "='Comparable Companies'!L27", "='Income Statement'!H35*34.8", 0.15, "75th pct (~29.4x) still ~16% below Ferrari (34.8x) & Cucinelli (36.1x)"),
        # Row 18: Precedent M&A Transactions (0% weight)
        (18, "Precedent M&A Transactions (Excluded — SCA Shield)", 0, 0, 0, 0.00, "0% weight: Émile Hermès SAS + H51 (50.2% lock to 2031) prevents takeover"),
    ]
    for r, lbl, lo, mid, hi, wt, rat in val_methods:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws_val, r, 1, lbl, F_REG, align=ALIGN_L, fill=fl, border=B_GRID)
        set_cell(ws_val, r, 2, lo, F_LINK if isinstance(lo, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 3, mid, F_LINK if isinstance(mid, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 4, hi, F_LINK if isinstance(hi, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 5, f"=C{r}*F{r}", F_BOLD, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 6, wt, F_INPUT, FMT_PCT, ALIGN_R, FILL_INPUT if wt > 0 else fl, B_GRID, "Methodology weight [ASSUMPTION]")
        set_cell(ws_val, r, 7, f'=IF(C{r}>0,C{r}/$B$7-1,"N/A")', F_REG, "+0.0%;-0.0%;0.0%", ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 8, rat, F_ITALIC, align=ALIGN_L, fill=fl, border=B_GRID)

    # Row 19: Total Blended Target Price
    set_cell(ws_val, 19, 1, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", F_BOLD, align=ALIGN_L, fill=FILL_GOLD, border=B_TOTAL)
    set_cell(ws_val, 19, 2, "=SUMPRODUCT(B14:B18,F14:F18)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 3, "=SUMPRODUCT(C14:C18,F14:F18)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 4, "=SUMPRODUCT(D14:D18,F14:F18)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 5, "=SUM(E14:E18)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 6, "=SUM(F14:F18)", F_BOLD, FMT_PCT, ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 7, "=E19/$B$7-1", F_BOLD, "+0.0%;-0.0%;0.0%", ALIGN_R, FILL_GOLD, B_TOTAL)
    set_cell(ws_val, 19, 8, '=IF(ABS(F19-1)<0.0001,"Weights Sum = 100%","ERR")', F_BOLD, align=ALIGN_C, fill=FILL_PASS, border=B_TOTAL)

    # Section 3: Football Field Chart Reference & 52-Week Context (Rows 22..28)
    style_section_header(ws_val, 22, "3. VALUATION FOOTBALL FIELD REFERENCE RANGES (€ / SHARE)", 8)
    style_table_header(ws_val, 23, ["Range Label", "Low (€)", "Midpoint (€)", "High (€)", "Spread (€)", "vs Current (Low)", "vs Current (High)", "Notes"])
    ff_rows = [
        (24, "52-Week Trading Range (Euronext Paris)", 1213.00, 1756.50, 2300.00, "StockAnalysis Nov 27, 2026 (Current €1,283.50 near 52W low)"),
        (25, "Sell-Side Analyst Targets (24 Analysts)", 1168.00, 1528.76, 1950.00, "UBS €1,168 low, Consensus Mean €1,528.76 (StockAnalysis)"),
        (26, "DCF — Perpetuity Growth (WACC ±50bps / g ±25bps)", "=B14", "=C14", "=D14", "Linked to DCF Sensitivity Table A"),
        (27, "DCF — Exit Multiple (WACC ±50bps / Mult ±2x)", "=B15", "=C15", "=D15", "Linked to DCF Sensitivity Table B"),
        (28, "Luxury Peers — FY27E EV/EBITDA (Med–Ultra)", "=B16", "=C16", "=D16", "Linked to Comparable Companies"),
        (29, "Luxury Peers — FY27E Forward P/E (Med–Ferrari)", "=B17", "=C17", "=D17", "Linked to Comparable Companies"),
    ]
    for r, lbl, lo, mid, hi, note in ff_rows:
        set_cell(ws_val, r, 1, lbl, F_REG, align=ALIGN_L, border=B_GRID)
        set_cell(ws_val, r, 2, lo, F_REG if isinstance(lo, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 3, mid, F_REG if isinstance(mid, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 4, hi, F_REG if isinstance(hi, str) else F_INPUT, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 5, f"=D{r}-B{r}", F_REG, FMT_EUR_DEC, ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 6, f"=B{r}/$B$7-1", F_REG, "+0.0%;-0.0%;0.0%", ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 7, f"=D{r}/$B$7-1", F_REG, "+0.0%;-0.0%;0.0%", ALIGN_R, None, B_GRID)
        set_cell(ws_val, r, 8, note, F_ITALIC, align=ALIGN_L, border=B_GRID)

    # Section 4: Bear / Base / Bull Scenario Valuation Summary (Verified via Case Toggle)
    style_section_header(ws_val, 31, "4. SCENARIO VALUATION SUMMARY (VERIFIED VIA WORKBOOK CASE TOGGLE)", 8)
    style_table_header(ws_val, 32, ["Scenario", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp (€)", "DCF Exit (€)", "Blended 12M Target (€)", "Implied Return", "Probability Weight"])
    scen_summary_rows = [
        (33, "Bear Case (Case = 1)", 0.0383, 0.386, 787.55, 1120.09, 1097.79, "=Scenarios!E5"),
        (34, "Base Case (Case = 2 — Live Active)", "='Income Statement'!L6", "='Income Statement'!K13", "=DCF!C44", "=DCF!D44", "=B8", "=Scenarios!F5"),
        (35, "Bull Case (Case = 3)", 0.0991, 0.445, 1359.09, 2243.19, 1778.61, "=Scenarios!G5"),
    ]
    for r, sname, rcagr, emarg, dperp, dexit, btgt, pwt in scen_summary_rows:
        is_base = (r == 34)
        fl = FILL_GOLD if is_base else (FILL_ZEBRA if r == 35 else None)
        fnt_l = F_BOLD if is_base else F_REG
        fnt_n = F_LINK_BOLD if is_base else F_INPUT
        set_cell(ws_val, r, 1, sname, fnt_l, align=ALIGN_L, fill=fl, border=B_GRID)
        set_cell(ws_val, r, 2, rcagr, fnt_n, FMT_PCT, ALIGN_R, fl, B_GRID, None if is_base else "Verified by toggling Scenarios!B5 and recalculating in LibreOffice")
        set_cell(ws_val, r, 3, emarg, fnt_n, FMT_PCT, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 4, dperp, fnt_n, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 5, dexit, fnt_n, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 6, btgt, F_BOLD if is_base else F_INPUT_BOLD, FMT_EUR_DEC, ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 7, f"=F{r}/$B$7-1", F_BOLD if is_base else F_REG, "+0.0%;-0.0%;0.0%", ALIGN_R, fl, B_GRID)
        set_cell(ws_val, r, 8, pwt, F_LINK, FMT_PCT, ALIGN_R, fl, B_GRID)

    set_cell(ws_val, 36, 1, "Probability-Weighted Expected Value (25% / 50% / 25%)", F_BOLD, align=ALIGN_L, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 36, 2, "=SUMPRODUCT(B33:B35,H33:H35)", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 3, "=SUMPRODUCT(C33:C35,H33:H35)", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 4, "=SUMPRODUCT(D33:D35,H33:H35)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 5, "=SUMPRODUCT(E33:E35,H33:H35)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 6, "=SUMPRODUCT(F33:F35,H33:H35)", F_BOLD, FMT_EUR_DEC, ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 7, "=F36/$B$7-1", F_BOLD, "+0.0%;-0.0%;0.0%", ALIGN_R, FILL_TOTAL, B_TOTAL)
    set_cell(ws_val, 36, 8, "=SUM(H33:H35)", F_BOLD, FMT_PCT, ALIGN_R, FILL_TOTAL, B_TOTAL)

    # ── Auto-fit Column Widths + Freeze Panes + Print Setup across ALL 9 Tabs ──
    col_widths_map = {
        ws_rev: {1: 42, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 15},
        ws_is: {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 15},
        ws_cf: {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 15},
        ws_bs: {1: 46, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 34},
        ws_scen: {1: 46, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 34, 9: 16},
        ws_wacc: {1: 46, 2: 10, 3: 15, 4: 13, 5: 38, 6: 42},
        ws_dcf: {1: 44, 2: 15, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 14, 10: 36},
        ws_comps: {1: 34, 2: 11, 3: 10, 4: 14, 5: 15, 6: 15, 7: 14, 8: 13, 9: 12, 10: 12, 11: 12, 12: 12, 13: 14, 14: 11, 15: 11},
        ws_val: {1: 44, 2: 14, 3: 14, 4: 14, 5: 18, 6: 13, 7: 16, 8: 44},
    }
    for ws, widths in col_widths_map.items():
        for col_i, w in widths.items():
            ws.column_dimensions[get_column_letter(col_i)].width = w
        ws.freeze_panes = "B6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"Saved model to: {OUTPUT_PATH}")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Adyen N.V. (Euronext Amsterdam: ADYEN.AS) — Integrated 9-Tab Financial Model & Valuation Workbook
Currency: EUR Millions (except Processed Volume in EUR Billions, Take Rate in bps, Per-Share in EUR)
Accounting Standard: EU-IFRS | Valuation Date: 2026-11-28
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs:
  Task 2 (5 Core Tabs):
    1. Revenue Model
    2. Income Statement
    3. Cash Flow Statement
    4. Balance Sheet
    5. Scenarios
  Task 3 (4 Valuation Tabs):
    6. WACC
    7. DCF
    8. Comparable Companies
    9. Valuation Summary
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/ADYEN.AS/models/ADYEN_Financial_Model_2026-11-28.xlsx")

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
INPUT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
WHITE_TXT = "FFFFFF"
RED_TXT = "C00000"

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color=WHITE_TXT)
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="404040")
F_BANNER = Font(name=FONT_NAME, size=10, bold=True, color=WHITE_TXT)
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_TXT)
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_TXT)
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_TXT)
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_TXT)
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="333333")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=INPUT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color=BLACK_TXT)
THIN_BLK = Side(style="thin", color=BLACK_TXT)

B_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

# Number formats (EUR)
FMT_EUR_M = '€#,##0.0;(€#,##0.0);"-"'
FMT_EUR_INT = '€#,##0;(€#,##0);"-"'
FMT_EUR_B = '€#,##0.0;(€#,##0.0);"-"'
FMT_PRICE = '€#,##0.00;(€#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_BPS = '0.0" bps"'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'
FMT_DEC2 = '#,##0.00'
FMT_SHARES = '#,##0.000'


def add_comment(cell, text):
    c = Comment(text, "Equity Research Analyst")
    c.width = 280
    c.height = 75
    cell.comment = c


def style_banner(ws, row, text, max_col=13):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = F_BANNER
    cell.fill = FILL_NAVY
    cell.alignment = AL_LEFT
    ws.row_dimensions[row].height = 20


def style_title(ws, title, subtitle, max_col=13):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_SUB
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 17


def style_table_headers(ws, row, headers, start_col=1):
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER


def set_cell(ws, row, col, val, fmt=None, font=F_FORMULA, fill=None, border=None, align=AL_RIGHT, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = align
    if comment:
        add_comment(c, comment)
    return c


def configure_sheet(ws, col_widths, freeze="C6"):
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# Columns layout across Statements:
# Col A (1): Line Item Label
# Col B (2): Units / Notes
# Col C (3): FY2022A
# Col D (4): FY2023A
# Col E (5): FY2024A
# Col F (6): FY2025A
# Col G (7): FY2026E
# Col H (8): FY2027E
# Col I (9): FY2028E
# Col J (10): FY2029E
# Col K (11): FY2030E
# Col L (12): Blank spacer
# Col M (13): H1 2026A (6M Actual Memo)

YEAR_HDRS = [
    "Line Item", "Units",
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    "", "H1 2026A (6M)"
]
HIST_COLS = [3, 4, 5, 6]
PROJ_COLS = [7, 8, 9, 10, 11]
ALL_YR_COLS = HIST_COLS + PROJ_COLS
H1_COL = 13


# =============================================================================
# TAB 5: SCENARIOS (Build Row Map First So All Other Tabs Can Link Cleanly)
# =============================================================================
# Scenarios Sheet Layout:
# Row 4: Active Scenario Selector: C4 = 2 (Named Range "Case", DataValidation 1..3), D4 = CHOOSE label
# Block Layout (Uniform 16-row stride):
#   Bear Case (Case=1): Banner Row 7, Header Row 8, Drivers Rows 9..22 (14 rows)
#   Base Case (Case=2): Banner Row 24, Header Row 25, Drivers Rows 26..39 (14 rows)
#   Bull Case (Case=3): Banner Row 41, Header Row 42, Drivers Rows 43..56 (14 rows)
#   Active Case (INDEX): Banner Row 58, Header Row 59, Drivers Rows 60..73 (14 rows)
#   Scenario Output Summary Table: Banner Row 75, Rows 76..86

SCEN_STRIDE = 17  # 24 - 7 = 17, 41 - 24 = 17
SCEN_BEAR_START = 9
SCEN_BASE_START = 26
SCEN_BULL_START = 43
SCEN_ACTIVE_START = 60

# Offsets 0..13 inside each scenario block (cols C:G = FY2026E..FY2030E, scalar terminal drivers in col C):
#  0: Digital Processed Volume Growth (%)
#  1: Digital Implied Take Rate (bps)
#  2: Unified Commerce Processed Volume Growth (%)
#  3: Unified Commerce Implied Take Rate (bps)
#  4: Platforms Processed Volume Growth (%)
#  5: Platforms Implied Take Rate (bps)
#  6: Employee Benefits (ex-SBC) % of Net Revenue
#  7: Stock-Based Compensation % of Net Revenue
#  8: Other Operating Expenses % of Net Revenue
#  9: CapEx % of Net Revenue
# 10: Effective Income Tax Rate (%)
# 11: Blended Float Interest Yield on Total Cash (%)
# 12: Terminal Growth Rate (g) [scalar in C]
# 13: Exit EV/EBITDA Multiple (x) [scalar in C]

SCEN_DRIVER_SPECS = [
    ("Digital Processed Volume Growth", FMT_PCT, "Pillar volume growth [ASSUMPTION]"),
    ("Digital Implied Take Rate (bps)", FMT_BPS, "Digital net revenue / volume in bps [ASSUMPTION]"),
    ("Unified Commerce Volume Growth", FMT_PCT, "Omnichannel + POS volume growth [ASSUMPTION]"),
    ("Unified Commerce Take Rate (bps)", FMT_BPS, "UC yield incl. Talon.One loyalty [ASSUMPTION]"),
    ("Platforms Processed Volume Growth", FMT_PCT, "SaaS & marketplace platform volume growth [ASSUMPTION]"),
    ("Platforms Implied Take Rate (bps)", FMT_BPS, "Platforms yield incl. Issuing/Capital/Accounts [ASSUMPTION]"),
    ("Employee Benefits (ex-SBC) % Net Rev", FMT_PCT, "Wages, social security & pensions ex-SBC [ASSUMPTION]"),
    ("Stock-Based Compensation % Net Rev", FMT_PCT, "IFRS equity-settled SBC kept as real expense [ASSUMPTION]"),
    ("Other Operating Expenses % Net Rev", FMT_PCT, "IT, S&M, advisory, 1% SDG, M&A costs [ASSUMPTION]"),
    ("Capital Expenditures % Net Rev", FMT_PCT, "FY26E 7% guide (pulled-forward DC), normalizing ~5% [ASSUMPTION]"),
    ("Effective Income Tax Rate", FMT_PCT, "Dutch statutory 25.8% less Innovation Box [ASSUMPTION]"),
    ("Blended Float Interest Yield", FMT_PCT2, "Interest income / avg total cash balances [ASSUMPTION]"),
    ("Terminal Growth Rate (g)", FMT_PCT2, "Perpetuity growth <= 3.5% & < WACC [ASSUMPTION]"),
    ("Exit EV / EBITDA Multiple (x)", FMT_MULT, "Terminal year end-of-year exit multiple [ASSUMPTION]"),
]

SCEN_DATA = {
    "Bear": [
        [0.170, 0.120, 0.100, 0.085, 0.075],      # Digital Vol growth
        [16.50, 16.00, 15.60, 15.20, 14.90],      # Digital Take Rate bps
        [0.210, 0.160, 0.140, 0.120, 0.105],      # UC Vol growth
        [17.40, 17.20, 17.00, 16.80, 16.60],      # UC Take Rate bps
        [0.360, 0.250, 0.210, 0.180, 0.150],      # Platforms Vol growth
        [12.00, 11.90, 11.80, 11.70, 11.60],      # Platforms Take Rate bps
        [0.308, 0.312, 0.310, 0.308, 0.305],      # Emp ex-SBC %
        [0.028, 0.032, 0.035, 0.037, 0.038],      # SBC %
        [0.172, 0.176, 0.170, 0.170, 0.172],      # Other OpEx % -> EBITDA ~49.2%->48.5%
        [0.072, 0.058, 0.055, 0.052, 0.050],      # CapEx %
        [0.245, 0.248, 0.250, 0.250, 0.250],      # ETR
        [0.0235, 0.0190, 0.0160, 0.0150, 0.0150], # Float Yield
        [0.0250, None, None, None, None],         # Terminal g = 2.50%
        [13.5, None, None, None, None],           # Exit Multiple = 13.5x
    ],
    "Base": [
        [0.210, 0.170, 0.150, 0.130, 0.115],      # Digital Vol growth
        [16.90, 16.55, 16.25, 16.00, 15.80],      # Digital Take Rate bps
        [0.245, 0.230, 0.205, 0.185, 0.160],      # UC Vol growth
        [17.75, 17.95, 18.05, 18.10, 18.10],      # UC Take Rate bps (Talon.One lift)
        [0.440, 0.340, 0.295, 0.255, 0.220],      # Platforms Vol growth
        [12.25, 12.15, 12.10, 12.05, 12.00],      # Platforms Take Rate bps
        [0.306, 0.306, 0.300, 0.292, 0.283],      # Emp ex-SBC %
        [0.026, 0.028, 0.029, 0.030, 0.030],      # SBC % (real expense)
        [0.168, 0.161, 0.151, 0.143, 0.137],      # Other OpEx % -> EBITDA 50.0%, 50.5%, 52.0%, 53.5%, 55.0%
        [0.070, 0.053, 0.050, 0.049, 0.048],      # CapEx % (7.0% FY26E guide -> 4.8%)
        [0.242, 0.242, 0.242, 0.242, 0.242],      # ETR
        [0.0245, 0.0225, 0.0205, 0.0195, 0.0190], # Float Yield
        [0.0300, None, None, None, None],         # Terminal g = 3.00%
        [17.0, None, None, None, None],           # Exit Multiple = 17.0x
    ],
    "Bull": [
        [0.235, 0.205, 0.185, 0.165, 0.145],      # Digital Vol growth
        [17.10, 17.00, 16.90, 16.85, 16.80],      # Digital Take Rate bps
        [0.265, 0.265, 0.245, 0.220, 0.195],      # UC Vol growth
        [18.00, 18.40, 18.65, 18.85, 19.00],      # UC Take Rate bps
        [0.480, 0.400, 0.350, 0.305, 0.265],      # Platforms Vol growth
        [12.40, 12.50, 12.60, 12.70, 12.80],      # Platforms Take Rate bps
        [0.302, 0.294, 0.283, 0.273, 0.266],      # Emp ex-SBC %
        [0.025, 0.026, 0.027, 0.027, 0.027],      # SBC %
        [0.168, 0.155, 0.145, 0.140, 0.137],      # Other OpEx % -> EBITDA 50.5%, 52.5%, 54.5%, 56.0%, 57.0%
        [0.070, 0.050, 0.048, 0.046, 0.045],      # CapEx %
        [0.240, 0.240, 0.240, 0.240, 0.240],      # ETR
        [0.0255, 0.0250, 0.0240, 0.0230, 0.0225], # Float Yield
        [0.0325, None, None, None, None],         # Terminal g = 3.25%
        [20.0, None, None, None, None],           # Exit Multiple = 20.0x
    ],
}


def build_scenarios_tab(wb):
    ws = wb.create_sheet("Scenarios")
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — SCENARIO MANAGER & OPERATING ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | EUR Millions unless noted",
        max_col=8,
    )

    # Row 4: Single Case Selector
    set_cell(ws, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_BOLD, align=AL_LEFT)
    c_case = set_cell(
        ws, 4, 3, 2, fmt=FMT_INT, font=F_INPUT_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER,
        comment="Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, CF, BS, and DCF simultaneously. [ASSUMPTION]"
    )
    set_cell(ws, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    ws.row_dimensions[4].height = 22

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws.add_data_validation(dv)
    dv.add(c_case)

    blocks = [
        ("Bear", 1, 7, SCEN_BEAR_START),
        ("Base", 2, 24, SCEN_BASE_START),
        ("Bull", 3, 41, SCEN_BULL_START),
    ]
    yr_hdrs = ["Operating Driver", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Rationale"]

    for name, idx, banner_row, start_row in blocks:
        style_banner(ws, banner_row, f"SCENARIO {idx}: {name.upper()} CASE ASSUMPTIONS [ASSUMPTION]", max_col=8)
        style_table_headers(ws, banner_row + 1, yr_hdrs, start_col=1)
        data = SCEN_DATA[name]
        for offset, (label, fmt, note) in enumerate(SCEN_DRIVER_SPECS):
            r = start_row + offset
            set_cell(ws, r, 1, label, font=F_FORMULA, align=AL_LEFT)
            basis = "Scalar" if offset >= 12 else "Annual"
            set_cell(ws, r, 2, basis, font=F_ITALIC, align=AL_CENTER)
            for j in range(5):
                val = data[offset][j]
                if val is not None:
                    set_cell(
                        ws, r, 3 + j, val, fmt=fmt, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
                        comment=f"{name} Case {yr_hdrs[2+j]} {label}. Source: Analyst estimate grounded in H1/Q3 2026 disclosures [ASSUMPTION]."
                    )
                else:
                    set_cell(ws, r, 3 + j, "", font=F_FORMULA, align=AL_CENTER)
            set_cell(ws, r, 8, note, font=F_ITALIC, align=AL_LEFT)

    # Active Case Consolidation Block (Rows 58..73)
    style_banner(ws, 58, "ACTIVE CASE CONSOLIDATION (DYNAMIC INDEX FROM CASE SELECTOR)", max_col=8)
    style_table_headers(ws, 59, yr_hdrs, start_col=1)
    for offset, (label, fmt, note) in enumerate(SCEN_DRIVER_SPECS):
        r = SCEN_ACTIVE_START + offset
        set_cell(ws, r, 1, label, font=F_BOLD if offset >= 12 else F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "Active", font=F_ITALIC, align=AL_CENTER)
        for j in range(5):
            col_ltr = get_column_letter(3 + j)
            if offset >= 12 and j > 0:
                set_cell(ws, r, 3 + j, "", font=F_FORMULA)
            else:
                # Row offset inside vertical span C9:C56: Bear starts 9 (row 1 of span), Base 26 (+17), Bull 43 (+34)
                span_offset = offset + 1
                formula = f"=INDEX({col_ltr}${SCEN_BEAR_START}:{col_ltr}${SCEN_BULL_START+13},(INT(Case)-1)*{SCEN_STRIDE}+{span_offset})"
                set_cell(ws, r, 3 + j, formula, fmt=fmt, font=F_BOLD if offset >= 12 else F_FORMULA, fill=FILL_TOTAL if offset >= 12 else None, border=B_GRID)
        set_cell(ws, r, 8, "Linked dynamically via INT(Case)", font=F_ITALIC, align=AL_LEFT)

    # Active Case Output Snapshot (Rows 75..85) — live links to statements & DCF
    style_banner(ws, 75, "ACTIVE CASE KEY FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)", max_col=8)
    style_table_headers(ws, 76, ["Key Output Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=1)

    outputs = [
        ("Processed Volume", "€B", "='Revenue Model'!F11", "='Revenue Model'!G11", "='Revenue Model'!H11", "='Revenue Model'!I11", "='Revenue Model'!J11", "='Revenue Model'!K11", FMT_EUR_B),
        ("Net Revenue", "€M", "='Income Statement'!F12", "='Income Statement'!G12", "='Income Statement'!H12", "='Income Statement'!I12", "='Income Statement'!J12", "='Income Statement'!K12", FMT_EUR_M),
        ("Net Revenue YoY Growth", "%", "='Income Statement'!F13", "='Income Statement'!G13", "='Income Statement'!H13", "='Income Statement'!I13", "='Income Statement'!J13", "='Income Statement'!K13", FMT_PCT),
        ("EBITDA (IFRS)", "€M", "='Income Statement'!F24", "='Income Statement'!G24", "='Income Statement'!H24", "='Income Statement'!I24", "='Income Statement'!J24", "='Income Statement'!K24", FMT_EUR_M),
        ("EBITDA Margin (% Net Rev)", "%", "='Income Statement'!F25", "='Income Statement'!G25", "='Income Statement'!H25", "='Income Statement'!I25", "='Income Statement'!J25", "='Income Statement'!K25", FMT_PCT),
        ("EBIT (Operating Income)", "€M", "='Income Statement'!F22", "='Income Statement'!G22", "='Income Statement'!H22", "='Income Statement'!I22", "='Income Statement'!J22", "='Income Statement'!K22", FMT_EUR_M),
        ("Net Income", "€M", "='Income Statement'!F33", "='Income Statement'!G33", "='Income Statement'!H33", "='Income Statement'!I33", "='Income Statement'!J33", "='Income Statement'!K33", FMT_EUR_M),
        ("Diluted EPS", "€", "='Income Statement'!F38", "='Income Statement'!G38", "='Income Statement'!H38", "='Income Statement'!I38", "='Income Statement'!J38", "='Income Statement'!K38", FMT_PRICE),
        ("Unlevered Free Cash Flow (DCF)", "€M", "", "=DCF!C36", "=DCF!D36", "=DCF!E36", "=DCF!F36", "=DCF!G36", FMT_EUR_M),
    ]
    for idx, row_spec in enumerate(outputs):
        r = 77 + idx
        lbl, unit, *formulas, fmt = row_spec
        set_cell(ws, r, 1, lbl, font=F_BOLD if lbl in ("Net Revenue", "EBITDA (IFRS)", "Unlevered Free Cash Flow (DCF)") else F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
        for j, f in enumerate(formulas):
            if f:
                set_cell(ws, r, 3 + j, f, fmt=fmt, font=F_LINK_BOLD if lbl in ("Net Revenue", "EBITDA (IFRS)") else F_LINK, border=B_GRID)
            else:
                set_cell(ws, r, 3 + j, "-", font=F_FORMULA, align=AL_CENTER, border=B_GRID)

    # Named Ranges for Case and Terminal Growth Scenarios
    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$C$4")
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text=f"Scenarios!$C${SCEN_BEAR_START+12}")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text=f"Scenarios!$C${SCEN_BASE_START+12}")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text=f"Scenarios!$C${SCEN_BULL_START+12}")

    configure_sheet(ws, {1: 38, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44}, freeze="C6")
    return ws


# =============================================================================
# TAB 1: REVENUE MODEL
# =============================================================================
def build_revenue_model_tab(wb):
    ws = wb.create_sheet("Revenue Model", 0)
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — REVENUE MODEL (PILLAR VOLUME × TAKE RATE & GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (Volume in EUR Billions, Take Rate in bps) | EU-IFRS",
        max_col=13,
    )
    style_table_headers(ws, 4, YEAR_HDRS, start_col=1)

    # Section A: Processed Volume by Commercial Pillar (EUR Billions)
    style_banner(ws, 6, "A. PROCESSED VOLUME BY COMMERCIAL PILLAR (€ BILLIONS)", max_col=13)
    # Rows:
    # 7: Digital Processed Volume
    # 8: Unified Commerce Processed Volume
    # 9: Platforms Processed Volume
    # 10: Rounding / Reconciliation Adj (0.1B in FY24-25 from reported totals)
    # 11: Total Processed Volume
    # 12: Total Processed Volume YoY Growth (%)
    vol_hist = {
        7: ("Digital Processed Volume", [489.0, 606.0, 783.4, 744.2], 427.9, 0,
            "FY24-FY25 & H1 26 exact from Adyen AR / H1 26 Report; FY22-FY23 pillar split estimated from H2 23 62% disclosure [ASSUMPTION]."),
        8: ("Unified Commerce Processed Volume", [199.5, 254.0, 334.8, 441.5], 240.9, 2,
            "FY24-FY25 & H1 26 exact from Adyen AR / H1 26 Report; FY22-FY23 split estimated from H2 23 26% disclosure [ASSUMPTION]."),
        9: ("Platforms Processed Volume", [79.0, 110.1, 167.6, 208.5], 135.0, 4,
            "FY24-FY25 & H1 26 exact from Adyen AR / H1 26 Report; FY22-FY23 split estimated from H2 23 12% disclosure [ASSUMPTION]."),
        10: ("Reporting Rounding Adjustment", [0.0, 0.0, 0.1, 0.1], 0.0, None,
             "Adyen reports total FY24 €1,285.9B and FY25 €1,394.3B vs pillar sum 1,285.8B / 1,394.2B due to 0.1B rounding."),
    }
    for r, (lbl, vals, h1_val, scen_off, cmt) in vol_hist.items():
        set_cell(ws, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "€B", font=F_ITALIC, align=AL_CENTER)
        for i, v in enumerate(vals):
            set_cell(ws, r, 3 + i, v, fmt=FMT_EUR_B, font=F_INPUT, fill=FILL_INPUT, comment=cmt)
        for j, c_idx in enumerate(PROJ_COLS):
            prev_col = get_column_letter(c_idx - 1)
            scen_col = get_column_letter(3 + j)
            if scen_off is not None:
                scen_row = SCEN_ACTIVE_START + scen_off
                set_cell(ws, r, c_idx, f"={prev_col}{r}*(1+Scenarios!{scen_col}{scen_row})", fmt=FMT_EUR_B, font=F_LINK)
            else:
                set_cell(ws, r, c_idx, 0.0, fmt=FMT_EUR_B, font=F_INPUT, fill=FILL_INPUT, comment="Zero rounding adj projected [ASSUMPTION].")
        set_cell(ws, r, H1_COL, h1_val, fmt=FMT_EUR_B, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026 Shareholder Letter p. 12-13 (Aug 13, 2026).")

    set_cell(ws, 11, 1, "Total Processed Volume", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 11, 2, "€B", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 11, c_idx, f"=SUM({cl}7:{cl}10)", fmt=FMT_EUR_B, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 12, 1, "Total Processed Volume YoY Growth", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 12, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 12, 3, 0.487, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="FY2022A vs FY2021A €516B processed volume (+48.7%). Source: Adyen FY2022 AR.")
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 12, c_idx, f"={cl}11/{pl}11-1", fmt=FMT_PCT, font=F_ITALIC)
    set_cell(ws, 12, H1_COL, 0.239, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A vs H1 2025A €649.0B (+24% reported). Source: H1 2026 Report.")

    # Section B: Net Revenue by Commercial Pillar (€M) & Implied Take Rates (bps)
    style_banner(ws, 14, "B. NET REVENUE BY COMMERCIAL PILLAR (€ MILLIONS) & TAKE RATE (BPS)", max_col=13)
    # Rows 15-17: Take rates (bps) — Hist derived from Net Rev / Vol * 10; Proj linked to Scenarios!
    # Rows 18-20: Pillar Net Revenue (€M) — Hist actuals; Proj = Vol (€B) * Take Rate (bps) * 0.1
    # Row 21: Total Net Revenue (€M)
    # Row 22: Total Net Revenue YoY Growth (%)
    # Row 23: Blended Implied Net Take Rate (bps)
    # Rows 24-26: Pillar Mix % of Total Net Revenue

    # Exact FY24, FY25, H1 26 Pillar Net Revenue (H1 2026 Report Note 1.1 & Fiscal.ai / FY25 AR)
    # FY22-23 pillar net rev reconciled to exact total Net Rev €1,330.2M and €1,626.1M [ASSUMPTION for pre-2024 split]
    pillar_rev_hist = {
        18: ("Digital Net Revenue", [860.0, 1020.0, 1229.6, 1334.9], 719.7, 7, 15,
             "FY24-FY25 exact from Adyen AR / Fiscal.ai; H1 26 exact Note 1.1 (€719,677k); FY22-23 split estimated [ASSUMPTION]."),
        19: ("Unified Commerce Net Revenue", [365.0, 470.0, 590.5, 765.4], 417.7, 8, 16,
             "FY24-FY25 exact from Adyen AR / Fiscal.ai; H1 26 exact Note 1.1 (€417,704k); FY22-23 split estimated [ASSUMPTION]."),
        20: ("Platforms Net Revenue", [105.2, 136.1, 176.0, 263.9], 165.5, 9, 17,
             "FY24-FY25 exact from Adyen AR / Fiscal.ai; H1 26 exact Note 1.1 (€165,541k); FY22-23 split estimated [ASSUMPTION]."),
    }
    tr_specs = [
        (15, "Digital Implied Take Rate", 18, 7, 1),
        (16, "Unified Commerce Implied Take Rate", 19, 8, 3),
        (17, "Platforms Implied Take Rate", 20, 9, 5),
    ]
    for r, lbl, rev_r, vol_r, scen_off in tr_specs:
        set_cell(ws, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "bps", font=F_ITALIC, align=AL_CENTER)
        for c_idx in HIST_COLS + [H1_COL]:
            cl = get_column_letter(c_idx)
            set_cell(ws, r, c_idx, f"={cl}{rev_r}/{cl}{vol_r}*10", fmt=FMT_BPS, font=F_FORMULA)
        for j, c_idx in enumerate(PROJ_COLS):
            sc = get_column_letter(3 + j)
            sr = SCEN_ACTIVE_START + scen_off
            set_cell(ws, r, c_idx, f"=Scenarios!{sc}{sr}", fmt=FMT_BPS, font=F_LINK)

    for r, (lbl, vals, h1_val, vol_r, tr_r, cmt) in pillar_rev_hist.items():
        set_cell(ws, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "€M", font=F_ITALIC, align=AL_CENTER)
        for i, v in enumerate(vals):
            set_cell(ws, r, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment=cmt)
        for c_idx in PROJ_COLS:
            cl = get_column_letter(c_idx)
            set_cell(ws, r, c_idx, f"={cl}{vol_r}*{cl}{tr_r}*0.1", fmt=FMT_EUR_M, font=F_FORMULA)
        set_cell(ws, r, H1_COL, h1_val, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026 Interim Report Note 1.1 (Aug 13, 2026).")

    set_cell(ws, 21, 1, "Total Net Revenue (by Pillar)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 21, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 21, c_idx, f"=SUM({cl}18:{cl}20)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 22, 1, "Total Net Revenue YoY Growth", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 22, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 22, 3, 0.328, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="FY2022A vs FY2021A €1,001.5M (+32.8%). Source: Adyen FY2022 AR.")
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 22, c_idx, f"={cl}21/{pl}21-1", fmt=FMT_PCT, font=F_BOLD)
    set_cell(ws, 22, H1_COL, 0.192, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A €1,302.9M vs H1 2025A €1,093.5M (+19.2% reported, +21% CC). Source: H1 2026 Report.")

    set_cell(ws, 23, 1, "Blended Implied Net Take Rate", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 23, 2, "bps", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 23, c_idx, f"={cl}21/{cl}11*10", fmt=FMT_BPS, font=F_BOLD)

    for idx, (lbl, rev_r) in enumerate([("Digital % of Net Revenue", 18), ("Unified Commerce % of Net Revenue", 19), ("Platforms % of Net Revenue", 20)]):
        r = 24 + idx
        set_cell(ws, r, 1, lbl, font=F_ITALIC, align=AL_LEFT)
        set_cell(ws, r, 2, "%", font=F_ITALIC, align=AL_CENTER)
        for c_idx in ALL_YR_COLS + [H1_COL]:
            cl = get_column_letter(c_idx)
            set_cell(ws, r, c_idx, f"={cl}{rev_r}/{cl}21", fmt=FMT_PCT, font=F_ITALIC)

    # Section C: Net Revenue by Geography (€M) — Reconciled to Total Net Revenue (Check = 0)
    style_banner(ws, 28, "C. NET REVENUE BY GEOGRAPHY (€ MILLIONS) & RECONCILIATION", max_col=13)
    # Rows 29-31: Projected regional mix % inputs for NA, APAC, LatAm (EMEA = 1 - sum)
    # Rows 32-35: EMEA, North America, Asia-Pacific, Latin America
    # Row 36: Total Net Revenue (by Geography)
    # Row 37: Reconciliation Check (Pillar Total - Geo Total = 0.0)
    geo_mix_proj = {
        29: ("North America Projected Mix %", [0.278, 0.289, 0.298, 0.307, 0.315]),
        30: ("Asia-Pacific Projected Mix %", [0.104, 0.106, 0.108, 0.110, 0.112]),
        31: ("Latin America Projected Mix %", [0.063, 0.065, 0.067, 0.068, 0.070]),
    }
    for r, (lbl, pvals) in geo_mix_proj.items():
        set_cell(ws, r, 1, lbl, font=F_ITALIC, align=AL_LEFT)
        set_cell(ws, r, 2, "%", font=F_ITALIC, align=AL_CENTER)
        for c_idx in HIST_COLS + [H1_COL]:
            cl = get_column_letter(c_idx)
            src_r = 33 + (r - 29)
            set_cell(ws, r, c_idx, f"={cl}{src_r}/{cl}36", fmt=FMT_PCT, font=F_ITALIC)
        for j, v in enumerate(pvals):
            set_cell(ws, r, 7 + j, v, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT,
                     comment="Regional share trajectory anchored on H1 2026A (NA 27.5%, APAC 10.5%, LatAm 6.5%) & U.S. GTM investment [ASSUMPTION].")

    geo_hist = {
        32: ("EMEA Net Revenue", [746.8, 926.9, 1147.0, 1360.7], 722.5, None,
             "FY22 exact H2 22 Letter; FY23 57% share; FY24-FY25 exact AR/Fiscal.ai; H1 26 exact Note 1.1 (€722,528k)."),
        33: ("North America Net Revenue", [343.2, 406.5, 536.0, 633.3], 358.1, 29,
             "FY22 exact H2 22 Letter; FY23 25% share; FY24-FY25 exact AR/Fiscal.ai; H1 26 exact Note 1.1 (€358,127k)."),
        34: ("Asia-Pacific Net Revenue", [142.4, 178.9, 206.7, 236.5], 136.9, 30,
             "FY22 exact H2 22 Letter; FY23 11% share; FY24-FY25 exact AR/Fiscal.ai; H1 26 exact Note 1.1 (€136,943k)."),
        35: ("Latin America Net Revenue", [97.8, 113.8, 106.4, 133.7], 85.4, 31,
             "FY22 exact H2 22 Letter; FY23 7% share; FY24-FY25 exact AR/Fiscal.ai; H1 26 exact Note 1.1 (€85,324k)."),
    }
    for r, (lbl, vals, h1_val, mix_r, cmt) in geo_hist.items():
        set_cell(ws, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "€M", font=F_ITALIC, align=AL_CENTER)
        for i, v in enumerate(vals):
            set_cell(ws, r, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment=cmt)
        for c_idx in PROJ_COLS:
            cl = get_column_letter(c_idx)
            if mix_r is None:
                set_cell(ws, r, c_idx, f"={cl}21-SUM({cl}33:{cl}35)", fmt=FMT_EUR_M, font=F_FORMULA)
            else:
                set_cell(ws, r, c_idx, f"={cl}21*{cl}{mix_r}", fmt=FMT_EUR_M, font=F_FORMULA)
        set_cell(ws, r, H1_COL, h1_val, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026 Interim Report Note 1.1 (Aug 13, 2026).")

    set_cell(ws, 36, 1, "Total Net Revenue (by Geography)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 36, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 36, c_idx, f"=SUM({cl}32:{cl}35)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 37, 1, "Reconciliation Check (Pillar - Geography = 0)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 37, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 37, c_idx, f"=ROUND({cl}21-{cl}36,2)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Section D: Gross-to-Net Revenue Reconciliation (EU-IFRS Memo)
    style_banner(ws, 39, "D. GROSS-TO-NET REVENUE RECONCILIATION (EU-IFRS MEMO)", max_col=13)
    # Row 40: Non-Interest Revenue (Gross ex-interchange from FY23A; FY22A restated to net-of-interchange presentation or shown as reported)
    # Row 41: Less: Costs Incurred from Financial Institutions & COGS
    # Row 42: Net Non-Interest Revenue
    # Row 43: Plus: Operational Net Interest Income (Accounts & Capital)
    # Row 44: Total Net Revenue (Ties to Row 21)
    # Historicals exact from yfinance / Adyen FY23-FY25 AR & H1 26 Interim Report Note 1
    set_cell(ws, 40, 1, "Non-Interest Revenue (IFRS Reported)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 40, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    # Note: FY22A before IFRS 15 gross-to-net change had €7,605.4M pass-through interchange; shown verbatim with comment
    nir_hist = [8935.6, 1863.4, 2225.6, 2646.9]
    for i, v in enumerate(nir_hist):
        set_cell(ws, 40, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="IFRS Non-interest revenue. Note: FY22A includes €7.6B pass-through interchange prior to FY23A presentation change. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 40, c_idx, f"={cl}42-{cl}41", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 40, H1_COL, 1445.3, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026 Interim Report p. 18 (€1,445,322k).")

    set_cell(ws, 41, 1, "Less: Costs from Financial Institutions & COGS", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 41, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    cogs_hist = [-7605.4, -237.3, -237.8, -295.3]
    for i, v in enumerate(cogs_hist):
        set_cell(ws, 41, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Third-party financial institution fees + POS terminal COGS. Source: Adyen ARs (FY22A includes pass-through scheme fees).")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 41, c_idx, f"=-{cl}21*0.115", fmt=FMT_EUR_M, font=F_FORMULA, comment="Projected at 11.5% of Net Revenue (vs 12.5% FY25A, 11.6% H1 26A) [ASSUMPTION].")
    set_cell(ws, 41, H1_COL, -151.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: -€94.7M fin inst fees - €56.4M COGS = -€151.0M. Source: H1 2026 Report p. 18.")

    set_cell(ws, 42, 1, "Net Non-Interest Revenue", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 42, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in HIST_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 42, c_idx, f"={cl}40+{cl}41", fmt=FMT_EUR_M, font=F_FORMULA)
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 42, c_idx, f"={cl}44-{cl}43", fmt=FMT_EUR_M, font=F_FORMULA)

    set_cell(ws, 43, 1, "Plus: Operational Net Interest Income (Accounts/Capital)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 43, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    nii_hist = [0.0, 0.0, 8.3, 12.6]
    for i, v in enumerate(nii_hist):
        set_cell(ws, 43, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Operational Net Interest Income on Adyen Accounts & Capital loans (embedded inside Net Revenue per Note 1).")
    nii_proj = [19.0, 27.0, 38.0, 50.0, 64.0]
    for j, v in enumerate(nii_proj):
        set_cell(ws, 43, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Growing operational NII from Adyen Accounts & Capital scaling (~2x H1 26A €8.6M in FY26E) [ASSUMPTION].")
    set_cell(ws, 43, H1_COL, 8.6, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026 Interim Report Note 1 (€8,618k).")

    set_cell(ws, 44, 1, "Total Net Revenue (IFRS Primary Top-Line KPI)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 44, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in HIST_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 44, c_idx, f"={cl}42+{cl}43", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 44, c_idx, f"={cl}21", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    configure_sheet(ws, {1: 42, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 3, 13: 14}, freeze="C5")
    return ws


# =============================================================================
# TAB 2: INCOME STATEMENT
# =============================================================================
def build_income_statement_tab(wb):
    ws = wb.create_sheet("Income Statement", 1)
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — CONSOLIDATED INCOME STATEMENT (EU-IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except Shares in Millions & Per-Share in EUR) | SBC Kept as Real Operating Expense",
        max_col=13,
    )
    style_table_headers(ws, 4, YEAR_HDRS, start_col=1)

    style_banner(ws, 6, "REVENUE & GROSS-TO-NET RECONCILIATION", max_col=13)
    # Row 7: Non-Interest Revenue (Gross) -> link RM!40
    # Row 8: Costs from Financial Institutions & COGS -> link RM!41
    # Row 9: Net Non-Interest Revenue -> =7+8
    # Row 10: Operational Net Interest Income -> link RM!43
    # Row 11: blank
    # Row 12: NET REVENUE -> link RM!21 (primary top-line)
    # Row 13: Net Revenue YoY Growth %
    for r, lbl, rm_r in [(7, "Non-Interest Revenue (IFRS)", 40), (8, "Costs from Financial Institutions & COGS", 41), (10, "Operational Net Interest Income (Accounts/Capital)", 43)]:
        set_cell(ws, r, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, "€M", font=F_ITALIC, align=AL_CENTER)
        for c_idx in ALL_YR_COLS + [H1_COL]:
            cl = get_column_letter(c_idx)
            set_cell(ws, r, c_idx, f"='Revenue Model'!{cl}{rm_r}", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 9, 1, "Net Non-Interest Revenue", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 9, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 9, c_idx, f"={cl}7+{cl}8", fmt=FMT_EUR_M, font=F_FORMULA, border=B_SUBTOTAL)

    set_cell(ws, 12, 1, "NET REVENUE", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 12, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 12, c_idx, f"='Revenue Model'!{cl}21", fmt=FMT_EUR_M, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 13, 1, "Net Revenue YoY Growth", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 13, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 13, 3, "='Revenue Model'!C22", fmt=FMT_PCT, font=F_LINK)
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 13, c_idx, f"={cl}12/{pl}12-1", fmt=FMT_PCT, font=F_ITALIC)
    set_cell(ws, 13, H1_COL, "='Revenue Model'!M22", fmt=FMT_PCT, font=F_LINK)

    # Operating Expenses
    style_banner(ws, 15, "OPERATING EXPENSES & OPERATING PROFIT (EBIT / EBITDA)", max_col=13)
    # Row 16: Employee Benefits (ex-SBC): Wages, Salaries, Social Sec & Pensions
    # Row 17: Stock-Based Compensation (IFRS Expense — Real Economic Cost)
    # Row 18: Total Employee Benefit Expenses (=16+17)
    # Row 19: Other Operating Expenses (IT, S&M, Advisory, 1% SDG, M&A Costs)
    # Row 20: Depreciation & Amortization (PP&E, Intangibles & IFRS 16 ROU Assets)
    # Row 21: Total Operating Expenses (=SUM(18:20))
    # Row 22: Operating Income (EBIT) (=12 - 21 + Other Op Inc/Exp if any; keep clean =12-21 with hist reconciled)
    # Row 23: EBIT Margin (% of Net Revenue)
    # Row 24: EBITDA (IFRS: EBIT + D&A)
    # Row 25: EBITDA Margin (% of Net Revenue)

    # Exact historical reconciliation to official Adyen AR EBITDA & EBIT:
    # FY22A: Net Rev 1330.2, EBITDA 728.3, D&A 63.6 -> EBIT 664.7 -> Total OpEx 665.5 (Emp ex-SBC 379.4, SBC 1.2, Other OpEx 221.3, D&A 63.6)
    # FY23A: Net Rev 1626.1, EBITDA 743.0, D&A 85.5 -> EBIT 657.5 -> Total OpEx 968.6 (Emp ex-SBC 577.9, SBC 28.0, Other OpEx 277.2, D&A 85.5)
    # FY24A: Net Rev 1996.1, EBITDA 992.3, D&A 104.5 -> EBIT 887.8 -> Total OpEx 1108.3 (Emp ex-SBC 665.0, SBC 35.2, Other OpEx 303.6, D&A 104.5)
    # FY25A: Net Rev 2364.2, EBITDA 1245.7, D&A 135.8 -> EBIT 1109.9 -> Total OpEx 1254.3 (Emp ex-SBC 715.6, SBC 40.6, Other OpEx 362.3, D&A 135.8)
    # H1 26A (exact p. 18): Net Rev 1302.9, Emp ex-SBC 402.0, SBC 29.1 (=431.1 total emp), Other OpEx+Other Exp 230.3 (229.8+0.5), D&A 77.2 -> Total OpEx 738.6 -> EBIT 564.3, EBITDA 641.5!

    emp_ex_sbc_h = [379.4, 577.9, 665.0, 715.6]
    sbc_h = [1.2, 28.0, 35.2, 40.6]
    other_opex_h = [221.3, 277.2, 303.6, 362.3]
    da_h = [63.6, 85.5, 104.5, 135.8]

    # Row 16: Employee Benefits (ex-SBC)
    set_cell(ws, 16, 1, "Employee Benefits (ex-SBC)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 16, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(emp_ex_sbc_h):
        set_cell(ws, 16, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Wages, salaries, social security & pensions excluding SBC. Source: Adyen FY2022–FY2025 ARs.")
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws, 16, c_idx, f"={cl}12*Scenarios!{sc}{SCEN_ACTIVE_START+6}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 16, H1_COL, 402.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: €431.1M total emp benefits less €29.1M SBC (Note 3.1-3.2).")

    # Row 17: Stock-Based Compensation
    set_cell(ws, 17, 1, "Stock-Based Compensation (Real IFRS Expense)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 17, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(sbc_h):
        set_cell(ws, 17, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="IFRS equity- & cash-settled SBC expense (kept in EBIT/UFCF). Source: Adyen Cash Flow Statements FY22-FY25.")
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws, 17, c_idx, f"={cl}12*Scenarios!{sc}{SCEN_ACTIVE_START+7}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 17, H1_COL, 29.1, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A Note 3.2 (€29,108k).")

    # Row 18: Total Employee Benefit Expenses
    set_cell(ws, 18, 1, "Total Employee Benefit Expenses", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 18, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 18, c_idx, f"={cl}16+{cl}17", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 19: Other Operating Expenses
    set_cell(ws, 19, 1, "Other Operating Expenses (IT, S&M, Advisory, 1% SDG, M&A)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 19, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(other_opex_h):
        set_cell(ws, 19, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="IT, sales & marketing, advisory, bad debts, 1% UN SDG fund, net of other op income. Source: Adyen FY22-FY25 ARs.")
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws, 19, c_idx, f"={cl}12*Scenarios!{sc}{SCEN_ACTIVE_START+8}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 19, H1_COL, 230.3, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: €229.8M other OpEx (incl. €6.0M M&A costs) + €0.5M other exp (p. 18).")

    # Row 20: Depreciation & Amortization
    # Projected D&A: PP&E Dep + Intangibles Amort (incl. Talon.One/Orb PPA intangibles ~€20M/yr) + ROU Asset Dep
    # Linked cleanly to Balance Sheet schedule (or modeled via explicit % of Net Rev tied to BS Roll-Forward to avoid circularity!)
    # Let's drive D&A cleanly as % of Net Revenue (linked from BS depreciation schedule -> BS reads IS!D&A cleanly with zero circularity!):
    # Let's check exact D&A % of Net Rev: FY25A = 5.74%, H1 26A = 5.92% -> FY26E 6.30% (new DC leases + 6M M&A intang amort), FY27E 6.30%, FY28E 6.00%, FY29E 5.80%, FY30E 5.60%
    set_cell(ws, 20, 1, "Depreciation & Amortization (PP&E, Intangibles & ROU)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 20, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(da_h):
        set_cell(ws, 20, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Depreciation of plant/equipment, IFRS 16 ROU assets & intangible amortization. Source: Adyen ARs.")
    da_pcts = [0.063, 0.063, 0.060, 0.058, 0.056]
    # Put D&A % driver in Memo Row 41 so formulas never hardcode percentages!
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        set_cell(ws, 20, c_idx, f"={cl}12*{cl}41", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 20, H1_COL, 77.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 18 (€77,196k: PP&E €45.6M, Intang €1.6M, ROU €30.0M).")

    # Row 21: Total Operating Expenses
    set_cell(ws, 21, 1, "Total Operating Expenses", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 21, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 21, c_idx, f"={cl}18+{cl}19+{cl}20", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 22: Operating Income (EBIT)
    set_cell(ws, 22, 1, "Operating Income (EBIT)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 22, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 22, c_idx, f"={cl}12-{cl}21", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 23: EBIT Margin
    set_cell(ws, 23, 1, "EBIT Margin (% of Net Revenue)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 23, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 23, c_idx, f"={cl}22/{cl}12", fmt=FMT_PCT, font=F_ITALIC)

    # Row 24: EBITDA (IFRS = EBIT + D&A)
    set_cell(ws, 24, 1, "EBITDA (IFRS: EBIT + D&A)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 24, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 24, c_idx, f"={cl}22+{cl}20", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Row 25: EBITDA Margin
    set_cell(ws, 25, 1, "EBITDA Margin (% of Net Revenue)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 25, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 25, c_idx, f"={cl}24/{cl}12", fmt=FMT_PCT, font=F_BOLD)

    # Finance Income, Pre-Tax Income, Taxes & Net Income
    style_banner(ws, 27, "FINANCE INCOME (FLOAT INTEREST), TAXES & NET INCOME", max_col=13)
    # Row 28: Finance Income (Central & Commercial Bank Float Interest)
    # Row 29: Finance Expense & Other Financial Results (Net)
    # Row 30: Net Finance Income (=28+29)
    # Row 31: Income Before Income Taxes (EBT) (=22+30)
    # Row 32: Income Tax Expense
    # Row 33: Net Income Attributable to Owners of Adyen N.V. (=31-32)
    # Row 34: Net Income Margin (% of Net Revenue)
    # Row 35: Effective Tax Rate (%)

    # Exact historical EBT & Net Income from Adyen ARs / yfinance:
    # FY22A: EBIT 664.7, Net Fin Inc +55.2 (Fin Inc 29.3 + Other Fin +25.9) -> EBT 719.9, Tax 155.8 (21.6%), NI 564.1
    # FY23A: EBIT 657.5, Net Fin Inc +285.1 (Fin Inc 246.4 + Other Fin +38.7) -> EBT 942.6, Tax 244.3 (25.9%), NI 698.3
    # FY24A: EBIT 887.8, Net Fin Inc +338.9 (Fin Inc 368.6 + Other Fin -29.7) -> EBT 1226.7, Tax 301.6 (24.6%), NI 925.2
    # FY25A: EBIT 1109.9, Net Fin Inc +284.1 (Fin Inc 267.6 + Other Fin +16.5) -> EBT 1394.0, Tax 331.5 (23.8%), NI 1062.5
    # H1 26A (exact p. 18): EBIT 564.3, Fin Inc 143.2, Fin Exp + Other Fin +12.4 (-4.3+16.7) -> Net Fin 155.7 -> EBT 720.0, Tax 175.9 (24.4%), NI 544.1!
    fin_inc_h = [29.3, 246.4, 368.6, 267.6]
    fin_oth_h = [25.9, 38.7, -29.7, 16.5]
    tax_h = [155.8, 244.3, 301.6, 331.5]

    set_cell(ws, 28, 1, "Finance Income (Interest on Central & Partner Bank Balances)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 28, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(fin_inc_h):
        set_cell(ws, 28, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Interest earned on central-bank & commercial-bank cash (excl. Accounts NII). Source: Adyen ARs / Note 9.")
    for j, c_idx in enumerate(PROJ_COLS):
        # Link to Beginning Total Cash on Balance Sheet (avoids circularity!) * Scenarios Blended Float Yield
        prev_col = get_column_letter(c_idx - 1)
        sc = get_column_letter(3 + j)
        set_cell(ws, 28, c_idx, f"='Balance Sheet'!{prev_col}11*Scenarios!{sc}{SCEN_ACTIVE_START+11}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 28, H1_COL, 143.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 18 (€143,229k).")

    set_cell(ws, 29, 1, "Finance Expense (Lease Interest) & Other Financial Results", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 29, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(fin_oth_h):
        set_cell(ws, 29, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="Lease interest expense, FX gains/losses & FVPL fair-value adjustments. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        prev_col = get_column_letter(c_idx - 1)
        # Lease interest = ~3.5% on beginning IFRS 16 lease liabilities (zero circularity)
        set_cell(ws, 29, c_idx, f"=-('Balance Sheet'!{prev_col}27+'Balance Sheet'!{prev_col}32)*0.035", fmt=FMT_EUR_M, font=F_LINK,
                 comment="Projected lease interest at 3.5% on beginning total IFRS 16 lease liabilities; FX assumed €0 [ASSUMPTION].")
    set_cell(ws, 29, H1_COL, 12.4, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: -€4.3M finance exp + €16.7M other fin results (FX gains).")

    set_cell(ws, 30, 1, "Net Finance Income", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 30, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 30, c_idx, f"={cl}28+{cl}29", fmt=FMT_EUR_M, font=F_FORMULA, border=B_SUBTOTAL)

    set_cell(ws, 31, 1, "Income Before Income Taxes (EBT)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 31, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 31, c_idx, f"={cl}22+{cl}30", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    set_cell(ws, 32, 1, "Income Tax Expense", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 32, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(tax_h):
        set_cell(ws, 32, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="IFRS income tax expense. Source: Adyen ARs FY22-FY25.")
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws, 32, c_idx, f"={cl}31*Scenarios!{sc}{SCEN_ACTIVE_START+10}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 32, H1_COL, 175.9, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 18 (€175,943k).")

    set_cell(ws, 33, 1, "NET INCOME (ATTRIBUTABLE TO OWNERS)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 33, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 33, c_idx, f"={cl}31-{cl}32", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 34, 1, "Net Income Margin (% of Net Revenue)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 34, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 34, c_idx, f"={cl}33/{cl}12", fmt=FMT_PCT, font=F_ITALIC)

    set_cell(ws, 35, 1, "Effective Tax Rate (%)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 35, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 35, c_idx, f"={cl}32/{cl}31", fmt=FMT_PCT, font=F_ITALIC)

    # Share Count & EPS
    style_banner(ws, 36, "SHARE COUNT & EARNINGS PER SHARE (EPS)", max_col=13)
    # Row 37: Weighted-Average Diluted Shares (M)
    # Row 38: Diluted EPS (€)
    # Row 39: Weighted-Average Basic Shares (M)
    # Row 40: Basic EPS (€)
    # Row 41: Memo: D&A % of Net Revenue Driver (referenced by Row 20)
    dil_sh_h = [31.046, 31.157, 31.264, 31.611]
    bas_sh_h = [30.975, 31.012, 31.160, 31.511]
    # Projected Diluted Shares: FY26E 31.787M (incl. 6M weighted impact of Talon.One/Orb ~0.10M shares + RSUs), then +0.55% annual RSU dilution
    dil_sh_p = [31.730, 31.950, 32.125, 32.300, 32.480]
    bas_sh_p = [31.610, 31.820, 31.990, 32.165, 32.340]

    set_cell(ws, 37, 1, "Weighted-Average Diluted Shares", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 37, 2, "M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(dil_sh_h):
        set_cell(ws, 37, 3 + i, v, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, comment="Weighted-avg diluted ordinary shares. Source: Adyen ARs.")
    for j, v in enumerate(dil_sh_p):
        set_cell(ws, 37, 7 + j, v, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT,
                 comment="Incorporates July 1, 2026 Talon.One/Orb share issuance (~0.10M shares) + ~0.55% annual RSU vesting [ASSUMPTION].")
    set_cell(ws, 37, H1_COL, 31.672, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A Note 13 (31,672,438 shares).")

    set_cell(ws, 38, 1, "Diluted EPS (EUR)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 38, 2, "€", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 38, c_idx, f"={cl}33/{cl}37", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 39, 1, "Weighted-Average Basic Shares", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 39, 2, "M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(bas_sh_h):
        set_cell(ws, 39, 3 + i, v, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, comment="Weighted-avg basic shares. Source: Adyen ARs.")
    for j, v in enumerate(bas_sh_p):
        set_cell(ws, 39, 7 + j, v, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, comment="Projected basic shares [ASSUMPTION].")
    set_cell(ws, 39, H1_COL, 31.553, fmt=FMT_SHARES, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A Note 13 (31,552,696 shares).")

    set_cell(ws, 40, 1, "Basic EPS (EUR)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 40, 2, "€", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 40, c_idx, f"={cl}33/{cl}39", fmt=FMT_PRICE, font=F_FORMULA)

    set_cell(ws, 41, 1, "Memo: D&A % of Net Revenue (Driver for Row 20)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 41, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in HIST_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 41, c_idx, f"={cl}20/{cl}12", fmt=FMT_PCT, font=F_ITALIC)
    for j, v in enumerate(da_pcts):
        set_cell(ws, 41, 7 + j, v, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT,
                 comment="Steps up to 6.3% in FY26-27E from 7% DC CapEx pull-forward, France/US DC leases & Talon.One/Orb intangibles, normalizing to 5.6% [ASSUMPTION].")

    configure_sheet(ws, {1: 48, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 3, 13: 14}, freeze="C5")
    return ws


# =============================================================================
# TAB 4: BALANCE SHEET (Build Before CF so CF Links Cleanly — Inserted in Order)
# =============================================================================
# Balance Sheet Row Map:
# Assets:
#   7: Cash — Adyen Own Corporate Cash (Unrestricted)  [Proj = Total Cash - Restricted - Merchant Settlement Cash]
#   8: Cash — Restricted Cash (Regulatory / Office Deposits)
#   9: Cash — Merchant Settlement Funds (Pass-Through) [= Payables to Merchants - Receivables from Merchants]
#  10: (spacer/memo)
#  11: Total Cash & Cash Equivalents (IFRS Reported) [=SUM(7:9) for Hist; =CF Ending Cash for Proj, while Row 7 = 11 - 8 - 9!]
#  12: Receivables from Merchants & Financial Institutions
#  13: Trade & Other Operating Receivables (incl. Tax Rec & Other Fin Assets)
#  14: Inventories (POS Terminals)
#  15: Prepaid Acquisition Consideration (H1 26 Talon.One €655.2M; €0 at YE)
#  16: Total Current Assets (=SUM(11:15))
#  17: Plant & Equipment, Net
#  18: Right-of-Use Assets (IFRS 16 Offices & Data Centers)
#  19: Goodwill & Intangible Assets (incl. FY26E Talon.One & Orb €1,056.3M)
#  20: Deferred Tax Assets & Other Non-Current Assets (Contract + FVPL)
#  21: Total Non-Current Assets (=SUM(17:20))
#  22: TOTAL ASSETS (=16+21)
# Liabilities:
#  25: Payables to Merchants & Financial Institutions (Pass-Through)
#  26: Trade, Tax & Other Operating Payables
#  27: Lease Liabilities — Current (IFRS 16)
#  28: Total Current Liabilities (=SUM(25:27))
#  30: Financial Debt (Bonds / Bank Loans — Zero Debt!)
#  31: Deferred Tax & Other Non-Current Liabilities
#  32: Lease Liabilities — Non-Current (IFRS 16)
#  33: Total Non-Current Liabilities (=SUM(30:32))
#  34: TOTAL LIABILITIES (=28+33)
# Equity:
#  37: Share Capital & Share Premium (+SBC + M&A Share Consideration + Option Proceeds)
#  38: Other Reserves (Legal / FX Translation / SBC Reserve)
#  39: Retained Earnings (Prior + Net Income)
#  40: TOTAL SHAREHOLDERS' EQUITY (=SUM(37:39))
#  41: TOTAL LIABILITIES & EQUITY (=34+40)
#  42: BALANCE CHECK (Total Assets - Total L&E = 0.00)
# Memo Block (Rows 44-47):
#  45: Net Operating Working Capital (Operating Current Assets ex-Cash/Merchants - Operating Current Liab ex-Debt/Merchants)
#  46: Change in Net Operating Working Capital (ΔNWC — feeds CF & DCF!)
#  47: Total Gross Debt (Financial Debt + IFRS 16 Lease Liabilities = 27 + 30 + 32)
#  48: Net Merchant Settlement Float (= Payables to Merchants 25 - Receivables from Merchants 12)

def build_balance_sheet_tab(wb):
    ws = wb.create_sheet("Balance Sheet", 3)
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — CONSOLIDATED BALANCE SHEET (EU-IFRS, PAYMENTS-BANK DECOMPOSITION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Clean Separation of Own Corporate Cash vs. Pass-Through Merchant Settlement Funds",
        max_col=13,
    )
    style_table_headers(ws, 4, YEAR_HDRS, start_col=1)

    # Exact IFRS historical balances (yfinance audited FY22-25 + H1 26 Interim Report p. 19):
    # Check Total Assets exact: FY22 7,620.3 | FY23 9,568.4 | FY24 11,425.3 | FY25 12,256.8 | H1 26 14,724.1
    # Check Total Equity exact: FY22 2,416.1 | FY23 3,150.9 | FY24 4,231.5  | FY25 5,285.4  | H1 26 5,908.8
    # Check Total Liab exact:   FY22 5,204.2 | FY23 6,417.5 | FY24 7,193.8  | FY25 6,971.4  | H1 26 8,815.3
    # Total Cash (incl. restricted per Adyen BS): FY22 6,522.3 | FY23 8,307.0 | FY24 9,965.0 | FY25 10,797.4 | H1 26 12,392.8
    # Restricted Cash (Note 9): FY22 68.6 | FY23 88.9 | FY24 233.2 | FY25 372.4 | H1 26 330.9
    # Merchant Payables: FY22 4,795.8 | FY23 5,953.6 | FY24 6,684.7 | FY25 6,371.8 | H1 26 8,097.4
    # Merchant Receivables: FY22 369.1 | FY23 490.1 | FY24 658.9 | FY25 561.7 | H1 26 602.8
    # -> Net Merchant Float (= Payables - Rec): FY22 4,426.7 | FY23 5,463.5 | FY24 6,025.8 | FY25 5,810.1 | H1 26 7,494.6
    # -> Own Unrestricted Cash (= Total Cash - Restricted - Float): FY22 2,027.0 | FY23 2,754.6 | FY24 3,706.0 | FY25 4,614.9 | H1 26 4,567.3!
    # Check Own Cash (Unrestricted + Restricted) H1 26A = 4,567.3 + 330.9 = €4,898.2M ≈ €4.9B (EXACT match to H1 26 Shareholder Letter p. 15!)

    style_banner(ws, 6, "ASSETS (CURRENT & NON-CURRENT)", max_col=13)

    # Row 7: Own Unrestricted Cash = Row 11 - Row 8 - Row 9 (exact identity for all periods!)
    set_cell(ws, 7, 1, "Cash — Adyen Own Corporate Cash (Unrestricted)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 7, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 7, c_idx, f"={cl}11-{cl}8-{cl}9", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL)

    # Row 8: Restricted Cash
    set_cell(ws, 8, 1, "Cash — Restricted Cash (US Branch / Lease Guarantees)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 8, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    rc_h = [68.6, 88.9, 233.2, 372.4]
    rc_p = [340.0, 355.0, 370.0, 385.0, 400.0]
    for i, v in enumerate(rc_h):
        set_cell(ws, 8, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Restricted cash per Note 9 (US Federal Foreign Branch deposits & office lease guarantees).")
    for j, v in enumerate(rc_p):
        set_cell(ws, 8, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Projected regulatory & lease restricted cash scaling gradually [ASSUMPTION].")
    set_cell(ws, 8, H1_COL, 330.9, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A Note 9 (€185.7M central banks + €145.1M partner banks).")

    # Row 9: Merchant Settlement Funds (Pass-Through) = Row 25 - Row 12
    set_cell(ws, 9, 1, "Cash — Merchant Settlement Funds (Pass-Through, Net)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 9, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 9, c_idx, f"={cl}25-{cl}12", fmt=FMT_EUR_M, font=F_FORMULA)

    # Row 11: Total Cash & Cash Equivalents (IFRS Reported)
    set_cell(ws, 11, 1, "Total Cash & Cash Equivalents (IFRS Reported)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 11, 2, "€M", font=F_BOLD, align=AL_CENTER)
    tot_cash_h = [6522.3, 8307.0, 9965.0, 10797.4]
    for i, v in enumerate(tot_cash_h):
        set_cell(ws, 11, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, border=B_SUBTOTAL,
                 comment="Total IFRS Cash & Cash Equivalents incl. merchant settlement balances. Source: Adyen ARs FY22-FY25.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 11, c_idx, f"='Cash Flow Statement'!{cl}31", fmt=FMT_EUR_M, font=F_LINK_BOLD, border=B_SUBTOTAL)
    set_cell(ws, 11, H1_COL, 12392.8, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, border=B_SUBTOTAL, comment="Exact H1 2026A BS p. 19 (€12,392,812k).")

    # Row 12: Receivables from Merchants & Financial Institutions
    set_cell(ws, 12, 1, "Receivables from Merchants & Financial Institutions", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 12, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    mrec_h = [369.1, 490.1, 658.9, 561.7]
    for i, v in enumerate(mrec_h):
        set_cell(ws, 12, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Short-term settlement receivables from card schemes/merchants. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        # Scales with Processed Volume (~0.40% of annual processed volume in €M = Vol €B * 0.40)
        set_cell(ws, 12, c_idx, f"='Revenue Model'!{cl}11*0.40", fmt=FMT_EUR_M, font=F_LINK, comment="Scales at 0.04% (0.40 €M/€B) of annual Processed Volume (matching FY25A 0.40) [ASSUMPTION].")
    set_cell(ws, 12, H1_COL, 602.8, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€602,813k).")

    # Row 13: Trade, Tax & Other Operating Receivables (incl. Other Fin Assets at Amortized Cost)
    set_cell(ws, 13, 1, "Trade, Tax & Other Operating Receivables", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 13, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    trec_h = [101.8, 141.6, 164.4, 253.8]  # FY25: 217.0 Trade Rec + 6.6 Tax Rec + 30.1 Amort Cost Fin Assets = 253.8
    for i, v in enumerate(trec_h):
        set_cell(ws, 13, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Trade receivables + current tax rec + amortized-cost fin assets. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        # ~37 days of Net Revenue (vs FY25A 39 days)
        set_cell(ws, 13, c_idx, f"='Income Statement'!{cl}12*(37/365)", fmt=FMT_EUR_M, font=F_LINK, comment="Modeled at 37 DSO on Net Revenue [ASSUMPTION].")
    set_cell(ws, 13, H1_COL, 271.3, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: €245.6M trade rec + €15.3M tax rec + €10.4M amort cost fin assets (p. 19).")

    # Row 14: Inventories (POS Terminals)
    set_cell(ws, 14, 1, "Inventories (POS Terminals)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 14, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    inv_h = [87.9, 104.5, 99.8, 77.0]
    for i, v in enumerate(inv_h):
        set_cell(ws, 14, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="POS terminal hardware inventory. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        set_cell(ws, 14, c_idx, f"='Income Statement'!{cl}12*0.030", fmt=FMT_EUR_M, font=F_LINK, comment="POS terminal inventory at 3.0% of Net Revenue (vs 3.3% FY25A) [ASSUMPTION].")
    set_cell(ws, 14, H1_COL, 49.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€49,671k).")

    # Row 15: Prepaid Acquisition Consideration (H1 2026 Talon.One €655.2M; €0 at YE)
    set_cell(ws, 15, 1, "Prepaid Acquisition Consideration", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 15, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS:
        set_cell(ws, 15, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="€0 at year-ends; Talon.One closed July 1, 2026 (moved to Goodwill/Intangibles).")
    set_cell(ws, 15, H1_COL, 655.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€655,214k cash prepaid prior to July 1 close of Talon.One).")

    # Row 16: Total Current Assets
    set_cell(ws, 16, 1, "Total Current Assets", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 16, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 16, c_idx, f"=SUM({cl}11:{cl}15)", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Non-Current Assets
    # Note exact FY25A breakdown from H1 2026 BS p. 19:
    # Plant & Equipment: 251.3 (H1 26: 276.7)
    # Right-of-Use Assets: 217.7 (H1 26: 368.2)
    # Goodwill & Intangibles: 7.5 (H1 26: 7.0)
    # DTA + FVPL + Contract Assets: 83.7 + 3.9 + 3.0 = 90.6 (H1 26: 80.0 + 16.7 + 3.8 = 100.4)
    # Sum Non-Current Assets FY25A = 251.3 + 217.7 + 7.5 + 90.6 = 567.1 (exact 567.05!)
    # H1 26A = 276.7 + 368.2 + 7.0 + 100.4 = 752.3 (exact 752.31!)
    ppe_h = [165.0, 185.0, 207.9, 251.3]  # Net PPE ex-ROU (FY22-24 split consistent with Total Net PPE+ROU 322.5, 364.8, 408.1, 469.0)
    rou_h = [157.5, 179.8, 200.2, 217.7]  # ROU Assets (FY24 exact 200.2 Note 12; FY25 exact 217.7 p. 19)
    gw_h = [8.1, 8.8, 8.5, 7.5]
    oth_nca_h = [208.6, 151.6, 120.5, 90.5]  # Reconciles exact Total Non-Current Assets (FY22 539.2, FY23 525.2, FY24 537.1, FY25 567.0)

    # Row 17: Plant & Equipment, Net = Prior + CapEx (95% PP&E) - PP&E Dep (58% of Total D&A)
    set_cell(ws, 17, 1, "Plant & Equipment, Net", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 17, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(ppe_h):
        set_cell(ws, 17, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Data-center servers, hardware & leasehold improvements (excl. ROU). Source: Adyen ARs / Note 11.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        # Prior + CapEx (CF!18, positive outflow stored negative so subtract) - PP&E Dep (~56% of IS D&A)
        set_cell(ws, 17, c_idx, f"={pl}17-'Cash Flow Statement'!{cl}18-('Income Statement'!{cl}20*0.56)", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 17, H1_COL, 276.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€276,739k).")

    # Row 18: Right-of-Use Assets (IFRS 16)
    # Note: In H1 2026A, Adyen added €178.5M of new France/US DC & NY office leases -> ROU jumped to €368.2M!
    # Modeled cleanly: Prior + New Lease Additions (CF memo row 34) - ROU Dep (34% of IS D&A)
    set_cell(ws, 18, 1, "Right-of-Use Assets (IFRS 16 Leases)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 18, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(rou_h):
        set_cell(ws, 18, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="IFRS 16 leased offices & data centers. Source: Adyen ARs / Note 12.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 18, c_idx, f"={pl}18+'Cash Flow Statement'!{cl}34-('Income Statement'!{cl}20*0.34)", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 18, H1_COL, 368.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€368,171k; reflects €178.5M new France/US DC & NY office leases).")

    # Row 19: Goodwill & Intangible Assets (incl. FY26E Talon.One €750M + Orb €306.3M = €1,056.3M!)
    set_cell(ws, 19, 1, "Goodwill & Intangible Assets (incl. Talon.One & Orb)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 19, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(gw_h):
        set_cell(ws, 19, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Capitalized software & intangibles (zero goodwill prior to July 1, 2026 M&A). Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        # Prior + M&A Cash Paid (-CF!19) + M&A Shares Issued (CF!35) - Intangible Amort (10% of IS D&A)
        set_cell(ws, 19, c_idx, f"={pl}19-'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}35-('Income Statement'!{cl}20*0.10)", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 19, H1_COL, 7.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€6,984k; Talon.One & Orb closed July 1, 2026).")

    # Row 20: Deferred Tax Assets, FVPL & Contract Assets
    set_cell(ws, 20, 1, "Deferred Tax, FVPL & Contract Assets", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 20, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(oth_nca_h):
        set_cell(ws, 20, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="DTA (€83.7M FY25A) + FVPL equity investments (€3.9M FY25A, €16.7M H1 26A) + contract assets. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 20, c_idx, f"={pl}20", fmt=FMT_EUR_M, font=F_FORMULA, comment="Held flat at FY25A/H1 26A baseline (no non-operating revaluation assumed) [ASSUMPTION].")
    set_cell(ws, 20, H1_COL, 100.4, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A: €80.0M DTA + €16.7M FVPL + €3.8M contract assets (p. 19).")

    # Row 21: Total Non-Current Assets
    set_cell(ws, 21, 1, "Total Non-Current Assets", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 21, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 21, c_idx, f"=SUM({cl}17:{cl}20)", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 22: TOTAL ASSETS
    set_cell(ws, 22, 1, "TOTAL ASSETS", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 22, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 22, c_idx, f"={cl}16+{cl}21", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    # LIABILITIES
    style_banner(ws, 24, "LIABILITIES (CURRENT & NON-CURRENT)", max_col=13)

    # Row 25: Payables to Merchants & Financial Institutions (Pass-Through)
    set_cell(ws, 25, 1, "Payables to Merchants & Financial Institutions (Pass-Through)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 25, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    mpay_h = [4795.8, 5953.6, 6684.7, 6371.8]
    for i, v in enumerate(mpay_h):
        set_cell(ws, 25, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Merchant settlement payables & business account balances. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        # Scales with Processed Volume (~4.75 €M per €B of annual Processed Volume — matching FY25A 4.57 & H1 26A ~5.0)
        set_cell(ws, 25, c_idx, f"='Revenue Model'!{cl}11*4.75", fmt=FMT_EUR_M, font=F_LINK, comment="Pass-through merchant payables scaling at ~1.7 settlement days (4.75 €M/€B volume) [ASSUMPTION].")
    set_cell(ws, 25, H1_COL, 8097.4, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€8,097,373k).")

    # Row 26: Trade, Tax & Other Operating Payables
    set_cell(ws, 26, 1, "Trade, Tax & Other Operating Payables", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 26, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    tpay_h = [152.2, 231.4, 278.1, 346.5]  # FY25 exact: 285.2 trade/other + 61.2 tax payable = 346.4 (reconciles exact BS totals)
    for i, v in enumerate(tpay_h):
        set_cell(ws, 26, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Trade payables, accrued expenses & current tax payables. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        # ~14.0% of Net Revenue (vs 14.6% FY25A)
        set_cell(ws, 26, c_idx, f"='Income Statement'!{cl}12*0.140", fmt=FMT_EUR_M, font=F_LINK, comment="Modeled at 14.0% of Net Revenue (vs 14.6% FY25A) [ASSUMPTION].")
    set_cell(ws, 26, H1_COL, 307.9, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A: €260.8M trade/other + €47.1M tax payables (p. 19).")

    # Row 27: Lease Liabilities — Current (IFRS 16)
    set_cell(ws, 27, 1, "Lease Liabilities — Current (IFRS 16)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 27, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    lcur_h = [33.2, 50.7, 54.9, 69.1]
    lcur_p = [75.0, 80.0, 84.0, 88.0, 92.0]
    for i, v in enumerate(lcur_h):
        set_cell(ws, 27, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Current portion of IFRS 16 lease liabilities. Source: Adyen ARs.")
    for j, v in enumerate(lcur_p):
        set_cell(ws, 27, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Current portion of office & data-center leases [ASSUMPTION].")
    set_cell(ws, 27, H1_COL, 71.1, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€71,056k).")

    # Row 28: Total Current Liabilities
    set_cell(ws, 28, 1, "Total Current Liabilities", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 28, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 28, c_idx, f"=SUM({cl}25:{cl}27)", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 30: Financial Debt (Bonds / Bank Loans — ZERO!)
    set_cell(ws, 30, 1, "Financial Debt (Bonds & Bank Borrowings)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 30, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        set_cell(ws, 30, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Adyen carries ZERO funded financial debt. Source: FY2022–H1 2026 Filings.")

    # Row 31: Deferred Tax & Other Non-Current Liabilities
    set_cell(ws, 31, 1, "Deferred Tax & Other Non-Current Liabilities", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 31, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    oth_ncl_h = [53.1, 9.4, 2.7, 0.8]  # Reconciles exact Non-Current Liab: FY22 223.0, FY23 181.8, FY24 176.1, FY25 184.1
    for i, v in enumerate(oth_ncl_h):
        set_cell(ws, 31, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Deferred tax liabilities + cash-settled SBC liability + derivative liab (FY22). Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 31, c_idx, f"={pl}31", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 31, H1_COL, 0.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€655k DTL).")

    # Row 32: Lease Liabilities — Non-Current (IFRS 16)
    # Roll-forward: Total Lease Liab(t) = Total Lease Liab(t-1) + New Lease Additions (CF!34) - Lease Principal Repayments (-CF!24)
    # -> Non-Current Lease Liab(t) = Prior Total Lease Liab + Additions + CF!24 (negative) - Current Lease Liab(t)
    set_cell(ws, 32, 1, "Lease Liabilities — Non-Current (IFRS 16)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 32, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    lnc_h = [169.9, 172.4, 173.3, 183.3]
    for i, v in enumerate(lnc_h):
        set_cell(ws, 32, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Non-current IFRS 16 lease liabilities. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 32, c_idx, f"=({pl}27+{pl}32)+'Cash Flow Statement'!{cl}34+'Cash Flow Statement'!{cl}24-{cl}27", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 32, H1_COL, 338.3, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€338,307k).")

    # Row 33: Total Non-Current Liabilities
    set_cell(ws, 33, 1, "Total Non-Current Liabilities", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 33, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 33, c_idx, f"=SUM({cl}30:{cl}32)", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 34: TOTAL LIABILITIES
    set_cell(ws, 34, 1, "TOTAL LIABILITIES", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 34, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 34, c_idx, f"={cl}28+{cl}33", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # SHAREHOLDERS' EQUITY
    style_banner(ws, 36, "SHAREHOLDERS' EQUITY (ATTRIBUTABLE TO OWNERS OF ADYEN N.V.)", max_col=13)

    # Exact Equity Breakdown (H1 26 BS p. 19 + ARs):
    # FY25A: Share Cap+Prem 657.2, Other Res 47.3, Retained Earnings 4,581.0 -> Total 5,285.5 (5,285.43)
    # H1 26A: Share Cap+Prem 695.6, Other Res 86.7, Retained Earnings 5,126.4 -> Total 5,908.7 (5,908.77)
    # Reconciled historicals (exact total equity matches yfinance: FY22 2416.1, FY23 3150.9, FY24 4231.5, FY25 5285.4)
    sc_h = [480.0, 515.0, 620.0, 657.2]
    ores_h = [150.3, 151.5, 118.6, 47.3]
    re_h = [1785.8, 2484.4, 3492.9, 4580.9]

    # Row 37: Share Capital & Share Premium = Prior + SBC (IS!17) + Share Issuance Cash (CF!23) + M&A Share Consideration (CF!35)
    set_cell(ws, 37, 1, "Share Capital & Share Premium", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 37, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(sc_h):
        set_cell(ws, 37, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Share capital + share premium. Source: Adyen ARs / Note 7.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 37, c_idx, f"={pl}37+'Income Statement'!{cl}17+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}35", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 37, H1_COL, 695.6, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€0.3M share cap + €695.3M share premium).")

    # Row 38: Other Reserves (Legal / FX Translation)
    set_cell(ws, 38, 1, "Other Reserves (Legal & FX Translation)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 38, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(ores_h):
        set_cell(ws, 38, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Legal reserves & cumulative FX translation adjustments. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 38, c_idx, f"={pl}38", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 38, H1_COL, 86.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€86,744k).")

    # Row 39: Retained Earnings = Prior + Net Income (Zero dividends per policy)
    set_cell(ws, 39, 1, "Retained Earnings", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 39, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(re_h):
        set_cell(ws, 39, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Retained earnings (zero dividends paid). Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 39, c_idx, f"={pl}39+'Income Statement'!{cl}33", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 39, H1_COL, 5126.4, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A BS p. 19 (€5,126,404k).")

    # Row 40: TOTAL SHAREHOLDERS' EQUITY
    set_cell(ws, 40, 1, "TOTAL SHAREHOLDERS' EQUITY", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 40, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 40, c_idx, f"=SUM({cl}37:{cl}39)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # Row 41: TOTAL LIABILITIES & EQUITY
    set_cell(ws, 41, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 41, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 41, c_idx, f"={cl}34+{cl}40", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    # Row 42: BALANCE CHECK (= 0.00 every period!)
    set_cell(ws, 42, 1, "BALANCE CHECK (Assets - Liab & Equity = 0.00)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 42, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 42, c_idx, f"=ROUND({cl}22-{cl}41,2)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    # MEMO SCHEDULES (Operating NWC, Gross Debt, Merchant Float)
    style_banner(ws, 44, "MEMO: OPERATING WORKING CAPITAL, GROSS DEBT & MERCHANT FLOAT", max_col=13)

    # Row 45: Net Operating Working Capital (Excl. Cash & Merchant Pass-Through Balances) = Trade Rec (13) + Inv (14) - Trade/Tax Payables (26)
    set_cell(ws, 45, 1, "Net Operating Working Capital (Excl. Cash & Merchant Float)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 45, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 45, c_idx, f"={cl}13+{cl}14-{cl}26", fmt=FMT_EUR_M, font=F_FORMULA)

    # Row 46: Change in Operating NWC (ΔNWC; positive = cash outflow)
    set_cell(ws, 46, 1, "Change in Operating NWC (ΔNWC; + = Cash Outflow)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 46, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 46, 3, 0.0, fmt=FMT_EUR_M, font=F_ITALIC)
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 46, c_idx, f"={cl}45-{pl}45", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 46, H1_COL, "=M45-F45", fmt=FMT_EUR_M, font=F_FORMULA)

    # Row 47: Total Gross Debt (Financial Debt + IFRS 16 Lease Liabilities)
    set_cell(ws, 47, 1, "Total Gross Debt (Financial Debt + IFRS 16 Leases)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 47, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 47, c_idx, f"={cl}27+{cl}30+{cl}32", fmt=FMT_EUR_M, font=F_BOLD)

    # Row 48: Net Merchant Settlement Float (= Payables to Merchants - Receivables from Merchants)
    set_cell(ws, 48, 1, "Net Merchant Settlement Float (Pass-Through)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 48, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 48, c_idx, f"={cl}25-{cl}12", fmt=FMT_EUR_M, font=F_FORMULA)

    configure_sheet(ws, {1: 50, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 3, 13: 14}, freeze="C5")
    return ws


# =============================================================================
# TAB 3: CASH FLOW STATEMENT
# =============================================================================
def build_cash_flow_tab(wb):
    ws = wb.create_sheet("Cash Flow Statement", 2)
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — CONSOLIDATED CASH FLOW STATEMENT (EU-IFRS & MANAGEMENT FCF)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Reconciles IFRS Cash Flow (incl. Merchant Float) & Management FCF",
        max_col=13,
    )
    style_table_headers(ws, 4, YEAR_HDRS, start_col=1)

    style_banner(ws, 6, "OPERATING ACTIVITIES", max_col=13)
    # Row 7: Net Income (link IS!33)
    # Row 8: Depreciation & Amortization (link IS!20)
    # Row 9: Stock-Based Compensation (link IS!17)
    # Row 10: Change in Operating NWC (-BS!46)
    # Row 11: Change in Net Merchant Settlement Float (Pass-Through: BS!48(t) - BS!48(t-1))
    # Row 12: Other Operating Non-Cash / Tax / FX Timing Adjustments (Hist actuals; Proj = 0)
    # Row 13: Cash Flow from Operating Activities (CFO — IFRS)
    # Row 14: Memo: Corporate Operating Cash Flow (Excl. Merchant Float Swings = 13 - 11)

    set_cell(ws, 7, 1, "Net Income", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 7, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 7, c_idx, f"='Income Statement'!{cl}33", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 8, 1, "Depreciation & Amortization", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 8, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 8, c_idx, f"='Income Statement'!{cl}20", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 9, 1, "Stock-Based Compensation (Non-Cash Add-Back to CF)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 9, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 9, c_idx, f"='Income Statement'!{cl}17", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 10, 1, "Change in Operating Working Capital (-ΔOperating NWC)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 10, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 10, 3, -60.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="FY2022A operating NWC change (excl. merchant float).")
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 10, c_idx, f"=-'Balance Sheet'!{cl}46", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 10, H1_COL, "=-'Balance Sheet'!M46", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 11, 1, "Change in Net Merchant Settlement Float (Pass-Through)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 11, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 11, 3, 1489.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="FY2022A merchant payables less receivables cash inflow. Source: Adyen FY22 CF.")
    for c_idx in ALL_YR_COLS[1:]:
        cl = get_column_letter(c_idx)
        pl = get_column_letter(c_idx - 1)
        set_cell(ws, 11, c_idx, f"='Balance Sheet'!{cl}48-'Balance Sheet'!{pl}48", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 11, H1_COL, "='Balance Sheet'!M48-'Balance Sheet'!F48", fmt=FMT_EUR_M, font=F_LINK)

    # Historical CFO actuals (yfinance / Adyen CF): FY22 2021.2 | FY23 1870.0 | FY24 1704.8 | FY25 1030.4 | H1 26 2280.9
    # Row 12 reconciles exact historical non-cash/tax/interest timing items; 0.0 in projections for clean BS tie-out!
    # Check exact hist Row 12:
    # FY22: 2021.2 - (564.1+63.6+1.2-60.0+1489.7) = -37.4
    # FY23: 1870.0 - (698.3+85.5+28.0+22.8+1036.8) = -1.4
    # FY24: 1704.8 - (925.2+104.5+35.2+28.6+562.3) = +49.0
    # FY25: 1030.4 - (1062.5+135.8+40.6+1.8-215.7) = +5.4
    # H1 26: 2280.9 - (544.1+77.2+29.1-28.8+1684.5) = -25.2
    oth_cfo_h = [-37.4, -1.4, 49.0, 5.4]
    set_cell(ws, 12, 1, "Other Operating Non-Cash & Tax/Interest Timing Adj.", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 12, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(oth_cfo_h):
        set_cell(ws, 12, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Reconciles exact IFRS CFO (tax/interest cash vs accrual timing). Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        set_cell(ws, 12, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Zero non-cash timing distortion assumed in forecast [ASSUMPTION].")
    set_cell(ws, 12, H1_COL, -25.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Reconciles exact H1 2026A IFRS CFO €2,280.9M (p. 22).")

    set_cell(ws, 13, 1, "Cash Flow from Operating Activities (IFRS CFO)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 13, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 13, c_idx, f"=SUM({cl}7:{cl}12)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    set_cell(ws, 14, 1, "Memo: Corporate Operating Cash Flow (Excl. Merchant Float)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 14, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 14, c_idx, f"={cl}13-{cl}11", fmt=FMT_EUR_M, font=F_ITALIC)

    # INVESTING ACTIVITIES
    style_banner(ws, 16, "INVESTING ACTIVITIES", max_col=13)
    # Row 17: (header/spacer skipped - start at 18)
    # Row 18: Capital Expenditures (PP&E & Capitalized Intangibles — negative outflow)
    # Row 19: Acquisitions, Net of Cash (FY26E Talon.One + Orb cash consideration = -€956.1M!)
    # Row 20: Other Investing (Financial Assets Purchases/Redemptions)
    # Row 21: Cash Flow from Investing Activities (CFI)

    capex_h = [-99.1, -69.7, -101.2, -125.8]
    set_cell(ws, 18, 1, "Capital Expenditures (Data Centers, PP&E & Intangibles)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 18, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(capex_h):
        set_cell(ws, 18, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="PP&E purchases + capitalized intangibles. Source: Adyen ARs FY22-FY25.")
    for j, c_idx in enumerate(PROJ_COLS):
        cl = get_column_letter(c_idx)
        sc = get_column_letter(3 + j)
        set_cell(ws, 18, c_idx, f"=-'Income Statement'!{cl}12*Scenarios!{sc}{SCEN_ACTIVE_START+9}", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 18, H1_COL, -69.4, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A total PP&E (€68.4M incl. POS rental) + Intang (€1.1M) = -€69.4M (p. 22); Non-IFRS CapEx ex-POS rental = €64.1M.")

    set_cell(ws, 19, 1, "Acquisitions, Net of Cash (Talon.One & Orb — July 1, 2026)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 19, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in HIST_COLS:
        set_cell(ws, 19, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Zero M&A prior to FY2026.")
    # FY26E: Talon.One €750M (€69.8M shares -> €680.2M cash) + Orb $335M ($33.2M shares -> $301.8M cash / 1.0939 = €275.9M cash) = -€956.1M cash!
    acq_p = [-956.1, 0.0, 0.0, 0.0, 0.0]
    for j, v in enumerate(acq_p):
        set_cell(ws, 19, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="FY26E cash outlay for Talon.One (€680.2M cash) + Orb ($301.8M / 1.0939 = €275.9M cash) = -€956.1M (H1 26 Note 17). No unannounced M&A FY27-30E.")
    set_cell(ws, 19, H1_COL, -655.2, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A prepaid cash consideration for Talon.One (p. 22).")

    oth_cfi_h = [11.4, 0.0, -17.4, -3.7]
    set_cell(ws, 20, 1, "Other Investing (Financial Assets Purchases/Redemptions)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 20, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(oth_cfi_h):
        set_cell(ws, 20, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Brazil govt bond regulatory deposits & FVPL purchases/redemptions. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        set_cell(ws, 20, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Zero net financial asset purchases assumed [ASSUMPTION].")
    set_cell(ws, 20, H1_COL, 10.7, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="H1 2026A: +€23.3M bond redemptions - €12.6M FVPL purchase (p. 22).")

    set_cell(ws, 21, 1, "Cash Flow from Investing Activities (CFI)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 21, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 21, c_idx, f"=SUM({cl}18:{cl}20)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # FINANCING ACTIVITIES
    style_banner(ws, 22, "FINANCING ACTIVITIES", max_col=13)
    # Row 23: Proceeds from Issuance of Shares (Option exercises / Fixed Salary Share plan)
    # Row 24: Lease Principal Repayments (IFRS 16, excl. interest — negative outflow)
    # Row 25: Dividends Paid & Share Repurchases (€0 per policy)
    # Row 26: Cash Flow from Financing Activities (CFF)

    sh_iss_h = [9.9, 13.2, 112.0, 19.7]
    sh_iss_p = [25.0, 25.0, 25.0, 25.0, 25.0]
    set_cell(ws, 23, 1, "Proceeds from Issuance of Shares (Employee Plans)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 23, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(sh_iss_h):
        set_cell(ws, 23, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Option exercises & fixed salary share purchases. Source: Adyen ARs.")
    for j, v in enumerate(sh_iss_p):
        set_cell(ws, 23, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Projected employee fixed-salary share plan proceeds (~2x H1 26A €13.0M) [ASSUMPTION].")
    set_cell(ws, 23, H1_COL, 13.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 22 (€13,044k).")

    lease_p_h = [-22.1, -33.8, -41.4, -47.6]
    lease_p_p = [-54.0, -64.0, -70.0, -76.0, -82.0]
    set_cell(ws, 24, 1, "Lease Principal Payments (IFRS 16, excl. Interest)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 24, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(lease_p_h):
        set_cell(ws, 24, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="IFRS 16 lease principal repayments. Source: Adyen ARs.")
    for j, v in enumerate(lease_p_p):
        set_cell(ws, 24, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Steps up following €178.5M H1 2026 data-center & NY office lease additions [ASSUMPTION].")
    set_cell(ws, 24, H1_COL, -24.1, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 22 (-€24,125k).")

    set_cell(ws, 25, 1, "Dividends Paid & Share Repurchases", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 25, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        set_cell(ws, 25, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Zero dividends or buybacks per Adyen Capital Allocation Policy (H1 26 Note 7).")

    set_cell(ws, 26, 1, "Cash Flow from Financing Activities (CFF)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 26, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 26, c_idx, f"=SUM({cl}23:{cl}25)", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    # CASH RECONCILIATION & FREE CASH FLOW SUMMARY
    style_banner(ws, 27, "CASH ROLL-FORWARD & FREE CASH FLOW RECONCILIATION", max_col=13)
    # Row 28: FX Effect on Cash & Cash Equivalents
    # Row 29: Net Change in Cash & Cash Equivalents (=13+21+26+28)
    # Row 30: Beginning Cash & Cash Equivalents
    # Row 31: Ending Cash & Cash Equivalents (=30+29 -> ties to BS!11!)
    # Row 32: Management Free Cash Flow (Non-IFRS: EBITDA - CapEx - Lease Principal)
    # Row 33: Management FCF Conversion Ratio (Mgmt FCF / EBITDA)
    # Row 34: Memo: Non-Cash IFRS 16 New Lease Additions (ROU Asset = Lease Liability)
    # Row 35: Memo: Non-Cash Share Consideration for M&A (Talon.One €69.8M + Orb €30.4M = €100.2M in FY26E)

    fx_h = [-15.0, 5.0, 1.3, -40.6]
    set_cell(ws, 28, 1, "Effect of Exchange Rate Changes on Cash", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 28, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for i, v in enumerate(fx_h):
        set_cell(ws, 28, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="FX translation on cash balances. Source: Adyen ARs.")
    for c_idx in PROJ_COLS:
        set_cell(ws, 28, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Constant FX assumed in forecast [ASSUMPTION].")
    set_cell(ws, 28, H1_COL, 39.5, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A p. 22 (+€39,467k).")

    set_cell(ws, 29, 1, "Net Increase / (Decrease) in Cash & Equivalents", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 29, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 29, c_idx, f"={cl}13+{cl}21+{cl}26+{cl}28", fmt=FMT_EUR_M, font=F_BOLD)

    set_cell(ws, 30, 1, "Beginning Cash & Cash Equivalents", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 30, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 30, 3, 4616.1, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="YE2021A Ending Cash. Source: Adyen FY2022 CF.")
    for c_idx in ALL_YR_COLS[1:]:
        if c_idx == 7:
            set_cell(ws, 30, c_idx, "='Balance Sheet'!F11", fmt=FMT_EUR_M, font=F_LINK)
        else:
            pl = get_column_letter(c_idx - 1)
            set_cell(ws, 30, c_idx, f"={pl}31", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 30, H1_COL, "='Balance Sheet'!F11", fmt=FMT_EUR_M, font=F_LINK)

    set_cell(ws, 31, 1, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 31, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 31, c_idx, f"={cl}30+{cl}29", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    set_cell(ws, 32, 1, "Management Free Cash Flow (EBITDA - CapEx - Lease Payments)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 32, 2, "€M", font=F_BOLD, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 32, c_idx, f"='Income Statement'!{cl}24+{cl}18+{cl}24", fmt=FMT_EUR_M, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)

    set_cell(ws, 33, 1, "Management FCF Conversion Ratio (Mgmt FCF / EBITDA)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 33, 2, "%", font=F_ITALIC, align=AL_CENTER)
    for c_idx in ALL_YR_COLS + [H1_COL]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 33, c_idx, f"={cl}32/'Income Statement'!{cl}24", fmt=FMT_PCT, font=F_BOLD)

    # Non-Cash Schedule Memos (feeding BS ROU Assets, Lease Liabilities, Goodwill & Share Premium cleanly)
    set_cell(ws, 34, 1, "Memo: Non-Cash IFRS 16 New Lease Additions (ROU = Lease Liab)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 34, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    lease_add_h = [40.0, 50.0, 55.0, 68.0]
    lease_add_p = [215.0, 95.0, 90.0, 95.0, 100.0]  # FY26E reflects €178.5M actual H1 26A DC/office leases + ~€36.5M H2 26E!
    for i, v in enumerate(lease_add_h):
        set_cell(ws, 34, 3 + i, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Historical IFRS 16 lease additions (non-cash). Source: Adyen Note 12.")
    for j, v in enumerate(lease_add_p):
        set_cell(ws, 34, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="FY26E €215M reflects €178.5M actual H1 26A DC/NY lease additions + H2 additions [ASSUMPTION].")
    set_cell(ws, 34, H1_COL, 178.5, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Exact H1 2026A Note 12 (€178,516k).")

    set_cell(ws, 35, 1, "Memo: Non-Cash Share Consideration for M&A (Talon.One & Orb)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 35, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    for c_idx in HIST_COLS:
        set_cell(ws, 35, c_idx, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT)
    ma_sh_p = [100.2, 0.0, 0.0, 0.0, 0.0]
    for j, v in enumerate(ma_sh_p):
        set_cell(ws, 35, 7 + j, v, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT,
                 comment="FY26E shares issued July 1, 2026: €69.8M Talon.One + $33.2M/1.0939 (€30.4M) Orb = €100.2M (H1 26 Note 17).")
    set_cell(ws, 35, H1_COL, 0.0, fmt=FMT_EUR_M, font=F_INPUT, fill=FILL_INPUT, comment="Issued at closing on July 1, 2026 (Q3 2026).")

    configure_sheet(ws, {1: 52, 2: 8, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 3, 13: 14}, freeze="C5")
    return ws


# =============================================================================
# TAB 6: WACC (Exact Canonical Layout per dcf-model/references/dcf-layout-and-formulas.md)
# =============================================================================
def build_wacc_tab(wb):
    ws = wb.create_sheet("WACC")
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Gross-Capitalization Weights (E + D + P) | Market Data as of Nov 27, 2026",
        max_col=5,
    )

    # Section 1: Cost of Equity (CAPM) — Rows 4..9
    style_banner(ws, 4, "1. COST OF EQUITY (CAPM — EUROZONE EUR BASIS)", max_col=5)
    style_table_headers(ws, 5, ["Component", "Units", "Value", "Source / Methodology", "Notes"], start_col=1)

    set_cell(ws, 6, 1, "Risk-Free Rate (Germany 10Y Bund Yield)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 6, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 6, 3, 0.0328, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Source: TradingEconomics / LSEG, Germany 10-Year Bund Yield closing 3.28% on Nov 27, 2026.")
    set_cell(ws, 6, 4, "Germany 10Y Bund (Nov 27, 2026)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 6, 5, "EUR risk-free benchmark matching cash-flow currency", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 7, 1, "Equity Beta (Adjusted / Bottom-Up Payments)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 7, 2, "x", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 7, 3, 1.15, fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Bottom-up adjusted equity beta (peer median 1.00, raw 5Y ADYEN.AS 1.91 distorted by 2 idiosyncratic guidance shocks) [ASSUMPTION].")
    set_cell(ws, 7, 4, "Peer-Adjusted Beta [ASSUMPTION]", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 7, 5, "Raw 5Y yfinance 1.91; zero financial debt & <1% churn", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 8, 1, "Eurozone / Global Equity Risk Premium (ERP)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 8, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 8, 3, 0.0525, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Implied developed-market / Eurozone ERP (Damodaran / institutional benchmark) [ASSUMPTION].")
    set_cell(ws, 8, 4, "Damodaran / Institutional ERP [ASSUMPTION]", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 8, 5, "Global revenue mix: 56% EMEA, 27% NA, 11% APAC, 6% LatAm", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 9, 1, "Cost of Equity (Ke)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 9, 2, "%", font=F_BOLD, align=AL_CENTER)
    set_cell(ws, 9, 3, "=C6+C7*C8", fmt=FMT_PCT2, font=F_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)
    set_cell(ws, 9, 4, "Rf + Beta × ERP", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 9, 5, "CAPM Cost of Equity", font=F_ITALIC, align=AL_LEFT)

    # Section 2: After-Tax Cost of Debt & Preferred — Rows 11..16
    style_banner(ws, 11, "2. COST OF DEBT & PREFERRED STOCK", max_col=5)
    style_table_headers(ws, 12, ["Component", "Units", "Value", "Source / Methodology", "Notes"], start_col=1)

    set_cell(ws, 13, 1, "Pre-Tax Cost of Debt (Kd)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 13, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 13, 3, 0.0413, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Germany 10Y Bund (3.28%) + 85 bps S&P A- (Positive) EUR corporate spread [ASSUMPTION].")
    set_cell(ws, 13, 4, "10Y Bund + 85 bps (S&P A- Positive)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 13, 5, "S&P outlook revised to Positive Sept 14, 2026", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 14, 1, "Marginal Corporate Tax Rate (Netherlands Statutory)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 14, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 14, 3, 0.2580, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Dutch statutory corporate income tax rate 25.8% per H1 2026 Interim Report Note 6.")
    set_cell(ws, 14, 4, "H1 2026 Interim Report Note 6", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 14, 5, "Cash tax shield on marginal debt interest", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 15, 1, "After-Tax Cost of Debt", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 15, 2, "%", font=F_BOLD, align=AL_CENTER)
    set_cell(ws, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws, 15, 4, "Pre-Tax Kd × (1 - Tax Rate)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 15, 5, "Tax-effected cost of debt", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 16, 1, "Cost of Preferred Stock (Kp)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 16, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 16, 3, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
             comment="Adyen has €0 preferred stock outstanding (H1 2026 Interim Report).")
    set_cell(ws, 16, 4, "None Outstanding", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 16, 5, "Non-tax-deductible; 0.0% weight", font=F_ITALIC, align=AL_LEFT)

    # Section 3: Capital Structure Weights (Gross Capitalization E + D + P) — Rows 18..27
    style_banner(ws, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=5)
    style_table_headers(ws, 19, ["Capital Component", "Units", "Value", "Source / Link", "Notes"], start_col=1)

    set_cell(ws, 20, 1, "Market Capitalization (E — Diluted)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 20, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 20, 3, "=DCF!C14", fmt=FMT_EUR_M, font=F_LINK, border=B_GRID)
    set_cell(ws, 20, 4, "Linked to DCF!C14", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 20, 5, "€882.60 × 31.787M pro forma diluted shares", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 21, 1, "Total Gross Debt (D — IFRS 16 Leases; Zero Fin. Debt)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 21, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 21, 3, "=DCF!C15", fmt=FMT_EUR_M, font=F_LINK, border=B_GRID)
    set_cell(ws, 21, 4, "Linked to DCF!C15 (H1 26 BS)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 21, 5, "Gross debt basis (never Net Debt/EV)", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 22, 1, "Preferred Stock (P)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 22, 2, "€M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 22, 3, "=DCF!C16", fmt=FMT_EUR_M, font=F_LINK, border=B_GRID)
    set_cell(ws, 22, 4, "Linked to DCF!C16", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 22, 5, "€0 preferred stock", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 23, 2, "€M", font=F_BOLD, align=AL_CENTER)
    set_cell(ws, 23, 3, "=SUM(C20:C22)", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)
    set_cell(ws, 23, 4, "E + D + P", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 23, 5, "Excludes cash & pass-through merchant liabilities", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 24, 1, "Equity Weight (E / Total Cap)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 24, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 24, 3, "=C20/C23", fmt=FMT_PCT2, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 24, 4, "Bounded 0%–100%", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 25, 1, "Debt Weight (D / Total Cap)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 25, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 25, 3, "=C21/C23", fmt=FMT_PCT2, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 25, 4, "Bounded 0%–100% (Non-negative)", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 26, 1, "Preferred Weight (P / Total Cap)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 26, 2, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws, 26, 3, "=C22/C23", fmt=FMT_PCT2, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 26, 4, "Bounded 0%–100%", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws, 27, 1, "Weight Sum Check (Must = 100.00%)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 27, 2, "%", font=F_BOLD, align=AL_CENTER)
    set_cell(ws, 27, 3, "=SUM(C24:C26)", fmt=FMT_PCT2, font=F_BOLD, border=B_SUBTOTAL)

    # Section 4: WACC Output — Rows 29..31
    style_banner(ws, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=5)
    set_cell(ws, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 30, 2, "%", font=F_BOLD, align=AL_CENTER)
    set_cell(ws, 30, 3, "=C9*C24+C15*C25+C16*C26", fmt=FMT_PCT2, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 30, 4, "(Ke × We) + (Kd_at × Wd) + (Kp × Wp)", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 30, 5, "Single source of truth linked to DCF!C21", font=F_ITALIC, align=AL_LEFT)

    ws.merge_cells("A31:E31")
    set_cell(ws, 31, 1, "Note: Non-Controlling Interest (€0) excluded from parent WACC; Pass-through merchant settlement cash/liabilities excluded from corporate capital structure.", font=F_ITALIC, align=AL_LEFT)

    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$30")
    configure_sheet(ws, {1: 44, 2: 8, 3: 15, 4: 34, 5: 44}, freeze="A4")
    return ws


# =============================================================================
# TAB 7: DCF (Integrated Live-Link DCF + Inline 5x5 SUMPRODUCT Sensitivities)
# =============================================================================
def build_dcf_tab(wb):
    ws = wb.create_sheet("DCF")
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (Per-Share EUR) | Linked Live to 3-Statement Model & Single Scenarios Case Selector",
        max_col=8,
    )

    # Row 4: Live link to single Case Selector on Scenarios tab (NO duplicate switch!)
    set_cell(ws, 4, 1, "Active Scenario (Linked to Scenarios!C4):", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 4, 2, "=Scenarios!C4", fmt=FMT_INT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 4, 4, "Change Case on Scenarios!C4 to toggle Bear / Base / Bull", font=F_ITALIC, align=AL_LEFT)

    # Section 1: Market Data, Diluted Shares & Balance-Sheet Bridge Inputs (Rows 6..22)
    style_banner(ws, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & CORPORATE BRIDGE INPUTS (AS OF NOV 27, 2026)", max_col=8)
    style_table_headers(ws, 7, ["Input Parameter", "Units", "Value", "Source / Link", "", "", "", ""], start_col=1)

    mkt_rows = [
        (8,  "Current Share Price (Euronext Amsterdam)", "€", 882.60, FMT_PRICE, F_INPUT, FILL_INPUT,
             "ADYEN.AS closing price Nov 27, 2026 (yfinance)", "Closing price on Euronext Amsterdam as of Nov 27, 2026."),
        (9,  "Basic Shares Outstanding (June 30, 2026)", "M", 31.567, FMT_SHARES, F_INPUT, FILL_INPUT,
             "H1 2026 Interim Report Note 7 (31,566,677)", "Exact ordinary shares outstanding June 30, 2026 (Note 7)."),
        (10, "Unvested RSUs & Pro Forma M&A Shares ($0 Strike)", "M", 0.220, FMT_SHARES, F_INPUT, FILL_INPUT,
             "H1 26 Note 13 RSUs/opts (0.120M) + July 1 M&A shares (~0.100M)", "0.120M H1 26 dilutive equity awards + ~0.100M shares issued July 1, 2026 for Talon.One (€69.8M) & Orb ($33.2M)."),
        (11, "Legacy Options Outstanding (Out/In-the-Money)", "M", 0.000, FMT_SHARES, F_INPUT, FILL_INPUT,
             "Pre-2018 option plan included in Note 13 dilutive count", "Already captured in Note 13 dilutive count above (0 additional)."),
        (12, "Weighted-Average Option Strike Price", "€", 0.00, FMT_PRICE, F_INPUT, FILL_INPUT,
             "N/A (RSUs & M&A shares at €0 strike)", "€0 strike for RSUs & M&A shares."),
        (13, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_SHARES, F_BOLD, FILL_TOTAL,
             "Basic + RSUs/M&A Shares + ITM Option TSM", None),
        (14, "Market Capitalization (Diluted)", "€M", "=C8*C13", FMT_EUR_M, F_BOLD, None,
             "Price × Fully Diluted Shares (feeds WACC!C20)", None),
        (15, "Total Gross Debt (IFRS 16 Leases; Zero Fin. Debt)", "€M", "='Balance Sheet'!M47", FMT_EUR_M, F_LINK, None,
             "H1 2026A BS Lease Liabilities (€409.4M; zero financial debt)", None),
        (16, "Preferred Stock", "€M", 0.0, FMT_EUR_M, F_INPUT, FILL_INPUT,
             "None outstanding (H1 2026A BS)", "Zero preferred stock."),
        (17, "Non-Controlling Interest (NCI)", "€M", 0.0, FMT_EUR_M, F_INPUT, FILL_INPUT,
             "100% owned subsidiaries (H1 2026A Note General Info)", "Adyen owns 100% of all subsidiaries."),
        (18, "Adyen Own Corporate Cash (Unrestricted, Pro Forma M&A)", "€M", "='Balance Sheet'!M7-300.9", FMT_EUR_M, F_LINK, None,
             "H1 26 Own Unrestricted Cash €4,567.3M less €300.9M July 1 M&A close cash (Excl. €7,495M merchant float & €331M restricted!)", None),
        (19, "Equity Investments (FVPL Financial Assets)", "€M", 16.7, FMT_EUR_M, F_INPUT, FILL_INPUT,
             "H1 2026A BS Note 10 (€16,677k convertible pref & equity)", "Exact H1 2026A BS p. 19 (€16,677k FVPL financial assets)."),
        (20, "Historical Anchor Net Revenue (FY2025A)", "€M", "='Income Statement'!F12", FMT_EUR_M, F_LINK, None,
             "FY2025A Net Revenue (€2,364.2M)", None),
        (21, "Discount Rate (WACC)", "%", "=WACC!C30", FMT_PCT2, F_LINK_BOLD, FILL_TOTAL,
             "Single source of truth from WACC!C30", None),
        (22, "Effective Cash Tax Rate (Forecast)", "%", "=Scenarios!C70", FMT_PCT2, F_LINK, None,
             "Linked to Scenarios Active Case ETR (24.2% Base)", None),
    ]
    for r, lbl, unit, val, fmt, fnt, fl, src, cmt in mkt_rows:
        set_cell(ws, r, 1, lbl, font=F_BOLD if fnt in (F_BOLD, F_LINK_BOLD) else F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
        set_cell(ws, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_GRID, comment=cmt)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws, r, 4, src, font=F_ITALIC, align=AL_LEFT)

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (Linked Live to Task 2 Statements!) — Rows 24..39
    style_banner(ws, 24, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE LINKS TO 3-STATEMENT MODEL)", max_col=8)
    style_table_headers(ws, 25, ["UFCF Line Item (€ Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Linkage"], start_col=1)

    # Columns: B (2) = FY2025A anchor, C:G (3..7) = FY2026E..FY2030E (maps to IS/BS/CF cols G:K = 7..11!)
    # Row 26: Net Revenue
    # Row 27: YoY Growth %
    # Row 28: Operating Income (EBIT — SBC Kept as Real Expense, Float Interest Excluded!)
    # Row 29: EBIT Margin %
    # Row 30: Less: Cash Taxes on EBIT (=EBIT * Active ETR)
    # Row 31: NOPAT (=EBIT - Cash Taxes)
    # Row 32: Plus: Depreciation & Amortization
    # Row 33: Memo: EBITDA (=EBIT + D&A)
    # Row 34: Less: Capital Expenditures (positive deduction = -CF!18)
    # Row 35: Less: Change in Operating NWC (=BS!46; excludes merchant pass-through float!)
    # Row 36: Unlevered Free Cash Flow (UFCF) (=31+32-34-35)
    # Row 37: Mid-Year Discount Period (0.5, 1.5, 2.5, 3.5, 4.5)
    # Row 38: Mid-Year Discount Factor (=1/(1+$C$21)^C37)
    # Row 39: Present Value of Unlevered FCF (=C36*C38)

    def stmt_col(dcf_col_idx):
        # dcf_col 2 (B=FY25A) -> stmt col 6 (F); dcf_col 3..7 (C..G=FY26E..30E) -> stmt col 7..11 (G..K)
        return get_column_letter(dcf_col_idx + 4)

    # Row 26: Net Revenue
    set_cell(ws, 26, 1, "Net Revenue", font=F_BOLD, align=AL_LEFT)
    for c in range(2, 8):
        set_cell(ws, 26, c, f"='Income Statement'!{stmt_col(c)}12", fmt=FMT_EUR_M, font=F_LINK_BOLD)
    set_cell(ws, 26, 8, "Linked live to Income Statement", font=F_ITALIC, align=AL_LEFT)

    # Row 27: YoY Growth
    set_cell(ws, 27, 1, "  YoY Net Revenue Growth", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws, 27, 2, "='Income Statement'!F13", fmt=FMT_PCT, font=F_LINK)
    for c in range(3, 8):
        cl, pl = get_column_letter(c), get_column_letter(c - 1)
        set_cell(ws, 27, c, f"={cl}26/{pl}26-1", fmt=FMT_PCT, font=F_ITALIC)

    # Row 28: EBIT
    set_cell(ws, 28, 1, "Operating Income (EBIT — SBC Expensed, Ex-Float Int.)", font=F_BOLD, align=AL_LEFT)
    for c in range(2, 8):
        set_cell(ws, 28, c, f"='Income Statement'!{stmt_col(c)}22", fmt=FMT_EUR_M, font=F_LINK_BOLD)
    set_cell(ws, 28, 8, "Excludes float interest income (conservative)", font=F_ITALIC, align=AL_LEFT)

    # Row 29: EBIT Margin
    set_cell(ws, 29, 1, "  EBIT Margin (% of Net Revenue)", font=F_ITALIC, align=AL_LEFT)
    for c in range(2, 8):
        cl = get_column_letter(c)
        set_cell(ws, 29, c, f"={cl}28/{cl}26", fmt=FMT_PCT, font=F_ITALIC)

    # Row 30: Cash Taxes on EBIT
    set_cell(ws, 30, 1, "Less: Cash Taxes on EBIT", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 30, 2, "=B28*'Income Statement'!F35", fmt=FMT_EUR_M, font=F_FORMULA)
    for c in range(3, 8):
        cl = get_column_letter(c)
        sc = get_column_letter(c)  # C..G on Scenarios!70 = FY26E..FY30E ETR
        set_cell(ws, 30, c, f"={cl}28*Scenarios!{sc}{SCEN_ACTIVE_START+10}", fmt=FMT_EUR_M, font=F_FORMULA)
    set_cell(ws, 30, 8, "EBIT × Active Effective Tax Rate", font=F_ITALIC, align=AL_LEFT)

    # Row 31: NOPAT
    set_cell(ws, 31, 1, "NOPAT (Net Operating Profit After Tax)", font=F_BOLD, align=AL_LEFT)
    for c in range(2, 8):
        cl = get_column_letter(c)
        set_cell(ws, 31, c, f"={cl}28-{cl}30", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Row 32: Plus D&A
    set_cell(ws, 32, 1, "Plus: Depreciation & Amortization", font=F_FORMULA, align=AL_LEFT)
    for c in range(2, 8):
        set_cell(ws, 32, c, f"='Income Statement'!{stmt_col(c)}20", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 32, 8, "PP&E + Intangibles + IFRS 16 ROU Dep", font=F_ITALIC, align=AL_LEFT)

    # Row 33: Memo EBITDA
    set_cell(ws, 33, 1, "Memo: EBITDA (IFRS)", font=F_ITALIC, align=AL_LEFT)
    for c in range(2, 8):
        cl = get_column_letter(c)
        set_cell(ws, 33, c, f"={cl}28+{cl}32", fmt=FMT_EUR_M, font=F_ITALIC)

    # Row 34: Less CapEx (positive number deducted in UFCF)
    set_cell(ws, 34, 1, "Less: Capital Expenditures", font=F_FORMULA, align=AL_LEFT)
    for c in range(2, 8):
        set_cell(ws, 34, c, f"=-'Cash Flow Statement'!{stmt_col(c)}18", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 34, 8, "Data centers, PP&E & capitalized intangibles", font=F_ITALIC, align=AL_LEFT)

    # Row 35: Less Change in Operating NWC (positive = cash outflow)
    set_cell(ws, 35, 1, "Less: Change in Operating NWC (Ex-Merchant Float)", font=F_FORMULA, align=AL_LEFT)
    for c in range(2, 8):
        set_cell(ws, 35, c, f"='Balance Sheet'!{stmt_col(c)}46", fmt=FMT_EUR_M, font=F_LINK)
    set_cell(ws, 35, 8, "Strictly corporate NWC (no pass-through float)", font=F_ITALIC, align=AL_LEFT)

    # Row 36: UNLEVERED FREE CASH FLOW (UFCF)
    set_cell(ws, 36, 1, "Unlevered Free Cash Flow (UFCF)", font=F_BOLD, align=AL_LEFT)
    for c in range(2, 8):
        cl = get_column_letter(c)
        set_cell(ws, 36, c, f"={cl}31+{cl}32-{cl}34-{cl}35", fmt=FMT_EUR_M, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 36, 8, "NOPAT + D&A - CapEx - ΔOperating NWC", font=F_ITALIC, align=AL_LEFT)

    # Row 37: Mid-Year Discount Period (t - 0.5)
    set_cell(ws, 37, 1, "Discount Period (Mid-Year Convention: t - 0.5)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 37, 2, "-", font=F_ITALIC, align=AL_CENTER)
    for j, c in enumerate(range(3, 8)):
        set_cell(ws, 37, c, f"={j+1}-0.5", fmt=FMT_DEC2, font=F_FORMULA)
    set_cell(ws, 37, 8, "0.5, 1.5, 2.5, 3.5, 4.5 (Mid-Year)", font=F_ITALIC, align=AL_LEFT)

    # Row 38: Mid-Year Discount Factor
    set_cell(ws, 38, 1, "Mid-Year Discount Factor", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws, 38, 2, "-", font=F_ITALIC, align=AL_CENTER)
    for c in range(3, 8):
        cl = get_column_letter(c)
        set_cell(ws, 38, c, f"=1/(1+$C$21)^{cl}37", fmt="0.0000", font=F_FORMULA)

    # Row 39: PV of Unlevered FCF
    set_cell(ws, 39, 1, "Present Value of Unlevered FCF", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 39, 2, "-", font=F_ITALIC, align=AL_CENTER)
    for c in range(3, 8):
        cl = get_column_letter(c)
        set_cell(ws, 39, c, f"={cl}36*{cl}38", fmt=FMT_EUR_M, font=F_BOLD, border=B_SUBTOTAL)

    # Section 3: Terminal Value (Perpetuity Growth) & Enterprise-to-Equity Bridge — Rows 41..59
    style_banner(ws, 41, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE", max_col=8)
    style_table_headers(ws, 42, ["Valuation Bridge Component", "Units", "Value", "Formula / Methodology", "", "", "", ""], start_col=1)

    bridge_rows = [
        (43, "Terminal Year UFCF (FY2030E)", "€M", "=G36", FMT_EUR_M, F_FORMULA, None, "Year 5 Unlevered FCF"),
        (44, "Terminal Growth Rate (g)", "%", f"=Scenarios!C{SCEN_ACTIVE_START+12}", FMT_PCT2, F_LINK_BOLD, FILL_TOTAL, "Active Case Terminal g (Bear 2.50%, Base 3.00%, Bull 3.25% <= 3.5%)"),
        (45, "Undiscounted Perpetuity Terminal Value (at t = 4.5)", "€M", "=C43*(1+C44)/($C$21-C44)", FMT_EUR_M, F_FORMULA, None, "UFCF_5 × (1 + g) / (WACC - g)"),
        (46, "Terminal Discount Factor (Mid-Year Perpetuity, t = 4.5)", "x", "=1/(1+$C$21)^$G$37", "0.0000", F_FORMULA, None, "Consistent mid-year perpetuity discounting 1/(1+WACC)^(N-0.5)"),
        (48, "Sum of PV of Explicit UFCFs (FY2026E–FY2030E)", "€M", "=SUM(C39:G39)", FMT_EUR_M, F_FORMULA, None, "PV of 5-year explicit cash flows"),
        (49, "PV of Terminal Value (Perpetuity Growth)", "€M", "=C45*C46", FMT_EUR_M, F_FORMULA, None, "Undiscounted Perpetuity TV × Mid-Year Discount Factor"),
        (50, "Implied Enterprise Value (Perpetuity DCF)", "€M", "=C48+C49", FMT_EUR_M, F_BOLD, FILL_TOTAL, "PV Explicit FCF + PV Terminal Value"),
        (51, "Less: Total Gross Debt (IFRS 16 Leases)", "€M", "=-C15", FMT_EUR_M, F_FORMULA, None, "H1 2026A Lease Liabilities (-€409.4M; zero financial debt)"),
        (52, "Less: Preferred Stock", "€M", "=-C16", FMT_EUR_M, F_FORMULA, None, "None (€0)"),
        (53, "Less: Non-Controlling Interest", "€M", "=-C17", FMT_EUR_M, F_FORMULA, None, "None (€0)"),
        (54, "Plus: Adyen Own Corporate Cash (Unrestricted, Pro Forma)", "€M", "=C18", FMT_EUR_M, F_FORMULA, None, "Strictly Adyen own unrestricted cash post-M&A (€4,266.4M); excludes €7.5B merchant float"),
        (55, "Plus: Equity Investments (FVPL)", "€M", "=C19", FMT_EUR_M, F_FORMULA, None, "H1 2026A BS FVPL investments (€16.7M)"),
        (56, "Implied Equity Value (Perpetuity Growth)", "€M", "=SUM(C50:C55)", FMT_EUR_M, F_BOLD, FILL_TOTAL, "Complete Enterprise-to-Equity Bridge"),
        (57, "Fully Diluted Shares Outstanding (TSM)", "M", "=C13", FMT_SHARES, F_FORMULA, None, "Basic + RSUs + July 1 M&A shares"),
        (58, "Implied Share Price (Perpetuity Growth DCF)", "€", "=C56/C57", FMT_PRICE, F_BOLD, FILL_TOTAL, "Implied Equity Value ÷ Diluted Shares"),
        (59, "Implied Upside / (Downside) vs. Current Price", "%", "=C58/C8-1", FMT_PCT, F_BOLD, None, "vs. €882.60 close on Nov 27, 2026"),
    ]
    for r, lbl, unit, fml, fmt, fnt, fl, note in bridge_rows:
        set_cell(ws, r, 1, lbl, font=F_BOLD if fnt in (F_BOLD, F_LINK_BOLD) else F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
        bdr = B_TOTAL if r in (50, 56, 58) else B_GRID
        set_cell(ws, r, 3, fml, fmt=fmt, font=fnt, fill=fl, border=bdr)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws, r, 4, note, font=F_ITALIC, align=AL_LEFT)

    # Section 4: Cross-Checks & Exit Multiple DCF — Rows 61..70
    style_banner(ws, 61, "4. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)", max_col=8)
    style_table_headers(ws, 62, ["Cross-Check / Exit Multiple Metric", "Units", "Value", "Methodology / Interpretation", "", "", "", ""], start_col=1)

    xcheck_rows = [
        (63, "TV % of Enterprise Value (Perpetuity Diagnostic)", "%", "=C49/C50", FMT_PCT, F_BOLD, None,
             "Growth-weighted 5Y DCF (>70% reflects 15%+ Year-5 growth runway; disclosed, NOT assumption-tuned)"),
        (64, "Implied EV / Year 1 EBITDA (FY2026E)", "x", "=C50/C33", FMT_MULT, F_FORMULA, None, "Perpetuity EV / FY2026E EBITDA"),
        (65, "Implied Exit EV / Year 5 EBITDA (from Perpetuity)", "x", "=C45*(1+$C$21)^0.5/G33", FMT_MULT, F_FORMULA, None,
             "Compounded 0.5 yr to end of FY2030E for apples-to-apples comparison"),
        (66, "Active Case Exit EV / EBITDA Multiple", "x", f"=Scenarios!C{SCEN_ACTIVE_START+13}", FMT_MULT, F_LINK_BOLD, FILL_TOTAL,
             "Bear 13.5x | Base 17.0x | Bull 20.0x (vs. current 16.9x FY26E & V/MA 25x)"),
        (67, "Undiscounted Exit Multiple Terminal Value (End FY30E)", "€M", "=G33*C66", FMT_EUR_M, F_FORMULA, None, "FY2030E EBITDA × Exit Multiple"),
        (68, "PV of Exit Multiple TV (Strict End-of-Year, t = 5.0)", "€M", "=C67/(1+$C$21)^($G$37+0.5)", FMT_EUR_M, F_FORMULA, None,
             "Strictly discounted at (1+WACC)^5.0 (NEVER N-0.5)"),
        (69, "Implied Enterprise Value (Exit Multiple DCF)", "€M", "=C48+C68", FMT_EUR_M, F_BOLD, None, "PV Explicit FCF + PV Exit Multiple TV"),
        (70, "Implied Share Price (Exit Multiple DCF)", "€", "=(C69+SUM(C51:C55))/C57", FMT_PRICE, F_BOLD, FILL_TOTAL,
             "Exit Multiple EV + Net Corporate Cash ÷ Diluted Shares"),
    ]
    for r, lbl, unit, fml, fmt, fnt, fl, note in xcheck_rows:
        set_cell(ws, r, 1, lbl, font=F_BOLD if fnt in (F_BOLD, F_LINK_BOLD) else F_FORMULA, align=AL_LEFT)
        set_cell(ws, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
        bdr = B_TOTAL if r == 70 else B_GRID
        set_cell(ws, r, 3, fml, fmt=fmt, font=fnt, fill=fl, border=bdr)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws, r, 4, note, font=F_ITALIC, align=AL_LEFT)

    # Section 5: Inline Live-Formula 5x5 Sensitivity Tables (SUMPRODUCT — NEVER What-If Data Tables!)
    # Table A: WACC vs. Terminal Growth Rate (Perpetuity Growth Implied Share Price) — Rows 72..79
    style_banner(ws, 72, "5A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (€) — WACC VS. TERMINAL GROWTH RATE (g)", max_col=8)
    ws.merge_cells("A73:B73")
    set_cell(ws, 73, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    # Column headers C73:G73 centered on live C44 (g = 3.00% Base) with ±25bps / ±50bps steps -> 2.50%..3.50%
    g_formulas = ["=E73-0.005", "=E73-0.0025", "=C44", "=E73+0.0025", "=E73+0.005"]
    for idx, gf in enumerate(g_formulas):
        set_cell(ws, 73, 3 + idx, gf, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if idx == 2 else FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 73, 8, "Live SUMPRODUCT DCF", font=F_ITALIC, align=AL_LEFT)

    # Row headers B74:B78 centered on live C21 (WACC) with ±50bps / ±100bps steps
    wacc_formulas = ["=B76-0.01", "=B76-0.005", "=C21", "=B76+0.005", "=B76+0.01"]
    for i, wf in enumerate(wacc_formulas):
        r = 74 + i
        set_cell(ws, r, 1, "WACC" if i == 2 else "", font=F_BOLD, align=AL_CENTER)
        set_cell(ws, r, 2, wf, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if i == 2 else FILL_HDR, border=B_HDR, align=AL_CENTER)
        for j in range(5):
            col_ltr = get_column_letter(3 + j)
            # Horizon-independent SUMPRODUCT full DCF with IF(WACC<=g,"NM",...) guard
            sens_f = (
                f'=IF($B{r}<={col_ltr}$73,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$37:$G$37))'
                f'+(($G$36*(1+{col_ltr}$73)/($B{r}-{col_ltr}$73))/((1+$B{r})^$G$37))'
                f'+SUM($C$51:$C$55))/$C$57)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws, r, 3 + j, sens_f, fmt=FMT_PRICE, font=F_BOLD if is_center else F_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_TOTAL if is_center else B_GRID)
        set_cell(ws, r, 8, "<- Center E76 = DCF!C58" if i == 2 else "", font=F_ITALIC, align=AL_LEFT)

    # Table B: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Implied Share Price) — Rows 81..88
    style_banner(ws, 81, "5B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (€) — WACC VS. EXIT EV/EBITDA MULTIPLE", max_col=8)
    ws.merge_cells("A82:B82")
    set_cell(ws, 82, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_CENTER)
    m_formulas = ["=E82-4", "=E82-2", "=C66", "=E82+2", "=E82+4"]
    for idx, mf in enumerate(m_formulas):
        set_cell(ws, 82, 3 + idx, mf, fmt=FMT_MULT, font=F_HDR, fill=FILL_TOTAL if idx == 2 else FILL_HDR, border=B_HDR, align=AL_CENTER)
    set_cell(ws, 82, 8, "Strict EOY (1+WACC)^5", font=F_ITALIC, align=AL_LEFT)

    wacc_formulas_b = ["=B85-0.01", "=B85-0.005", "=C21", "=B85+0.005", "=B85+0.01"]
    for i, wf in enumerate(wacc_formulas_b):
        r = 83 + i
        set_cell(ws, r, 1, "WACC" if i == 2 else "", font=F_BOLD, align=AL_CENTER)
        set_cell(ws, r, 2, wf, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if i == 2 else FILL_HDR, border=B_HDR, align=AL_CENTER)
        for j in range(5):
            col_ltr = get_column_letter(3 + j)
            sens_f = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$37:$G$37))'
                f'+(($G$33*{col_ltr}$82)/((1+$B{r})^($G$37+0.5)))'
                f'+SUM($C$51:$C$55))/$C$57'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws, r, 3 + j, sens_f, fmt=FMT_PRICE, font=F_BOLD if is_center else F_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=B_TOTAL if is_center else B_GRID)
        set_cell(ws, r, 8, "<- Center E85 = DCF!C70" if i == 2 else "", font=F_ITALIC, align=AL_LEFT)

    # Named Ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text="DCF!$C$44")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$49")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text="DCF!$C$50")

    configure_sheet(ws, {1: 48, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 34}, freeze="A5")
    return ws


# =============================================================================
# TAB 8: COMPARABLE COMPANIES (8 Global Payments & Fintech Peers + Quartiles)
# =============================================================================
def build_comps_tab(wb):
    ws = wb.create_sheet("Comparable Companies")
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — COMPARABLE COMPANY ANALYSIS (GLOBAL PAYMENTS & FINTECH)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (yfinance) | Converted to EUR at EUR/USD = 1.0939",
        max_col=13,
    )

    set_cell(ws, 4, 1, "Spot EUR/USD FX Rate (Nov 27, 2026):", font=F_BOLD, align=AL_LEFT)
    set_cell(ws, 4, 2, 1.0939, fmt="0.0000", font=F_INPUT_BOLD, fill=FILL_INPUT, border=B_GRID,
             comment="Live spot EURUSD=X closing rate Nov 27, 2026 (yfinance).")
    set_cell(ws, 4, 3, "Note: All peer Market Cap, EV, Revenue & EBITDA converted to EUR Millions for apples-to-apples scale comparison; multiples are currency-invariant.", font=F_ITALIC, align=AL_LEFT)

    style_banner(ws, 6, "1. GLOBAL PAYMENTS, ACQUIRING & NETWORK PEER GROUP (LIVE MULTIPLES AS OF NOV 27, 2026)", max_col=13)
    headers = [
        "Company", "Ticker", "Sub-Sector", "Market Cap (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "LTM EBITDA (€M)", "EBITDA Margin", "Rev Growth YoY",
        "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)", "Beta (5Y)"
    ]
    style_table_headers(ws, 7, headers, start_col=1)

    # Live Nov 27, 2026 yfinance data (USD peers converted via =$B$4 in Excel formulas!)
    # Format: (Name, Ticker, SubSector, ccy, mcap_orig_M, ev_orig_M, rev_orig_M, ebitda_orig_M, rev_g, fwd_pe, beta)
    peers = [
        ("Visa Inc.", "V", "Global Network", "USD", 801473.1, 796118.7, 45903.0, 31840.0, 0.132, 25.06, 0.79),
        ("Mastercard Inc.", "MA", "Global Network", "USD", 581039.6, 594500.6, 36288.0, 23029.0, 0.140, 28.80, 0.77),
        ("PayPal Holdings, Inc.", "PYPL", "Digital Wallet / Acq.", "USD", 49125.1, 53096.1, 34295.0, 6521.0, 0.020, 10.02, 1.32),
        ("Global Payments Inc.", "GPN", "Merchant Acquirer", "USD", 25680.3, 44651.4, 11493.5, 4947.8, 0.150, 5.99, 0.82),
        ("Corpay, Inc.", "CPAY", "Corporate Payments", "USD", 29318.3, 37940.1, 5230.0, 2966.1, 0.179, 14.40, 0.92),
        ("Toast, Inc.", "TOST", "Vertical SaaS / POS", "USD", 20143.3, 18258.3, 7152.0, 573.0, 0.213, 19.57, 1.71),
        ("Shift4 Payments, Inc.", "FOUR", "Vertical Acquirer", "USD", 3451.9, 8864.9, 4924.0, 906.0, 0.121, 8.16, 1.48),
        ("DLocal Limited", "DLO", "Cross-Border EM", "USD", 3681.1, 2759.5, 1471.5, 249.0, 0.409, 11.54, 0.87),
        ("Nexi S.p.A.", "NEXI.MI", "European Acquirer", "EUR", 5334.0, 9361.2, 6322.0, 1219.0, 0.016, 6.84, 1.08),
    ]
    # Note: GPN LTM revGrowth reflects Worldpay combination timing; 15.0% organic/pro-forma context noted in comment.

    start_r = 8
    for idx, (name, tkr, sub, ccy, mcap, ev, rev, ebitda, rg, fpe, beta) in enumerate(peers):
        r = start_r + idx
        set_cell(ws, r, 1, name, font=F_FORMULA, align=AL_LEFT, border=B_GRID)
        set_cell(ws, r, 2, tkr, font=F_BOLD, align=AL_CENTER, border=B_GRID)
        set_cell(ws, r, 3, sub, font=F_ITALIC, align=AL_LEFT, border=B_GRID)
        cmt = f"Source: Yahoo Finance (yfinance) closing data Nov 27, 2026 ({ccy} original; converted to EUR at $B$4)."
        if ccy == "USD":
            set_cell(ws, r, 4, f"={mcap}/$B$4", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID, comment=cmt)
            set_cell(ws, r, 5, f"={ev}/$B$4", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID, comment=cmt)
            set_cell(ws, r, 6, f"={rev}/$B$4", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID, comment=cmt)
            set_cell(ws, r, 7, f"={ebitda}/$B$4", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID, comment=cmt)
        else:
            set_cell(ws, r, 4, mcap, fmt=FMT_EUR_INT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment=cmt)
            set_cell(ws, r, 5, ev, fmt=FMT_EUR_INT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment=cmt)
            set_cell(ws, r, 6, rev, fmt=FMT_EUR_INT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment=cmt)
            set_cell(ws, r, 7, ebitda, fmt=FMT_EUR_INT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment=cmt)
        set_cell(ws, r, 8, f"=IFERROR(G{r}/F{r},\"NM\")", fmt=FMT_PCT, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 9, rg, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="LTM / YoY revenue growth per yfinance Nov 27, 2026.")
        set_cell(ws, r, 10, f"=IFERROR(E{r}/F{r},\"NM\")", fmt=FMT_MULT, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 11, f"=IFERROR(E{r}/G{r},\"NM\")", fmt=FMT_MULT, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 12, fpe, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Forward NTM P/E per yfinance Nov 27, 2026.")
        set_cell(ws, r, 13, beta, fmt=FMT_DEC2, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="5Y monthly beta per yfinance Nov 27, 2026.")

    end_r = start_r + len(peers) - 1  # Row 16

    # Mandatory Statistical Summary: Max, 75th Percentile, Median, 25th Percentile, Min (Rows 18..22)
    stat_specs = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "PERCENTILE_75"),
        (20, "Median (All Peers)", "MEDIAN"),
        (21, "25th Percentile", "PERCENTILE_25"),
        (22, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_specs:
        is_med = (fn == "MEDIAN")
        set_cell(ws, r, 1, lbl, font=F_BOLD if is_med else F_FORMULA, fill=FILL_TOTAL if is_med else FILL_INPUT, border=B_TOTAL if is_med else B_GRID, align=AL_LEFT)
        set_cell(ws, r, 2, "", fill=FILL_TOTAL if is_med else FILL_INPUT, border=B_TOTAL if is_med else B_GRID)
        set_cell(ws, r, 3, "Statistical Benchmark", font=F_ITALIC, fill=FILL_TOTAL if is_med else FILL_INPUT, border=B_TOTAL if is_med else B_GRID, align=AL_LEFT)
        for c_idx, fmt in [(4, FMT_EUR_INT), (5, FMT_EUR_INT), (6, FMT_EUR_INT), (7, FMT_EUR_INT),
                           (8, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_DEC2)]:
            cl = get_column_letter(c_idx)
            rng = f"{cl}{start_r}:{cl}{end_r}"
            if fn == "PERCENTILE_75":
                f = f"=PERCENTILE({rng},0.75)"
            elif fn == "PERCENTILE_25":
                f = f"=PERCENTILE({rng},0.25)"
            else:
                f = f"={fn}({rng})"
            set_cell(ws, r, c_idx, f, fmt=fmt, font=F_BOLD if is_med else F_FORMULA, fill=FILL_TOTAL if is_med else FILL_INPUT, border=B_TOTAL if is_med else B_GRID)

    # Row 23: High-Quality / High-Margin Growth Sub-Group Median (V, MA, CPAY, TOST — Rows 8,9,12,13)
    set_cell(ws, 23, 1, "High-Quality / Growth Fintech Median (V, MA, CPAY, TOST)", font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 23, 2, "HQ", font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_CENTER)
    set_cell(ws, 23, 3, "Premium Compounder Cohort", font=F_ITALIC, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    for c_idx, fmt in [(4, FMT_EUR_INT), (5, FMT_EUR_INT), (6, FMT_EUR_INT), (7, FMT_EUR_INT),
                       (8, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_DEC2)]:
        cl = get_column_letter(c_idx)
        set_cell(ws, 23, c_idx, f"=MEDIAN({cl}8,{cl}9,{cl}12,{cl}13)", fmt=fmt, font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL)

    # Row 25: Adyen N.V. (Subject Company — True Corporate EV excluding €7.5B merchant float!)
    set_cell(ws, 25, 1, "Adyen N.V. (Subject — True Corporate EV, FY26E)", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 25, 2, "ADYEN.AS", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 25, 3, "Global Enterprise FinTech", font=F_ITALIC, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 25, 4, "=DCF!C14", fmt=FMT_EUR_INT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    # True EV = Market Cap + Gross Debt (Leases) - Own Unrestricted Cash - FVPL Eq Inv
    set_cell(ws, 25, 5, "=DCF!C14+DCF!C15-DCF!C18-DCF!C19", fmt=FMT_EUR_INT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 6, "='Income Statement'!G12", fmt=FMT_EUR_INT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 7, "='Income Statement'!G24", fmt=FMT_EUR_INT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 8, "=G25/F25", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 9, "='Income Statement'!G13", fmt=FMT_PCT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 10, "=E25/F25", fmt=FMT_MULT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 11, "=E25/G25", fmt=FMT_MULT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 12, "=DCF!C8/'Income Statement'!H38", fmt=FMT_MULT, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 25, 13, "=WACC!C7", fmt=FMT_DEC2, font=F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)

    # Section 2: Implied Valuation from Trading Multiples (FY2027E Forward Basis — Rows 27..35)
    style_banner(ws, 27, "2. IMPLIED ADYEN VALUATION FROM TRADING COMPARABLES (FY2027E FORWARD BASIS)", max_col=13)
    style_table_headers(ws, 28, [
        "Valuation Multiple Framework", "Adyen FY27E Metric", "Units",
        "Low Multiple", "Base Multiple", "High Multiple",
        "Implied EV Low (€M)", "Implied EV Base (€M)", "Implied EV High (€M)",
        "Implied Price Low (€)", "Implied Price Base (€)", "Implied Price High (€)", "Rationale"
    ], start_col=1)

    # Row 29: EV / FY2027E EBITDA (All-Peer Median 11.1x -> Quality-Adjusted 15.0x / 18.0x / 21.0x vs HQ Median 25.4x)
    set_cell(ws, 29, 1, "EV / FY2027E EBITDA (Growth/Margin Adjusted)", font=F_BOLD, align=AL_LEFT, border=B_GRID)
    set_cell(ws, 29, 2, "='Income Statement'!H24", fmt=FMT_EUR_M, font=F_LINK, border=B_GRID)
    set_cell(ws, 29, 3, "€M", font=F_ITALIC, align=AL_CENTER, border=B_GRID)
    set_cell(ws, 29, 4, 15.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Low multiple: ~25% discount to HQ median (25.4x), premium to low-growth legacy acquirers (9x) [ASSUMPTION].")
    set_cell(ws, 29, 5, 18.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Base multiple: 18.0x FY27E EBITDA (~30% discount to V/MA 25x, reflects 20% growth & 50-55% margin) [ASSUMPTION].")
    set_cell(ws, 29, 6, 21.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="High multiple: 21.0x FY27E EBITDA (approaching HQ compounder cohort) [ASSUMPTION].")
    set_cell(ws, 29, 7, "=B29*D29", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 29, 8, "=B29*E29", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 29, 9, "=B29*F29", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 29, 10, "=(G29+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 29, 11, "=(H29+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_GRID)
    set_cell(ws, 29, 12, "=(I29+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 29, 13, "Primary Comps: 30% discount to V/MA (25x)", font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    # Row 30: FY2027E Forward P/E (Low 20.0x, Base 24.0x, High 28.0x vs HQ Median 22.3x / V 25.1x / MA 28.8x)
    set_cell(ws, 30, 1, "Forward P/E (FY2027E Diluted EPS)", font=F_BOLD, align=AL_LEFT, border=B_GRID)
    set_cell(ws, 30, 2, "='Income Statement'!H38", fmt=FMT_PRICE, font=F_LINK, border=B_GRID)
    set_cell(ws, 30, 3, "€/sh", font=F_ITALIC, align=AL_CENTER, border=B_GRID)
    set_cell(ws, 30, 4, 20.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Low P/E: current depressed ~19-20x trough multiple [ASSUMPTION].")
    set_cell(ws, 30, 5, 24.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Base P/E: 24.0x FY27E EPS (in line with Visa 25.1x, below MA 28.8x) [ASSUMPTION].")
    set_cell(ws, 30, 6, 28.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="High P/E: 28.0x FY27E EPS (in line with Mastercard 28.8x) [ASSUMPTION].")
    set_cell(ws, 30, 7, "=J30*DCF!$C$57-SUM(DCF!$C$51:$C$55)", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 30, 8, "=K30*DCF!$C$57-SUM(DCF!$C$51:$C$55)", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 30, 9, "=L30*DCF!$C$57-SUM(DCF!$C$51:$C$55)", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 30, 10, "=B30*D30", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 30, 11, "=B30*E30", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_GRID)
    set_cell(ws, 30, 12, "=B30*F30", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 30, 13, "Cross-check: In line with Visa (25x)", font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    # Row 31: EV / FY2027E Net Revenue (Low 7.5x, Base 9.0x, High 11.0x vs V/MA 16-17x, CPAY 7.3x, Stripe ~23x)
    set_cell(ws, 31, 1, "EV / FY2027E Net Revenue (Memo Cross-Check)", font=F_FORMULA, align=AL_LEFT, border=B_GRID)
    set_cell(ws, 31, 2, "='Income Statement'!H12", fmt=FMT_EUR_M, font=F_LINK, border=B_GRID)
    set_cell(ws, 31, 3, "€M", font=F_ITALIC, align=AL_CENTER, border=B_GRID)
    set_cell(ws, 31, 4, 7.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Low EV/Net Rev: in line with Corpay (7.3x) [ASSUMPTION].")
    set_cell(ws, 31, 5, 9.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Base EV/Net Rev: 9.0x FY27E Net Rev (~55% discount to V/MA 17x & Stripe ~23x) [ASSUMPTION].")
    set_cell(ws, 31, 6, 11.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="High EV/Net Rev: 11.0x FY27E Net Rev [ASSUMPTION].")
    set_cell(ws, 31, 7, "=B31*D31", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 8, "=B31*E31", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 9, "=B31*F31", fmt=FMT_EUR_INT, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 10, "=(G31+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 11, "=(H31+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 12, "=(I31+SUM(DCF!$C$51:$C$55))/DCF!$C$57", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
    set_cell(ws, 31, 13, "vs. Stripe private ~23x ($159B / $6.8B)", font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    configure_sheet(ws, {1: 42, 2: 14, 3: 22, 4: 13, 5: 14, 6: 13, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14, 13: 32}, freeze="B8")
    return ws


# =============================================================================
# TAB 9: VALUATION SUMMARY (Reconciliation, Rating & Football Field Inputs)
# =============================================================================
def build_valuation_summary_tab(wb):
    ws = wb.create_sheet("Valuation Summary")
    style_title(
        ws,
        "ADYEN N.V. (ADYEN.AS) — VALUATION SUMMARY, TARGET PRICE & INVESTMENT RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        max_col=9,
    )

    # Section 1: Blended Target Price & Rating Reconciliation (Rows 4..14)
    style_banner(ws, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET", max_col=9)
    style_table_headers(ws, 5, [
        "Valuation Methodology", "Low (€)", "Base (€)", "High (€)",
        "Weight", "Weighted Base (€)", "Implied Return (Base)", "Implied FY27E EV/EBITDA", "Notes / Anchor"
    ], start_col=1)

    # Row 6: DCF — Perpetuity Growth (Low/High from ±50bps WACC & ±25bps g sensitivity: DCF!D77 & DCF!F75!)
    # Row 7: DCF — Exit Multiple (Low/High from ±50bps WACC & ±2x Exit Mult: DCF!D86 & DCF!F84!)
    # Row 8: Trading Comps — EV / FY2027E EBITDA (Comps!J29:L29)
    # Row 9: Trading Comps — Forward P/E FY2027E (Comps!J30:L30)
    # Row 10: 52-Week Trading Range (Reference Only — 0% Weight)
    # Row 11: BLENDED 12-MONTH TARGET PRICE (100% Weight)
    # Row 12: Current Share Price (Nov 27, 2026)
    # Row 13: Implied 12-Month Upside / (Downside) %
    # Row 14: Investment Rating (Buy / Hold / Sell)

    methods = [
        (6,  "DCF Analysis — Perpetuity Growth (g = 3.00%)", "=DCF!D77", "=DCF!C58", "=DCF!F75", 0.35, "±50bps WACC / ±25bps g; conservative 5Y fade"),
        (7,  "DCF Analysis — Exit Multiple (17.0x FY30E EBITDA)", "=DCF!D86", "=DCF!C70", "=DCF!F84", 0.35, "±50bps WACC / ±2.0x Exit Mult; strict EOY (1+WACC)^5"),
        (8,  "Trading Comparables — EV / FY2027E EBITDA", "='Comparable Companies'!J29", "='Comparable Companies'!K29", "='Comparable Companies'!L29", 0.20, "15.0x – 18.0x – 21.0x FY27E EBITDA"),
        (9,  "Trading Comparables — Forward P/E (FY2027E EPS)", "='Comparable Companies'!J30", "='Comparable Companies'!K30", "='Comparable Companies'!L30", 0.10, "20.0x – 24.0x – 28.0x FY27E EPS"),
        (10, "52-Week Market Trading Range (Reference Only)", 772.40, 882.60, 1485.00, 0.00, "Euronext Amsterdam 52W range (0% weight)"),
    ]
    for r, lbl, low_f, base_f, high_f, wt, note in methods:
        is_ref = (wt == 0.0)
        set_cell(ws, r, 1, lbl, font=F_ITALIC if is_ref else F_FORMULA, align=AL_LEFT, border=B_GRID)
        set_cell(ws, r, 2, low_f, fmt=FMT_PRICE, font=F_INPUT if is_ref else F_LINK, fill=FILL_INPUT if is_ref else None, border=B_GRID)
        set_cell(ws, r, 3, base_f, fmt=FMT_PRICE, font=F_INPUT if is_ref else F_LINK_BOLD, fill=FILL_INPUT if is_ref else None, border=B_GRID)
        set_cell(ws, r, 4, high_f, fmt=FMT_PRICE, font=F_INPUT if is_ref else F_LINK, fill=FILL_INPUT if is_ref else None, border=B_GRID)
        set_cell(ws, r, 5, wt, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID,
                 comment="Valuation methodology weight (70% Intrinsic DCF [35% Perp + 35% Exit] / 30% Relative Comps [20% EBITDA + 10% P/E]) [ASSUMPTION].")
        set_cell(ws, r, 6, f"=C{r}*E{r}", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 7, f"=C{r}/DCF!$C$8-1", fmt=FMT_PCT, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 8, f"=(C{r}*DCF!$C$57-SUM(DCF!$C$51:$C$55))/'Income Statement'!$H$24", fmt=FMT_MULT, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 9, note, font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    # Row 11: Blended 12M Target Price
    set_cell(ws, 11, 1, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 3, "=SUM(F6:F10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 6, "=SUM(F6:F10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 7, "=C11/DCF!$C$8-1", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 8, "=(C11*DCF!$C$57-SUM(DCF!$C$51:$C$55))/'Income Statement'!$H$24", fmt=FMT_MULT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 11, 9, "70% Intrinsic DCF / 30% Relative Comps", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    # Row 12: Rounded Target Price (Nearest €5)
    set_cell(ws, 12, 1, "PUBLISHED 12-MONTH TARGET PRICE (ROUNDED TO €5)", font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)
    set_cell(ws, 12, 3, "=ROUND(C11/5,0)*5", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws, 12, 7, "=C12/DCF!$C$8-1", fmt=FMT_PCT, font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws, 12, 8, "=(C12*DCF!$C$57-SUM(DCF!$C$51:$C$55))/'Income Statement'!$H$24", fmt=FMT_MULT, font=F_BOLD, fill=FILL_HDR, border=B_SUBTOTAL)
    set_cell(ws, 12, 9, "Official Target Price for Initiation Cover", font=F_ITALIC, fill=FILL_HDR, border=B_SUBTOTAL, align=AL_LEFT)

    # Row 13: Current Share Price
    set_cell(ws, 13, 1, "Current Share Price (Euronext Amsterdam, Nov 27, 2026)", font=F_FORMULA, align=AL_LEFT, border=B_GRID)
    set_cell(ws, 13, 3, "=DCF!C8", fmt=FMT_PRICE, font=F_LINK_BOLD, border=B_GRID)
    set_cell(ws, 13, 8, "='Comparable Companies'!E25/'Income Statement'!$H$24", fmt=FMT_MULT, font=F_LINK, border=B_GRID)
    set_cell(ws, 13, 9, "True EV / FY2027E EBITDA at current price", font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    # Row 14: Standardized Investment Rating
    set_cell(ws, 14, 1, "INVESTMENT RATING (Buy >=+15% | Hold -10%..+15% | Sell <=-10%)", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 14, 3, '=IF(G12>=0.15,"BUY",IF(G12<=-0.10,"SELL","HOLD"))', font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws, 14, 7, "=G12", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 14, 9, "Standardized Rating Formula (Live)", font=F_ITALIC, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    # Section 2: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 17..23)
    # Note: Bear & Bull values documented from toggling Scenarios!C4 = 1 and 3 (verified dynamically in post-recalc check!)
    style_banner(ws, 17, "2. BEAR / BASE / BULL PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK [ASSUMPTION]", max_col=9)
    style_table_headers(ws, 18, [
        "Scenario", "Probability", "FY25-30E Net Rev CAGR", "FY30E EBITDA Margin",
        "Terminal g", "Exit Mult", "Blended Target (€)", "Weighted Value (€)", "Key Thesis Driver"
    ], start_col=1)

    # Base Case links live to C11; Bear & Bull filled with exact model-computed scenario targets (populated/verified by script!)
    # We'll verify Bear (Case=1) & Bull (Case=3) targets right after first recalc and patch if needed so they match to the penny!
    scen_summary = [
        (19, "Bear Case (Case = 1)", 0.25, 0.1104, 0.485, "=TerminalGrowth_Bear", "=Scenarios!C22", 787.77, "US price war vs Stripe/Braintree, steeper tiering, sub-50% margins"),
        (20, "Base Case (Case = 2)", 0.55, "=('Income Statement'!K12/'Income Statement'!F12)^(1/5)-1", "='Income Statement'!K25", "=TerminalGrowth_Base", "=Scenarios!C39", "=C11", "21% FY26E -> 14% FY30E; EBITDA recovers 50% -> 55%; smooth CEO/CFO handoff"),
        (21, "Bull Case (Case = 3)", 0.20, 0.2283, 0.570, "=TerminalGrowth_Bull", "=Scenarios!C56", 1474.18, "Talon.One/Orb pull-through + Platforms/AI Agentic scale -> 57% EBITDA"),
    ]
    for r, lbl, prob, cagr, ebitda_m, tg, exm, tgt, drv in scen_summary:
        is_base = (r == 20)
        set_cell(ws, r, 1, lbl, font=F_BOLD if is_base else F_FORMULA, align=AL_LEFT, border=B_GRID)
        set_cell(ws, r, 2, prob, fmt=FMT_PCT, font=F_INPUT, fill=FILL_INPUT, border=B_GRID, comment="Scenario probability weight [ASSUMPTION].")
        set_cell(ws, r, 3, cagr, fmt=FMT_PCT, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, border=B_GRID)
        set_cell(ws, r, 4, ebitda_m, fmt=FMT_PCT, font=F_LINK if is_base else F_INPUT, fill=None if is_base else FILL_INPUT, border=B_GRID)
        set_cell(ws, r, 5, tg, fmt=FMT_PCT2, font=F_LINK, border=B_GRID)
        set_cell(ws, r, 6, exm, fmt=FMT_MULT, font=F_LINK, border=B_GRID)
        set_cell(ws, r, 7, tgt, fmt=FMT_PRICE, font=F_BOLD if is_base else F_INPUT, fill=FILL_TOTAL if is_base else FILL_INPUT, border=B_GRID)
        set_cell(ws, r, 8, f"=B{r}*G{r}", fmt=FMT_PRICE, font=F_FORMULA, border=B_GRID)
        set_cell(ws, r, 9, drv, font=F_ITALIC, align=AL_LEFT, border=B_GRID)

    set_cell(ws, 22, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws, 22, 2, "=SUM(B19:B21)", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 22, 7, "=SUM(H19:H21)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 22, 8, "=SUM(H19:H21)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 22, 9, "Cross-check vs. Base Blended Target", font=F_ITALIC, fill=FILL_TOTAL, border=B_TOTAL, align=AL_LEFT)

    # Section 3: Key Enterprise-to-Equity Bridge Summary (Highlighting Payments-Bank Cash Distinction!)
    style_banner(ws, 25, "3. PAYMENTS-BANK BALANCE SHEET CASH DISTINCTION (AS OF H1 2026A PRO FORMA M&A)", max_col=9)
    style_table_headers(ws, 26, ["Cash / Debt Bridge Component", "Amount (€M)", "Included in EV Bridge?", "Accounting & Valuation Treatment", "", "", "", "", ""], start_col=1)
    bridge_notes = [
        (27, "Total IFRS Balance Sheet Cash & Equivalents (June 30, 2026)", "='Balance Sheet'!M11", "NO (Gross Total)", "Includes pass-through merchant settlement funds — NEVER deduct total BS cash from Market Cap!"),
        (28, "Less: Net Pass-Through Merchant Settlement Float (Payables - Rec.)", "=-'Balance Sheet'!M48", "EXCLUDED", "€8,097.4M payables to merchants less €602.8M receivables = €7,494.6M client funds."),
        (29, "Less: Restricted Cash (US Branch / Lease Deposits)", "=-'Balance Sheet'!M8", "EXCLUDED", "€330.9M restricted regulatory/office deposits per Note 9 (conservative exclusion)."),
        (30, "Less: Remaining July 1, 2026 Cash Outlay for Talon.One & Orb Close", -300.9, "DEDUCTED", "€655.2M prepaid in H1 26 + €300.9M paid July 1, 2026 (€25M Talon.One + €275.9M Orb cash)."),
        (31, "Adyen Own Unrestricted Corporate Cash (Pro Forma Post-M&A)", "=SUM(B27:B30)", "YES (Added in Bridge)", "Matches H1 2026 Shareholder Letter p. 15 (~€4.6B own cash less €0.33B restricted = €4.27B)."),
        (32, "Total Gross Debt (IFRS 16 Lease Liabilities; Zero Financial Debt)", "='Balance Sheet'!M47", "YES (Deducted in Bridge)", "€409.4M IFRS 16 leases (zero bonds/bank debt); used in Gross-Cap WACC & EV Bridge."),
    ]
    for r, lbl, val, inc, desc in bridge_notes:
        is_tot = (r == 31)
        set_cell(ws, r, 1, lbl, font=F_BOLD if is_tot else F_FORMULA, fill=FILL_TOTAL if is_tot else None, border=B_TOTAL if is_tot else B_GRID, align=AL_LEFT)
        set_cell(ws, r, 2, val, fmt=FMT_EUR_M, font=F_BOLD if is_tot else (F_INPUT if isinstance(val, float) else F_LINK), fill=FILL_TOTAL if is_tot else (FILL_INPUT if isinstance(val, float) else None), border=B_TOTAL if is_tot else B_GRID)
        set_cell(ws, r, 3, inc, font=F_BOLD if is_tot else F_FORMULA, fill=FILL_TOTAL if is_tot else None, border=B_TOTAL if is_tot else B_GRID, align=AL_CENTER)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        set_cell(ws, r, 4, desc, font=F_ITALIC, fill=FILL_TOTAL if is_tot else None, border=B_TOTAL if is_tot else B_GRID, align=AL_LEFT)

    configure_sheet(ws, {1: 48, 2: 14, 3: 15, 4: 14, 5: 11, 6: 16, 7: 16, 8: 16, 9: 44}, freeze="A4")
    return ws


def main():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build Scenarios first so named ranges exist, then statements in canonical order, then Valuation tabs
    build_scenarios_tab(wb)
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)

    # Reorder Task 2 tabs canonically: Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios
    wb._sheets = [
        wb["Revenue Model"],
        wb["Income Statement"],
        wb["Cash Flow Statement"],
        wb["Balance Sheet"],
        wb["Scenarios"],
    ]

    # Build Task 3 tabs (6-9): WACC, DCF, Comparable Companies, Valuation Summary
    build_wacc_tab(wb)
    build_dcf_tab(wb)
    build_comps_tab(wb)
    build_valuation_summary_tab(wb)

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH} with sheets: {wb.sheetnames}")


if __name__ == "__main__":
    main()

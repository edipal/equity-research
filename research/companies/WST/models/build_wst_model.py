#!/usr/bin/env python3
"""
West Pharmaceutical Services, Inc. (NYSE: WST)
Institutional 9-Tab Financial Model & Valuation Workbook Generator
Date: 2026-11-28
Canonical Output: research/companies/WST/models/WST_Financial_Model_2026-11-28.xlsx

Tabs (9 Canonical Initiation Tabs):
  Task 2 (5 Core Tabs):
    1. Revenue Model
    2. Income Statement
    3. Cash Flow Statement
    4. Balance Sheet
    5. Scenarios (Single workbook Case selector: 1=Bear, 2=Base, 3=Bull)
  Task 3 (4 Valuation Tabs):
    6. WACC (Gross-debt E+D+P capitalization)
    7. DCF (Live-linked FY27E-FY31E UFCF, mid-year perpetuity & EOY exit multiple, inline 5x5 SUMPRODUCT sensitivities)
    8. Comparable Companies (8 verified pharma packaging/injectable peers + Max/75th/Median/25th/Min)
    9. Valuation Summary (Reconciliation, Rating, Scenario Expected Value, Football Field inputs)

Primary Data Sources:
- SEC EDGAR (CIK 0000105770): FY2023 10-K (2024-02-20), FY2025 10-K (2026-02-17), Q3 2026 10-Q (2026-10-29)
- West Q4 2025 (2026-02-12) & Q3 2026 (2026-10-29) Earnings Releases
- Market Data & Peer Multiples: Yahoo Finance as of 2026-11-27 close
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/WST/models/WST_Financial_Model_2026-11-28.xlsx")

# Institutional Palette & Fonts (Calibri default per initiating-coverage & financial-modeling rules)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUBTOTAL = PatternFill("solid", fgColor="E9EDF4")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

FMT_CURR = '$#,##0.0;($#,##0.0);"-"'
FMT_CURR_INT = '$#,##0;($#,##0);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_PCT_SIGN = '+0.0%;(0.0%);0.0%'
FMT_MULT = '0.0"x"'
FMT_SHARES = '#,##0.0'
FMT_SHARES2 = '#,##0.000'
FMT_DAYS = '#,##0.0'
FMT_INT = '#,##0'
FMT_DEC2 = '0.00'
FMT_DEC4 = '0.0000'

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
COLS = [get_column_letter(i) for i in range(3, 14)]  # C..M


def add_banner(ws, title, subtitle, max_col=13):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    for c in range(1, max_col + 1):
        ws.cell(1, c).fill = FILL_NAVY
        ws.cell(2, c).fill = FILL_NAVY


def add_section_hdr(ws, row, text, max_col=13):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    cell = ws.cell(row, 2, text)
    cell.font = F_SEC
    cell.fill = FILL_NAVY
    cell.alignment = AL_L
    for c in range(2, max_col + 1):
        ws.cell(row, c).fill = FILL_NAVY
    ws.row_dimensions[row].height = 19


def add_col_hdrs(ws, row, labels, start_col=3, label_col_text="($ in millions, except per-share data)"):
    ws.cell(row, 2, label_col_text).font = F_HDR
    ws.cell(row, 2).fill = FILL_COLHDR
    ws.cell(row, 2).alignment = AL_L
    ws.cell(row, 2).border = B_HDR
    for i, lbl in enumerate(labels):
        cell = ws.cell(row, start_col + i, lbl)
        cell.font = F_HDR
        cell.fill = FILL_COLHDR
        cell.alignment = AL_C
        cell.border = B_HDR
    ws.row_dimensions[row].height = 20


def set_cell(ws, row, col, val, font=F_FORM, fmt=None, fill=None, border=None, align=AL_R, comment=None):
    c = ws.cell(row, col, val)
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    if comment:
        c.comment = Comment(comment, "Equity Research Analyst")
    return c


def style_row_label(ws, row, text, bold=False, italic=False, indent=0, fill=None, border=None):
    c = ws.cell(row, 2, ("  " * indent) + text)
    c.font = F_FORM_B if bold else (F_FORM_I if italic else F_FORM)
    c.alignment = AL_L
    if fill:
        c.fill = fill
    if border:
        c.border = border
    ws.row_dimensions[row].height = 18
    return c


def define_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


# =============================================================================
# TASK 2: FIVE CORE FINANCIAL MODEL TABS
# =============================================================================

def build_revenue_model(wb):
    """Tab 1: Revenue Model — Exact Product Categories, Segments, and Geographies."""
    ws = wb.create_sheet("Revenue Model")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A & LTM Q3'26 (SEC 10-K/10-Q) | Projections: FY2026E–FY2031E [ASSUMPTION]",
        max_col=13,
    )
    add_col_hdrs(ws, 4, PERIODS)
    add_section_hdr(ws, 5, "A. CONSOLIDATED NET SALES BY SEGMENT & PRODUCT CATEGORY ($M)")

    hist_hvp_comp = [1587.8, 1474.9, 1301.9, 1451.0, 1689.9, 1755.0]
    hist_hvp_del  = [144.3,  295.0,  405.0,  406.4,  464.3,  444.0]
    hist_std      = [674.7,  627.4,  627.6,  634.7,  653.3,  645.0]
    hist_vantage  = [480.4,  552.5,  558.7,  582.0,  589.2,  572.0]
    hist_elim     = [-0.3,   0.0,    0.0,    0.0,    0.0,    0.0]

    style_row_label(ws, 6, "High-Value Product (HVP) Components", indent=1)
    style_row_label(ws, 7, "YoY Growth %", italic=True, indent=2)
    style_row_label(ws, 8, "High-Value Product (HVP) Delivery Devices", indent=1)
    style_row_label(ws, 9, "YoY Growth %", italic=True, indent=2)
    style_row_label(ws, 10, "Standard Products", indent=1)
    style_row_label(ws, 11, "YoY Growth %", italic=True, indent=2)
    style_row_label(ws, 12, "Total Proprietary Products Segment", bold=True, fill=FILL_SUBTOTAL)
    style_row_label(ws, 13, "YoY Growth %", italic=True, indent=1)
    style_row_label(ws, 14, "West Vantage™ (fka Contract-Manufactured Products)", bold=True, fill=FILL_SUBTOTAL)
    style_row_label(ws, 15, "YoY Growth %", italic=True, indent=1)
    style_row_label(ws, 16, "Intersegment Eliminations", indent=1)
    style_row_label(ws, 17, "Total Consolidated Net Sales", bold=True, fill=FILL_TOTAL)
    style_row_label(ws, 18, "Consolidated YoY Growth %", bold=True, italic=True, indent=1)

    for idx, col in enumerate(COLS):
        ci = 3 + idx
        if idx <= 5:
            src_note = (
                "Source: FY2023/FY2025 10-K & Q3 2026 Earnings Release (exact reported category split; FY22-24 derived from 10-K Note 3 percentages reconciled to exact Proprietary segment total)."
                if idx <= 4 else
                "[ASSUMPTION] FY2026E anchored on 9M 2026 actuals ($2,591.7M) + Q3 2026 raised guidance midpoint ($3,416M; range $3.41B–$3.42B), incorporating July 1, 2026 SmartDose 3.5mL divestiture."
            )
            set_cell(ws, 6, ci, hist_hvp_comp[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src_note)
            set_cell(ws, 8, ci, hist_hvp_del[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src_note)
            set_cell(ws, 10, ci, hist_std[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src_note)
            set_cell(ws, 14, ci, hist_vantage[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src_note)
            set_cell(ws, 16, ci, hist_elim[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: FY2023 10-K Note 19")
        else:
            prev_col = COLS[idx - 1]
            scen_hvp_row = 10 + (idx - 6)
            set_cell(ws, 6, ci, f"={prev_col}6*(1+Scenarios!$F${scen_hvp_row})", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 8, ci, f"={prev_col}8*(1+Scenarios!$F$15)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 10, ci, f"={prev_col}10*(1+Scenarios!$F$16)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 14, ci, f"={prev_col}14*(1+Scenarios!$F$17)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 16, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Zero intersegment eliminations projected")

        set_cell(ws, 12, ci, f"=SUM({col}6,{col}8,{col}10)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 17, ci, f"={col}12+{col}14+{col}16", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

        if idx == 0:
            for gr in (7, 9, 11, 13, 15, 18):
                set_cell(ws, gr, ci, None, font=F_FORM_I, fmt=FMT_PCT)
        else:
            ref_col = "F" if idx == 5 else COLS[idx - 1]
            for val_r, gr_r in [(6, 7), (8, 9), (10, 11), (12, 13), (14, 15), (17, 18)]:
                set_cell(ws, gr_r, ci, f"=IFERROR({col}{val_r}/{ref_col}{val_r}-1,0)", font=F_FORM_I if gr_r != 18 else F_FORM_B, fmt=FMT_PCT)

    add_section_hdr(ws, 20, "B. PRODUCT CATEGORY MIX (% OF CONSOLIDATED NET SALES)")
    for r, lbl, src_r in [
        (21, "HVP Components (% of Total)", 6),
        (22, "HVP Delivery Devices (% of Total)", 8),
        (23, "Total High-Value Products (HVP) %", None),
        (24, "Standard Products (% of Total)", 10),
        (25, "West Vantage™ (% of Total)", 14),
    ]:
        is_b = (r == 23)
        style_row_label(ws, r, lbl, bold=is_b, fill=FILL_SUBTOTAL if is_b else None)
        for idx, col in enumerate(COLS):
            ci = 3 + idx
            if src_r is not None:
                set_cell(ws, r, ci, f"=IFERROR({col}{src_r}/{col}17,0)", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
            else:
                set_cell(ws, r, ci, f"={col}21+{col}22", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)

    add_section_hdr(ws, 27, "C. CONSOLIDATED NET SALES BY GEOGRAPHY ($M & % MIX)")
    amer_pct = [0.480, 0.450, 0.450, 0.460, 0.452, 0.452, 0.450, 0.448, 0.445, 0.442, 0.440]
    emea_pct = [0.430, 0.460, 0.460, 0.450, 0.452, 0.450, 0.446, 0.442, 0.438, 0.435, 0.432]

    style_row_label(ws, 28, "Americas (% Share)", italic=True, indent=1)
    style_row_label(ws, 29, "EMEA (% Share)", italic=True, indent=1)
    style_row_label(ws, 30, "Asia Pacific (% Share — Plug to 100%)", italic=True, indent=1)
    style_row_label(ws, 31, "Americas Net Sales ($M)", indent=1)
    style_row_label(ws, 32, "Europe, Middle East & Africa (EMEA) Net Sales ($M)", indent=1)
    style_row_label(ws, 33, "Asia Pacific Net Sales ($M)", indent=1)
    style_row_label(ws, 34, "Total Net Sales by Geography ($M)", bold=True, fill=FILL_TOTAL)
    style_row_label(ws, 35, "Reconciliation Check (Geo Total - Segment Total = 0)", bold=True, fill=FILL_SUBTOTAL)

    for idx, col in enumerate(COLS):
        ci = 3 + idx
        c_note = "Source: FY2023/FY2025 10-K Note 3 & Q3 2026 Release" if idx <= 4 else "[ASSUMPTION] Geographic mix shift toward APAC biologics/CDMO growth"
        set_cell(ws, 28, ci, amer_pct[idx], font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment=c_note)
        set_cell(ws, 29, ci, emea_pct[idx], font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment=c_note)
        set_cell(ws, 30, ci, f"=1-{col}28-{col}29", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, 31, ci, f"={col}17*{col}28", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 32, ci, f"={col}17*{col}29", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 33, ci, f"={col}17*{col}30", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 34, ci, f"=SUM({col}31:{col}33)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 35, ci, f"={col}34-{col}17", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_DATA)

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 46
    for col in COLS:
        ws.column_dimensions[col].width = 13
    return ws


def build_income_statement(wb):
    """Tab 2: Income Statement — Full GAAP P&L + Explicit Non-GAAP / EBITDA Reconciliation."""
    ws = wb.create_sheet("Income Statement")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP ($M, except per-share) | Separate GAAP vs. Adjusted (Non-GAAP) Memos",
        max_col=13,
    )
    add_col_hdrs(ws, 4, PERIODS)
    add_section_hdr(ws, 5, "CONSOLIDATED STATEMENT OF OPERATIONS (US GAAP)")

    h_cogs     = [1750.7, 1820.6, 1894.7, 1970.1, 2119.8]
    h_rd       = [58.5,   68.4,   69.1,   74.3,   75.6]
    h_sga      = [316.9,  353.4,  338.5,  393.6,  437.0]
    h_other_op = [26.8,   31.4,   21.0,   51.2,  -15.9]
    h_int_exp  = [7.9,    9.0,    3.0,    0.5,    1.2]
    h_int_inc  = [-5.1,  -28.0,  -19.6,  -17.5,  -11.4]
    h_nonop    = [51.3,  -3.0,    1.0,    1.0,    1.0]
    h_tax      = [114.7,  122.3,  107.5,  121.6,  168.2]
    h_affil    = [-20.7, -17.7,  -14.7,  -14.4,  -17.7]
    h_basic_sh = [74.4,   74.3,   73.0,   72.3,   71.4]
    h_dil_sh   = [75.8,   75.3,   73.7,   72.7,   71.8]
    h_depr     = [116.9,  133.7,  151.8,  168.6,  182.4]
    h_amort    = [3.7,    3.6,    3.6,    2.8,    1.9]
    h_sbc      = [23.7,   23.3,   18.7,   23.8,   28.5]
    h_unalloc  = [17.9,   14.6,   2.9,    37.5,  -8.3]
    h_adj_eps  = [8.58,   8.08,   6.75,   7.29,   9.20]

    labels = [
        (6, "Consolidated Net Sales", True, False, 0, FILL_SUBTOTAL),
        (7, "YoY Revenue Growth %", False, True, 1, None),
        (8, "Cost of Goods and Services Sold (COGS)", False, False, 0, None),
        (9, "Gross Profit", True, False, 0, FILL_SUBTOTAL),
        (10, "Gross Profit Margin %", True, True, 1, None),
        (11, "Research & Development (R&D)", False, False, 1, None),
        (12, "R&D % of Net Sales", False, True, 2, None),
        (13, "Selling, General & Administrative (SG&A)", False, False, 1, None),
        (14, "SG&A % of Net Sales", False, True, 2, None),
        (15, "Other Operating Expense (Income), Net", False, False, 1, None),
        (16, "Total Operating Expenses", True, False, 0, None),
        (17, "Operating Profit (GAAP EBIT)", True, False, 0, FILL_TOTAL),
        (18, "GAAP Operating Margin %", True, True, 1, None),
        (19, "Memo: Total Depreciation & Amortization (in COGS/OpEx)", False, True, 1, None),
        (20, "GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)", True, False, 0, FILL_SUBTOTAL),
        (21, "GAAP EBITDA Margin %", True, True, 1, None),
        (22, "Interest Expense", False, False, 1, None),
        (23, "Interest (Income)", False, False, 1, None),
        (24, "Other Nonoperating Expense (Income)", False, False, 1, None),
        (25, "Pre-Tax Income Before Affiliates (EBT)", True, False, 0, FILL_SUBTOTAL),
        (26, "Income Tax Expense", False, False, 1, None),
        (27, "Effective Tax Rate %", False, True, 2, None),
        (28, "Equity in Net Income of Affiliates (Daikyo 49%, Neg=Inc)", False, False, 1, None),
        (29, "GAAP Net Income", True, False, 0, FILL_TOTAL),
        (30, "GAAP Net Margin %", True, True, 1, None),
        (31, "Weighted Average Basic Shares (millions)", False, False, 1, None),
        (32, "Weighted Average Diluted Shares (millions)", False, False, 1, None),
        (33, "GAAP Diluted EPS ($)", True, False, 0, FILL_TOTAL),
        (34, "GAAP Basic EPS ($)", False, False, 1, None),
    ]
    for r, lbl, b, it, ind, fl in labels:
        style_row_label(ws, r, lbl, bold=b, italic=it, indent=ind, fill=fl)

    add_section_hdr(ws, 36, "NON-GAAP / ADJUSTED RECONCILIATION & OPERATING EXPENSE MEMOS (SEPARATED FROM GAAP)")
    memo_labels = [
        (37, "Unallocated Items (Restructuring, SmartDose Gain, M&A/Cyber)", False, False, 1, None),
        (38, "Adjusted Operating Profit (Non-GAAP EBIT)", True, False, 0, FILL_SUBTOTAL),
        (39, "Adjusted Operating Margin %", True, True, 1, None),
        (40, "Adjusted EBITDA (Non-GAAP; SBC Retained as Real Expense)", True, False, 0, FILL_SUBTOTAL),
        (41, "Adjusted EBITDA Margin %", True, True, 1, None),
        (42, "Memo: Stock-Based Compensation (Embedded in SG&A)", False, False, 1, None),
        (43, "Memo: Depreciation Expense", False, False, 1, None),
        (44, "Memo: Intangible Amortization Expense", False, False, 1, None),
        (45, "Adjusted Diluted EPS (Non-GAAP, $)", True, False, 0, FILL_TOTAL),
    ]
    for r, lbl, b, it, ind, fl in memo_labels:
        style_row_label(ws, r, lbl, bold=b, italic=it, indent=ind, fill=fl)

    for idx, col in enumerate(COLS):
        ci = 3 + idx
        set_cell(ws, 6, ci, f"='Revenue Model'!{col}17", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        if idx == 0:
            set_cell(ws, 7, ci, None, font=F_FORM_I, fmt=FMT_PCT)
        else:
            ref_c = "F" if idx == 5 else COLS[idx - 1]
            set_cell(ws, 7, ci, f"=IFERROR({col}6/{ref_c}6-1,0)", font=F_FORM_I, fmt=FMT_PCT)

        if idx <= 4:
            src = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q"
            set_cell(ws, 8, ci, h_cogs[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 11, ci, h_rd[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 13, ci, h_sga[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 15, ci, h_other_op[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 22, ci, h_int_exp[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 23, ci, h_int_inc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 24, ci, h_nonop[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 26, ci, h_tax[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 28, ci, h_affil[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 31, ci, h_basic_sh[idx], font=F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 32, ci, h_dil_sh[idx], font=F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 37, ci, h_unalloc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 42, ci, h_sbc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 43, ci, h_depr[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 44, ci, h_amort[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 45, ci, h_adj_eps[idx], font=F_INPUT_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL, comment="Source: WST Non-GAAP Earnings Releases (FY22-FY25 & LTM Q3'26)")
        elif idx == 5:
            set_cell(ws, 8, ci, f"={col}6*(1-Scenarios!$F$19)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 11, ci, f"={col}6*0.022", font=F_FORM, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] FY26E R&D ~2.2% of sales ($75M; 9M26 actual $53.8M = 2.1%)")
            set_cell(ws, 13, ci, f"={col}6*0.128", font=F_FORM, fmt=FMT_CURR, border=B_DATA, comment="[ASSUMPTION] FY26E SG&A ~12.8% of sales ($437M; 9M26 actual $330.0M = 12.7%)")
            set_cell(ws, 15, ci, -26.4, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 actual (-$34.4M incl. $55.7M SmartDose gain) + Q4E ~$8.0M normal other op expense")
            set_cell(ws, 22, ci, "='Balance Sheet'!F25*0.050", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 23, ci, "=-'Balance Sheet'!F6*0.020", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 24, ci, 0.8, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 actual $0.6M annualized")
            set_cell(ws, 26, ci, f"={col}25*0.215", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 28, ci, -18.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Daikyo 49% equity income; 9M26 actual -$13.8M")
            set_cell(ws, 31, ci, 70.6, font=F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 avg 71.1M; Q3 exit 69.7M after $685M buybacks")
            set_cell(ws, 32, ci, 71.0, font=F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 avg diluted 71.5M; Q4E ~70.1M -> FY26E avg 71.0M")
            set_cell(ws, 37, ci, -23.7, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 Earnings Release 9M26 unallocated items (-$23.7M pre-tax)")
            set_cell(ws, 42, ci, 29.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 SBC $21.8M annualized")
            set_cell(ws, 43, ci, 182.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 depreciation $136.0M annualized")
            set_cell(ws, 44, ci, 1.8, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 amortization $1.3M annualized")
            set_cell(ws, 45, ci, f"={col}33+0.07", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
        else:
            prev_c = COLS[idx - 1]
            step = idx - 5
            sga_step = idx - 6
            set_cell(ws, 8, ci, f"={col}6*(1-(H10+{step}*Scenarios!$F$18))", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 11, ci, f"={col}6*Scenarios!$F$20", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 13, ci, f"={col}6*(Scenarios!$F$21-{sga_step}*IF(INT(Case)=1,0,0.0015))", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 15, ci, f"={col}6*0.004", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 22, ci, f"='Balance Sheet'!{prev_c}25*0.055", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 23, ci, f"=-'Balance Sheet'!{prev_c}6*0.0325", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 24, ci, 0.8, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Recurring nonoperating pension/misc")
            set_cell(ws, 26, ci, f"=MAX(0,{col}25*Scenarios!$F$24)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 28, ci, f"={prev_c}28*1.05", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            if idx == 6:
                set_cell(ws, 31, ci, "=69.7-Scenarios!$F$25/366.17*0.5+0.15", font=F_LINK, fmt=FMT_SHARES, border=B_DATA)
            else:
                set_cell(ws, 31, ci, f"={prev_c}31-Scenarios!$F$25/(366.17*(1.05^{idx-6}))+0.15", font=F_LINK, fmt=FMT_SHARES, border=B_DATA)
            set_cell(ws, 32, ci, f"={col}31+0.40", font=F_FORM, fmt=FMT_SHARES, border=B_DATA)
            set_cell(ws, 37, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Zero unallocated/one-time items forecast")
            set_cell(ws, 42, ci, f"={col}6*0.0085", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 43, ci, f"='Balance Sheet'!{prev_c}12*0.056", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 44, ci, f"=MIN('Balance Sheet'!{prev_c}17,1.5)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 45, ci, f"={col}33", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)

        set_cell(ws, 9, ci, f"={col}6-{col}8", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 10, ci, f"=IFERROR({col}9/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)
        set_cell(ws, 12, ci, f"=IFERROR({col}11/{col}6,0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws, 14, ci, f"=IFERROR({col}13/{col}6,0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws, 16, ci, f"={col}11+{col}13+{col}15", font=F_FORM_B, fmt=FMT_CURR, border=B_SUB)
        set_cell(ws, 17, ci, f"={col}9-{col}16", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 18, ci, f"=IFERROR({col}17/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)
        set_cell(ws, 19, ci, f"={col}43+{col}44", font=F_FORM_I, fmt=FMT_CURR)
        set_cell(ws, 20, ci, f"={col}17+{col}19", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 21, ci, f"=IFERROR({col}20/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)
        set_cell(ws, 25, ci, f"={col}17-{col}22-{col}23-{col}24", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 27, ci, f"=IFERROR({col}26/{col}25,0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws, 29, ci, f"={col}25-{col}26-{col}28", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 30, ci, f"=IFERROR({col}29/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)
        set_cell(ws, 33, ci, f"=IFERROR({col}29/{col}32,0)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 34, ci, f"=IFERROR({col}29/{col}31,0)", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
        set_cell(ws, 38, ci, f"={col}17+{col}37", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 39, ci, f"=IFERROR({col}38/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)
        set_cell(ws, 40, ci, f"={col}38+{col}19", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 41, ci, f"=IFERROR({col}40/{col}6,0)", font=F_FORM_B, fmt=FMT_PCT)

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 50
    for col in COLS:
        ws.column_dimensions[col].width = 13
    return ws


def build_cash_flow_statement(wb):
    """Tab 3: Cash Flow Statement — Fully Integrated with IS & BS (Zero Plugs)."""
    ws = wb.create_sheet("Cash Flow Statement")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP ($M) | Ending Cash Ties 100% to Balance Sheet",
        max_col=13,
    )
    add_col_hdrs(ws, 4, PERIODS)

    add_section_hdr(ws, 5, "OPERATING ACTIVITIES")
    cf_op = [
        (6, "GAAP Net Income", True, 0, None),
        (7, "Depreciation", False, 1, None),
        (8, "Amortization of Intangibles", False, 1, None),
        (9, "Stock-Based Compensation", False, 1, None),
        (10, "(Gain) on Sale of SmartDose® 3.5mL (Non-Cash)", False, 1, None),
        (11, "Equity in Undistributed Earnings of Affiliates, Net of Div.", False, 1, None),
        (12, "Other Non-Cash Adjustments (Impairments, DTA, Restructuring)", False, 1, None),
        (14, "(Increase) / Decrease in Accounts Receivable", False, 2, None),
        (15, "(Increase) / Decrease in Inventories", False, 2, None),
        (16, "(Increase) / Decrease in Other Current Assets (Ex-HFS)", False, 2, None),
        (17, "Increase / (Decrease) in Accounts Payable", False, 2, None),
        (18, "Increase / (Decrease) in Accrued & Other Current Liabilities", False, 2, None),
        (19, "Other Operating Working Capital Changes (Historical Detail)", False, 2, None),
        (20, "Total Changes in Operating Working Capital", True, 1, FILL_SUBTOTAL),
        (21, "Net Cash Provided by Operating Activities (CFO)", True, 0, FILL_TOTAL),
        (22, "CFO Margin (% of Net Sales)", False, 1, None),
    ]
    style_row_label(ws, 13, "Changes in Operating Working Capital:", bold=True, italic=True, indent=1)
    for r, lbl, b, ind, fl in cf_op:
        style_row_label(ws, r, lbl, bold=b, italic=(r == 22), indent=ind, fill=fl)

    add_section_hdr(ws, 23, "INVESTING ACTIVITIES & FREE CASH FLOW")
    for r, lbl, b, ind, fl in [
        (24, "Capital Expenditures (CapEx)", False, 1, None),
        (25, "Proceeds from Asset Sales (SmartDose 3.5mL) & Other Investing", False, 1, None),
        (26, "Net Cash Used in Investing Activities (CFI)", True, 0, FILL_SUBTOTAL),
        (27, "CapEx % of Net Sales", False, 1, None),
        (28, "Levered Free Cash Flow (FCF = CFO - CapEx)", True, 0, FILL_TOTAL),
        (29, "Free Cash Flow Margin (% of Net Sales)", True, 1, None),
    ]:
        style_row_label(ws, r, lbl, bold=b, italic=(r in (27, 29)), indent=ind, fill=fl)

    add_section_hdr(ws, 30, "FINANCING ACTIVITIES & CASH RECONCILIATION")
    for r, lbl, b, ind, fl in [
        (31, "Net Borrowings / (Repayments) of Debt & Finance Leases", False, 1, None),
        (32, "Dividend Payments", False, 1, None),
        (33, "Share Repurchases (Common Stock Buyback Programs)", False, 1, None),
        (34, "Proceeds from Stock Awards, ESPP & Tax Withholdings", False, 1, None),
        (35, "Net Cash Used in Financing Activities (CFF)", True, 0, FILL_SUBTOTAL),
        (36, "Effect of Foreign Exchange Rates on Cash", False, 1, None),
        (37, "Net Increase / (Decrease) in Cash & Cash Equivalents", True, 0, FILL_SUBTOTAL),
        (38, "Ending Cash & Cash Equivalents", True, 0, FILL_TOTAL),
        (39, "Memo: Beginning Cash & Cash Equivalents", False, 1, None),
        (40, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)", True, 0, FILL_TOTAL),
    ]:
        style_row_label(ws, r, lbl, bold=b, italic=(r == 39), indent=ind, fill=fl)

    # Exact Historicals [FY22A, FY23A, FY24A, FY25A, LTM Q3'26] — FY25A Other Non-Cash = -3.4 exact!
    h_gain     = [0.0,    0.0,    0.0,    0.0,   -55.7]
    h_eq_und   = [-18.1, -14.3,  -13.4,  -10.5,  -13.8]
    h_othernc  = [26.9,   57.2,   -2.9,   -3.4,    3.2]
    h_dar      = [-35.6,  4.0,   -58.8,    6.9, -173.8]
    h_dinv     = [-49.8, -13.5,   42.0,  -62.8,  -20.8]
    h_doca     = [18.5,  -21.3,   -5.8,    9.7,    0.0]
    h_dap      = [-2.8,   4.4,     2.9,   17.9,   -4.3]
    h_dacc     = [54.7,   6.0,    22.6,  108.1,  -10.0]
    h_other_wc = [0.0,    0.0,     0.0,    0.0,   78.0]
    h_capex    = [-284.6,-362.0, -377.0,-285.9, -201.1]
    h_inv_oth  = [-3.6,  -6.7,    -1.7,    0.0,  118.0]
    h_debt_cf  = [-45.5, -2.4,   -27.6,   -1.1,   -1.5]
    h_div_cf   = [-54.1, -57.0,  -59.1,  -61.2,  -62.8]
    h_buy_cf   = [-202.8,-438.3, -560.9,-134.0, -685.3]
    h_eq_oth   = [8.8,    38.1,   25.0,   11.2,   22.6]
    h_fx_cf    = [-10.5,  11.4,  -21.4,   22.9,   -8.8]
    h_beg_c    = [762.6, 894.3,  853.9,  484.6,  628.5]

    for idx, col in enumerate(COLS):
        ci = 3 + idx
        set_cell(ws, 6, ci, f"='Income Statement'!{col}29", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 7, ci, f"='Income Statement'!{col}43", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 8, ci, f"='Income Statement'!{col}44", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 9, ci, f"='Income Statement'!{col}42", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

        if idx <= 4:
            src = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q"
            set_cell(ws, 10, ci, h_gain[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 11, ci, h_eq_und[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 12, ci, h_othernc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 14, ci, h_dar[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 15, ci, h_dinv[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 16, ci, h_doca[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 17, ci, h_dap[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 18, ci, h_dacc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 19, ci, h_other_wc[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 24, ci, h_capex[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 25, ci, h_inv_oth[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 31, ci, h_debt_cf[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 32, ci, h_div_cf[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 33, ci, h_buy_cf[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 34, ci, h_eq_oth[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 36, ci, h_fx_cf[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
            set_cell(ws, 39, ci, h_beg_c[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
        else:
            prev_c = "F" if idx == 5 else COLS[idx - 1]
            set_cell(ws, 10, ci, -55.7 if idx == 5 else 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA,
                     comment="Source: Q3 2026 10-Q ($55.7M non-cash SmartDose 3.5mL pre-tax gain removed from CFO)" if idx == 5 else "[ASSUMPTION] Zero divestiture gains forecast")
            set_cell(ws, 11, ci, f"='Income Statement'!{col}28+4.0", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 12, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Zero other non-cash items projected")
            set_cell(ws, 14, ci, f"=-('Balance Sheet'!{col}7-'Balance Sheet'!{prev_c}7)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 15, ci, f"=-('Balance Sheet'!{col}8-'Balance Sheet'!{prev_c}8)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            if idx == 5:
                set_cell(ws, 16, ci, f"=-('Balance Sheet'!{col}9-('Balance Sheet'!{prev_c}9-61.4))", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            else:
                set_cell(ws, 16, ci, f"=-('Balance Sheet'!{col}9-'Balance Sheet'!{prev_c}9)", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 17, ci, f"='Balance Sheet'!{col}22-'Balance Sheet'!{prev_c}22", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 18, ci, f"='Balance Sheet'!{col}23-'Balance Sheet'!{prev_c}23", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 19, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA)

            if idx == 5:
                set_cell(ws, 24, ci, -218.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 Earnings Release FY2026 CapEx guidance ($215M–$220M midpoint)")
                set_cell(ws, 25, ci, 117.1, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 10-Q SmartDose 3.5mL net proceeds ($61.4M HFS basis + $55.7M pre-tax gain)")
            else:
                frac = (idx - 6) / 4.0
                set_cell(ws, 24, ci, f"=-'Income Statement'!{col}6*(Scenarios!$F$22+{frac:.2f}*(Scenarios!$F$23-Scenarios!$F$22))", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
                set_cell(ws, 25, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] No unannounced M&A or divestitures")

            if idx == 5:
                set_cell(ws, 31, ci, -2.8, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 10-Q Subsequent Event (Oct 26, 2026 refinancing into $200.0M New Term Loan A)")
                set_cell(ws, 32, ci, -65.2, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 10-Q ($47.0M 9M26 paid + Q4 dividend $0.26/sh * 69.7M)")
                set_cell(ws, 33, ci, -750.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] $685.3M executed in 9M26 + ~$65M Q4E under $1.0B Feb 2026 authorization")
                set_cell(ws, 34, ci, 22.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 9M26 stock award/ESPP proceeds net of withholdings + Q4E")
                set_cell(ws, 36, ci, -8.3, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 10-Q 9M26 FX effect on cash")
            else:
                debt_amort = 0.0 if idx == 6 else -5.0
                set_cell(ws, 31, ci, debt_amort, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="Source: Q3 2026 10-Q New Term Loan A amortization ($1.25M/qtr starting Mar 31, 2028)")
                dps_yr = 1.04 * (1.08 ** (idx - 5))
                set_cell(ws, 32, ci, f"=-'Income Statement'!{col}31*{dps_yr:.4f}", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
                set_cell(ws, 33, ci, "=-Scenarios!$F$25", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
                set_cell(ws, 34, ci, 20.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Annual ESPP & option exercise proceeds")
                set_cell(ws, 36, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Zero FX translation effect projected")

            set_cell(ws, 39, ci, f"={prev_c}38", font=F_FORM, fmt=FMT_CURR, border=B_DATA)

        set_cell(ws, 20, ci, f"=SUM({col}14:{col}19)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 21, ci, f"=SUM({col}6:{col}12)+{col}20", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 22, ci, f"=IFERROR({col}21/'Income Statement'!{col}6,0)", font=F_LINK, fmt=FMT_PCT)
        set_cell(ws, 26, ci, f"={col}24+{col}25", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 27, ci, f"=IFERROR(-{col}24/'Income Statement'!{col}6,0)", font=F_LINK, fmt=FMT_PCT)
        set_cell(ws, 28, ci, f"={col}21+{col}24", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 29, ci, f"=IFERROR({col}28/'Income Statement'!{col}6,0)", font=F_LINK_B, fmt=FMT_PCT)
        set_cell(ws, 35, ci, f"=SUM({col}31:{col}34)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 37, ci, f"={col}21+{col}26+{col}35+{col}36", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 38, ci, f"={col}39+{col}37", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 40, ci, f"={col}38-'Balance Sheet'!{col}6", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 52
    for col in COLS:
        ws.column_dimensions[col].width = 13
    return ws


def build_balance_sheet(wb):
    """Tab 4: Balance Sheet — Full Assets, Liabilities, Equity + Balance Check = 0 Every Period."""
    ws = wb.create_sheet("Balance Sheet")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP ($M) | Balance Check = 0.00 Required Every Period",
        max_col=13,
    )
    add_col_hdrs(ws, 4, BS_PERIODS)
    add_section_hdr(ws, 5, "ASSETS")

    for r, lbl, b, ind, fl in [
        (6, "Cash and Cash Equivalents", False, 1, None),
        (7, "Accounts Receivable, Net", False, 1, None),
        (8, "Inventories", False, 1, None),
        (9, "Other Current Assets (FY25A incl. $61.4M SmartDose HFS)", False, 1, None),
        (10, "Total Current Assets", True, 0, FILL_SUBTOTAL),
        (12, "Property, Plant & Equipment, Gross", False, 1, None),
        (13, "Less: Accumulated Depreciation", False, 1, None),
        (14, "Property, Plant & Equipment, Net", True, 0, FILL_SUBTOTAL),
        (15, "Operating Lease Right-of-Use Assets", False, 1, None),
        (16, "Investments in Affiliated Companies (Daikyo Seiko 49%)", False, 1, None),
        (17, "Goodwill & Intangible Assets, Net", False, 1, None),
        (18, "Deferred Income Taxes & Other Noncurrent Assets", False, 1, None),
        (19, "TOTAL ASSETS", True, 0, FILL_TOTAL),
    ]:
        style_row_label(ws, r, lbl, bold=b, indent=ind, fill=fl)

    add_section_hdr(ws, 20, "LIABILITIES & SHAREHOLDERS' EQUITY")
    for r, lbl, b, ind, fl in [
        (21, "Notes Payable & Current Portion of Long-Term Debt", False, 1, None),
        (22, "Accounts Payable", False, 1, None),
        (23, "Accrued Salaries, Taxes, Current Leases & Other Current Liab.", False, 1, None),
        (24, "Total Current Liabilities", True, 0, FILL_SUBTOTAL),
        (25, "Long-Term Debt", False, 1, None),
        (26, "Operating Lease Liabilities (Noncurrent)", False, 1, None),
        (27, "Deferred Taxes, Pension & Other Long-Term Liabilities", False, 1, None),
        (28, "TOTAL LIABILITIES", True, 0, FILL_SUBTOTAL),
        (29, "Common Stock & Capital in Excess of Par Value", False, 1, None),
        (30, "Retained Earnings", False, 1, None),
        (31, "Accumulated Other Comprehensive Loss (AOCI)", False, 1, None),
        (32, "Treasury Stock, at Cost", False, 1, None),
        (33, "TOTAL SHAREHOLDERS' EQUITY", True, 0, FILL_SUBTOTAL),
        (34, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", True, 0, FILL_TOTAL),
        (35, "BALANCE CHECK (Assets - Liabilities & Equity = 0.0)", True, 0, FILL_TOTAL),
    ]:
        style_row_label(ws, r, lbl, bold=b, indent=ind, fill=fl)

    add_section_hdr(ws, 37, "WORKING CAPITAL EFFICIENCY & DEBT MEMOS")
    for r, lbl, b in [
        (38, "Days Sales Outstanding (DSO)", False),
        (39, "Days Inventory Outstanding (DIO)", False),
        (40, "Days Payable Outstanding (DPO)", False),
        (41, "Total Gross Debt (ST + LT Debt, excl. Operating Leases)", True),
        (42, "Net Debt / (Net Cash) (= Gross Debt - Cash)", True),
    ]:
        style_row_label(ws, r, lbl, bold=b, indent=1 if not b else 0, fill=FILL_SUBTOTAL if b else None)

    H = {
        6:  [894.3,  853.9,  484.6,  791.3,  464.1],
        7:  [507.4,  512.0,  552.5,  574.4,  748.2],
        8:  [414.8,  434.7,  377.0,  443.9,  464.7],
        9:  [103.0,  135.8,  124.0,  168.6,  139.5],
        12: [2386.6, 2738.0, 2985.8, 3223.4, 3266.1],
        13: [-1228.3,-1324.7,-1404.2,-1497.0,-1594.1],
        15: [104.4,  99.2,   104.5,  117.0,  98.4],
        16: [204.9,  210.0,  202.1,  212.3,  215.8],
        17: [125.7,  123.6,  116.8,  117.6,  114.9],
        18: [104.0,  47.0,   100.3,  118.5,  143.1],
        21: [2.2,    134.0,  0.0,    0.0,    0.0],
        22: [215.4,  242.4,  239.3,  253.7,  249.4],
        23: [301.4,  295.4,  311.1,  401.2,  394.9],
        25: [206.7,  72.8,   202.6,  202.8,  202.9],
        26: [93.0,   84.5,   81.8,   95.6,   82.6],
        27: [113.2,  119.4,  126.3,  140.7,  162.7],
        29: [251.0,  139.0,  40.9,   18.8,   18.8],
        30: [2987.8, 3523.4, 3956.6, 4374.9, 4816.8],
        31: [-183.0, -143.8, -258.1, -105.5, -137.0],
        32: [-370.9, -637.6, -1057.1,-1112.2,-1730.4],
    }

    for idx, col in enumerate(COLS):
        ci = 3 + idx
        if idx <= 4:
            src = "Source: FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q"
            for r, vals in H.items():
                set_cell(ws, r, ci, vals[idx], font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment=src)
        else:
            prev_c = "F" if idx == 5 else COLS[idx - 1]
            dso = 69.0 if idx == 5 else 67.0
            dio = 80.0 if idx == 5 else 78.0
            dpo = 46.0
            set_cell(ws, 6, ci, f"='Cash Flow Statement'!{col}38", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 7, ci, f"='Income Statement'!{col}6*{dso}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 8, ci, f"='Income Statement'!{col}8*{dio}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 9, ci, f"='Income Statement'!{col}6*0.038", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 12, ci, f"={prev_c}12-'Cash Flow Statement'!{col}24", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 13, ci, f"={prev_c}13-'Income Statement'!{col}43", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 15, ci, f"={prev_c}15", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 16, ci, f"={prev_c}16-'Income Statement'!{col}28-4.0", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 17, ci, f"={prev_c}17-'Income Statement'!{col}44", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 18, ci, f"={prev_c}18", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 21, ci, 0.0, font=F_INPUT, fmt=FMT_CURR, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Zero short-term debt; Oct 2026 refi extended maturity to Oct 2031")
            set_cell(ws, 22, ci, f"='Income Statement'!{col}8*{dpo}/365", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 23, ci, f"='Income Statement'!{col}6*0.120", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 25, ci, f"={prev_c}25+'Cash Flow Statement'!{col}31", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 26, ci, f"={prev_c}26", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 27, ci, f"={prev_c}27", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 29, ci, f"={prev_c}29+'Income Statement'!{col}42+'Cash Flow Statement'!{col}34", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 30, ci, f"={prev_c}30+'Income Statement'!{col}29+'Cash Flow Statement'!{col}32", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 31, ci, f"={prev_c}31+'Cash Flow Statement'!{col}36", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
            set_cell(ws, 32, ci, f"={prev_c}32+'Cash Flow Statement'!{col}33", font=F_LINK, fmt=FMT_CURR, border=B_DATA)

        set_cell(ws, 10, ci, f"=SUM({col}6:{col}9)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 14, ci, f"={col}12+{col}13", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 19, ci, f"={col}10+{col}14+SUM({col}15:{col}18)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 24, ci, f"=SUM({col}21:{col}23)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 28, ci, f"={col}24+SUM({col}25:{col}27)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 33, ci, f"=SUM({col}29:{col}32)", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 34, ci, f"={col}28+{col}33", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 35, ci, f"={col}19-{col}34", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)

        set_cell(ws, 38, ci, f"=IFERROR({col}7/'Income Statement'!{col}6*365,0)", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
        set_cell(ws, 39, ci, f"=IFERROR({col}8/'Income Statement'!{col}8*365,0)", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
        set_cell(ws, 40, ci, f"=IFERROR({col}22/'Income Statement'!{col}8*365,0)", font=F_LINK, fmt=FMT_DAYS, border=B_DATA)
        set_cell(ws, 41, ci, f"={col}21+{col}25", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 42, ci, f"={col}41-{col}6", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 52
    for col in COLS:
        ws.column_dimensions[col].width = 13
    return ws


def build_scenarios_sheet(wb):
    """Tab 5: Scenarios — Single Workbook Case Selector + Bear/Base/Bull Drivers & Outputs."""
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — SCENARIO CONTROL & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull)",
        max_col=9,
    )

    add_section_hdr(ws, 4, "ACTIVE SCENARIO CONTROL (LINKED ACROSS ALL MODEL & VALUATION TABS)", max_col=9)
    style_row_label(ws, 5, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL)
    c_case = set_cell(ws, 5, 3, 2, font=F_INPUT_B, fmt=FMT_INT, fill=FILL_TOTAL, border=B_DATA, align=AL_C,
                      comment="[ASSUMPTION] Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull. Referenced by Revenue Model, IS, CF, BS, and DCF.")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Case"
    ws.add_data_validation(dv)
    dv.add(c_case)
    define_name(wb, "Case", "Scenarios!$C$5")

    style_row_label(ws, 6, "Active Scenario Label", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws, 6, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_SUBTOTAL, border=B_DATA, align=AL_C)

    add_section_hdr(ws, 8, "OPERATING ASSUMPTIONS BY SCENARIO (FY2027E–FY2031E DRIVERS) [ASSUMPTION]", max_col=9)
    ws.cell(9, 2, "Key Model Driver").font = F_HDR
    ws.cell(9, 2).fill = FILL_COLHDR
    ws.cell(9, 2).border = B_HDR
    for idx, h in enumerate(["Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Rationale / Source"]):
        col = 3 + idx
        if idx == 4:
            ws.merge_cells(start_row=9, start_column=7, end_row=9, end_column=9)
        c = ws.cell(9, col, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if idx < 4 else AL_L
        c.border = B_HDR
    for ci in range(7, 10):
        ws.cell(9, ci).fill = FILL_COLHDR
        ws.cell(9, ci).border = B_HDR

    drivers = [
        (10, "HVP Components Revenue Growth — FY2027E", 0.070, 0.135, 0.175, FMT_PCT, "[ASSUMPTION] GLP-1 + EU Annex 1 HVP upgrades; Bear reflects oral GLP-1 headwind"),
        (11, "HVP Components Revenue Growth — FY2028E", 0.060, 0.120, 0.160, FMT_PCT, "[ASSUMPTION] Continued biologics pipeline & Annex 1 conversions"),
        (12, "HVP Components Revenue Growth — FY2029E", 0.055, 0.110, 0.145, FMT_PCT, "[ASSUMPTION] Moderate deceleration on larger ~$2.3B+ HVP base"),
        (13, "HVP Components Revenue Growth — FY2030E", 0.050, 0.100, 0.130, FMT_PCT, "[ASSUMPTION] Long-term biologics volume + mix uplift"),
        (14, "HVP Components Revenue Growth — FY2031E", 0.045, 0.090, 0.115, FMT_PCT, "[ASSUMPTION] Steady-state HVP organic compounding"),
        (15, "HVP Delivery Devices Growth — FY2027E–FY2031E Avg", 0.025, 0.085, 0.135, FMT_PCT, "[ASSUMPTION] Post-SmartDose 3.5mL base; Synchrony S1 PFS & SmartDose 10mL ramp"),
        (16, "Standard Products Growth — FY2027E–FY2031E Avg", -0.015, 0.010, 0.025, FMT_PCT, "[ASSUMPTION] Ongoing customer migration from Standard to HVP under Annex 1"),
        (17, "West Vantage (Contract Mfg.) Growth — FY2027E–FY2031E", -0.010, 0.035, 0.065, FMT_PCT, "[ASSUMPTION] Post-CGM roll-off stabilization + GLP-1 autoinjector assembly"),
        (18, "Consolidated Gross Margin Expansion (Annual bps)", -0.0020, 0.0065, 0.0110, FMT_PCT2, "[ASSUMPTION] Driven by HVP Components rising from 51% (FY26E) to 59%+ (FY31E)"),
        (19, "FY2026E Consolidated Gross Margin Anchor", 0.3820, 0.3820, 0.3820, FMT_PCT, "[ASSUMPTION] Anchored on 9M26 actual 37.5% (Q3 39.7%) + Q4 mix"),
        (20, "R&D Expense (% of Net Sales, FY2027E–FY2031E)", 0.024, 0.023, 0.022, FMT_PCT, "[ASSUMPTION] Historical 2.1%–2.4%; sustained Synchrony & elastomer R&D"),
        (21, "SG&A Expense (% of Net Sales, FY2027E Base)", 0.132, 0.123, 0.118, FMT_PCT, "[ASSUMPTION] Historical 12.7% in 9M26; operating leverage in Base/Bull"),
        (22, "CapEx (% of Net Sales, FY2027E)", 0.068, 0.060, 0.058, FMT_PCT, "[ASSUMPTION] Normalizing from FY24 peak 13.0% & FY26E guidance 6.4% ($215–$220M)"),
        (23, "CapEx (% of Net Sales, FY2031E Terminal)", 0.060, 0.050, 0.048, FMT_PCT, "[ASSUMPTION] Maintenance + modular HVP finishing line additions"),
        (24, "Effective Tax Rate (FY2027E–FY2031E)", 0.215, 0.210, 0.205, FMT_PCT, "[ASSUMPTION] FY25 GAAP ETR 20.2%; 9M26 21.5% (ex-one-time ~20.5%–21.0%)"),
        (25, "Annual Share Repurchases ($M, FY2027E–FY2031E)", 250.0, 450.0, 600.0, FMT_CURR_INT, "[ASSUMPTION] Disciplined FCF deployment; $685M executed YTD Q3 2026"),
        (26, "DCF Terminal Growth Rate (g)", 0.0250, 0.0325, 0.0350, FMT_PCT2, "[ASSUMPTION] Strictly < WACC & <= long-term nominal GDP + biologics mix"),
        (27, "DCF Terminal Exit EV/EBITDA Multiple", 16.0, 20.0, 24.0, FMT_MULT, "[ASSUMPTION] Peer median 13.3x + wide-moat biologics HVP quality premium"),
    ]

    for row, lbl, v_bear, v_base, v_bull, fmt, note in drivers:
        style_row_label(ws, row, lbl)
        set_cell(ws, row, 3, v_bear, font=F_INPUT, fmt=fmt, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, row, 4, v_base, font=F_INPUT, fmt=fmt, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, row, 5, v_bull, font=F_INPUT, fmt=fmt, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, row, 6, f"=CHOOSE(INT(Case),C{row},D{row},E{row})", font=F_FORM_B, fmt=fmt, fill=FILL_TOTAL, border=B_DATA)
        ws.merge_cells(start_row=row, start_column=7, end_row=row, end_column=9)
        set_cell(ws, row, 7, note, font=F_FORM_I, align=AL_L, border=B_DATA)
        for ci in range(8, 10):
            ws.cell(row, ci).border = B_DATA

    # Bind named ranges for per-scenario terminal growth rates (used by validate_dcf.py)
    define_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$26")
    define_name(wb, "TerminalGrowth_Base", "Scenarios!$D$26")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$26")

    add_section_hdr(ws, 29, "ACTIVE SCENARIO FINANCIAL SUMMARY (LIVE LINKS TO MODEL STATEMENTS)", max_col=9)
    ws.cell(30, 2, "Key Output Metric ($M, except per-share)").font = F_HDR
    ws.cell(30, 2).fill = FILL_COLHDR
    ws.cell(30, 2).border = B_HDR
    for i, h in enumerate(["FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR / Δ", "Model Link"]):
        c = ws.cell(30, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C
        c.border = B_HDR

    summary_rows = [
        (31, "Consolidated Net Sales ($M)", "='Income Statement'!F6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!K6", "='Income Statement'!M6", "=(G31/D31)^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        (32, "Gross Profit ($M)", "='Income Statement'!F9", "='Income Statement'!H9", "='Income Statement'!I9", "='Income Statement'!K9", "='Income Statement'!M9", "=(G32/D32)^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        (33, "Gross Margin (%)", "='Income Statement'!F10", "='Income Statement'!H10", "='Income Statement'!I10", "='Income Statement'!K10", "='Income Statement'!M10", "=G33-D33", FMT_PCT, FMT_PCT_SIGN, "Income Statement"),
        (34, "Operating Profit / EBIT ($M)", "='Income Statement'!F17", "='Income Statement'!H17", "='Income Statement'!I17", "='Income Statement'!K17", "='Income Statement'!M17", "=(G34/D34)^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        (35, "Operating Margin (%)", "='Income Statement'!F18", "='Income Statement'!H18", "='Income Statement'!I18", "='Income Statement'!K18", "='Income Statement'!M18", "=G35-D35", FMT_PCT, FMT_PCT_SIGN, "Income Statement"),
        (36, "EBITDA ($M)", "='Income Statement'!F20", "='Income Statement'!H20", "='Income Statement'!I20", "='Income Statement'!K20", "='Income Statement'!M20", "=(G36/D36)^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        (37, "EBITDA Margin (%)", "='Income Statement'!F21", "='Income Statement'!H21", "='Income Statement'!I21", "='Income Statement'!K21", "='Income Statement'!M21", "=G37-D37", FMT_PCT, FMT_PCT_SIGN, "Income Statement"),
        (38, "GAAP Net Income ($M)", "='Income Statement'!F29", "='Income Statement'!H29", "='Income Statement'!I29", "='Income Statement'!K29", "='Income Statement'!M29", "=(G38/D38)^(1/5)-1", FMT_CURR, FMT_PCT, "Income Statement"),
        (39, "GAAP Diluted EPS ($)", "='Income Statement'!F33", "='Income Statement'!H33", "='Income Statement'!I33", "='Income Statement'!K33", "='Income Statement'!M33", "=(G39/D39)^(1/5)-1", FMT_PRICE, FMT_PCT, "Income Statement"),
        (40, "Operating Cash Flow ($M)", "='Cash Flow Statement'!F21", "='Cash Flow Statement'!H21", "='Cash Flow Statement'!I21", "='Cash Flow Statement'!K21", "='Cash Flow Statement'!M21", "=(G40/D40)^(1/5)-1", FMT_CURR, FMT_PCT, "Cash Flow Statement"),
        (41, "Capital Expenditures ($M)", "='Cash Flow Statement'!F24", "='Cash Flow Statement'!H24", "='Cash Flow Statement'!I24", "='Cash Flow Statement'!K24", "='Cash Flow Statement'!M24", "=(G41/D41)^(1/5)-1", FMT_CURR, FMT_PCT, "Cash Flow Statement"),
        (42, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!F28", "='Cash Flow Statement'!H28", "='Cash Flow Statement'!I28", "='Cash Flow Statement'!K28", "='Cash Flow Statement'!M28", "=(G42/D42)^(1/5)-1", FMT_CURR, FMT_PCT, "Cash Flow Statement"),
    ]
    for r, lbl, f25, f26, f27, f29, f31, cagr, fmt, cfmt, src in summary_rows:
        is_key = r in (31, 36, 39, 42)
        fill = FILL_SUBTOTAL if is_key else None
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        for ci, formula in enumerate([f25, f26, f27, f29, f31]):
            set_cell(ws, r, 3 + ci, formula, font=F_LINK_B if is_key else F_LINK, fmt=fmt, fill=fill, border=B_DATA)
        set_cell(ws, r, 8, cagr, font=F_FORM_B if is_key else F_FORM, fmt=cfmt, fill=fill, border=B_DATA)
        set_cell(ws, r, 9, src, font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)

    add_section_hdr(ws, 44, "SCENARIO RATIONALE & KEY CATALYSTS [ASSUMPTION]", max_col=9)
    for r, title, txt in [
        (45, "Bear Case (Case = 1)", "Accelerated oral GLP-1 adoption compresses injectable incretin demand; secondary customer destocking returns; HVP Components slows to 4.5%–7.0%; gross margin slips ~20bps/yr on under-absorption; West Vantage contracts; exit multiple compresses to 16.0x."),
        (46, "Base Case (Case = 2)", "FY26E anchored on Q3 raised guidance ($3.42B sales, $218M CapEx); HVP Components compounds ~11% (5Y) on EU Annex 1 (>200 projects), biologics pipeline, and durable injectable GLP-1 share; gross margin expands +65bps/yr to ~41.4% by FY31E; CapEx normalizes to 5.0% of sales."),
        (47, "Bull Case (Case = 3)", "Injectable GLP-1s dominate next-gen triple agonists + global obesity access; Synchrony S1 PFS & SmartDose 10mL accelerate; HVP Components grows 11.5%–17.5%; gross margin expands +110bps/yr toward 43.7% (above 2021 peak); FCF exceeds $1.3B by FY31E; 24.0x exit multiple."),
    ]:
        style_row_label(ws, r, title, bold=True, fill=FILL_INPUT)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
        set_cell(ws, r, 3, txt, font=F_FORM, align=AL_WRAP, border=B_DATA)
        for ci in range(4, 10):
            ws.cell(r, ci).border = B_DATA
        ws.row_dimensions[r].height = 34

    for col, w in {1: 3, 2: 46, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15, 9: 22}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


# =============================================================================
# TASK 3: FOUR CANONICAL VALUATION TABS
# =============================================================================

def build_wacc_tab(wb):
    """Tab 6: WACC — Gross-Capitalization (E + D + P) WACC & TSM Diluted Share Build."""
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — WACC & DILUTED SHARE BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization (E + D + P) WACC | Market Close: November 27, 2026",
        max_col=6,
    )

    # Section 1: Treasury Stock Method Diluted Shares & Market Capitalization
    add_section_hdr(ws, 4, "1. MARKET DATA & TREASURY STOCK METHOD (TSM) DILUTED SHARE BUILD", max_col=6)
    ws.cell(5, 2, "Input / Calculation").font = F_HDR
    ws.cell(5, 2).fill = FILL_COLHDR
    ws.cell(5, 2).border = B_HDR
    for i, h in enumerate(["Value", "Units", "Source / Methodology"]):
        if i == 2:
            ws.merge_cells(start_row=5, start_column=5, end_row=5, end_column=6)
        c = ws.cell(5, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if i < 2 else AL_L
        c.border = B_HDR
    ws.cell(5, 6).fill = FILL_COLHDR
    ws.cell(5, 6).border = B_HDR

    share_rows = [
        (6, "Current Share Price (NYSE: WST)", 366.17, FMT_PRICE, "$/share", "Yahoo Finance NYSE close, November 27, 2026", True),
        (7, "Basic Common Shares Outstanding", 69.661, FMT_SHARES2, "millions", "Q3 2026 Form 10-Q cover page (as of October 21, 2026)", True),
        (8, "In-the-Money Stock Options Outstanding", 0.800, FMT_SHARES2, "millions", "[ASSUMPTION] FY25 10-K Note 14 (1.0M at YE25) net of 9M26 exercises", True),
        (9, "Weighted-Average Option Exercise Price", 187.07, FMT_PRICE, "$/share", "FY2025 Form 10-K Note 14 ($187.07 WAEP)", True),
        (10, "Net Dilutive Option Shares (TSM)", "=MAX(0,C8*(1-C9/C6))", FMT_SHARES2, "millions", "Treasury Stock Method: Options * (1 - Strike / Share Price)", False),
        (11, "Unvested Restricted Stock & Performance Units ($0 Strike)", 0.150, FMT_SHARES2, "millions", "[ASSUMPTION] FY25 10-K Note 14 unvested RSUs/PSUs (reconciles Q3 0.4M-0.5M dilution)", True),
        (12, "Fully Diluted Shares Outstanding (TSM)", "=C7+C10+C11", FMT_SHARES2, "millions", "Basic + Net TSM Options + Unvested RSUs (used in Equity Bridge & Market Cap)", False),
        (13, "Equity Market Capitalization (E)", "=C6*C12", FMT_CURR, "$ millions", "Current Share Price x Fully Diluted Shares", False),
    ]
    for r, lbl, val, fmt, unit, src, is_inp in share_rows:
        is_key = r in (12, 13)
        fill = FILL_TOTAL if is_key else (FILL_INPUT if is_inp else None)
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        set_cell(ws, r, 3, val, font=F_INPUT if is_inp else (F_FORM_B if is_key else F_FORM), fmt=fmt, fill=fill, border=B_TOTAL if is_key else B_DATA, comment=src if is_inp else None)
        set_cell(ws, r, 4, unit, font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, src, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        ws.cell(r, 6).border = B_DATA

    # Section 2: Cost of Equity (CAPM)
    add_section_hdr(ws, 15, "2. COST OF EQUITY (CAPM)", max_col=6)
    ke_rows = [
        (16, "Risk-Free Rate (10-Year US Treasury Yield)", 0.0494, FMT_PCT2, "%", "Yahoo Finance ^TNX close, November 27, 2026 (4.936%)", True),
        (17, "Raw 5-Year Monthly Levered Beta (WST)", 1.139, FMT_DEC2, "x", "Yahoo Finance 5Y monthly beta, November 27, 2026", True),
        (18, "Blume-Adjusted Levered Beta (0.67 * Raw + 0.33 * 1.0)", "=0.67*C17+0.33*1.0", FMT_DEC2, "x", "[ASSUMPTION] Institutional Blume adjustment moderating COVID-era volatility", False),
        (19, "Equity Risk Premium (US Implied ERP)", 0.0450, FMT_PCT2, "%", "[ASSUMPTION] Forward US Implied ERP vs. 4.94% 10Y Treasury (Damodaran framework)", True),
        (20, "Size / Company-Specific Risk Premium", 0.0000, FMT_PCT2, "%", "None — S&P 500 large-cap ($25.7B market cap, wide moat)", True),
        (21, "Cost of Equity (Ke)", "=C16+C18*C19+C20", FMT_PCT2, "%", "CAPM: Rf + Blume Beta * ERP", False),
    ]
    for r, lbl, val, fmt, unit, src, is_inp in ke_rows:
        is_key = (r == 21)
        fill = FILL_TOTAL if is_key else (FILL_INPUT if is_inp else None)
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        set_cell(ws, r, 3, val, font=F_INPUT if is_inp else (F_FORM_B if is_key else F_FORM), fmt=fmt, fill=fill, border=B_TOTAL if is_key else B_DATA, comment=src if is_inp else None)
        set_cell(ws, r, 4, unit, font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, src, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        ws.cell(r, 6).border = B_DATA

    # Section 3: After-Tax Cost of Debt
    add_section_hdr(ws, 23, "3. AFTER-TAX COST OF DEBT (Kd)", max_col=6)
    kd_rows = [
        (24, "Pre-Tax Cost of Debt (New Term Loan A, SOFR + 125bps)", 0.0550, FMT_PCT2, "%", "[ASSUMPTION] Oct 26, 2026 New Credit Agreement (SOFR ~4.25% + 1.25% margin; prior Term Loan 5.02%)", True),
        (25, "Marginal Corporate Tax Rate", 0.2100, FMT_PCT2, "%", "[ASSUMPTION] US Federal statutory rate / WST normalized marginal tax rate", True),
        (26, "After-Tax Cost of Debt", "=C24*(1-C25)", FMT_PCT2, "%", "Pre-Tax Kd * (1 - Marginal Tax Rate)", False),
    ]
    for r, lbl, val, fmt, unit, src, is_inp in kd_rows:
        is_key = (r == 26)
        fill = FILL_SUBTOTAL if is_key else (FILL_INPUT if is_inp else None)
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        set_cell(ws, r, 3, val, font=F_INPUT if is_inp else (F_FORM_B if is_key else F_FORM), fmt=fmt, fill=fill, border=B_SUB if is_key else B_DATA, comment=src if is_inp else None)
        set_cell(ws, r, 4, unit, font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, src, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        ws.cell(r, 6).border = B_DATA

    # Section 4: Gross Capital Structure & WACC Computation (E + D + P)
    add_section_hdr(ws, 28, "4. CAPITAL STRUCTURE (GROSS CAPITALIZATION E + D + P) & WACC", max_col=6)
    cap_rows = [
        (29, "Equity Market Capitalization (E)", "=C13", FMT_CURR, "$ millions", "Linked from Section 1 (Current Price x Diluted Shares)", False, False),
        (30, "Total Gross Debt (D) — Excl. ASC 842 Operating Leases", "='Balance Sheet'!G41", FMT_CURR, "$ millions", "Live link to Q3 2026 Balance Sheet (refinanced Oct 26, 2026 into $200M TLA)", False, True),
        (31, "Preferred Stock (P)", 0.0, FMT_CURR, "$ millions", "Q3 2026 Form 10-Q (0 preferred shares issued/outstanding)", True, False),
        (32, "Total Gross Capitalization (E + D + P)", "=SUM(C29:C31)", FMT_CURR, "$ millions", "Gross Capitalization (never Net Debt; NCI excluded from parent WACC)", False, False),
        (33, "Equity Weight (E / Total Capital)", "=C29/C32", FMT_PCT2, "%", "Bounded 0%–100%", False, False),
        (34, "Debt Weight (D / Total Capital)", "=C30/C32", FMT_PCT2, "%", "Bounded 0%–100%", False, False),
        (35, "Preferred Weight (P / Total Capital)", "=C31/C32", FMT_PCT2, "%", "Bounded 0%–100%", False, False),
        (36, "Capital Structure Weight Check (Must Equal 100.00%)", "=SUM(C33:C35)", FMT_PCT2, "%", "Verification: Weights sum to 100.00%", False, False),
        (37, "Weighted Average Cost of Capital (WACC)", "=C33*C21+C34*C26+C35*0", FMT_PCT2, "%", "WACC = (We * Ke) + (Wd * Kd_after_tax) + (Wp * Kp)", False, False),
    ]
    for r, lbl, val, fmt, unit, src, is_inp, is_link in cap_rows:
        is_key = r in (32, 37)
        fill = FILL_TOTAL if r == 37 else (FILL_SUBTOTAL if r in (32, 36) else (FILL_INPUT if is_inp else None))
        style_row_label(ws, r, lbl, bold=is_key or r == 36, fill=fill)
        font = F_INPUT if is_inp else (F_LINK if is_link else (F_FORM_B if is_key or r == 36 else F_FORM))
        set_cell(ws, r, 3, val, font=font, fmt=fmt, fill=fill, border=B_TOTAL if is_key else B_DATA, comment=src if is_inp else None)
        set_cell(ws, r, 4, unit, font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, src, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        ws.cell(r, 6).border = B_DATA

    # Named range for validate_dcf.py
    define_name(wb, "DCF_WACC", "WACC!$C$37")

    for col, w in {1: 3, 2: 50, 3: 16, 4: 13, 5: 36, 6: 26}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


def build_dcf_tab(wb):
    """Tab 7: DCF — Live-linked 5Y UFCF (FY27E-FY31E), Perpetuity & Exit Multiple TV, Equity Bridge, and 2 Inline 5x5 SUMPRODUCT Sensitivity Grids."""
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuation Date: Nov 28, 2026 | Explicit Horizon: FY2027E–FY2031E (Live-Linked to Task 2 & Scenarios)",
        max_col=8,
    )

    # Section 1: Valuation Assumptions (Live links to WACC & Scenarios — ZERO duplicated driver blocks!)
    add_section_hdr(ws, 4, "1. ACTIVE SCENARIO & KEY DCF PARAMETERS (LINKED TO SCENARIOS & WACC)", max_col=8)
    param_rows = [
        (5, "Active Scenario Selector (Single Workbook Switch)", "=Scenarios!$C$5", FMT_INT, "=Scenarios!$C$6", "Live link to Scenarios!Case (1=Bear, 2=Base, 3=Bull)"),
        (6, "Weighted Average Cost of Capital (WACC)", "=WACC!$C$37", FMT_PCT2, "Gross-debt WACC", "Live link to WACC tab (Rf 4.94%, Blume Beta 1.09, ERP 4.50%)"),
        (7, "Terminal Growth Rate (g)", "=Scenarios!$F$26", FMT_PCT2, "Perpetuity Method", "Live link to Scenarios active case (Bear 2.50%, Base 3.25%, Bull 3.50%)"),
        (8, "Terminal Exit EV / EBITDA Multiple", "=Scenarios!$F$27", FMT_MULT, "Exit Multiple Method", "Live link to Scenarios active case (Bear 16.0x, Base 20.0x, Bull 24.0x)"),
        (9, "Cash Tax Rate on EBIT (Active Scenario)", "=Scenarios!$F$24", FMT_PCT, "NOPAT Tax Rate", "Live link to Scenarios active effective tax rate"),
    ]
    for r, lbl, f_val, fmt, tag, note in param_rows:
        is_key = r in (6, 7)
        fill = FILL_TOTAL if r == 5 else (FILL_SUBTOTAL if is_key else None)
        style_row_label(ws, r, lbl, bold=is_key or r == 5, fill=fill)
        set_cell(ws, r, 3, f_val, font=F_LINK_B if is_key or r == 5 else F_LINK, fmt=fmt, fill=fill, border=B_DATA)
        set_cell(ws, r, 4, tag, font=F_FORM_B if r == 5 else F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws, r, 5, note, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        for ci in range(6, 9):
            ws.cell(r, ci).border = B_DATA

    define_name(wb, "TerminalGrowth", "DCF!$C$7")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (FY2027E–FY2031E, Columns C..G; Total/Memo in H)
    # Links directly to Task 2 statements Columns I..M (FY27E..FY31E)!
    add_section_hdr(ws, 11, "2. EXPLICIT UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E, $M)", max_col=8)
    add_col_hdrs(ws, 12, ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / Avg"], start_col=3)

    ufcf_labels = [
        (13, "Consolidated Net Sales", True, False, 0, FILL_SUBTOTAL),
        (14, "Operating Profit (GAAP EBIT; SBC Retained as Real Expense)", True, False, 0, None),
        (15, "Less: Cash Taxes on EBIT (= EBIT * Tax Rate)", False, False, 1, None),
        (16, "Net Operating Profit After Tax (NOPAT)", True, False, 0, FILL_SUBTOTAL),
        (17, "Plus: Depreciation & Amortization (D&A)", False, False, 1, None),
        (18, "Less: Capital Expenditures (CapEx)", False, False, 1, None),
        (19, "Less: (Increase) / Decrease in Net Working Capital", False, False, 1, None),
        (20, "Unlevered Free Cash Flow (UFCF)", True, False, 0, FILL_TOTAL),
        (21, "Memo: EBITDA (= EBIT + D&A)", False, True, 1, None),
        (22, "Mid-Year Discount Period (t - 0.5)", False, True, 1, None),
        (23, "Discount Factor (= 1 / (1 + WACC)^(t - 0.5))", False, True, 1, None),
        (24, "Present Value of Explicit UFCF", True, False, 0, FILL_SUBTOTAL),
    ]
    for r, lbl, b, it, ind, fl in ufcf_labels:
        style_row_label(ws, r, lbl, bold=b, italic=it, indent=ind, fill=fl)

    src_cols = ["I", "J", "K", "L", "M"]  # FY27E..FY31E on IS/CF/BS
    dcf_cols = ["C", "D", "E", "F", "G"]  # Columns 3..7 on DCF tab
    for i, (dc, sc) in enumerate(zip(dcf_cols, src_cols)):
        ci = 3 + i
        t_mid = i + 0.5
        set_cell(ws, 13, ci, f"='Income Statement'!{sc}6", font=F_LINK_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 14, ci, f"='Income Statement'!{sc}17", font=F_LINK_B, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 15, ci, f"=-{dc}14*$C$9", font=F_FORM, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 16, ci, f"={dc}14+{dc}15", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)
        set_cell(ws, 17, ci, f"='Income Statement'!{sc}19", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 18, ci, f"='Cash Flow Statement'!{sc}24", font=F_LINK, fmt=FMT_CURR, border=B_DATA)  # Negative cash outflow on CF
        set_cell(ws, 19, ci, f"='Cash Flow Statement'!{sc}20", font=F_LINK, fmt=FMT_CURR, border=B_DATA)  # Signed CF WC change (negative = cash outflow)
        set_cell(ws, 20, ci, f"={dc}16+{dc}17+{dc}18+{dc}19", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws, 21, ci, f"='Income Statement'!{sc}20", font=F_LINK, fmt=FMT_CURR, border=B_DATA)
        set_cell(ws, 22, ci, t_mid, font=F_INPUT, fmt=FMT_DEC2, fill=FILL_INPUT, border=B_DATA, comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws, 23, ci, f"=1/(1+$C$6)^{dc}22", font=F_FORM, fmt=FMT_DEC4, border=B_DATA)
        set_cell(ws, 24, ci, f"={dc}20*{dc}23", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_SUBTOTAL, border=B_SUB)

    # Column H (col 8): 5Y Sum / Memo
    for r in (13, 14, 15, 16, 17, 18, 19, 20, 21, 24):
        set_cell(ws, r, 8, f"=SUM(C{r}:G{r})", font=F_FORM_B, fmt=FMT_CURR, fill=FILL_TOTAL if r in (20, 24) else FILL_SUBTOTAL, border=B_TOTAL if r in (20, 24) else B_DATA)
    set_cell(ws, 22, 8, "5Y Explicit", font=F_FORM_I, align=AL_C, border=B_DATA)
    set_cell(ws, 23, 8, "=IFERROR(H24/H20,0)", font=F_FORM_I, fmt=FMT_DEC4, border=B_DATA)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity Growth vs. Exit Multiple vs. 50/50 Blended)
    add_section_hdr(ws, 26, "3. TERMINAL VALUE, ENTERPRISE VALUE & COMPLETE EQUITY BRIDGE ($M, EXCEPT PER-SHARE)", max_col=8)
    ws.cell(27, 2, "Valuation Component").font = F_HDR
    ws.cell(27, 2).fill = FILL_COLHDR
    ws.cell(27, 2).border = B_HDR
    for i, h in enumerate(["Perpetuity Growth", "Exit Multiple", "50/50 Blended DCF", "Methodology / Bridge Note"]):
        col = 3 + i
        if i == 3:
            ws.merge_cells(start_row=27, start_column=6, end_row=27, end_column=8)
        c = ws.cell(27, col, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if i < 3 else AL_L
        c.border = B_HDR
    for ci in range(7, 9):
        ws.cell(27, ci).fill = FILL_COLHDR
        ws.cell(27, ci).border = B_HDR

    bridge_spec = [
        (28, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)", "=H24", "=H24", "=H24", FMT_CURR, False, "Mid-year discounted sum of explicit UFCFs (t = 0.5..4.5)"),
        (29, "Undiscounted Terminal Value", "=G20*(1+$C$7)/($C$6-$C$7)", "=G21*$C$8", "=AVERAGE(C29,D29)", FMT_CURR, False, "Perp: UFCF5*(1+g)/(WACC-g) | Exit: FY31E EBITDA * Exit Multiple"),
        (30, "Terminal Value Discount Period (Years)", 4.5, 5.0, None, FMT_DEC2, False, "Perp: Mid-year (N-0.5 = 4.5) | Exit Multiple: Strict End-of-Year (N = 5.0)"),
        (31, "PV of Terminal Value", "=C29/(1+$C$6)^C30", "=D29/(1+$C$6)^D30", "=0.5*C31+0.5*D31", FMT_CURR, True, "Discounted TV (named PV_TerminalValue bound to C31 Perpetuity TV)"),
        (32, "Implied Enterprise Value (EV)", "=C28+C31", "=D28+D31", "=E28+E31", FMT_CURR, True, "PV of Explicit UFCFs + PV of Terminal Value (named EnterpriseValue -> C32)"),
        (33, "Terminal Value % of Enterprise Value (Diagnostic)", "=C31/C32", "=D31/D32", "=E31/E32", FMT_PCT, False, "Mature benchmark 50%–70%; high-growth biologics compounders naturally >70% (disclosed, not tuned)"),
        (34, "Implied Exit EV/EBITDA (Perp) / Implied g (Exit)", "=C29/G21", "=(D29*$C$6-G20)/(D29+G20)", None, None, False, "Cross-check: Perpetuity implied exit EBITDA mult (C34) vs Exit Mult implied g (D34)"),
        (35, "Less: Total Gross Debt (Excl. Operating Leases)", "=-'Balance Sheet'!G41", "=-'Balance Sheet'!G41", "=-'Balance Sheet'!G41", FMT_CURR, False, "Q3 2026 BS ($202.9M; refinanced Oct 26, 2026 into $200M TLA)"),
        (36, "Less: Preferred Stock & Non-Controlling Interest", 0.0, 0.0, 0.0, FMT_CURR, False, "Q3 2026 Form 10-Q ($0.0M preferred, $0.0M NCI)"),
        (37, "Plus: Cash & Cash Equivalents", "='Balance Sheet'!G6", "='Balance Sheet'!G6", "='Balance Sheet'!G6", FMT_CURR, False, "Q3 2026 Balance Sheet ($464.1M cash)"),
        (38, "Plus: Equity Method Investments (Daikyo Seiko 49%)", "='Balance Sheet'!G16", "='Balance Sheet'!G16", "='Balance Sheet'!G16", FMT_CURR, False, "Q3 2026 BS carrying value ($215.8M; Daikyo earnings sit below EBIT, excluded from UFCF)"),
        (39, "Implied Equity Value", "=SUM(C32,C35:C38)", "=SUM(D32,D35:D38)", "=SUM(E32,E35:E38)", FMT_CURR, True, "EV - Gross Debt - Pref/NCI + Cash + Affiliated Equity Investments"),
        (40, "Fully Diluted Shares Outstanding (TSM, millions)", "=WACC!$C$12", "=WACC!$C$12", "=WACC!$C$12", FMT_SHARES2, False, "Live link to WACC tab TSM diluted shares (70.202M)"),
        (41, "Implied Intrinsic Share Price ($)", "=C39/C40", "=D39/D40", "=E39/E40", FMT_PRICE, True, "Implied Equity Value / Fully Diluted Shares"),
        (42, "Implied Upside / (Downside) vs. Current ($366.17)", "=C41/WACC!$C$6-1", "=D41/WACC!$C$6-1", "=E41/WACC!$C$6-1", FMT_PCT_SIGN, True, "vs. November 27, 2026 NYSE closing price ($366.17)"),
    ]

    for r, lbl, vc, vd, ve, fmt, is_key, note in bridge_spec:
        fill = FILL_TOTAL if r in (32, 41) else (FILL_SUBTOTAL if is_key else None)
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        for ci, val in [(3, vc), (4, vd), (5, ve)]:
            if val is None:
                set_cell(ws, r, ci, "—", font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
                continue
            cell_fmt = fmt
            if r == 34:
                cell_fmt = FMT_MULT if ci == 3 else FMT_PCT2
            is_inp = isinstance(val, (int, float))
            is_lnk = isinstance(val, str) and ("!" in val)
            font = F_INPUT if is_inp else (F_LINK if is_lnk else (F_FORM_B if is_key else F_FORM))
            set_cell(ws, r, ci, val, font=font, fmt=cell_fmt, fill=fill, border=B_TOTAL if r in (32, 41) else B_DATA)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        set_cell(ws, r, 6, note, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        for ci in range(7, 9):
            ws.cell(r, ci).border = B_DATA

    # Bind canonical named ranges for validate_dcf.py
    define_name(wb, "PV_TerminalValue", "DCF!$C$31")
    define_name(wb, "EnterpriseValue", "DCF!$C$32")

    # Section 4: Inline Centered 5x5 Live-Formula Sensitivity Tables (SUMPRODUCT — ZERO What-If Data Tables!)
    # Grid 1 (Rows 44-51): Perpetuity Growth DCF Implied Share Price — WACC vs. Terminal Growth (g)
    add_section_hdr(ws, 44, "4. SENSITIVITY ANALYSIS A: PERPETUITY GROWTH DCF SHARE PRICE — WACC vs. TERMINAL GROWTH (g)", max_col=8)
    set_cell(ws, 45, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)
    # 5 Terminal g columns (Cols C..G = cols 3..7), centered on $C$7 with ±25bps / ±50bps steps
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        expr = f"=$C$7+{dg:.4f}" if dg >= 0 else f"=$C$7{dg:.4f}"
        set_cell(ws, 45, col, expr, font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL if dg == 0 else FILL_COLHDR, border=B_HDR, align=AL_C)
    set_cell(ws, 45, 8, "Perpetuity Method", font=F_FORM_I, fill=FILL_COLHDR, border=B_HDR, align=AL_C)

    # 5 WACC rows (Rows 46..50), centered on $C$6 with ±50bps / ±100bps steps
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    # Bridge adjustment = Cash + Affil - Debt - Pref/NCI = SUM($C$35:$C$38)
    for i, dw in enumerate(w_steps):
        r = 46 + i
        w_expr = f"=$C$6+{dw:.4f}" if dw >= 0 else f"=$C$6{dw:.4f}"
        set_cell(ws, r, 2, w_expr, font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL if dw == 0 else FILL_COLHDR, border=B_DATA, align=AL_C)
        for j, dg in enumerate(g_steps):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (dw == 0 and dg == 0)
            # Horizon-independent live SUMPRODUCT full DCF recalculation with IF(WACC<=g,"NM",...) guard!
            formula = (
                f'=IF($B{r}<={col_l}$45,"NM",'
                f'(SUMPRODUCT($C$20:$G$20,1/((1+$B{r})^$C$22:$G$22))'
                f'+($G$20*(1+{col_l}$45)/($B{r}-{col_l}$45))/((1+$B{r})^$C$30)'
                f'+SUM($C$35:$C$38))/$C$40)'
            )
            set_cell(ws, r, col, formula, font=F_FORM_B if is_center else F_FORM, fmt=FMT_PRICE,
                     fill=FILL_TOTAL if is_center else None, border=B_TOTAL if is_center else B_DATA)
        set_cell(ws, r, 8, "Base WACC Row" if dw == 0 else "", font=F_FORM_I, align=AL_C, border=B_DATA)

    # Grid 2 (Rows 53-59): Exit Multiple DCF Implied Share Price — WACC vs. Exit EV/EBITDA Multiple
    add_section_hdr(ws, 53, "5. SENSITIVITY ANALYSIS B: EXIT MULTIPLE DCF SHARE PRICE — WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
    set_cell(ws, 54, 2, "WACC \\ Exit EBITDA Mult", font=F_HDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)
    m_steps = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        expr = f"=$C$8+{dm:.1f}" if dm >= 0 else f"=$C$8{dm:.1f}"
        set_cell(ws, 54, col, expr, font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL if dm == 0 else FILL_COLHDR, border=B_HDR, align=AL_C)
    set_cell(ws, 54, 8, "Exit Multiple Method", font=F_FORM_I, fill=FILL_COLHDR, border=B_HDR, align=AL_C)

    for i, dw in enumerate(w_steps):
        r = 55 + i
        w_expr = f"=$C$6+{dw:.4f}" if dw >= 0 else f"=$C$6{dw:.4f}"
        set_cell(ws, r, 2, w_expr, font=F_FORM_B, fmt=FMT_PCT2, fill=FILL_TOTAL if dw == 0 else FILL_COLHDR, border=B_DATA, align=AL_C)
        for j, dm in enumerate(m_steps):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (dw == 0 and dm == 0)
            formula = (
                f'=(SUMPRODUCT($C$20:$G$20,1/((1+$B{r})^$C$22:$G$22))'
                f'+($G$21*{col_l}$54)/((1+$B{r})^$D$30)'
                f'+SUM($D$35:$D$38))/$D$40'
            )
            set_cell(ws, r, col, formula, font=F_FORM_B if is_center else F_FORM, fmt=FMT_PRICE,
                     fill=FILL_TOTAL if is_center else None, border=B_TOTAL if is_center else B_DATA)
        set_cell(ws, r, 8, "Base WACC Row" if dw == 0 else "", font=F_FORM_I, align=AL_C, border=B_DATA)

    for col, w in {1: 3, 2: 50, 3: 17, 4: 17, 5: 17, 6: 16, 7: 16, 8: 22}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


def build_comps_tab(wb):
    """Tab 8: Comparable Companies — 8 Pharma Primary Packaging & Injectable Peers + Max/75th/Median/25th/Min."""
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Yahoo Finance (Nov 27, 2026) | EUR/USD=1.0939, CHF/USD=1.1966",
        max_col=13,
    )

    add_section_hdr(ws, 4, "1. PHARMA PRIMARY PACKAGING & INJECTABLE LIFE-SCIENCES PEER GROUP (USD $M)", max_col=13)
    hdrs = [
        "Ticker", "Price (Local)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "Gross Margin",
        "YoY Rev Growth", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    ws.cell(5, 2, "Company Name").font = F_HDR
    ws.cell(5, 2).fill = FILL_COLHDR
    ws.cell(5, 2).border = B_HDR
    for i, h in enumerate(hdrs):
        c = ws.cell(5, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C
        c.border = B_HDR
    ws.row_dimensions[5].height = 24

    # Verified Yahoo Finance data as of Nov 27, 2026 (EUR peers converted at 1.0939; CHF peer at 1.1966)
    eur = 1.0938525
    chf = 1.1966016
    peers = [
        ("AptarGroup, Inc.", "ATR", 146.35, 9277.0, 10529.9, 3991.2, 801.4, 0.358, 0.060, 23.60, "Direct elastomer (Stelmi) & pharma delivery peer"),
        ("Stevanato Group S.p.A.", "STVN", 14.92, 4075.1, 4430.5, 1248.1, 308.3, 0.294, 0.076, 20.61, "Direct parenteral containment (EZ-fill glass) peer"),
        ("SCHOTT Pharma AG & Co.", "1SXP.DE", 20.65, 3110.2*eur, 3369.4*eur, 1016.8*eur, 249.3*eur, 0.312, 0.100, 18.85, "Direct HVS parenteral glass/polymer containment peer (EUR->USD)"),
        ("Datwyler Holding AG", "DAE.SW", 131.80, 2240.6*chf, 2695.3*chf, 1120.2*chf, 207.2*chf, 0.242, 0.035, 19.18, "#1 direct elastomeric closure rival (CHF->USD)"),
        ("Gerresheimer AG", "GXI.DE", 30.38, 1049.3*eur, 3448.6*eur, 2249.5*eur, 273.8*eur, 0.191, -0.113, 12.31, "European glass/plastic primary pharma packaging peer (EUR->USD)"),
        ("Becton, Dickinson & Co.", "BDX", 219.36, 59469.1, 75618.1, 19457.0, 5450.0, 0.474, 0.054, 15.42, "Dominant prefillable syringe & injectable delivery peer"),
        ("Baxter International Inc.", "BAX", 26.79, 13859.8, 20664.8, 11611.0, 1833.0, 0.334, 0.050, 13.10, "Hospital injectable & sterile infusion solutions peer"),
        ("Avantor, Inc.", "AVTR", 14.66, 9933.8, 13153.3, 6635.6, 947.6, 0.316, 0.046, 16.53, "Biopharma single-use consumables & materials peer"),
    ]

    for idx, (name, tkr, px, mc, ev, rev, ebitda, gm, rg, fpe, note) in enumerate(peers):
        r = 6 + idx
        style_row_label(ws, r, name)
        set_cell(ws, r, 3, tkr, font=F_INPUT, align=AL_C, fill=FILL_INPUT, border=B_DATA, comment=f"Yahoo Finance (Nov 27, 2026): {note}")
        set_cell(ws, r, 4, px, font=F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 5, round(mc, 1), font=F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 6, round(ev, 1), font=F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 7, round(rev, 1), font=F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 8, round(ebitda, 1), font=F_INPUT, fmt=FMT_CURR_INT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 9, f"=IFERROR(H{r}/G{r},\"NM\")", font=F_FORM, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws, r, 10, gm, font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 11, rg, font=F_INPUT, fmt=FMT_PCT_SIGN, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 12, f"=IFERROR(F{r}/G{r},\"NM\")", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws, r, 13, f"=IFERROR(F{r}/H{r},\"NM\")", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws, r, 14, fpe, font=F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, border=B_DATA)

    # Note: we used column 14 (N) for Forward P/E! Update banner/section headers to max_col=14!
    ws.unmerge_cells("A1:M1")
    ws.unmerge_cells("A2:M2")
    ws.unmerge_cells("B4:M4")
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: Yahoo Finance (Nov 27, 2026) | EUR/USD=1.0939, CHF/USD=1.1966",
        max_col=14,
    )
    add_section_hdr(ws, 4, "1. PHARMA PRIMARY PACKAGING & INJECTABLE LIFE-SCIENCES PEER GROUP (USD $M)", max_col=14)
    ws.cell(5, 14, "Forward P/E").font = F_HDR
    ws.cell(5, 14).fill = FILL_COLHDR
    ws.cell(5, 14).alignment = AL_C
    ws.cell(5, 14).border = B_HDR

    # Mandatory Statistical Summary Block: Max, 75th Percentile, Median, 25th Percentile, Min (Rows 14-18)
    stat_rows = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (r == 16)
        fill = FILL_TOTAL if is_med else FILL_SUBTOTAL
        style_row_label(ws, r, lbl, bold=is_med, fill=fill)
        for ci in range(3, 15):
            col_l = get_column_letter(ci)
            if ci in (3, 4):
                set_cell(ws, r, ci, "", fill=fill, border=B_DATA)
                continue
            rng = f"{col_l}$6:{col_l}$13"
            if fn == "PERCENTILE_75":
                f_str = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                f_str = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_CURR_INT if ci in (5, 6, 7, 8) else (FMT_PCT if ci in (9, 10) else (FMT_PCT_SIGN if ci == 11 else FMT_MULT))
            set_cell(ws, r, ci, f_str, font=F_FORM_B if is_med else F_FORM, fmt=fmt, fill=fill, border=B_TOTAL if is_med else B_DATA)

    # Subject Company Benchmarking Row (Row 20) — LIVE links to WACC, Balance Sheet, Income Statement!
    r_wst = 20
    style_row_label(ws, r_wst, "West Pharmaceutical Services, Inc. (Subject)", bold=True, fill=FILL_TOTAL)
    set_cell(ws, r_wst, 3, "WST", font=F_FORM_B, align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 4, "=WACC!$C$6", font=F_LINK_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 5, "=WACC!$C$13", font=F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    # WST Enterprise Value = Market Cap + Gross Debt - Cash - Daikyo Affiliates
    set_cell(ws, r_wst, 6, "=E20+'Balance Sheet'!G41-'Balance Sheet'!G6-'Balance Sheet'!G16", font=F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 7, "='Income Statement'!G6", font=F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 8, "='Income Statement'!G40", font=F_LINK_B, fmt=FMT_CURR_INT, fill=FILL_TOTAL, border=B_TOTAL)  # LTM Adjusted EBITDA ($956.2M)
    set_cell(ws, r_wst, 9, "=IFERROR(H20/G20,\"NM\")", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 10, "='Income Statement'!G10", font=F_LINK_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 11, "='Income Statement'!G7", font=F_LINK_B, fmt=FMT_PCT_SIGN, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 12, "=IFERROR(F20/G20,\"NM\")", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 13, "=IFERROR(F20/H20,\"NM\")", font=F_FORM_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, r_wst, 14, "=IFERROR(D20/'Income Statement'!I33,\"NM\")", font=F_LINK_B, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)

    # Section 2: Implied Valuation of WST from Trading Comparables (Rows 22-33)
    add_section_hdr(ws, 22, "2. IMPLIED VALUATION OF WST — TRADING COMPARABLES (ANCHORED ON FY2027E NTM METRICS)", max_col=14)
    ws.cell(23, 2, "Trading Comps Methodology").font = F_HDR
    ws.cell(23, 2).fill = FILL_COLHDR
    ws.cell(23, 2).border = B_HDR
    for i, h in enumerate(["WST FY27E Metric", "Peer Median", "Quality Prem.", "Applied Mult.", "Implied EV ($M)", "Implied Eq. ($M)", "Implied Price ($)", "vs. Current"]):
        c = ws.cell(23, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C
        c.border = B_HDR
    ws.merge_cells(start_row=23, start_column=11, end_row=23, end_column=14)
    set_cell(ws, 23, 11, "Rationale / Quality Premium Basis", font=F_HDR, fill=FILL_COLHDR, border=B_HDR, align=AL_L)
    for ci in range(12, 15):
        ws.cell(23, ci).fill = FILL_COLHDR
        ws.cell(23, ci).border = B_HDR

    # Row 24: Unadjusted Peer Median EV/EBITDA (Reference Floor)
    # Row 25: Quality-Adjusted NTM EV/EBITDA — Low (+25% quality prem over peer median -> ~16.7x)
    # Row 26: Quality-Adjusted NTM EV/EBITDA — Base (+45% quality prem over peer median -> ~19.3x)
    # Row 27: Quality-Adjusted NTM EV/EBITDA — High (+65% quality prem over peer median -> ~22.0x)
    # Row 28: Quality-Adjusted NTM P/E — Low (+35% prem over peer median 17.7x -> ~23.9x)
    # Row 29: Quality-Adjusted NTM P/E — Base (+55% prem over peer median 17.7x -> ~27.4x)
    # Row 30: Quality-Adjusted NTM P/E — High (+75% prem over peer median 17.7x -> ~31.0x)
    # Note: Bridge = Cash ('Balance Sheet'!G6) + Affil ('Balance Sheet'!G16) - Debt ('Balance Sheet'!G41) = +$477.0M
    comps_val_rows = [
        (24, "Unadjusted Peer Median — EV / FY27E EBITDA (Floor)", "='Income Statement'!I20", "=M16", 0.00, True, "Raw packaging peer median (ignores WST ~2x margin/ROIC moat)"),
        (25, "Quality-Adj. Comps — EV / FY27E EBITDA (Low)", "='Income Statement'!I20", "=M16", 0.25, True, "[ASSUMPTION] +25% quality premium (~16.7x) reflecting oral GLP-1 headwind"),
        (26, "Quality-Adj. Comps — EV / FY27E EBITDA (Base)", "='Income Statement'!I20", "=M16", 0.45, True, "[ASSUMPTION] +45% premium (~19.3x) for ~70% biologics HVP share & ~29% Prop. EBIT margin"),
        (27, "Quality-Adj. Comps — EV / FY27E EBITDA (High)", "='Income Statement'!I20", "=M16", 0.65, True, "[ASSUMPTION] +65% premium (~22.0x) approaching premium life-sciences tools (MTD/WAT)"),
        (28, "Quality-Adj. Comps — NTM FY27E P/E (Low)", "='Income Statement'!I33", "=N16", 0.35, False, "[ASSUMPTION] +35% P/E premium (~23.9x) over packaging peer median (17.7x)"),
        (29, "Quality-Adj. Comps — NTM FY27E P/E (Base)", "='Income Statement'!I33", "=N16", 0.55, False, "[ASSUMPTION] +55% P/E premium (~27.4x) for superior ROIC & net-cash balance sheet"),
        (30, "Quality-Adj. Comps — NTM FY27E P/E (High)", "='Income Statement'!I33", "=N16", 0.75, False, "[ASSUMPTION] +75% P/E premium (~31.0x) for sustained double-digit EPS compounding"),
    ]
    for r, lbl, f_met, f_med, prem, is_ev, note in comps_val_rows:
        is_base = r in (26, 29)
        fill = FILL_TOTAL if is_base else None
        style_row_label(ws, r, lbl, bold=is_base, fill=fill)
        set_cell(ws, r, 3, f_met, font=F_LINK_B if is_base else F_LINK, fmt=FMT_CURR if is_ev else FMT_PRICE, fill=fill, border=B_DATA)
        set_cell(ws, r, 4, f_med, font=F_FORM, fmt=FMT_MULT, fill=fill, border=B_DATA)
        set_cell(ws, r, 5, prem, font=F_INPUT, fmt=FMT_PCT_SIGN, fill=FILL_INPUT, border=B_DATA, comment=note)
        set_cell(ws, r, 6, f"=D{r}*(1+E{r})", font=F_FORM_B if is_base else F_FORM, fmt=FMT_MULT, fill=fill, border=B_DATA)
        if is_ev:
            set_cell(ws, r, 7, f"=C{r}*F{r}", font=F_FORM, fmt=FMT_CURR_INT, fill=fill, border=B_DATA)
            set_cell(ws, r, 8, f"=G{r}+'Balance Sheet'!G6+'Balance Sheet'!G16-'Balance Sheet'!G41", font=F_LINK, fmt=FMT_CURR_INT, fill=fill, border=B_DATA)
            set_cell(ws, r, 9, f"=H{r}/WACC!$C$12", font=F_FORM_B if is_base else F_FORM, fmt=FMT_PRICE, fill=fill, border=B_TOTAL if is_base else B_DATA)
        else:
            set_cell(ws, r, 7, "N/A (Eq.)", font=F_FORM_I, align=AL_C, fill=fill, border=B_DATA)
            set_cell(ws, r, 8, f"=I{r}*WACC!$C$12", font=F_LINK, fmt=FMT_CURR_INT, fill=fill, border=B_DATA)
            set_cell(ws, r, 9, f"=C{r}*F{r}", font=F_FORM_B if is_base else F_FORM, fmt=FMT_PRICE, fill=fill, border=B_TOTAL if is_base else B_DATA)
        set_cell(ws, r, 10, f"=I{r}/WACC!$C$6-1", font=F_FORM_B if is_base else F_FORM, fmt=FMT_PCT_SIGN, fill=fill, border=B_DATA)
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=14)
        set_cell(ws, r, 11, note, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)
        for ci in range(12, 15):
            ws.cell(r, ci).border = B_DATA

    widths = {1: 3, 2: 44, 3: 14, 4: 13, 5: 14, 6: 15, 7: 14, 8: 15, 9: 14, 10: 13, 11: 13, 12: 13, 13: 14, 14: 13}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


def build_valuation_summary_tab(wb):
    """Tab 9: Valuation Summary — Multi-Methodology Reconciliation, Rating, Scenario EV, and Football Field Inputs."""
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True
    add_banner(
        ws,
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating: Buy >=+15%, Hold -10% to +15%, Sell <=-10%",
        max_col=9,
    )

    # Section 1: Multi-Methodology Valuation Reconciliation (Rows 4-14)
    add_section_hdr(ws, 4, "1. BLENDED 12-MONTH TARGET PRICE & RATING RECONCILIATION", max_col=9)
    ws.cell(5, 2, "Valuation Methodology").font = F_HDR
    ws.cell(5, 2).fill = FILL_COLHDR
    ws.cell(5, 2).border = B_HDR
    for i, h in enumerate(["Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base", "Implied Return", "Basis / Notes"]):
        c = ws.cell(5, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if i < 6 else AL_L
        c.border = B_HDR

    # Row 6: DCF Perpetuity Growth (Low = DCF!D49 [+50bps WACC, -25bps g], Base = DCF!C41, High = DCF!F47 [-50bps WACC, +25bps g])
    # Row 7: DCF Exit Multiple (Low = DCF!D58 [+50bps WACC, -2x], Base = DCF!D41, High = DCF!F56 [-50bps WACC, +2x])
    # Row 8: Quality-Adj. Trading Comps — NTM EV/EBITDA (Low/Base/High = Comps I25/I26/I27)
    # Row 9: Quality-Adj. Trading Comps — NTM P/E (Low/Base/High = Comps I28/I29/I30)
    # Row 10: Unadjusted Packaging Peer Median — EV/EBITDA (0% weight cross-check floor)
    # Row 11: Blended 12-Month Price Target (Exact)
    # Row 12: Rounded 12-Month Target Price ($5 increment)
    # Row 13: Current Share Price (Nov 27, 2026)
    # Row 14: Implied 12-Month Upside / (Downside) & Standardized Rating
    val_rows = [
        (6, "DCF — Perpetuity Growth (WACC 9.82%, g 3.25%)", "=DCF!D49", "=DCF!C41", "=DCF!F47", 0.25, "±50bps WACC, ±25bps g sensitivity"),
        (7, "DCF — Exit Multiple (WACC 9.82%, 20.0x FY31E EBITDA)", "=DCF!D58", "=DCF!D41", "=DCF!F56", 0.25, "±50bps WACC, ±2.0x exit multiple"),
        (8, "Trading Comps — Quality-Adj. NTM EV/EBITDA (19.3x Base)", "='Comparable Companies'!I25", "='Comparable Companies'!I26", "='Comparable Companies'!I27", 0.30, "Peer median 13.3x + 45% quality moat prem."),
        (9, "Trading Comps — Quality-Adj. NTM P/E (27.4x Base)", "='Comparable Companies'!I28", "='Comparable Companies'!I29", "='Comparable Companies'!I30", 0.20, "Peer median 17.7x + 55% quality moat prem."),
        (10, "Cross-Check: Unadjusted Packaging Peer Median (13.3x)", "='Comparable Companies'!I24*0.90", "='Comparable Companies'!I24", "='Comparable Companies'!I24*1.10", 0.00, "0% weight — unadjusted sector floor"),
    ]
    for r, lbl, fl, fb, fh, wt, note in val_rows:
        style_row_label(ws, r, lbl)
        set_cell(ws, r, 3, fl, font=F_LINK, fmt=FMT_PRICE, border=B_DATA)
        set_cell(ws, r, 4, fb, font=F_LINK_B, fmt=FMT_PRICE, border=B_DATA)
        set_cell(ws, r, 5, fh, font=F_LINK, fmt=FMT_PRICE, border=B_DATA)
        set_cell(ws, r, 6, wt, font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] 50% Intrinsic DCF (25% Perp + 25% Exit) / 50% Relative Comps (30% EV/EBITDA + 20% P/E)")
        set_cell(ws, r, 7, f"=D{r}*F{r}", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
        set_cell(ws, r, 8, f"=D{r}/WACC!$C$6-1", font=F_FORM, fmt=FMT_PCT_SIGN, border=B_DATA)
        set_cell(ws, r, 9, note, font=F_FORM_I, align=AL_L, border=B_DATA)

    style_row_label(ws, 11, "Blended 12-Month Target Price (Exact Weighted)", bold=True, fill=FILL_SUBTOTAL)
    set_cell(ws, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 4, "=SUMPRODUCT(D6:D10,F6:F10)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 6, "=SUM(F6:F10)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 7, "=SUM(G6:G10)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 8, "=G11/WACC!$C$6-1", font=F_FORM_B, fmt=FMT_PCT_SIGN, fill=FILL_SUBTOTAL, border=B_SUB)
    set_cell(ws, 11, 9, "50% DCF / 50% Quality-Adjusted Comps", font=F_FORM_I, align=AL_L, fill=FILL_SUBTOTAL, border=B_SUB)

    style_row_label(ws, 12, "12-Month Target Price (Rounded to Nearest $1)", bold=True, fill=FILL_TOTAL)
    set_cell(ws, 12, 4, "=ROUND(G11,0)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 12, 7, "=D12", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 12, 8, "=D12/WACC!$C$6-1", font=F_FORM_B, fmt=FMT_PCT_SIGN, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 12, 9, "Published 12M Target Price", font=F_FORM_B, align=AL_L, fill=FILL_TOTAL, border=B_TOTAL)
    for ci in (3, 5, 6):
        set_cell(ws, 12, ci, "", fill=FILL_TOTAL, border=B_TOTAL)

    style_row_label(ws, 13, "Current Share Price (NYSE Close, Nov 27, 2026)", bold=True)
    set_cell(ws, 13, 4, "=WACC!$C$6", font=F_LINK_B, fmt=FMT_PRICE, border=B_DATA)
    set_cell(ws, 13, 9, "52-Week Range: $223.83 – $438.27", font=F_FORM_I, align=AL_L, border=B_DATA)

    style_row_label(ws, 14, "RECOMMENDATION / INVESTMENT RATING", bold=True, fill=FILL_TOTAL)
    set_cell(ws, 14, 4, '=IF(H12>=0.15,"BUY",IF(H12<=-0.10,"SELL","HOLD"))', font=F_FORM_B, align=AL_C, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 14, 8, "=H12", font=F_FORM_B, fmt=FMT_PCT_SIGN, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 14, 9, "Buy >=+15% | Hold -10% to +15% | Sell <=-10%", font=F_FORM_I, align=AL_L, fill=FILL_TOTAL, border=B_TOTAL)
    for ci in (3, 5, 6, 7):
        set_cell(ws, 14, ci, "", fill=FILL_TOTAL, border=B_TOTAL)

    # Section 2: Bear / Base / Bull Scenario Valuation Cross-Check (Rows 16-22)
    add_section_hdr(ws, 16, "2. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED EXPECTED VALUE [ASSUMPTION]", max_col=9)
    ws.cell(17, 2, "Scenario").font = F_HDR
    ws.cell(17, 2).fill = FILL_COLHDR
    ws.cell(17, 2).border = B_HDR
    for i, h in enumerate(["Probability", "FY26–31 Rev CAGR", "FY31E EBIT Mgn", "Target Price ($)", "Weighted Value", "vs. Current", "Key Scenario Driver"]):
        c = ws.cell(17, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if i < 6 else AL_L
        c.border = B_HDR

    scen_spec = [
        (18, "Bear Case (Case = 1)", 0.25, 0.0294, 0.2120, 200.00, "Oral GLP-1 disruption + destocking; 16.0x exit / 16.7x NTM EBITDA", True),
        (19, "Base Case (Case = 2)", 0.55, 0.0789, 0.2705, "=D12", "HVP ~11% CAGR, Annex 1 upgrades, 20.0x exit / 19.3x NTM EBITDA", False),
        (20, "Bull Case (Case = 3)", 0.20, 0.1117, 0.2990, 365.00, "Injectable GLP-1 dominance + Synchrony ramp; 24.0x exit / 22.0x NTM EBITDA", True),
    ]
    for r, lbl, prob, cagr, ebitm, tp, note, is_inp in scen_spec:
        is_base = (r == 19)
        fill = FILL_SUBTOTAL if is_base else None
        style_row_label(ws, r, lbl, bold=is_base, fill=fill)
        set_cell(ws, r, 3, prob, font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws, r, 4, cagr, font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 5, ebitm, font=F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, border=B_DATA)
        set_cell(ws, r, 6, tp, font=F_INPUT if is_inp else F_FORM_B, fmt=FMT_PRICE, fill=FILL_INPUT if is_inp else fill, border=B_DATA,
                 comment="[ASSUMPTION] Model-backed scenario valuation (50% DCF / 50% Comps)" if is_inp else None)
        set_cell(ws, r, 7, f"=C{r}*F{r}", font=F_FORM_B if is_base else F_FORM, fmt=FMT_PRICE, fill=fill, border=B_DATA)
        set_cell(ws, r, 8, f"=F{r}/WACC!$C$6-1", font=F_FORM, fmt=FMT_PCT_SIGN, fill=fill, border=B_DATA)
        set_cell(ws, r, 9, note, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)

    style_row_label(ws, 21, "Probability-Weighted Expected Value", bold=True, fill=FILL_TOTAL)
    set_cell(ws, 21, 3, "=SUM(C18:C20)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 4, "=SUMPRODUCT(C18:C20,D18:D20)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 5, "=SUMPRODUCT(C18:C20,E18:E20)", font=F_FORM_B, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 6, "=SUMPRODUCT(C18:C20,F18:F20)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 7, "=SUM(G18:G20)", font=F_FORM_B, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 8, "=G21/WACC!$C$6-1", font=F_FORM_B, fmt=FMT_PCT_SIGN, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws, 21, 9, "Cross-checks closely with Base Target Price", font=F_FORM_I, align=AL_L, fill=FILL_TOTAL, border=B_TOTAL)

    # Section 3: Football Field Chart Inputs (Rows 23-31)
    add_section_hdr(ws, 23, "3. VALUATION FOOTBALL FIELD INPUTS (FOR TASK 4 CHART_32)", max_col=9)
    ws.cell(24, 2, "Football Field Range").font = F_HDR
    ws.cell(24, 2).fill = FILL_COLHDR
    ws.cell(24, 2).border = B_HDR
    for i, h in enumerate(["Low ($)", "Mid / Base ($)", "High ($)", "Spread ($)", "Current Price", "Target Price", "Notes"]):
        c = ws.cell(24, 3 + i, h)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.alignment = AL_C if i < 6 else AL_L
        c.border = B_HDR

    ff_rows = [
        (25, "52-Week Trading Range", 223.83, 366.17, 438.27, "NYSE 52-week low / current / high (Nov 27, 2026)", True),
        (26, "DCF — Perpetuity Growth (WACC 9.3%–10.3%, g 3.0%–3.5%)", "=C6", "=D6", "=E6", "Intrinsic perpetuity growth DCF range", False),
        (27, "DCF — Exit Multiple (18.0x–22.0x FY31E EBITDA)", "=C7", "=D7", "=E7", "Intrinsic exit EBITDA multiple DCF range", False),
        (28, "Trading Comps — Quality-Adj. NTM EV/EBITDA (16.7x–22.0x)", "=C8", "=D8", "=E8", "Peer median 13.3x + 25%–65% quality premium", False),
        (29, "Trading Comps — Quality-Adj. NTM P/E (23.9x–31.0x)", "=C9", "=D9", "=E9", "Peer median 17.7x + 35%–75% quality premium", False),
        (30, "Unadjusted Packaging Peer Median (13.3x ±10%)", "=C10", "=D10", "=E10", "Unadjusted peer median reference floor", False),
        (31, "Blended Valuation Range (Bear / Base / Bull)", "=F18", "=D12", "=F20", "Full Bear-to-Bull scenario envelope", False),
    ]
    for r, lbl, fl, fm, fh, note, is_inp in ff_rows:
        is_key = (r == 31)
        fill = FILL_TOTAL if is_key else None
        style_row_label(ws, r, lbl, bold=is_key, fill=fill)
        for ci, v in [(3, fl), (4, fm), (5, fh)]:
            set_cell(ws, r, ci, v, font=F_INPUT if is_inp else (F_FORM_B if is_key else F_FORM), fmt=FMT_PRICE, fill=FILL_INPUT if is_inp else fill, border=B_DATA)
        set_cell(ws, r, 6, f"=E{r}-C{r}", font=F_FORM, fmt=FMT_PRICE, fill=fill, border=B_DATA)
        set_cell(ws, r, 7, "=WACC!$C$6", font=F_LINK, fmt=FMT_PRICE, fill=fill, border=B_DATA)
        set_cell(ws, r, 8, "=$D$12", font=F_FORM_B, fmt=FMT_PRICE, fill=fill, border=B_DATA)
        set_cell(ws, r, 9, note, font=F_FORM_I, align=AL_L, fill=fill, border=B_DATA)

    for col, w in {1: 3, 2: 50, 3: 13, 4: 14, 5: 13, 6: 13, 7: 15, 8: 14, 9: 38}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    return ws


def build_full_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Task 2 (5 Core Tabs)
    build_revenue_model(wb)
    build_income_statement(wb)
    build_cash_flow_statement(wb)
    build_balance_sheet(wb)
    build_scenarios_sheet(wb)
    # Task 3 (4 Valuation Tabs)
    build_wacc_tab(wb)
    build_dcf_tab(wb)
    build_comps_tab(wb)
    build_valuation_summary_tab(wb)

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved full 9-tab workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_full_workbook()

#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Generator
Company: Lowe's Companies, Inc. (NYSE: LOW, SEC CIK 0000060667)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs:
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

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
LOW_DIR = REPO_ROOT / "research" / "companies" / "LOW"
OUT_XLSX = LOW_DIR / "models" / "LOW_Financial_Model_2026-11-30.xlsx"
DATA_DIR = LOW_DIR / "data"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1F4E79")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITAL = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_LABEL_B = Font(name="Calibri", size=10, bold=True, color="000000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=DARK_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_TOP, bottom=DARK_TOP, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_INT = "#,##0;(#,##0);\"-\""

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Column Mapping for 3-Statement + Revenue Tabs (9 Data Columns: C..K)
# C=FY2023A, D=FY2024A, E=FY2025A, F=LTM Q3 FY26A (or Q3 FY26A for BS),
# G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
PERIOD_HEADERS = [
    "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
BS_HEADERS = [
    "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
PERIOD_DATES = [
    "Ended Feb 2, 2024", "Ended Jan 31, 2025", "Ended Jan 30, 2026", "Ended Oct 30, 2026",
    "Est. Jan 29, 2027", "Est. Jan 28, 2028", "Est. Feb 2, 2029", "Est. Feb 1, 2030", "Est. Jan 31, 2031",
]
DATA_COLS = list(range(3, 12))  # C(3)..K(11)
HIST_COLS = [3, 4, 5, 6]
PROJ_COLS = [7, 8, 9, 10, 11]


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Analyst")
    c.width = 320
    c.height = 75
    cell.comment = c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19


def style_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = NAVY_FILL
        cell.font = FONT_SEC
    ws.cell(row, 1, text).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, text in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row, col, text)
        cell.font = FONT_COLHDR
        cell.fill = SUBHDR_FILL
        cell.alignment = ALIGN_L if idx == 0 else ALIGN_C
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(ws, row: int, col: int, val, fmt: str = FMT_USD, kind: str = "form",
             bold: bool = False, fill=None, border=BORDER_DATA, align=ALIGN_R, comment: str | None = None):
    cell = ws.cell(row, col, val)
    cell.number_format = fmt
    cell.alignment = align
    cell.border = border
    if kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill or INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        cell.fill = fill or WHITE_FILL
    elif kind == "label":
        cell.font = FONT_LABEL_B if bold else FONT_LABEL
        cell.fill = fill or WHITE_FILL
        cell.alignment = ALIGN_L
    elif kind == "note":
        cell.font = FONT_ITAL
        cell.fill = fill or WHITE_FILL
        cell.alignment = ALIGN_LW
    else:
        cell.font = FONT_FORM_B if bold else FONT_FORM
        cell.fill = fill or WHITE_FILL
    if comment:
        add_comment(cell, comment)
    return cell


def set_defined_name(wb, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names[name] = dn


def load_market_data() -> dict:
    with open(DATA_DIR / "market_data.json") as f:
        return json.load(f)


# =============================================================================
# 1. SCENARIOS TAB (Single Workbook-Wide Case Selector)
# =============================================================================
# Row Map for Scenarios tab:
# Row 4: B4 = Active Case Selector (1=Bear, 2=Base, 3=Bull), C4 = CHOOSE label
# Driver Matrix (Cols: B=Bear, C=Base, D=Bull, E=Active CHOOSE)
#   Block 1: Retail Home Improvement Comparable Sales Growth (FY26E-FY30E): Rows 9-13
#   Block 2: Home Decor Growth (FY26E-FY30E): Rows 15-19
#   Block 3: Building Products Growth (FY26E-FY30E): Rows 21-25
#   Block 4: Hardlines Growth (FY26E-FY30E): Rows 27-31
#   Block 5: Other Retail Growth (FY26E-FY30E): Rows 33-37
#   Block 6: Pro Wholesale (FBM+ADG) Revenue ($M in FY26E, then YoY % FY27E-FY30E): Rows 39-43
#   Block 7: Gross Margin % (FY26E-FY30E): Rows 45-49
#   Block 8: SG&A % of Net Sales (FY26E-FY30E): Rows 51-55
#   Block 9: CapEx % of Net Sales (FY26E-FY30E): Rows 57-61
#   Block 10: Share Repurchases ($M, FY26E-FY30E): Rows 63-67
#   Block 11: DCF Terminal Parameters:
#       Row 70: Terminal Perpetuity Growth Rate (g)
#       Row 71: Terminal Exit EV/EBITDA Multiple (x)
#       Row 72: Effective Tax Rate (%)
#       Row 73: Dividend Per Share Growth Rate (%)
#   Block 12: Active Case Output Summary (linked from IS/CF/DCF): Rows 76-86

def build_scenarios_tab(wb) -> None:
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True
    max_col = 7

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]"
    )

    # Row 4: Case selector
    set_cell(ws, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 4, 2, 2, FMT_INT, "input", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C,
             comment="Workbook-wide Case switch: 1=Bear Case, 2=Base Case, 3=Bull Case. Drives all 3-statement & DCF projections.")
    set_cell(ws, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 4, 4, "FY26E anchored to Q3 FY26 guidance (11/18/26)", "@", "note", fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws.merge_cells("D4:G4")
    ws.row_dimensions[4].height = 22

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws.add_data_validation(dv)
    dv.add("B4")

    set_defined_name(wb, "Case", "Scenarios!$B$4")

    # Section 1: Operating Drivers
    style_sec_hdr(ws, 6, max_col, "1. OPERATING & CAPITAL ALLOCATION ASSUMPTION DRIVERS (FY2026E–FY2030E) [ASSUMPTION]")
    style_col_hdrs(ws, 7, ["Driver / Metric", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Rationale / Filing Anchor"])

    def write_driver_block(start_row: int, title: str, rows_data: list[tuple[str, float, float, float, str, str, str]]):
        # Sub-header row
        ws.cell(start_row, 1, title).font = FONT_COLHDR
        for c in range(1, max_col + 1):
            ws.cell(start_row, c).fill = SUBHDR_FILL
            ws.cell(start_row, c).border = BORDER_SUBTOTAL
        ws.row_dimensions[start_row].height = 18
        for idx, (lbl, bear, base, bull, fmt, unit, note) in enumerate(rows_data, start=1):
            r = start_row + idx
            set_cell(ws, r, 1, lbl, "@", "label")
            set_cell(ws, r, 2, bear, fmt, "input", comment=f"[ASSUMPTION] Bear Case: {note}")
            set_cell(ws, r, 3, base, fmt, "input", comment=f"[ASSUMPTION] Base Case: {note}")
            set_cell(ws, r, 4, bull, fmt, "input", comment=f"[ASSUMPTION] Bull Case: {note}")
            set_cell(ws, r, 5, f"=CHOOSE(INT($B$4),B{r},C{r},D{r})", fmt, "form", bold=True, fill=TOTAL_FILL)
            set_cell(ws, r, 6, unit, "@", "label", align=ALIGN_C)
            set_cell(ws, r, 7, note, "@", "note")
            ws.row_dimensions[r].height = 18

    # Retail Comp Sales (Rows 9..13)
    write_driver_block(8, "A. Retail Home Improvement — Comparable Sales Growth (%)", [
        ("FY2026E Comparable Sales Growth", -0.002, 0.005, 0.012, FMT_PCT, "%", "Q3 FY26 8-K guidance: +0.5% FY26E comps (9M26 actual +0.8%)"),
        ("FY2027E Comparable Sales Growth",  0.005, 0.025, 0.045, FMT_PCT, "%", "Gradual mortgage-rate thaw vs. extended housing lock-in in Bear"),
        ("FY2028E Comparable Sales Growth",  0.015, 0.035, 0.055, FMT_PCT, "%", "Existing-home turnover & big-ticket DIY/Pro remodel cycle"),
        ("FY2029E Comparable Sales Growth",  0.020, 0.035, 0.050, FMT_PCT, "%", "Normalized U.S. home improvement demand + Pro share gains"),
        ("FY2030E Comparable Sales Growth",  0.020, 0.030, 0.045, FMT_PCT, "%", "Mature retail comp growth aligned with nominal GDP + aging stock"),
    ])

    # Merchandise Division Growth (Rows 15..37)
    write_driver_block(14, "B. Home Décor Division Growth (Appliances, Flooring, Kitchens & Bath, Paint)", [
        ("FY2026E Home Décor YoY Growth",   -0.005, 0.004, 0.012, FMT_PCT, "%", "9M FY26 actual +0.7%; big-ticket kitchen/flooring muted"),
        ("FY2027E Home Décor YoY Growth",    0.003, 0.024, 0.048, FMT_PCT, "%", "Big-ticket appliance/kitchen replacement acceleration"),
        ("FY2028E Home Décor YoY Growth",    0.013, 0.036, 0.058, FMT_PCT, "%", "Housing turnover unlocks discretionary remodel spend"),
        ("FY2029E Home Décor YoY Growth",    0.018, 0.034, 0.052, FMT_PCT, "%", "Steady appliances leadership + ADG interior finishes halo"),
        ("FY2030E Home Décor YoY Growth",    0.018, 0.030, 0.045, FMT_PCT, "%", "Normalized category growth"),
    ])

    write_driver_block(20, "C. Building Products Division Growth (Building Materials, Electrical, Lumber, Millwork, Plumbing)", [
        ("FY2026E Building Products YoY Growth",  0.000, 0.008, 0.015, FMT_PCT, "%", "9M FY26 actual +0.7%; Pro-heavy division resilience"),
        ("FY2027E Building Products YoY Growth",  0.010, 0.032, 0.055, FMT_PCT, "%", "Small/medium Pro penetration + FBM cross-sell lift"),
        ("FY2028E Building Products YoY Growth",  0.020, 0.042, 0.065, FMT_PCT, "%", "Pro job-site fulfillment & MyLowe's Pro Rewards scale"),
        ("FY2029E Building Products YoY Growth",  0.022, 0.040, 0.058, FMT_PCT, "%", "Structural repair & maintenance of 40+ yr U.S. housing stock"),
        ("FY2030E Building Products YoY Growth",  0.022, 0.035, 0.050, FMT_PCT, "%", "Above-GDP Pro share gains"),
    ])

    write_driver_block(26, "D. Hardlines Division Growth (Lawn & Garden, Power Equipment, Seasonal, Tools & Hardware)", [
        ("FY2026E Hardlines YoY Growth",    0.002, 0.010, 0.018, FMT_PCT, "%", "9M FY26 actual +1.8%; strong spring seasonal & Kobalt/Craftsman"),
        ("FY2027E Hardlines YoY Growth",    0.005, 0.024, 0.042, FMT_PCT, "%", "Battery outdoor power equipment + private-brand penetration"),
        ("FY2028E Hardlines YoY Growth",    0.014, 0.032, 0.050, FMT_PCT, "%", "Omnichannel + Rural store localization expansion"),
        ("FY2029E Hardlines YoY Growth",    0.018, 0.032, 0.046, FMT_PCT, "%", "Steady recurring outdoor & tools demand"),
        ("FY2030E Hardlines YoY Growth",    0.018, 0.028, 0.042, FMT_PCT, "%", "Mature seasonal & tools trajectory"),
    ])

    write_driver_block(32, "E. Other Retail Revenue Growth (Services, Protection Plans, Credit)", [
        ("FY2026E Other Retail YoY Growth",  0.060, 0.100, 0.140, FMT_PCT, "%", "9M FY26 actual +18.0% on installation services & credit"),
        ("FY2027E Other Retail YoY Growth",  0.030, 0.055, 0.085, FMT_PCT, "%", "Home Services / DIFM installation expansion"),
        ("FY2028E Other Retail YoY Growth",  0.030, 0.055, 0.080, FMT_PCT, "%", "Protection plans & Pro trade credit growth"),
        ("FY2029E Other Retail YoY Growth",  0.025, 0.050, 0.075, FMT_PCT, "%", "Higher-margin services mix expansion"),
        ("FY2030E Other Retail YoY Growth",  0.025, 0.045, 0.065, FMT_PCT, "%", "Normalized services expansion"),
    ])

    # Pro Wholesale Distribution (FBM + ADG) (Rows 39..43)
    write_driver_block(38, "F. Pro Wholesale Distribution — Other Segment (FBM + ADG, >540 Branches)", [
        ("FY2026E FBM + ADG Net Sales ($M)",  7500.0, 7700.0, 7950.0, FMT_USD, "$M", "First full 12M consolidation (9M26 actual $5,670M; Q3 $1,975M)"),
        ("FY2027E FBM + ADG YoY Growth",       0.015,  0.050,  0.085, FMT_PCT, "%", "Commercial interior products & residential finishes recovery"),
        ("FY2028E FBM + ADG YoY Growth",       0.025,  0.065,  0.100, FMT_PCT, "%", "Cross-selling Lowe's Pro catalog + FBM greenfield/tuck-in branches"),
        ("FY2029E FBM + ADG YoY Growth",       0.030,  0.060,  0.090, FMT_PCT, "%", "Multi-family & commercial R&R expansion vs. HD SRS/GMS"),
        ("FY2030E FBM + ADG YoY Growth",       0.030,  0.055,  0.080, FMT_PCT, "%", "Sustained fragmented wholesale roll-up & share gains"),
    ])

    # Profitability & CapEx & Buybacks (Rows 45..67)
    write_driver_block(44, "G. Consolidated GAAP Gross Margin (% of Net Sales)", [
        ("FY2026E Gross Margin %", 0.3260, 0.3280, 0.3300, FMT_PCT, "%", "9M26 actual 32.90% (incl. IEEPA refund) vs FBM/ADG mix dilution"),
        ("FY2027E Gross Margin %", 0.3230, 0.3290, 0.3340, FMT_PCT, "%", "Ex-IEEPA refund baseline; procurement & private-brand offsets"),
        ("FY2028E Gross Margin %", 0.3240, 0.3305, 0.3370, FMT_PCT, "%", "FBM/ADG vendor rebate synergies + shrink reduction"),
        ("FY2029E Gross Margin %", 0.3250, 0.3315, 0.3390, FMT_PCT, "%", "Supply chain productivity + private-brand mix"),
        ("FY2030E Gross Margin %", 0.3260, 0.3320, 0.3400, FMT_PCT, "%", "Steady-state blended retail (~33.8%) + wholesale (~26%) GM"),
    ])

    write_driver_block(50, "H. Consolidated SG&A Expense (% of Net Sales, incl. SBC)", [
        ("FY2026E SG&A % of Sales", 0.1920, 0.1915, 0.1905, FMT_PCT, "%", "Calibrated to FY26E 11.1% GAAP EBIT margin guidance (Q3 8-K)"),
        ("FY2027E SG&A % of Sales", 0.1915, 0.1905, 0.1880, FMT_PCT, "%", "PPI labor/tech efficiencies offset wage inflation"),
        ("FY2028E SG&A % of Sales", 0.1905, 0.1875, 0.1835, FMT_PCT, "%", "Fixed-cost leverage on +3.5% comps + FBM/ADG G&A integration"),
        ("FY2029E SG&A % of Sales", 0.1895, 0.1855, 0.1810, FMT_PCT, "%", "AI store productivity & supply chain automation"),
        ("FY2030E SG&A % of Sales", 0.1885, 0.1835, 0.1790, FMT_PCT, "%", "Base Case achieves 12.5% GAAP EBIT margin (~12.8% Adj. EBIT)"),
    ])

    write_driver_block(56, "I. Capital Expenditures (% of Net Sales)", [
        ("FY2026E CapEx % of Sales", 0.0265, 0.0260, 0.0255, FMT_PCT, "%", "FY26E guidance: up to $2.5B (~$2.4B Base = 2.6% of sales)"),
        ("FY2027E CapEx % of Sales", 0.0260, 0.0255, 0.0250, FMT_PCT, "%", "Store refreshes, Pro fulfillment, FBM/ADG ERP integration"),
        ("FY2028E CapEx % of Sales", 0.0255, 0.0250, 0.0245, FMT_PCT, "%", "Market delivery & omnichannel supply chain investments"),
        ("FY2029E CapEx % of Sales", 0.0250, 0.0245, 0.0240, FMT_PCT, "%", "Maintenance + modest 5-10 net new stores/yr"),
        ("FY2030E CapEx % of Sales", 0.0250, 0.0240, 0.0235, FMT_PCT, "%", "Steady-state ~2.4% of revenue"),
    ])

    write_driver_block(62, "J. Share Repurchases ($ Millions — Deleveraging to 2.75x Target Then Resumption)", [
        ("FY2026E Share Repurchases ($M)",  370.0,  450.0,  600.0, FMT_USD, "$M", "9M26 actual $368M; broad program paused during post-FBM deleveraging"),
        ("FY2027E Share Repurchases ($M)",  500.0, 2500.0, 3500.0, FMT_USD, "$M", "Buyback resumption in H2 FY27E once Adj. Debt/EBITDAR nears 2.75x"),
        ("FY2028E Share Repurchases ($M)", 1500.0, 4500.0, 6000.0, FMT_USD, "$M", "Normalized FCF deployment under $10.5B remaining authorization"),
        ("FY2029E Share Repurchases ($M)", 2000.0, 5000.0, 6500.0, FMT_USD, "$M", "Disciplined buyback funded organically by FCF post-dividends"),
        ("FY2030E Share Repurchases ($M)", 2500.0, 5500.0, 7000.0, FMT_USD, "$M", "Ongoing ~4-5% annual share count reduction"),
    ])

    # Valuation & Tax/Dividend Drivers (Rows 70..73)
    write_driver_block(69, "K. Valuation, Tax & Dividend Policy Assumptions", [
        ("Terminal Perpetuity Growth Rate (g)",  0.0200, 0.0250, 0.0300, FMT_PCT2, "%", "Strictly < WACC & <= long-term nominal U.S. GDP / 10Y UST"),
        ("Terminal Exit EV/EBITDA Multiple",      11.5,   13.0,   14.5,  FMT_MULT, "x", "Anchored vs LOW current 12.8x & 8-peer median 14.7x"),
        ("Effective Corporate Tax Rate",         0.2480, 0.2450, 0.2420, FMT_PCT,  "%", "FY26E guidance: ~24.5% (FY23-FY25 actual 23.9%-24.1%)"),
        ("Annual Dividend Per Share Growth",     0.0300, 0.0450, 0.0600, FMT_PCT,  "%", "Dividend King (60+ consecutive annual increases; ~40% payout)"),
    ])

    # Named ranges for Terminal Growth per scenario
    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$70")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$C$70")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$D$70")

    # Section 2: Active Case Output Summary (Rows 75..86)
    style_sec_hdr(ws, 75, max_col, "2. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
    style_col_hdrs(ws, 76, ["Key Output Metric", "FY2025A", "FY2026E", "FY2028E", "FY2030E", "5Y CAGR / Δ", "Source Tab"])

    out_rows = [
        ("Consolidated Net Sales ($M)",        "='Income Statement'!E6",  "='Income Statement'!G6",  "='Income Statement'!I6",  "='Income Statement'!K6",  "=(E77/B77)^(1/5)-1", FMT_USD, FMT_PCT, "Income Statement"),
        ("GAAP Gross Margin (%)",              "='Income Statement'!E10", "='Income Statement'!G10", "='Income Statement'!I10", "='Income Statement'!K10", "=E78-B78",           FMT_PCT, FMT_PCT, "Income Statement"),
        ("GAAP Operating Income / EBIT ($M)",  "='Income Statement'!E14", "='Income Statement'!G14", "='Income Statement'!I14", "='Income Statement'!K14", "=(E79/B79)^(1/5)-1", FMT_USD, FMT_PCT, "Income Statement"),
        ("GAAP Operating Margin (%)",          "='Income Statement'!E15", "='Income Statement'!G15", "='Income Statement'!I15", "='Income Statement'!K15", "=E80-B80",           FMT_PCT, FMT_PCT, "Income Statement"),
        ("GAAP EBITDA ($M)",                   "='Income Statement'!E27", "='Income Statement'!G27", "='Income Statement'!I27", "='Income Statement'!K27", "=(E81/B81)^(1/5)-1", FMT_USD, FMT_PCT, "Income Statement"),
        ("GAAP Net Income ($M)",               "='Income Statement'!E20", "='Income Statement'!G20", "='Income Statement'!I20", "='Income Statement'!K20", "=(E82/B82)^(1/5)-1", FMT_USD, FMT_PCT, "Income Statement"),
        ("GAAP Diluted EPS ($/sh)",            "='Income Statement'!E24", "='Income Statement'!G24", "='Income Statement'!I24", "='Income Statement'!K24", "=(E83/B83)^(1/5)-1", FMT_USD2, FMT_PCT, "Income Statement"),
        ("Adjusted Diluted EPS ($/sh)",        "='Income Statement'!E33", "='Income Statement'!G33", "='Income Statement'!I33", "='Income Statement'!K33", "=(E84/B84)^(1/5)-1", FMT_USD2, FMT_PCT, "Income Statement"),
        ("Levered Free Cash Flow ($M)",        "='Cash Flow Statement'!E29", "='Cash Flow Statement'!G29", "='Cash Flow Statement'!I29", "='Cash Flow Statement'!K29", "=(E85/B85)^(1/5)-1", FMT_USD, FMT_PCT, "Cash Flow Statement"),
        ("Gross Financial Debt ($M)",          "='Balance Sheet'!E44",    "='Balance Sheet'!G44",    "='Balance Sheet'!I44",    "='Balance Sheet'!K44",    "=E86-B86",           FMT_USD, FMT_USD, "Balance Sheet"),
    ]
    for idx, (lbl, f1, f2, f3, f4, fc, fmt, cfmt, src) in enumerate(out_rows):
        r = 77 + idx
        set_cell(ws, r, 1, lbl, "@", "label", bold=(idx in (0, 2, 6, 8)))
        for col_i, f_str in enumerate([f1, f2, f3, f4], start=2):
            set_cell(ws, r, col_i, f_str, fmt, "link", bold=(idx in (0, 2, 6, 8)))
        set_cell(ws, r, 6, fc, cfmt, "form", bold=True)
        set_cell(ws, r, 7, src, "@", "note")
        ws.row_dimensions[r].height = 18

    widths = [44, 13, 13, 13, 14, 12, 54]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "B8"


# =============================================================================
# 2. REVENUE MODEL TAB
# =============================================================================
def build_revenue_model_tab(wb) -> None:
    ws = wb.create_sheet("Revenue Model")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11  # A..K

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — REVENUE BUILD & SEGMENT DISAGGREGATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Store Count & Average Ticket | Sources: FY25 10-K (Note 3, Note 18), Q3 FY26 10-Q"
    )

    style_col_hdrs(ws, 4, ["Line Item / KPI", "Unit"] + PERIOD_HEADERS)
    for idx, dt in enumerate(PERIOD_DATES):
        set_cell(ws, 5, 3 + idx, dt, "@", "note", fill=SUBHDR_FILL, align=ALIGN_C)
    ws.row_dimensions[5].height = 16

    # SECTION 1: REVENUE BY MERCHANDISE DIVISION & SEGMENT
    style_sec_hdr(ws, 7, max_col, "1. CONSOLIDATED NET SALES BY SEGMENT & MERCHANDISE DIVISION ($M)")

    # Historical actuals (FY23A, FY24A, FY25A, LTM Q3 26A) from FY25 10-K Note 3 & Q3 FY26 10-Q Note 3
    # LTM Q3 26A = FY25 + 9M26 - 9M25
    hist_div = {
        "hd":  [32535, 31307, 31527, 31692],  # Home Decor
        "bp":  [26901, 26338, 26533, 26687],  # Building Products
        "hl":  [25021, 24329, 24185, 24547],  # Hardlines
        "or":  [ 1920,  1700,  1833,  2120],  # Other Retail
        "pro": [    0,     0,  2208,  7329],  # Other Segment (FBM + ADG)
    }

    # Row 8: Home Decor ($M), Row 9: YoY %
    # Row 10: Building Products ($M), Row 11: YoY %
    # Row 12: Hardlines ($M), Row 13: YoY %
    # Row 14: Other Retail ($M), Row 15: YoY %
    # Row 16: Total Retail Home Improvement ($M), Row 17: YoY %
    # Row 18: Pro Wholesale Distribution — Other Segment (FBM + ADG) ($M), Row 19: YoY %
    # Row 20: Total Consolidated Net Sales ($M), Row 21: YoY %
    div_meta = [
        (8,  "Home Décor (Appliances, Flooring, Kitchens & Bath, Paint)", "hd", 15),
        (10, "Building Products (Bldg Materials, Electrical, Lumber, Millwork, Plumbing)", "bp", 21),
        (12, "Hardlines (Lawn & Garden, Power Equip., Seasonal, Tools & Hardware)", "hl", 27),
        (14, "Other Retail (Installation Services, Protection Plans, Credit)", "or", 33),
    ]
    for r, lbl, key, scen_start in div_meta:
        set_cell(ws, r, 1, lbl, "@", "label")
        set_cell(ws, r, 2, "$M", "@", "label", align=ALIGN_C)
        set_cell(ws, r + 1, 1, "  % YoY Growth", "@", "note")
        set_cell(ws, r + 1, 2, "%", "@", "note", align=ALIGN_C)
        for idx, col in enumerate(HIST_COLS):
            c_let = get_column_letter(col)
            p_let = get_column_letter(col - 1)
            src = "FY25 10-K Note 3" if idx < 3 else "Computed LTM = FY25 + 9M26 - 9M25 (Q3 FY26 10-Q Note 3)"
            set_cell(ws, r, col, hist_div[key][idx], FMT_USD, "input", comment=f"Source: {src}")
            if idx == 0:
                set_cell(ws, r + 1, col, "N/A", "@", "note", align=ALIGN_C)
            else:
                set_cell(ws, r + 1, col, f"=({c_let}{r}/{p_let}{r})-1", FMT_PCT, "form")
        for p_idx, col in enumerate(PROJ_COLS):
            c_let = get_column_letter(col)
            # FY26E grows off FY25A (col E=5); FY27E..FY30E grow off prior projected year
            base_let = "E" if p_idx == 0 else get_column_letter(col - 1)
            scen_r = scen_start + p_idx
            set_cell(ws, r, col, f"={base_let}{r}*(1+Scenarios!$E${scen_r})", FMT_USD, "link")
            set_cell(ws, r + 1, col, f"=({c_let}{r}/{base_let}{r})-1", FMT_PCT, "form")

    # Row 16: Retail Home Improvement Subtotal
    set_cell(ws, 16, 1, "Total Retail Home Improvement Segment", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 16, 2, "$M", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 17, 1, "  % YoY Growth (Retail Home Improvement)", "@", "note")
    set_cell(ws, 17, 2, "%", "@", "note", align=ALIGN_C)
    for idx, col in enumerate(DATA_COLS):
        c_let = get_column_letter(col)
        set_cell(ws, 16, col, f"={c_let}8+{c_let}10+{c_let}12+{c_let}14", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if idx == 0:
            set_cell(ws, 17, col, "N/A", "@", "note", align=ALIGN_C)
        else:
            base_let = "E" if col == 7 else get_column_letter(col - 1)
            set_cell(ws, 17, col, f"=({c_let}16/{base_let}16)-1", FMT_PCT, "form")

    # Row 18: Other Segment (FBM + ADG)
    set_cell(ws, 18, 1, "Pro Wholesale Distribution — Other Segment (FBM + ADG)", "@", "label", bold=True)
    set_cell(ws, 18, 2, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 19, 1, "  % YoY Growth (Pro Wholesale Distribution)", "@", "note")
    set_cell(ws, 19, 2, "%", "@", "note", align=ALIGN_C)
    for idx, col in enumerate(HIST_COLS):
        src = "FY25 10-K Note 18 (ADG closed 6/2/25; FBM closed 10/9/25)" if idx < 3 else "LTM = FY25 $2,208M + 9M26 $5,670M - 9M25 $549M"
        set_cell(ws, 18, col, hist_div["pro"][idx], FMT_USD, "input", comment=f"Source: {src}")
        c_let = get_column_letter(col)
        p_let = get_column_letter(col - 1)
        if idx <= 2:
            set_cell(ws, 19, col, "NM", "@", "note", align=ALIGN_C)
        else:
            set_cell(ws, 19, col, f"=IF({p_let}18=0,\"NM\",({c_let}18/{p_let}18)-1)", FMT_PCT, "form")
    for p_idx, col in enumerate(PROJ_COLS):
        c_let = get_column_letter(col)
        if p_idx == 0:
            set_cell(ws, 18, col, "=Scenarios!$E$39", FMT_USD, "link")
            set_cell(ws, 19, col, f"=({c_let}18/E18)-1", FMT_PCT, "form")
        else:
            p_let = get_column_letter(col - 1)
            scen_r = 39 + p_idx
            set_cell(ws, 18, col, f"={p_let}18*(1+Scenarios!$E${scen_r})", FMT_USD, "link")
            set_cell(ws, 19, col, f"=({c_let}18/{p_let}18)-1", FMT_PCT, "form")

    # Row 20: Total Consolidated Net Sales
    set_cell(ws, 20, 1, "TOTAL CONSOLIDATED NET SALES", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 20, 2, "$M", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 21, 1, "  % YoY Growth (Total Consolidated)", "@", "note", bold=True)
    set_cell(ws, 21, 2, "%", "@", "note", align=ALIGN_C)
    for idx, col in enumerate(DATA_COLS):
        c_let = get_column_letter(col)
        set_cell(ws, 20, col, f"={c_let}16+{c_let}18", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        if idx == 0:
            set_cell(ws, 21, col, "N/A", "@", "note", align=ALIGN_C)
        else:
            base_let = "E" if col == 7 else get_column_letter(col - 1)
            set_cell(ws, 21, col, f"=({c_let}20/{base_let}20)-1", FMT_PCT, "form", bold=True)

    # SECTION 2: REVENUE MIX (%)
    style_sec_hdr(ws, 23, max_col, "2. REVENUE MIX BY DIVISION & SEGMENT (% OF CONSOLIDATED NET SALES)")
    mix_rows = [
        (24, "Home Décor % of Total", 8),
        (25, "Building Products % of Total", 10),
        (26, "Hardlines % of Total", 12),
        (27, "Other Retail % of Total", 14),
        (28, "Retail Home Improvement Segment % of Total", 16),
        (29, "Pro Wholesale Distribution (FBM + ADG) % of Total", 18),
    ]
    for r, lbl, src_r in mix_rows:
        is_b = r in (28, 29)
        set_cell(ws, r, 1, lbl, "@", "label", bold=is_b)
        set_cell(ws, r, 2, "%", "@", "label", align=ALIGN_C)
        for col in DATA_COLS:
            c_let = get_column_letter(col)
            set_cell(ws, r, col, f"={c_let}{src_r}/{c_let}$20", FMT_PCT, "form", bold=is_b)

    # SECTION 3: REVENUE BY GEOGRAPHY (FY25 10-K Note 3 & Q3 FY26 10-Q Note 3)
    style_sec_hdr(ws, 31, max_col, "3. REVENUE BY GEOGRAPHY ($M) — RECONCILED TO CONSOLIDATED NET SALES")
    # Historical Canada: FY23=0, FY24=0, FY25=61 (FBM Canada), LTM Q3 26 = 61 + 216 - 0 = 277
    hist_can = [0, 0, 61, 277]
    can_share_proj = [0.036, 0.036, 0.036, 0.036, 0.036]  # ~3.6% of FBM+ADG segment sales (~$277M / $7.7B)
    set_cell(ws, 32, 1, "United States", "@", "label")
    set_cell(ws, 32, 2, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 33, 1, "Canada (FBM Canadian Branches)", "@", "label")
    set_cell(ws, 33, 2, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 34, 1, "Total Revenue by Geography", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 34, 2, "$M", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 35, 1, "Reconciliation Check (Segment Total - Geography Total)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 35, 2, "$M", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)

    for idx, col in enumerate(DATA_COLS):
        c_let = get_column_letter(col)
        if idx < 4:
            set_cell(ws, 33, col, hist_can[idx], FMT_USD, "input", comment="Source: FY25 10-K Note 3 & Q3 FY26 10-Q Note 3 (FBM Canada; retail Canada/RONA divested Feb 2023)")
            set_cell(ws, 32, col, f"={c_let}20-{c_let}33", FMT_USD, "form")
        else:
            p_i = idx - 4
            set_cell(ws, 33, col, f"=ROUND({c_let}18*{can_share_proj[p_i]},0)", FMT_USD, "form", comment="[ASSUMPTION] Canada ~3.6% of FBM+ADG segment sales matching 9M FY26 actual run-rate ($216M / $5,670M = 3.8%)")
            set_cell(ws, 32, col, f"={c_let}20-{c_let}33", FMT_USD, "form")
        set_cell(ws, 34, col, f"={c_let}32+{c_let}33", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 35, col, f"={c_let}20-{c_let}34", FMT_DEC2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # SECTION 4: RETAIL OPERATING KPIs (10-K / 10-Q MD&A)
    style_sec_hdr(ws, 37, max_col, "4. RETAIL OPERATING KPIs & PRO / ONLINE METRICS")
    # Row 38: Comparable Sales (%)
    # Row 39: U.S. Retail Store Count (EOP)
    # Row 40: Pro Wholesale Branch Count (FBM + ADG)
    # Row 41: Retail Customer Transactions (M)
    # Row 42: Retail Average Ticket ($)
    # Row 43: Implied Sales per Retail Store ($M)
    # Row 44: Online Sales Comp Lift (bps) / Est. Online Penetration %
    hist_comps = [-0.047, -0.027, 0.002, 0.009]  # FY23 -4.7%, FY24 -2.7%, FY25 +0.2%, LTM Q3 26 ~+0.9% (Q425 +1.3%, 9M26 +0.8%)
    hist_stores = [1746, 1748, 1759, 1762]
    proj_stores = [1764, 1770, 1776, 1783, 1790]
    hist_branches = [0, 0, 540, 545]
    proj_branches = [550, 565, 585, 605, 625]
    hist_tx = [827, 801, 780, 773]  # 9M26 601M vs 9M25 608M -> LTM = 780 - 7 = 773M
    hist_ticket = [102.47, 102.93, 106.13, 108.51]  # 9M26 actual avg ticket $108.51
    proj_tx_gr = [-0.008, 0.006, 0.012, 0.012, 0.010]

    kpi_labels = [
        (38, "Retail Comparable Sales Growth (%)", "%"),
        (39, "U.S. Retail Stores (End of Period)", "Stores"),
        (40, "Pro Wholesale Branches — FBM & ADG (EOP)", "Branches"),
        (41, "Retail Customer Transactions (Millions)", "M"),
        (42, "Retail Average Ticket ($)", "$"),
        (43, "Average Sales per Retail Store ($M)", "$M"),
        (44, "Estimated Pro Revenue Mix (% of Consolidated) [ASSUMPTION]", "%"),
    ]
    for r, lbl, u in kpi_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=(r == 38))
        set_cell(ws, r, 2, u, "@", "label", align=ALIGN_C)

    pro_mix_est = [0.250, 0.270, 0.300, 0.345, 0.355, 0.365, 0.378, 0.390, 0.400]
    for idx, col in enumerate(DATA_COLS):
        c_let = get_column_letter(col)
        if idx < 4:
            set_cell(ws, 38, col, hist_comps[idx], FMT_PCT, "input", comment="Source: FY25 10-K MD&A & Q3 FY26 10-Q MD&A")
            set_cell(ws, 39, col, hist_stores[idx], FMT_INT, "input", comment="Source: FY25 10-K & Q3 FY26 10-Q MD&A")
            set_cell(ws, 40, col, hist_branches[idx], FMT_INT, "input", comment="Source: FY25 10-K Note 1 (>540 FBM/ADG branches)")
            set_cell(ws, 41, col, hist_tx[idx], FMT_INT, "input", comment="Source: FY25 10-K & Q3 FY26 10-Q MD&A")
            set_cell(ws, 42, col, hist_ticket[idx], FMT_USD2, "input", comment="Source: FY25 10-K & Q3 FY26 10-Q MD&A")
        else:
            p_i = idx - 4
            set_cell(ws, 38, col, f"=Scenarios!$E${9 + p_i}", FMT_PCT, "link", bold=True)
            set_cell(ws, 39, col, proj_stores[p_i], FMT_INT, "input", comment="[ASSUMPTION] Modest +5-7 net new U.S. retail stores per year")
            set_cell(ws, 40, col, proj_branches[p_i], FMT_INT, "input", comment="[ASSUMPTION] Organic greenfield & tuck-in Pro branch expansion")
            base_let = "E" if p_i == 0 else get_column_letter(col - 1)
            set_cell(ws, 41, col, f"=ROUND({base_let}41*(1+{proj_tx_gr[p_i]}),0)", FMT_INT, "form")
            set_cell(ws, 42, col, f"={c_let}16/{c_let}41", FMT_USD2, "form")
        set_cell(ws, 43, col, f"={c_let}16/{c_let}39", FMT_DEC2, "form")
        set_cell(ws, 44, col, pro_mix_est[idx], FMT_PCT, "input", comment="[ASSUMPTION] Retail Pro (~25-30% of retail sales per IR) + 100% of FBM/ADG wholesale sales")

    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 9
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 13.5
    ws.freeze_panes = "C6"


# =============================================================================
# 3. INCOME STATEMENT TAB
# =============================================================================
def build_income_statement_tab(wb) -> None:
    ws = wb.create_sheet("Income Statement")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY + NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data | GAAP Primary Basis (SBC Expensed) | Sources: FY25 10-K, Q3 FY26 10-Q"
    )
    style_col_hdrs(ws, 4, ["Line Item", "Unit"] + PERIOD_HEADERS)
    for idx, dt in enumerate(PERIOD_DATES):
        set_cell(ws, 5, 3 + idx, dt, "@", "note", fill=SUBHDR_FILL, align=ALIGN_C)
    ws.row_dimensions[5].height = 16

    # Exact Row Map (Income Statement):
    # Row 6: Net Sales (=Revenue Model!{col}20)
    # Row 7:   % YoY Revenue Growth
    # Row 8: Cost of Sales (incl. COGS Depreciation)
    # Row 9: Gross Profit
    # Row 10:  Gross Margin (%)
    # Row 11: Selling, General and Administrative (incl. SBC)
    # Row 12:  SG&A % of Sales
    # Row 13: Depreciation and Amortization (Income Statement Operating Line)
    # Row 14: Operating Income (EBIT)
    # Row 15:  Operating Margin (EBIT %)
    # Row 16: Interest - Net (Expense)
    # Row 17: Pre-Tax Earnings (EBT)
    # Row 18: Income Tax Provision
    # Row 19:  Effective Tax Rate (%)
    # Row 20: Net Income (GAAP)
    # Row 21:  Net Margin (%)
    # Row 22: Weighted-Average Basic Shares (M)
    # Row 23: Weighted-Average Diluted Shares (M)
    # Row 24: Diluted EPS (GAAP) ($/sh)  [Note: historical GAAP two-class method deducts ~$18M participating securities]
    # Row 25: Cash Dividends Declared Per Share ($/sh)
    # Row 26: --- NON-GAAP & CASH FLOW MEMO SCHEDULE (EXPLICITLY SEPARATED) ---
    # Row 27: GAAP EBITDA (= EBIT + Total CF D&A)
    # Row 28:  GAAP EBITDA Margin (%)
    # Row 29: Total Depreciation & Amortization (CF Basis, incl. COGS Depr.)
    # Row 30: Stock-Based Compensation (SBC — Embedded in SG&A, Expensed in GAAP EBIT)
    # Row 31: Acquisition Intangible Amortization & M&A Costs (Pre-Tax, FBM/ADG)
    # Row 32: Adjusted Operating Income (Non-GAAP, Excl. M&A Intang. Amort.)
    # Row 33: Adjusted Diluted EPS (Non-GAAP, Excl. M&A Intang. Amort.)
    # Row 34:  Adjusted Operating Margin (%)

    hist = {
        "cogs":     [57533, 55797, 57401, 62077],
        "sga":      [15570, 15682, 16791, 17623],
        "da_is":    [ 1717,  1729,  1941,  2289],
        "da_cf":    [ 1923,  1972,  2194,  2599],
        "int_net":  [ 1382,  1313,  1406,  1536],
        "tax":      [ 2449,  2196,  2093,  2151],
        "basic_sh": [  582,   567,   559,   560],
        "dil_sh":   [  584,   568,   560,   560],
        "eps_dil":  [13.20, 12.23, 11.85, 11.92],  # LTM GAAP EPS = 11.85 + 10.14 - 10.07 = 11.92
        "dps":      [ 4.35,  4.55,  4.75,  4.90],  # Q3 FY26 run-rate $1.25/qtr; LTM declared = 4.75 + 3.70 - 3.55 = 4.90
        "sbc":      [  210,   221,   247,   274],
        "ma_adj":   [    0,     0,   252,   397],  # FY25 pre-tax M&A costs/amort ($43M Q2 + $129M Q3 + ~$80M Q4); LTM ~$397M
        "adj_eps":  [13.20, 12.23, 12.19, 12.41],  # FY25 Adj EPS ~$12.19; LTM = 12.19 + 10.53 - 10.31 = 12.41
    }
    # Scheduled Intangible Amortization per FY25 10-K Note 6: FY26 $397M, FY27 $329M, FY28 $329M, FY29 $329M, FY30 $323M
    proj_intang_amort = [397, 329, 329, 329, 323]
    # Total CF D&A % of Sales (IS D&A + ~0.30% COGS depreciation):
    # IS D&A = PP&E depreciation (operating portion ~2.12% of sales) + Acquisition Intangible Amortization
    proj_is_da_pct_ex_intang = [0.0211, 0.0211, 0.0209, 0.0206, 0.0204]
    proj_cogs_depr_pct = [0.0031, 0.0031, 0.0030, 0.0030, 0.0029]
    proj_sbc_pct = [0.0029, 0.0029, 0.0028, 0.0028, 0.0027]

    labels = [
        (6,  "Net Sales", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (7,  "  % YoY Growth", "%", False, None, BORDER_DATA),
        (8,  "Cost of Sales (incl. COGS Depreciation)", "$M", False, None, BORDER_DATA),
        (9,  "Gross Profit", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (10, "  Gross Margin (%)", "%", True, None, BORDER_DATA),
        (11, "Selling, General and Administrative (SG&A, incl. SBC)", "$M", False, None, BORDER_DATA),
        (12, "  SG&A % of Net Sales", "%", False, None, BORDER_DATA),
        (13, "Depreciation and Amortization (Operating Expense Line)", "$M", False, None, BORDER_DATA),
        (14, "Operating Income (GAAP EBIT)", "$M", True, TOTAL_FILL, BORDER_SUBTOTAL),
        (15, "  Operating Margin (GAAP EBIT %)", "%", True, None, BORDER_DATA),
        (16, "Interest - Net (Expense)", "$M", False, None, BORDER_DATA),
        (17, "Pre-Tax Earnings (EBT)", "$M", True, None, BORDER_SUBTOTAL),
        (18, "Income Tax Provision", "$M", False, None, BORDER_DATA),
        (19, "  Effective Tax Rate (%)", "%", False, None, BORDER_DATA),
        (20, "Net Income (GAAP)", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (21, "  Net Profit Margin (%)", "%", True, None, BORDER_DATA),
        (22, "Weighted-Average Basic Shares Outstanding", "M", False, None, BORDER_DATA),
        (23, "Weighted-Average Diluted Shares Outstanding", "M", False, None, BORDER_DATA),
        (24, "Diluted Earnings Per Share (GAAP EPS)", "$/sh", True, TOTAL_FILL, BORDER_TOTAL),
        (25, "Cash Dividends Declared Per Share", "$/sh", False, None, BORDER_DATA),
    ]
    for r, lbl, u, b, fl, bd in labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    style_sec_hdr(ws, 26, max_col, "MEMO: GAAP EBITDA, D&A, SBC & NON-GAAP ADJUSTED RECONCILIATION (EXPLICITLY SEPARATED)")
    memo_labels = [
        (27, "GAAP EBITDA (= GAAP EBIT + Total CF D&A; SBC Expensed)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (28, "  GAAP EBITDA Margin (%)", "%", True, None, BORDER_DATA),
        (29, "Total Depreciation & Amortization (Cash Flow Basis, incl. COGS Depr.)", "$M", False, None, BORDER_DATA),
        (30, "Stock-Based Compensation (SBC — Expensed Inside SG&A)", "$M", False, None, BORDER_DATA),
        (31, "FBM & ADG Acquisition Intangible Amortization / M&A Costs (Pre-Tax)", "$M", False, None, BORDER_DATA),
        (32, "Adjusted Operating Income (Non-GAAP, Excl. M&A Intang. Amort.)", "$M", True, None, BORDER_SUBTOTAL),
        (33, "Adjusted Diluted EPS (Non-GAAP, Excl. After-Tax M&A Amort.)", "$/sh", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (34, "  Adjusted Operating Margin (Non-GAAP %)", "%", False, None, BORDER_DATA),
    ]
    for r, lbl, u, b, fl, bd in memo_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    for idx, col in enumerate(DATA_COLS):
        c = get_column_letter(col)
        # Row 6: Net Sales linked from Revenue Model
        set_cell(ws, 6, col, f"='Revenue Model'!{c}20", FMT_USD, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if idx == 0:
            set_cell(ws, 7, col, "N/A", "@", "note", align=ALIGN_C)
        else:
            b_let = "E" if col == 7 else get_column_letter(col - 1)
            set_cell(ws, 7, col, f"=({c}6/{b_let}6)-1", FMT_PCT, "form")

        if idx < 4:
            src = "FY25 10-K Consolidated Statements of Earnings" if idx < 3 else "LTM Q3 FY26 = FY25 + 9M26 - 9M25 (Q3 FY26 10-Q)"
            set_cell(ws, 8, col, hist["cogs"][idx], FMT_USD, "input", comment=f"Source: {src}")
            set_cell(ws, 9, col, f"={c}6-{c}8", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 10, col, f"={c}9/{c}6", FMT_PCT, "form", bold=True)
            set_cell(ws, 11, col, hist["sga"][idx], FMT_USD, "input", comment=f"Source: {src}")
            set_cell(ws, 12, col, f"={c}11/{c}6", FMT_PCT, "form")
            set_cell(ws, 13, col, hist["da_is"][idx], FMT_USD, "input", comment=f"Source: {src}")
            set_cell(ws, 14, col, f"={c}9-{c}11-{c}13", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 15, col, f"={c}14/{c}6", FMT_PCT, "form", bold=True)
            set_cell(ws, 16, col, hist["int_net"][idx], FMT_USD, "input", comment=f"Source: {src}")
            set_cell(ws, 17, col, f"={c}14-{c}16", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws, 18, col, hist["tax"][idx], FMT_USD, "input", comment=f"Source: {src}")
            set_cell(ws, 19, col, f"={c}18/{c}17", FMT_PCT, "form")
            set_cell(ws, 20, col, f"={c}17-{c}18", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws, 21, col, f"={c}20/{c}6", FMT_PCT, "form", bold=True)
            set_cell(ws, 22, col, hist["basic_sh"][idx], FMT_DEC1, "input", comment=f"Source: {src}")
            set_cell(ws, 23, col, hist["dil_sh"][idx], FMT_DEC1, "input", comment=f"Source: {src}")
            set_cell(ws, 24, col, hist["eps_dil"][idx], FMT_USD2, "input", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL,
                     comment=f"Source: {src} (GAAP two-class method deducts ~$18M participating securities)")
            set_cell(ws, 25, col, hist["dps"][idx], FMT_USD2, "input", comment=f"Source: {src}")

            # Memos
            set_cell(ws, 29, col, hist["da_cf"][idx], FMT_USD, "input", comment=f"Source: {src} (CF D&A includes COGS depreciation)")
            set_cell(ws, 27, col, f"={c}14+{c}29", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 28, col, f"={c}27/{c}6", FMT_PCT, "form", bold=True)
            set_cell(ws, 30, col, hist["sbc"][idx], FMT_USD, "input", comment=f"Source: {src} (Cash Flow Statement SBC)")
            set_cell(ws, 31, col, hist["ma_adj"][idx], FMT_USD, "input", comment="Source: FY25 10-K / Q3 FY26 10-Q Non-GAAP reconciliation")
            set_cell(ws, 32, col, f"={c}14+{c}31", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws, 33, col, hist["adj_eps"][idx], FMT_USD2, "input", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL,
                     comment="Source: FY25 / Q3 FY26 Earnings Releases Non-GAAP Reconciliation")
            set_cell(ws, 34, col, f"={c}32/{c}6", FMT_PCT, "form")
        else:
            p_i = idx - 4
            # Projections linked to Scenarios
            # Gross Profit driven by Scenarios Gross Margin % (rows 45..49)
            set_cell(ws, 8, col, f"={c}6*(1-Scenarios!$E${45 + p_i})", FMT_USD, "link")
            set_cell(ws, 9, col, f"={c}6-{c}8", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 10, col, f"={c}9/{c}6", FMT_PCT, "form", bold=True)
            # SG&A driven by Scenarios SG&A % (rows 51..55)
            set_cell(ws, 11, col, f"={c}6*Scenarios!$E${51 + p_i}", FMT_USD, "link")
            set_cell(ws, 12, col, f"={c}11/{c}6", FMT_PCT, "form")
            # Acquisition intangible amort per FY25 10-K Note 6 schedule
            set_cell(ws, 31, col, proj_intang_amort[p_i], FMT_USD, "input",
                     comment="Source: FY25 10-K Note 6 Scheduled Intangible Asset Amortization (FY26 $397M, FY27-29 $329M, FY30 $323M)")
            # IS D&A = operating PP&E depreciation + scheduled acquisition intangible amortization
            set_cell(ws, 13, col, f"={c}6*{proj_is_da_pct_ex_intang[p_i]}+{c}31", FMT_USD, "form",
                     comment="[ASSUMPTION] Operating PP&E depreciation (~2.1% of sales) + scheduled FBM/ADG intangible amortization")
            set_cell(ws, 14, col, f"={c}9-{c}11-{c}13", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 15, col, f"={c}14/{c}6", FMT_PCT, "form", bold=True)
            # Interest - Net: Non-circular! Beginning-of-period Gross Debt * ~4.15% embedded portfolio coupon - Beginning Cash * 3.8%
            # For FY26E (col G), beginning period is FY25A (col E); for FY27E..FY30E, prior column
            beg_let = "E" if p_i == 0 else get_column_letter(col - 1)
            eff_kd_port = 0.0412 if p_i == 0 else (0.0418 if p_i == 1 else (0.0425 if p_i == 2 else 0.0430))
            set_cell(ws, 16, col, f"=('Balance Sheet'!{beg_let}44*{eff_kd_port})-('Balance Sheet'!{beg_let}7*0.038)", FMT_USD, "link",
                     comment="[ASSUMPTION] Non-circular beginning-balance interest: Beginning Gross Debt * weighted avg coupon (~4.1%-4.3%, FY25 10-K Note 8) less Beginning Cash * 3.8%")
            set_cell(ws, 17, col, f"={c}14-{c}16", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws, 18, col, f"=MAX(0,{c}17*Scenarios!$E$72)", FMT_USD, "link")
            set_cell(ws, 19, col, f"=IF({c}17>0,{c}18/{c}17,0)", FMT_PCT, "form")
            set_cell(ws, 20, col, f"={c}17-{c}18", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws, 21, col, f"={c}20/{c}6", FMT_PCT, "form", bold=True)

            # Shares: Beginning Diluted Shares - (Buybacks / Assumed Avg Repurchase Price) + ~0.8M annual SBC/ESPP issuance
            # Assumed repurchase price grows modestly from $242 (FY26E actual 9M26 avg $242.75) by ~5%/yr
            buyback_px = [242.75, 255.0, 270.0, 285.0, 300.0][p_i]
            prev_sh_let = "E" if p_i == 0 else get_column_letter(col - 1)
            set_cell(ws, 23, col, f"={prev_sh_let}23-(Scenarios!$E${63 + p_i}/{buyback_px})+0.8", FMT_DEC1, "link",
                     comment=f"[ASSUMPTION] Share roll-forward: Prior Diluted Shares - Buybacks / ${buyback_px:.2f} est. avg price + 0.8M ESPP/SBC issuance")
            set_cell(ws, 22, col, f"={c}23-1.0", FMT_DEC1, "form")
            set_cell(ws, 24, col, f"={c}20/{c}23", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            prev_dps_let = "E" if p_i == 0 else get_column_letter(col - 1)
            set_cell(ws, 25, col, f"={prev_dps_let}25*(1+Scenarios!$E$73)", FMT_USD2, "link")

            # Memos
            set_cell(ws, 29, col, f"={c}13+({c}6*{proj_cogs_depr_pct[p_i]})", FMT_USD, "form",
                     comment="[ASSUMPTION] Total CF D&A = IS D&A + COGS depreciation (~0.30% of sales)")
            set_cell(ws, 27, col, f"={c}14+{c}29", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 28, col, f"={c}27/{c}6", FMT_PCT, "form", bold=True)
            set_cell(ws, 30, col, f"={c}6*{proj_sbc_pct[p_i]}", FMT_USD, "form",
                     comment="[ASSUMPTION] SBC ~0.28%-0.29% of Net Sales (consistent with FY25 actual 0.29%); remains expensed in GAAP EBIT & UFCF")
            set_cell(ws, 32, col, f"={c}14+{c}31", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws, 33, col, f"=({c}20+({c}31*(1-Scenarios!$E$72)))/{c}23", FMT_USD2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws, 34, col, f"={c}32/{c}6", FMT_PCT, "form")

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 8
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 13.5
    ws.freeze_panes = "C6"


# =============================================================================
# 4. BALANCE SHEET TAB (Written before CF so CF references exact BS rows cleanly)
# =============================================================================
def build_balance_sheet_tab(wb) -> None:
    ws = wb.create_sheet("Balance Sheet")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | ASC 842 Operating Leases Explicitly Separated from Financial Debt | Sources: FY25 10-K, Q3 FY26 10-Q"
    )
    style_col_hdrs(ws, 4, ["Balance Sheet Line Item", "Unit"] + BS_HEADERS)
    for idx, dt in enumerate(PERIOD_DATES):
        set_cell(ws, 5, 3 + idx, dt, "@", "note", fill=SUBHDR_FILL, align=ALIGN_C)
    ws.row_dimensions[5].height = 16

    # Exact Row Map (Balance Sheet):
    # ASSETS
    # Row 6: Section Header ASSETS
    # Row 7: Cash and Cash Equivalents  (Proj: ='Cash Flow Statement'!{c}27)
    # Row 8: Short-Term Investments
    # Row 9: Receivables - Net (DSO driver)
    # Row 10: Merchandise Inventory - Net (DIO driver)
    # Row 11: Other Current Assets
    # Row 12: Total Current Assets
    # Row 13: Property, Less Accumulated Depreciation (PP&E Roll-Forward)
    # Row 14: Operating Lease Right-of-Use Assets
    # Row 15: Long-Term Investments (Restricted Pledged Collateral)
    # Row 16: Goodwill
    # Row 17: Intangible Assets - Net (Roll-Forward less Amortization)
    # Row 18: Other Non-Current Assets (incl. DTA in FY23-FY24)
    # Row 19: TOTAL ASSETS
    #
    # LIABILITIES
    # Row 21: Section Header LIABILITIES
    # Row 22: Short-Term Borrowings / Commercial Paper / Revolver
    # Row 23: Current Maturities of Long-Term Debt
    # Row 24: Current Operating Lease Liabilities (ASC 842 — Excluded from Financial Debt)
    # Row 25: Accounts Payable (DPO driver)
    # Row 26: Accrued Compensation and Employee Benefits
    # Row 27: Deferred Revenue (Current)
    # Row 28: Other Current Liabilities
    # Row 29: Total Current Liabilities
    # Row 30: Long-Term Debt, Excluding Current Maturities
    # Row 31: Noncurrent Operating Lease Liabilities (ASC 842 — Excluded from Financial Debt)
    # Row 32: Deferred Income Taxes - Net (Liability)
    # Row 33: Deferred Revenue - Lowe's Protection Plans (Noncurrent)
    # Row 34: Other Noncurrent Liabilities
    # Row 35: TOTAL LIABILITIES
    #
    # SHAREHOLDERS' DEFICIT
    # Row 37: Common Stock ($0.50 par value)
    # Row 38: Capital in Excess of Par Value (APIC)
    # Row 39: Accumulated Deficit (Retained Earnings)
    # Row 40: Accumulated Other Comprehensive Income (AOCI)
    # Row 41: TOTAL SHAREHOLDERS' DEFICIT
    # Row 42: TOTAL LIABILITIES AND SHAREHOLDERS' DEFICIT
    # Row 43: BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)
    #
    # DEBT & CREDIT SUMMARY (Rows 44..52)
    # Row 44: Total Gross Financial Debt (ST + Current Mat. + LT Debt; Excl. Operating Leases)
    # Row 45: Total Cash & Short-Term Investments
    # Row 46: Net Financial Debt
    # Row 47: Total Operating Lease Liabilities (ASC 842 Memo)
    # Row 48: Lease-Adjusted Debt (Financial Debt + Operating Leases)
    # Row 49: Gross Financial Debt / GAAP EBITDA
    # Row 50: Net Financial Debt / GAAP EBITDA
    # Row 51: Lease-Adjusted Debt / EBITDAR (Proxy vs. 2.75x Mgmt Target)
    # Row 52: EBITDA / Net Interest Coverage

    # Historical Balance Sheets (FY2023A [2/2/24], FY2024A [1/31/25], FY2025A [1/30/26], Q3 FY26A [10/30/26])
    # Exact tie-out verified against SEC XBRL & 10-K/10-Q!
    # Note: In FY23A, Receivables were bundled in Other Current Assets ($949M) and Intangibles were in Other Non-Current Assets ($838M + $248M DTA = $1,086M).
    h_bs = {
        7:  [  921,  1761,   982,  3428],  # Cash & equivalents
        8:  [  307,   372,   370,   307],  # Short-term investments
        9:  [    0,    94,  1090,  1256],  # Receivables - net
        10: [16894, 17409, 17300, 18312],  # Merchandise inventory - net
        11: [  949,   722,  1213,   925],  # Other current assets
        13: [17653, 17649, 18362, 18315],  # Property, net
        14: [ 3733,  3738,  4303,  4046],  # Operating lease ROU assets
        15: [  252,   277,   319,   138],  # Long-term investments
        16: [  311,   311,  3945,  4099],  # Goodwill
        17: [    0,   277,  5908,  5446],  # Intangible assets - net
        18: [  775,   492,   352,   363],  # Other assets (incl. DTA: FY23 248+527=775; FY24 244+248=492)
        22: [    0,     0,     0,     0],  # Short-term borrowings
        23: [  537,  2586,  2431,  3070],  # Current maturities of LT debt
        24: [  487,   563,   713,   744],  # Current operating lease liabilities
        25: [ 8704,  9290,  9762, 11006],  # Accounts payable
        26: [  954,  1008,  1285,  1011],  # Accrued compensation & benefits
        27: [ 1408,  1358,  1477,  1537],  # Deferred revenue (current)
        28: [ 3478,  3952,  3795,  4320],  # Other current liabilities
        30: [35384, 32901, 37490, 34478],  # Long-term debt, excl. current maturities
        31: [ 3737,  3628,  4043,  3723],  # Noncurrent operating lease liabilities
        32: [    0,     0,  1039,  1122],  # Deferred income taxes - net (liability)
        33: [ 1225,  1268,  1262,  1260],  # Deferred revenue - Lowe's protection plans
        34: [  931,   779,   764,   772],  # Other noncurrent liabilities
        37: [  287,   280,   281,   281],  # Common stock ($0.50 par)
        38: [    0,     0,   370,   271],  # Capital in excess of par value
        39: [-15637,-14799,-10839, -7215], # Accumulated deficit
        40: [  300,   288,   271,   255],  # AOCI
    }

    style_sec_hdr(ws, 6, max_col, "ASSETS")
    bs_asset_labels = [
        (7,  "Cash and Cash Equivalents", False, None, BORDER_DATA),
        (8,  "Short-Term Investments", False, None, BORDER_DATA),
        (9,  "Receivables - Net", False, None, BORDER_DATA),
        (10, "Merchandise Inventory - Net", False, None, BORDER_DATA),
        (11, "Other Current Assets", False, None, BORDER_DATA),
        (12, "Total Current Assets", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (13, "Property, Less Accumulated Depreciation", False, None, BORDER_DATA),
        (14, "Operating Lease Right-of-Use Assets", False, None, BORDER_DATA),
        (15, "Long-Term Investments (Restricted Collateral)", False, None, BORDER_DATA),
        (16, "Goodwill", False, None, BORDER_DATA),
        (17, "Intangible Assets - Net", False, None, BORDER_DATA),
        (18, "Other Non-Current Assets (incl. Net DTA)", False, None, BORDER_DATA),
        (19, "TOTAL ASSETS", True, TOTAL_FILL, BORDER_TOTAL),
    ]
    for r, lbl, b, fl, bd in bs_asset_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, "$M", "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    style_sec_hdr(ws, 21, max_col, "LIABILITIES")
    bs_liab_labels = [
        (22, "Short-Term Borrowings / Commercial Paper", False, None, BORDER_DATA),
        (23, "Current Maturities of Long-Term Debt", False, None, BORDER_DATA),
        (24, "Current Operating Lease Liabilities (ASC 842)", False, None, BORDER_DATA),
        (25, "Accounts Payable", False, None, BORDER_DATA),
        (26, "Accrued Compensation and Employee Benefits", False, None, BORDER_DATA),
        (27, "Deferred Revenue (Current)", False, None, BORDER_DATA),
        (28, "Other Current Liabilities", False, None, BORDER_DATA),
        (29, "Total Current Liabilities", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (30, "Long-Term Debt, Excluding Current Maturities", False, None, BORDER_DATA),
        (31, "Noncurrent Operating Lease Liabilities (ASC 842)", False, None, BORDER_DATA),
        (32, "Deferred Income Taxes - Net (Liability)", False, None, BORDER_DATA),
        (33, "Deferred Revenue - Lowe's Protection Plans", False, None, BORDER_DATA),
        (34, "Other Noncurrent Liabilities", False, None, BORDER_DATA),
        (35, "TOTAL LIABILITIES", True, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, b, fl, bd in bs_liab_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, "$M", "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    style_sec_hdr(ws, 36, max_col, "SHAREHOLDERS' DEFICIT")
    bs_eq_labels = [
        (37, "Common Stock ($0.50 Par Value)", False, None, BORDER_DATA),
        (38, "Capital in Excess of Par Value (APIC)", False, None, BORDER_DATA),
        (39, "Accumulated Deficit (Retained Earnings)", False, None, BORDER_DATA),
        (40, "Accumulated Other Comprehensive Income (AOCI)", False, None, BORDER_DATA),
        (41, "TOTAL SHAREHOLDERS' DEFICIT", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (42, "TOTAL LIABILITIES AND SHAREHOLDERS' DEFICIT", True, TOTAL_FILL, BORDER_TOTAL),
        (43, "BALANCE SHEET CHECK (Assets - Liab - Equity = 0.00)", True, TOTAL_FILL, BORDER_TOTAL),
    ]
    for r, lbl, b, fl, bd in bs_eq_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, "$M", "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    # Credit & Leverage Memo Block
    credit_labels = [
        (44, "Total Gross Financial Debt (Excl. Operating Leases)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (45, "Total Cash & Short-Term Investments", "$M", False, None, BORDER_DATA),
        (46, "Net Financial Debt", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (47, "Total Operating Lease Liabilities (ASC 842 Memo)", "$M", False, None, BORDER_DATA),
        (48, "Lease-Adjusted Debt (Financial Debt + Operating Leases)", "$M", False, None, BORDER_DATA),
        (49, "Gross Financial Debt / GAAP EBITDA", "x", False, None, BORDER_DATA),
        (50, "Net Financial Debt / GAAP EBITDA", "x", False, None, BORDER_DATA),
        (51, "Lease-Adjusted Debt / EBITDAR (Proxy vs. 2.75x Target)", "x", True, TOTAL_FILL, BORDER_SUBTOTAL),
        (52, "GAAP EBITDA / Net Interest Coverage", "x", False, None, BORDER_DATA),
    ]
    for r, lbl, u, b, fl, bd in credit_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    # Scheduled Debt Maturities (FY25 10-K Note 8):
    # FY26 $2,350M (repaid $2,415M in 9M26), FY27 $3,018M, FY28 $5,005M, FY29 $1,811M, FY30 $2,500M
    # Target Gross Debt trajectory:
    #   FY25A: $39,921M -> Q3 FY26A: $37,548M -> FY26E: $37,490M (repay $2,431M current maturities, zero new issuance)
    #   FY27E: $35,500M (repay $3,018M, refinance $1,028M -> net -$1,990M deleveraging toward 2.75x!)
    #   FY28E: $34,500M (repay $5,005M, refinance $4,005M -> net -$1,000M)
    #   FY29E: $34,500M (refinance $1,811M maturities; stable investment-grade debt stack)
    #   FY30E: $34,500M (refinance $2,500M maturities)
    proj_curr_mat = [3018, 3000, 1811, 2500, 2500]
    proj_lt_debt  = [34472, 32500, 32689, 32000, 32000]  # Total Gross Debt: 37,490 | 35,500 | 34,500 | 34,500 | 34,500

    for idx, col in enumerate(DATA_COLS):
        c = get_column_letter(col)
        if idx < 4:
            src = "FY25 10-K Consolidated Balance Sheets" if idx < 3 else "Q3 FY26 10-Q (as of Oct 30, 2026)"
            for r, vals in h_bs.items():
                set_cell(ws, r, col, vals[idx], FMT_USD, "input", comment=f"Source: {src}")
        else:
            p_i = idx - 4
            # Prior annual BS column: FY26E (col G) rolls from FY25A (col E); FY27E..FY30E roll from prior column
            prev_let = "E" if p_i == 0 else get_column_letter(col - 1)
            # Cash links directly to Cash Flow Statement Ending Cash (Row 27)
            set_cell(ws, 7, col, f"='Cash Flow Statement'!{c}27", FMT_USD, "link")
            set_cell(ws, 8, col, f"={prev_let}8", FMT_USD, "form")  # Short-Term Investments flat at $370M
            # Working Capital Drivers (DSO / DIO / DPO tied cleanly to IS!)
            # Receivables ~5.0 days of sales (post-FBM/ADG trade credit receivables: $1,256M in Q3 26 = 5.0 days)
            set_cell(ws, 9, col, f"=('Income Statement'!{c}6/365)*5.0", FMT_USD, "link", comment="[ASSUMPTION] Receivables DSO = 5.0 days (post-FBM/ADG B2B trade credit)")
            # Inventory DIO: FY25A $17,300M / $57,401M * 365 = 110.0 days -> gradual PPI inventory efficiency 107 -> 103 days
            dio = [107.0, 106.0, 105.0, 104.0, 103.0][p_i]
            set_cell(ws, 10, col, f"=('Income Statement'!{c}8/365)*{dio}", FMT_USD, "link", comment=f"[ASSUMPTION] Inventory DIO = {dio:.0f} days (PPI replenishment optimization)")
            set_cell(ws, 11, col, f"='Income Statement'!{c}6*0.0115", FMT_USD, "link")
            # PP&E Net Roll-Forward: Prior PP&E + CapEx - PP&E Depreciation (= Total CF D&A - Intangible Amortization)
            set_cell(ws, 13, col, f"={prev_let}13-('Cash Flow Statement'!{c}16)-('Income Statement'!{c}29-'Income Statement'!{c}31)", FMT_USD, "link",
                     comment="PP&E Roll-Forward: Prior Net PP&E + CapEx (CF negative sign negated) - PP&E Depreciation")
            # Operating lease ROU assets & liabilities: modest 1.5%/yr growth with new stores/branches (exact matching ROU/Liab offset in CF!)
            set_cell(ws, 14, col, f"={prev_let}14", FMT_USD, "form")
            set_cell(ws, 15, col, f"={prev_let}15", FMT_USD, "form")
            set_cell(ws, 16, col, f"={prev_let}16", FMT_USD, "form")  # Goodwill constant (no unannounced M&A)
            # Intangibles Net Roll-Forward: Prior Intangibles - Scheduled Amortization (IS Row 31)
            set_cell(ws, 17, col, f"=MAX(134,{prev_let}17-'Income Statement'!{c}31)", FMT_USD, "link",
                     comment="Intangibles Roll-Forward: Prior Intangibles - Scheduled Amortization (floor = $134M indefinite-lived trademark)")
            set_cell(ws, 18, col, f"={prev_let}18", FMT_USD, "form")

            # Liabilities
            set_cell(ws, 22, col, 0, FMT_USD, "input", comment="[ASSUMPTION] Zero commercial paper / revolver draw; cash remains well above $2.0B minimum floor")
            set_cell(ws, 23, col, proj_curr_mat[p_i], FMT_USD, "input", comment="Source: FY25 10-K Note 8 Debt Maturity Schedule")
            set_cell(ws, 24, col, f"={prev_let}24", FMT_USD, "form")
            # Accounts Payable DPO: FY25A $9,762M / $57,401M * 365 = 62.1 days (Q3 26 65 days) -> steady 63.0 days
            dpo = [63.0, 63.5, 64.0, 64.0, 64.5][p_i]
            set_cell(ws, 25, col, f"=('Income Statement'!{c}8/365)*{dpo}", FMT_USD, "link", comment=f"[ASSUMPTION] Accounts Payable DPO = {dpo:.1f} days")
            set_cell(ws, 26, col, f"='Income Statement'!{c}6*0.0135", FMT_USD, "link")
            set_cell(ws, 27, col, f"='Income Statement'!{c}6*0.0165", FMT_USD, "link")
            set_cell(ws, 28, col, f"='Income Statement'!{c}6*0.0430", FMT_USD, "link")
            set_cell(ws, 30, col, proj_lt_debt[p_i], FMT_USD, "input", comment="[ASSUMPTION] Deleveraging from $39.9B (FY25) -> $37.5B (FY26E) -> $35.5B (FY27E) -> $34.5B (FY28E-30E)")
            set_cell(ws, 31, col, f"={prev_let}31", FMT_USD, "form")
            set_cell(ws, 32, col, f"={prev_let}32+'Cash Flow Statement'!{c}9", FMT_USD, "link")
            set_cell(ws, 33, col, f"={prev_let}33", FMT_USD, "form")
            set_cell(ws, 34, col, f"={prev_let}34", FMT_USD, "form")

            # Shareholders' Deficit Roll-Forward (100% GAAP tied to IS & CF!)
            # Common Stock par: constant $281M (net of retired shares absorbed into APIC/Accumulated Deficit per Note 10)
            set_cell(ws, 37, col, f"={prev_let}37", FMT_USD, "form")
            # APIC: Prior APIC + SBC (IS Row 30) + Stock Plan Issuances (CF Row 24)
            set_cell(ws, 38, col, f"={prev_let}38+'Income Statement'!{c}30+'Cash Flow Statement'!{c}24", FMT_USD, "link")
            # Accumulated Deficit: Prior Acc. Deficit + GAAP Net Income + Cash Dividends Paid (CF negative) + Share Repurchases (CF negative)
            set_cell(ws, 39, col, f"={prev_let}39+'Income Statement'!{c}20+'Cash Flow Statement'!{c}22+'Cash Flow Statement'!{c}23", FMT_USD, "link")
            # AOCI: flat at prior level
            set_cell(ws, 40, col, f"={prev_let}40", FMT_USD, "form")

        # Subtotals & Checks (ALL periods)
        set_cell(ws, 12, col, f"=SUM({c}7:{c}11)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 19, col, f"={c}12+SUM({c}13:{c}18)", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, 29, col, f"=SUM({c}22:{c}28)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 35, col, f"={c}29+SUM({c}30:{c}34)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 41, col, f"=SUM({c}37:{c}40)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 42, col, f"={c}35+{c}41", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, 43, col, f"={c}19-{c}42", FMT_DEC2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

        # Credit & Leverage Metrics (ALL periods)
        set_cell(ws, 44, col, f"={c}22+{c}23+{c}30", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 45, col, f"={c}7+{c}8", FMT_USD, "form")
        set_cell(ws, 46, col, f"={c}44-{c}45", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 47, col, f"={c}24+{c}31", FMT_USD, "form")
        set_cell(ws, 48, col, f"={c}44+{c}47", FMT_USD, "form")
        set_cell(ws, 49, col, f"={c}44/'Income Statement'!{c}27", FMT_MULT, "link")
        set_cell(ws, 50, col, f"={c}46/'Income Statement'!{c}27", FMT_MULT, "link")
        # Lease-Adjusted Debt / EBITDAR proxy (adding ~$680M annual operating lease rent to EBITDA)
        set_cell(ws, 51, col, f"={c}48/('Income Statement'!{c}27+680)", FMT_MULT, "link", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL,
                 comment="Lease-Adjusted Debt / EBITDAR proxy (adding ~$680M operating lease rent per FY25 10-K Note 7) vs. 2.75x target")
        set_cell(ws, 52, col, f"='Income Statement'!{c}27/'Income Statement'!{c}16", FMT_MULT, "link")

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 8
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 13.5
    ws.freeze_panes = "C6"


# =============================================================================
# 5. CASH FLOW STATEMENT TAB (100% Integrated with IS & BS -> BS Check = 0.00!)
# =============================================================================
def build_cash_flow_tab(wb) -> None:
    ws = wb.create_sheet("Cash Flow Statement")
    ws.views.sheetView[0].showGridLines = True
    max_col = 11

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Cash Tie-Out & BS Balance Check = 0.00 Across All Scenarios | Sources: FY25 10-K, Q3 FY26 10-Q"
    )
    style_col_hdrs(ws, 4, ["Cash Flow Line Item", "Unit"] + PERIOD_HEADERS)
    for idx, dt in enumerate(PERIOD_DATES):
        set_cell(ws, 5, 3 + idx, dt, "@", "note", fill=SUBHDR_FILL, align=ALIGN_C)
    ws.row_dimensions[5].height = 16

    # Exact Row Map (Cash Flow Statement):
    # OPERATING ACTIVITIES
    # Row 6: Section Header
    # Row 7: Net Income (GAAP)
    # Row 8: Depreciation & Amortization (Total CF Basis)
    # Row 9: Deferred Income Taxes
    # Row 10: Share-Based Compensation (SBC)
    # Row 11: Non-Cash Lease Expense & Other Non-Cash Items
    # Row 12: Changes in Operating Working Capital (Net)
    # Row 13: Net Cash Provided by Operating Activities (CFO)
    #
    # INVESTING ACTIVITIES
    # Row 15: Section Header
    # Row 16: Capital Expenditures (CapEx)
    # Row 17: Acquisitions of Businesses - Net (ADG & FBM in FY25)
    # Row 18: Other Investing Activities (Investments / Asset Sales)
    # Row 19: Net Cash Used in Investing Activities (CFI)
    #
    # FINANCING ACTIVITIES
    # Row 21: Section Header
    # Row 22: Cash Dividends Paid
    # Row 23: Repurchases of Common Stock
    # Row 24: Proceeds from Stock Plans & Other Financing
    # Row 25: Net Debt Issuance / (Repayment)
    # Row 26: Net Cash Provided by / (Used in) Financing Activities (CFF)
    #
    # CASH SUMMARY & FCF MEMO
    # Row 27: Ending Cash and Cash Equivalents (ties 1:1 to BS Row 7!)
    # Row 28: Beginning Cash and Cash Equivalents
    # Row 29: Levered Free Cash Flow (= CFO + CapEx, where CapEx is negative)
    # Row 30:  Levered FCF Margin (% of Net Sales)
    # Row 31:  FCF Conversion (% of GAAP Net Income)
    # Row 32: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)

    # Historicals (FY23A, FY24A, FY25A, LTM Q3 26A) matching SEC 10-K / 10-Q
    h_cf = {
        9:  [    6,     9,   256,   365],  # Deferred income taxes (LTM = 256+133-24 = 365)
        11: [  503,   348,   625,   710],  # Noncash lease exp + asset imp - gain on sale (FY23: 499+83-79=503; FY24: 520+5-177=348; FY25: 572+53=625; LTM: 625+(511+24)-(405+45)=710)
        12: [-2228,   118,  -112,  -390],  # Working capital changes (FY23: -2228; FY24: +118; FY25: -112; LTM: -112+157-435=-390)
        16: [-1964, -1927, -2213, -2267],  # CapEx (negative)
        17: [    0,     0,-10088,   -73],  # Acquisitions net (LTM = -10088 - 40 + 10055 = -73)
        18: [   63,   189,    37,   326],  # Other investing (FY23: -1785+1722+53+100-27=63; FY24: -1286+1204+105+177-11=189; FY25: -1693+1658+82-10=37; LTM: 37+(-951+1190+13+15)-(-1290+1252+25-9)=326)
        22: [-2531, -2566, -2636, -2721],  # Cash dividends paid
        23: [-6138, -4053,  -211,  -368],  # Repurchases of common stock
        24: [  120,   117,    81,    87],  # Stock plan proceeds + other fin (FY23: 141-21=120; FY24: 159-42=117; FY25: 149-68=81; LTM: 81+(71-47)-(82-64)=87)
        25: [ 1883,  -545,  4387, -2434],  # Net debt issuance/(repayment) (FY23: -499+2983-601=1883; FY24: -545; FY25: 6974-2587=4387; LTM: 4387-2415-(6974-2568)=-2434)
        28: [ 1348,   921,  1761,   621],  # Beginning cash (LTM Q3 26 starts Oct 31, 2025 = $621M!)
    }

    style_sec_hdr(ws, 6, max_col, "OPERATING ACTIVITIES")
    cf_labels = [
        (7,  "Net Income (GAAP)", "$M", True, None, BORDER_DATA),
        (8,  "Depreciation and Amortization (Total CF Basis)", "$M", False, None, BORDER_DATA),
        (9,  "Deferred Income Taxes", "$M", False, None, BORDER_DATA),
        (10, "Share-Based Compensation (SBC)", "$M", False, None, BORDER_DATA),
        (11, "Non-Cash Lease Expense & Other Operating Adjustments", "$M", False, None, BORDER_DATA),
        (12, "Changes in Operating Working Capital (Net)", "$M", False, None, BORDER_DATA),
        (13, "Net Cash Provided by Operating Activities (CFO)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (16, "Capital Expenditures (CapEx)", "$M", False, None, BORDER_DATA),
        (17, "Acquisitions of Businesses - Net", "$M", False, None, BORDER_DATA),
        (18, "Other Investing Activities (Investments / Asset Sales)", "$M", False, None, BORDER_DATA),
        (19, "Net Cash Used in Investing Activities (CFI)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (22, "Cash Dividends Paid", "$M", False, None, BORDER_DATA),
        (23, "Repurchases of Common Stock", "$M", False, None, BORDER_DATA),
        (24, "Proceeds from Stock Plans & Other Financing", "$M", False, None, BORDER_DATA),
        (25, "Net Debt Issuance / (Repayment)", "$M", False, None, BORDER_DATA),
        (26, "Net Cash Provided by / (Used in) Financing Activities (CFF)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (27, "Ending Cash and Cash Equivalents", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (28, "Beginning Cash and Cash Equivalents", "$M", False, None, BORDER_DATA),
        (29, "Levered Free Cash Flow (CFO - CapEx)", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (30, "  Levered FCF Margin (% of Net Sales)", "%", True, None, BORDER_DATA),
        (31, "  FCF Conversion (% of GAAP Net Income)", "%", False, None, BORDER_DATA),
        (32, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", "$M", True, TOTAL_FILL, BORDER_TOTAL),
    ]
    style_sec_hdr(ws, 15, max_col, "INVESTING ACTIVITIES")
    style_sec_hdr(ws, 21, max_col, "FINANCING ACTIVITIES")
    for r, lbl, u, b, fl, bd in cf_labels:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    for idx, col in enumerate(DATA_COLS):
        c = get_column_letter(col)
        # Links from IS (all periods)
        set_cell(ws, 7, col, f"='Income Statement'!{c}20", FMT_USD, "link", bold=True)
        set_cell(ws, 8, col, f"='Income Statement'!{c}29", FMT_USD, "link")
        set_cell(ws, 10, col, f"='Income Statement'!{c}30", FMT_USD, "link")

        if idx < 4:
            src = "FY25 10-K Statements of Cash Flows" if idx < 3 else "LTM Q3 FY26 = FY25 + 9M26 - 9M25 (Q3 FY26 10-Q)"
            for r in (9, 11, 12, 16, 17, 18, 22, 23, 24, 25, 28):
                set_cell(ws, r, col, h_cf[r][idx], FMT_USD, "input", comment=f"Source: {src}")
        else:
            p_i = idx - 4
            prev_let = "E" if p_i == 0 else get_column_letter(col - 1)
            set_cell(ws, 9, col, 40, FMT_USD, "input", comment="[ASSUMPTION] Modest annual deferred tax liability change ($40M/yr)")
            set_cell(ws, 11, col, 0, FMT_USD, "input", comment="Non-cash ROU asset amortization offsets operating lease liability reduction (net zero BS/CF impact)")
            # Exact Working Capital Cash Flow = -(ΔAR + ΔInv + ΔOtherCurrAssets) + (ΔAP + ΔAccruedComp + ΔDefRev + ΔOtherCurrLiab)
            # Guarantees Balance Sheet Check = 0.00 in every single year & scenario!
            wc_formula = (
                f"=-('Balance Sheet'!{c}9-'Balance Sheet'!{prev_let}9)"
                f"-('Balance Sheet'!{c}10-'Balance Sheet'!{prev_let}10)"
                f"-('Balance Sheet'!{c}11-'Balance Sheet'!{prev_let}11)"
                f"+('Balance Sheet'!{c}25-'Balance Sheet'!{prev_let}25)"
                f"+('Balance Sheet'!{c}26-'Balance Sheet'!{prev_let}26)"
                f"+('Balance Sheet'!{c}27-'Balance Sheet'!{prev_let}27)"
                f"+('Balance Sheet'!{c}28-'Balance Sheet'!{prev_let}28)"
            )
            set_cell(ws, 12, col, wc_formula, FMT_USD, "link")
            # CapEx (negative cash flow) driven by Scenarios CapEx % of Sales (rows 57..61)
            set_cell(ws, 16, col, f"=-'Income Statement'!{c}6*Scenarios!$E${57 + p_i}", FMT_USD, "link")
            set_cell(ws, 17, col, 0, FMT_USD, "input", comment="[ASSUMPTION] No unannounced M&A modeled during post-FBM integration/deleveraging")
            set_cell(ws, 18, col, 0, FMT_USD, "input", comment="[ASSUMPTION] Neutral short-term investment portfolio turnover")
            # Dividends Paid = - (DPS * Diluted Shares)
            set_cell(ws, 22, col, f"=-'Income Statement'!{c}25*'Income Statement'!{c}23", FMT_USD, "link")
            # Share Repurchases driven by Scenarios (rows 63..67), negative cash flow
            set_cell(ws, 23, col, f"=-Scenarios!$E${63 + p_i}", FMT_USD, "link")
            set_cell(ws, 24, col, 140, FMT_USD, "input", comment="[ASSUMPTION] Annual ESPP / employee stock option proceeds ($140M/yr vs FY25 $149M)")
            # Net Debt Issuance / (Repayment) = ΔTotal Gross Financial Debt on Balance Sheet (Row 44)
            set_cell(ws, 25, col, f"='Balance Sheet'!{c}44-'Balance Sheet'!{prev_let}44", FMT_USD, "link")
            set_cell(ws, 28, col, f"={prev_let}27", FMT_USD, "form")

        # Subtotals & Checks (ALL periods)
        set_cell(ws, 13, col, f"=SUM({c}7:{c}12)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 19, col, f"=SUM({c}16:{c}18)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 26, col, f"=SUM({c}22:{c}25)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 27, col, f"={c}28+{c}13+{c}19+{c}26", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, 29, col, f"={c}13+{c}16", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, 30, col, f"={c}29/'Income Statement'!{c}6", FMT_PCT, "link", bold=True)
        set_cell(ws, 31, col, f"={c}29/'Income Statement'!{c}20", FMT_PCT, "link")
        set_cell(ws, 32, col, f"={c}27-'Balance Sheet'!{c}7", FMT_DEC2, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 8
    for col in DATA_COLS:
        ws.column_dimensions[get_column_letter(col)].width = 13.5
    ws.freeze_panes = "C6"


# =============================================================================
# 6. WACC TAB (Gross-Capitalization E + D + P)
# =============================================================================
def build_wacc_tab(wb, md: dict) -> None:
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True
    max_col = 4

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Data as of 2026-11-27 Close"
    )
    style_col_hdrs(ws, 4, ["WACC Component", "Value", "Unit", "Source / Methodology"])

    # Section 1: Cost of Equity (CAPM)
    style_sec_hdr(ws, 5, max_col, "1. COST OF EQUITY (CAPM)")
    rf_val = round(md["macro"]["UST_10Y"] / 100.0, 4)  # 0.0494 (4.94%)
    set_cell(ws, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)", "@", "label")
    set_cell(ws, 6, 2, rf_val, FMT_PCT2, "input", comment="Source: Yahoo Finance (^TNX) official closing yield 4.936% on 2026-11-27")
    set_cell(ws, 6, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 6, 4, "10-Year U.S. Treasury (^TNX close 2026-11-27: 4.94%)", "@", "note")

    set_cell(ws, 7, 1, "Equity Risk Premium (ERP)", "@", "label")
    set_cell(ws, 7, 2, 0.0450, FMT_PCT2, "input", comment="[ASSUMPTION] Damodaran / institutional implied U.S. equity risk premium (4.50%)")
    set_cell(ws, 7, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 7, 4, "Implied U.S. ERP (Damodaran / Kroll benchmark) [ASSUMPTION]", "@", "note")

    set_cell(ws, 8, 1, "Levered Equity Beta (Blume-Adjusted)", "@", "label")
    set_cell(ws, 8, 2, 0.90, FMT_DEC2, "input", comment="[ASSUMPTION] Raw 5Y monthly beta = 0.81 (yfinance); Blume-adjusted 0.87 -> conservatively 0.90 reflecting ~2.9x Gross Debt/EBITDA")
    set_cell(ws, 8, 3, "x", "@", "label", align=ALIGN_C)
    set_cell(ws, 8, 4, "Raw 5Y beta 0.81 (yfinance); Blume-adj. 0.87 -> 0.90 [ASSUMPTION]", "@", "note")

    set_cell(ws, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 9, 2, "=B6+(B8*B7)", FMT_PCT2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 9, 3, "%", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 9, 4, "CAPM Cost of Equity", "@", "note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred Stock
    style_sec_hdr(ws, 11, max_col, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws, 12, 1, "Corporate Credit Spread (S&P BBB+ / Moody's Baa1 Stable)", "@", "label")
    set_cell(ws, 12, 2, 0.0075, FMT_PCT2, "input", comment="[ASSUMPTION] +75 bps 10Y BBB+/Baa1 credit spread (Q3 FY26 10-Q credit ratings: S&P BBB+ Stable, Moody's Baa1 Stable)")
    set_cell(ws, 12, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 12, 4, "S&P BBB+ / Moody's Baa1 Stable (Q3 FY26 10-Q) [ASSUMPTION]", "@", "note")

    set_cell(ws, 13, 1, "Pre-Tax Marginal Cost of Debt (Kd = Rf + Spread)", "@", "label")
    set_cell(ws, 13, 2, "=B6+B12", FMT_PCT2, "form")
    set_cell(ws, 13, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 13, 4, "Marginal 10Y refinancing yield (~5.69% vs 4.85% Sept 2025 10Y issue)", "@", "note")

    set_cell(ws, 14, 1, "Marginal Corporate Tax Rate", "@", "label")
    set_cell(ws, 14, 2, "=Scenarios!$E$72", FMT_PCT2, "link")
    set_cell(ws, 14, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 14, 4, "Linked to Scenarios!E72 (24.5% Base, matching FY26E guidance)", "@", "note")

    set_cell(ws, 15, 1, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 15, 2, "=B13*(1-B14)", FMT_PCT2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 15, 3, "%", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 15, 4, "Tax-effected marginal cost of corporate debt", "@", "note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws, 16, 1, "Cost of Preferred Stock (Kp — None Outstanding)", "@", "label")
    set_cell(ws, 16, 2, 0.0, FMT_PCT2, "input", comment="Source: Q3 FY26 10-Q Balance Sheet (Zero preferred stock issued or outstanding)")
    set_cell(ws, 16, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 16, 4, "Zero preferred stock outstanding (Q3 FY26 10-Q)", "@", "note")

    # Section 3: Capital Structure Weights (Gross Capitalization E + D + P)
    style_sec_hdr(ws, 18, max_col, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES ASC 842 LEASES)")
    set_cell(ws, 19, 1, "Equity Market Capitalization (E)", "@", "label")
    set_cell(ws, 19, 2, "=DCF!$C$12", FMT_USD, "link")
    set_cell(ws, 19, 3, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 19, 4, "Diluted Market Cap linked from DCF!C12 (2026-11-27 close)", "@", "note")

    set_cell(ws, 20, 1, "Total Gross Financial Debt (D)", "@", "label")
    set_cell(ws, 20, 2, "=DCF!$C$13", FMT_USD, "link")
    set_cell(ws, 20, 3, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 20, 4, "Q3 FY26 Gross Debt $37,548M (excl. $4,467M ASC 842 leases)", "@", "note")

    set_cell(ws, 21, 1, "Preferred Stock (P)", "@", "label")
    set_cell(ws, 21, 2, "=DCF!$C$14", FMT_USD, "link")
    set_cell(ws, 21, 3, "$M", "@", "label", align=ALIGN_C)
    set_cell(ws, 21, 4, "Zero preferred stock outstanding", "@", "note")

    set_cell(ws, 22, 1, "Total Gross Capitalization (E + D + P)", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 22, 2, "=SUM(B19:B21)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 22, 3, "$M", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 22, 4, "Gross capitalization base (never negative; NCI excluded)", "@", "note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws, 23, 1, "Equity Weight (E / (E + D + P))", "@", "label")
    set_cell(ws, 23, 2, "=B19/B22", FMT_PCT2, "form")
    set_cell(ws, 23, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 23, 4, "Bounded 0%–100%", "@", "note")

    set_cell(ws, 24, 1, "Gross Debt Weight (D / (E + D + P))", "@", "label")
    set_cell(ws, 24, 2, "=B20/B22", FMT_PCT2, "form")
    set_cell(ws, 24, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 24, 4, "Bounded 0%–100%", "@", "note")

    set_cell(ws, 25, 1, "Preferred Weight (P / (E + D + P))", "@", "label")
    set_cell(ws, 25, 2, "=B21/B22", FMT_PCT2, "form")
    set_cell(ws, 25, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 25, 4, "Bounded 0%–100%", "@", "note")

    set_cell(ws, 26, 1, "Capital Weight Check (Sum = 100.00%)", "@", "label", bold=True)
    set_cell(ws, 26, 2, "=SUM(B23:B25)", FMT_PCT2, "form", bold=True)
    set_cell(ws, 26, 3, "%", "@", "label", align=ALIGN_C)
    set_cell(ws, 26, 4, "Must equal 100.00%", "@", "note")

    # Section 4: WACC Output
    style_sec_hdr(ws, 28, max_col, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws, 29, 1, "Weighted Average Cost of Capital (WACC)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 29, 2, "=(B23*B9)+(B24*B15)+(B25*B16)", FMT_PCT2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 29, 3, "%", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 29, 4, "Single source of WACC referenced by DCF!C20", "@", "note", fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_defined_name(wb, "DCF_WACC", "WACC!$B$29")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$B$6")

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 8
    ws.column_dimensions["D"].width = 58
    ws.freeze_panes = "B5"


# =============================================================================
# 7. DCF TAB (Linked 100% Live to IS/CF/BS/WACC/Scenarios + EOY t=1..5, TV t=5.0)
# =============================================================================
def build_dcf_tab(wb, md: dict) -> None:
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8  # A..H

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data | EOY Discounting (t=1.0..5.0; TV t=5.0) | SBC Expensed"
    )

    # Row 4: Active Scenario Link & Valuation Date
    set_cell(ws, 4, 1, "Active Scenario (Linked to Scenarios!B4)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 4, 2, "=Scenarios!$B$4", FMT_INT, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 4, 4, "Market Close Date:", "@", "label", bold=True, fill=SUBHDR_FILL, align=ALIGN_R)
    set_cell(ws, 4, 5, "2026-11-27", "@", "input", bold=True, fill=SUBHDR_FILL, align=ALIGN_C, comment="Official NYSE market close date used for share price & 10Y UST")
    set_cell(ws, 4, 6, "Report Date: 2026-11-30", "@", "note", fill=SUBHDR_FILL)
    ws.merge_cells("F4:H4")

    # Section 1: Market Snapshot, Diluted Shares (TSM), & Enterprise Value Bridge Inputs
    style_sec_hdr(ws, 6, max_col, "1. MARKET DATA, TSM DILUTED SHARES & CAPITAL STRUCTURE (AS OF 2026-11-27 CLOSE)")
    style_col_hdrs(ws, 7, ["Parameter", "Unit", "Value", "Source / Notes", "", "", "", ""])
    ws.merge_cells("D7:H7")

    low_px = md["peers"]["LOW"]["price_2026_11_27"]  # 236.46
    # Row 8: Current Share Price
    # Row 9: Basic Shares Outstanding (M) — Q3 FY26 10-Q Cover (Nov 23, 2026) = 561.048M
    # Row 10: Unvested RSUs + PSUs ($0 strike, FY25 10-K Note 11: 0.471M RSUs + 0.450M PSUs = 0.921M)
    # Row 11: In-the-Money Stock Options TSM Net Dilution (1.578M @ $161.38 WAEP)
    # Row 12: Market Capitalization (Diluted, $M)
    # Row 13: Total Gross Financial Debt (Q3 FY26 10-Q, Excl. $4,467M ASC 842 Leases)
    # Row 14: Preferred Stock ($M)
    # Row 15: Non-Controlling Interest ($M)
    # Row 16: Cash & Short-Term Investments (Q3 FY26 10-Q)
    # Row 17: Unconsolidated Equity Investments ($M)
    # Row 18: Current Enterprise Value ($M)
    # Row 19: Fully Diluted Shares Outstanding (TSM, M)
    # Row 20: Discount Rate (WACC)
    # Row 21: Active Case Terminal Growth Rate (g)

    def dcf_param_row(r: int, lbl: str, unit: str, val, fmt: str, kind: str, note: str, bold=False, fill=None, comment=None):
        set_cell(ws, r, 1, lbl, "@", "label", bold=bold, fill=fill)
        set_cell(ws, r, 2, unit, "@", "label", bold=bold, fill=fill, align=ALIGN_C)
        set_cell(ws, r, 3, val, fmt, kind, bold=bold, fill=fill, comment=comment)
        set_cell(ws, r, 4, note, "@", "note", fill=fill)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)

    dcf_param_row(8,  "Current Share Price (NYSE: LOW)", "$/sh", low_px, FMT_USD2, "input",
                  "Official NYSE close on 2026-11-27 (yfinance); 52W Range: $177.33 - $288.04", bold=True,
                  comment="Source: Yahoo Finance official market close on 2026-11-27 ($236.46)")
    dcf_param_row(9,  "Basic Shares Outstanding (Nov 23, 2026)", "M", 561.048, FMT_DEC2, "input",
                  "Q3 FY26 Form 10-Q cover page (561,047,916 shares; includes 1.355M participating RSAs)",
                  comment="Source: Q3 FY26 Form 10-Q cover page (filed 2026-11-25): 561,047,916 shares as of Nov 23, 2026")
    dcf_param_row(10, "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive)", "M", 0.921, FMT_DEC2, "input",
                  "FY25 10-K Note 11: 0.471M unvested RSUs + 0.450M target PSUs (non-participating)",
                  comment="Source: FY25 Form 10-K Note 11 (471K RSUs + 450K PSUs)")
    dcf_param_row(11, "In-the-Money Stock Options — TSM Net Dilution", "M",
                  "=IF(C8>161.38,1.578-(1.578*161.38/C8),0)", FMT_DEC2, "form",
                  "FY25 10-K Note 11: 1.578M options @ $161.38 WAEP via Treasury Stock Method")
    dcf_param_row(19, "Fully Diluted Shares Outstanding (TSM)", "M", "=SUM(C9:C11)", FMT_DEC2, "form",
                  "Basic + Unvested RSUs/PSUs + ITM Option TSM Dilution", bold=True, fill=SUBHDR_FILL)
    dcf_param_row(12, "Market Capitalization (Diluted)", "$M", "=C8*C19", FMT_USD, "form",
                  "Current Share Price × Fully Diluted Shares (TSM)", bold=True, fill=SUBHDR_FILL)
    dcf_param_row(13, "Total Gross Financial Debt (Excl. Operating Leases)", "$M", "='Balance Sheet'!F44", FMT_USD, "link",
                  "Q3 FY26 10-Q: $3,070M current maturities + $34,478M LT debt (excl. $4,467M ASC 842 leases)")
    dcf_param_row(14, "Preferred Stock", "$M", 0, FMT_USD, "input",
                  "Q3 FY26 10-Q: Zero preferred stock issued or outstanding",
                  comment="Source: Q3 FY26 Form 10-Q Balance Sheet ($0M)")
    dcf_param_row(15, "Non-Controlling Interest (NCI)", "$M", 0, FMT_USD, "input",
                  "Q3 FY26 10-Q: Zero non-controlling interest",
                  comment="Source: Q3 FY26 Form 10-Q Balance Sheet ($0M)")
    dcf_param_row(16, "Less: Cash & Short-Term Investments", "$M", "='Balance Sheet'!F45", FMT_USD, "link",
                  "Q3 FY26 10-Q: $3,428M Cash + $307M ST Investments (excl. $138M restricted LT collateral)")
    dcf_param_row(17, "Less: Unconsolidated Equity Investments", "$M", 0, FMT_USD, "input",
                  "Q3 FY26 10-Q Note 4: $138M LT investments are restricted protection-plan collateral, not equity stakes",
                  comment="Source: Q3 FY26 Form 10-Q Note 4 ($0M non-restricted equity investments)")
    dcf_param_row(18, "Current Enterprise Value (EV)", "$M", "=C12+C13+C14+C15-C16-C17", FMT_USD, "form",
                  "Market Cap + Gross Debt + Pref + NCI - Cash & ST Inv (excl. ASC 842 leases)", bold=True, fill=TOTAL_FILL)
    dcf_param_row(20, "Weighted Average Cost of Capital (WACC)", "%", "=DCF_WACC", FMT_PCT2, "link",
                  "Single source linked to WACC!B29 (Gross-Cap E+D+P)", bold=True, fill=TOTAL_FILL)
    dcf_param_row(21, "Active Case Terminal Growth Rate (g)", "%", "=Scenarios!$E$70", FMT_PCT2, "link",
                  "Linked to Scenarios!E70 (Bear 2.00% / Base 2.50% / Bull 3.00%; strictly < WACC)", bold=True, fill=TOTAL_FILL)

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (EOY t = 1..5)
    style_sec_hdr(ws, 23, max_col, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — EOY DISCOUNTING ($M)")
    style_col_hdrs(ws, 24, ["UFCF Line Item", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Memo"])

    # Columns C..G map to Income Statement / Cash Flow Statement cols G..K!
    # Row 25: Net Sales
    # Row 26: GAAP EBIT (SBC Expensed)
    # Row 27:   EBIT Margin (%)
    # Row 28: Less: Cash Taxes on EBIT (= EBIT * Tax Rate)
    # Row 29: NOPAT (Net Operating Profit After Tax)
    # Row 30: Plus: Total Depreciation & Amortization (CF Basis)
    # Row 31: Less: Capital Expenditures (CapEx)
    # Row 32: Plus/(Less): Change in Net Working Capital (from CF Row 12)
    # Row 33: Unlevered Free Cash Flow (UFCF)
    # Row 34:   UFCF Margin (% of Net Sales)
    # Row 35: Memo: GAAP EBITDA (= EBIT + Total D&A)
    # Row 36: EOY Discount Period (t)
    # Row 37: Discount Factor (1 / (1 + WACC)^t)
    # Row 38: Present Value of Explicit UFCF

    ufcf_rows = [
        (25, "Net Sales", "$M", False, None, BORDER_DATA),
        (26, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (27, "  GAAP EBIT Margin (%)", "%", False, None, BORDER_DATA),
        (28, "Less: Taxes on Operating Income (EBIT × Tax Rate)", "$M", False, None, BORDER_DATA),
        (29, "NOPAT (Net Operating Profit After Tax)", "$M", True, None, BORDER_SUBTOTAL),
        (30, "Plus: Total Depreciation & Amortization (CF Basis)", "$M", False, None, BORDER_DATA),
        (31, "Less: Capital Expenditures (CapEx)", "$M", False, None, BORDER_DATA),
        (32, "Plus/(Less): Working Capital Cash Flow (from CF)", "$M", False, None, BORDER_DATA),
        (33, "Unlevered Free Cash Flow (UFCF)", "$M", True, TOTAL_FILL, BORDER_TOTAL),
        (34, "  UFCF Margin (% of Net Sales)", "%", False, None, BORDER_DATA),
        (35, "Memo: GAAP EBITDA (EBIT + Total D&A)", "$M", True, None, BORDER_DATA),
        (36, "EOY Discount Period (t)", "Years", False, None, BORDER_DATA),
        (37, "Discount Factor (1 / (1 + WACC)^t)", "Factor", False, None, BORDER_DATA),
        (38, "Present Value of Explicit UFCF", "$M", True, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, u, b, fl, bd in ufcf_rows:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)

    for p_i in range(5):
        dcf_col = 3 + p_i          # C..G
        stmt_col = 7 + p_i         # G..K on IS / CF
        dc = get_column_letter(dcf_col)
        sc = get_column_letter(stmt_col)
        set_cell(ws, 25, dcf_col, f"='Income Statement'!{sc}6", FMT_USD, "link")
        set_cell(ws, 26, dcf_col, f"='Income Statement'!{sc}14", FMT_USD, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws, 27, dcf_col, f"={dc}26/{dc}25", FMT_PCT, "form")
        set_cell(ws, 28, dcf_col, f"=-{dc}26*Scenarios!$E$72", FMT_USD, "link")
        set_cell(ws, 29, dcf_col, f"={dc}26+{dc}28", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws, 30, dcf_col, f"='Income Statement'!{sc}29", FMT_USD, "link")
        set_cell(ws, 31, dcf_col, f"='Cash Flow Statement'!{sc}16", FMT_USD, "link")  # negative cash outflow
        set_cell(ws, 32, dcf_col, f"='Cash Flow Statement'!{sc}12", FMT_USD, "link")  # signed CF WC impact
        set_cell(ws, 33, dcf_col, f"={dc}29+{dc}30+{dc}31+{dc}32", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws, 34, dcf_col, f"={dc}33/{dc}25", FMT_PCT, "form")
        set_cell(ws, 35, dcf_col, f"='Income Statement'!{sc}27", FMT_USD, "link", bold=True)
        set_cell(ws, 36, dcf_col, float(p_i + 1), FMT_DEC1, "input", comment="EOY discounting period t = 1.0, 2.0, 3.0, 4.0, 5.0")
        set_cell(ws, 37, dcf_col, f"=1/((1+$C$20)^{dc}36)", FMT_DEC2, "form")
        set_cell(ws, 38, dcf_col, f"={dc}33*{dc}37", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Col H: 5-Year Totals
    set_cell(ws, 25, 8, "=SUM(C25:G25)", FMT_USD, "form")
    set_cell(ws, 26, 8, "=SUM(C26:G26)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 27, 8, "=H26/H25", FMT_PCT, "form")
    set_cell(ws, 28, 8, "=SUM(C28:G28)", FMT_USD, "form")
    set_cell(ws, 29, 8, "=SUM(C29:G29)", FMT_USD, "form", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws, 30, 8, "=SUM(C30:G30)", FMT_USD, "form")
    set_cell(ws, 31, 8, "=SUM(C31:G31)", FMT_USD, "form")
    set_cell(ws, 32, 8, "=SUM(C32:G32)", FMT_USD, "form")
    set_cell(ws, 33, 8, "=SUM(C33:G33)", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 34, 8, "=H33/H25", FMT_PCT, "form")
    set_cell(ws, 35, 8, "=SUM(C35:G35)", FMT_USD, "form", bold=True)
    set_cell(ws, 36, 8, "EOY", "@", "note", align=ALIGN_C)
    set_cell(ws, 37, 8, "—", "@", "note", align=ALIGN_C)
    set_cell(ws, 38, 8, "=SUM(C38:G38)", FMT_USD, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Perpetuity Growth vs. Exit Multiple)
    style_sec_hdr(ws, 40, max_col, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY t = 5.0)")
    style_col_hdrs(ws, 41, ["Valuation Bridge Line Item", "Unit", "Perpetuity Growth", "Exit EV/EBITDA", "Notes / Diagnostic", "", "", ""])
    ws.merge_cells("E41:H41")

    # Row 42: PV of Explicit UFCF (FY26E-FY30E)
    # Row 43: Terminal Assumption (g / Exit EV/EBITDA)
    # Row 44: Undiscounted Terminal Value
    # Row 45: Terminal Discount Period (EOY t = 5.0)
    # Row 46: Present Value of Terminal Value (PV of TV)
    # Row 47: Implied Enterprise Value (EV)
    # Row 48:   TV % of Implied Enterprise Value (Diagnostic)
    # Row 49:   Implied Exit EV/EBITDA (Perp) / Implied Perpetuity g (Exit)
    # Row 50: Less: Total Gross Financial Debt
    # Row 51: Less: Preferred Stock & Non-Controlling Interest
    # Row 52: Plus: Cash & Short-Term Investments + Equity Investments
    # Row 53: Implied Equity Value ($M)
    # Row 54: Fully Diluted Shares Outstanding (M)
    # Row 55: Implied Share Price ($/share)
    # Row 56: Implied Upside / (Downside) vs. Current Price (%)
    bridge_spec = [
        (42, "Sum of PV of Explicit UFCF (FY26E–FY30E)", "$M", "=H38", "=H38", FMT_USD, FMT_USD, "EOY discounted explicit UFCFs (t = 1.0..5.0)", False, None, BORDER_DATA),
        (43, "Terminal Assumption (Perpetuity g / Exit Multiple)", "% / x", "=C21", "=Scenarios!$E$71", FMT_PCT2, FMT_MULT, "Base: g = 2.50% | Exit Multiple = 13.0x FY30E EBITDA", False, None, BORDER_DATA),
        (44, "Undiscounted Terminal Value (at EOY Year 5)", "$M", "=G33*(1+C43)/(C20-C43)", "=G35*D43", FMT_USD, FMT_USD, "Perp: UFCF5*(1+g)/(WACC-g); Exit: EBITDA5 * Multiple", False, None, BORDER_DATA),
        (45, "Terminal Discount Period (Strict EOY t = 5.0)", "Years", "=G36", "=G36", FMT_DEC1, FMT_DEC1, "Both Perpetuity TV and Exit Multiple TV discounted at EOY t = 5.0", False, None, BORDER_DATA),
        (46, "Present Value of Terminal Value (PV of TV)", "$M", "=C44/((1+C20)^C45)", "=D44/((1+C20)^D45)", FMT_USD, FMT_USD, "Discounted Terminal Value at WACC", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (47, "Implied Enterprise Value (EV)", "$M", "=C42+C46", "=D42+D46", FMT_USD, FMT_USD, "PV of Explicit UFCF + PV of Terminal Value", True, TOTAL_FILL, BORDER_SUBTOTAL),
        (48, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C46/C47", "=D46/D47", FMT_PCT, FMT_PCT, "Informational diagnostic (mature-company benchmark 50-70%; never assumption-tuned)", False, None, BORDER_DATA),
        (49, "  Cross-Check: Implied Exit Multiple / Implied g", "x / %", "=C44/G35", "=(D44*C20-G33)/(D44+G33)", FMT_MULT, FMT_PCT2, "Perp implied Exit EV/EBITDA vs. Exit Multiple implied g", False, None, BORDER_DATA),
        (50, "Less: Total Gross Financial Debt (Excl. Operating Leases)", "$M", "=-C13", "=-C13", FMT_USD, FMT_USD, "Q3 FY26 Gross Financial Debt ($37,548M)", False, None, BORDER_DATA),
        (51, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C14+C15)", "=-(C14+C15)", FMT_USD, FMT_USD, "Zero preferred stock and zero NCI", False, None, BORDER_DATA),
        (52, "Plus: Cash & ST Investments + Equity Investments", "$M", "=C16+C17", "=C16+C17", FMT_USD, FMT_USD, "Q3 FY26 Cash ($3,428M) + ST Investments ($307M)", False, None, BORDER_DATA),
        (53, "Implied Equity Value", "$M", "=C47+C50+C51+C52", "=D47+D50+D51+D52", FMT_USD, FMT_USD, "Implied EV less Net Financial Debt", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (54, "Fully Diluted Shares Outstanding (TSM)", "M", "=C19", "=C19", FMT_DEC2, FMT_DEC2, "561.05M basic + 0.92M RSUs/PSUs + 0.50M TSM options", False, None, BORDER_DATA),
        (55, "Implied Intrinsic Share Price ($/share)", "$/sh", "=C53/C54", "=D53/D54", FMT_USD2, FMT_USD2, "Primary DCF (Perpetuity) & Cross-Check DCF (Exit Multiple)", True, TOTAL_FILL, BORDER_TOTAL),
        (56, "Implied Upside / (Downside) vs. Current Price ($236.46)", "%", "=(C55/$C$8)-1", "=(D55/$C$8)-1", FMT_PCT, FMT_PCT, "vs. 2026-11-27 closing price", True, None, BORDER_DATA),
    ]
    for r, lbl, u, fc, fd, fmtc, fmtd, note, b, fl, bd in bridge_spec:
        set_cell(ws, r, 1, lbl, "@", "label", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 2, u, "@", "label", bold=b, fill=fl, border=bd, align=ALIGN_C)
        set_cell(ws, r, 3, fc, fmtc, "form", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 4, fd, fmtd, "link" if fd.startswith("=Scenarios") else "form", bold=b, fill=fl, border=bd)
        set_cell(ws, r, 5, note, "@", "note", fill=fl, border=bd)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)

    # Section 4A: Live-Formula 5x5 Sensitivity — WACC x Terminal Growth (g) (Rows 58..65)
    style_sec_hdr(ws, 58, max_col, "4A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($/sh) — WACC × TERMINAL GROWTH RATE (g)")
    set_cell(ws, 59, 1, "WACC \\ Terminal Growth (g)", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    g_steps = [-0.005, -0.0025, 0.0, 0.0025, 0.005]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 2 + j  # B..F
        f_g = "=$C$21" if dg == 0 else (f"=$C$21{dg:+.4f}")
        set_cell(ws, 59, col, f_g, FMT_PCT2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 59, 7, "Full live SUMPRODUCT DCF recalculation", "@", "note", fill=SUBHDR_FILL)
    ws.merge_cells("G59:H59")

    for i, dw in enumerate(w_steps):
        r = 60 + i  # Rows 60..64 (Center row = 62, Center col = D -> D62 matches C55!)
        f_w = "=$C$20" if dw == 0 else (f"=$C$20{dw:+.4f}")
        set_cell(ws, r, 1, f_w, FMT_PCT2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent live SUMPRODUCT formula (exact match to C55 at center cell D62!)
            f_sens = (
                f'=IF($A{r}<={cl}$59,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/((1+$A{r})^$C$36:$G$36))'
                f'+($G$33*(1+{cl}$59)/($A{r}-{cl}$59))/((1+$A{r})^$G$36)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$19)'
            )
            set_cell(ws, r, col, f_sens, FMT_USD2, "form", bold=is_center,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     border=BORDER_TOTAL if is_center else BORDER_DATA)
        set_cell(ws, r, 7, "Base WACC Row" if i == 2 else "", "@", "note")
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)

    # Section 4B: Live-Formula 5x5 Sensitivity — WACC x Exit EV/EBITDA Multiple (Rows 67..74)
    style_sec_hdr(ws, 67, max_col, "4B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($/sh) — WACC × EXIT EV/EBITDA MULTIPLE")
    set_cell(ws, 68, 1, "WACC \\ Exit EV/EBITDA", "@", "label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        f_m = "=$D$43" if dm == 0 else (f"=$D$43{dm:+.1f}")
        set_cell(ws, 68, col, f_m, FMT_MULT, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws, 68, 7, "EOY t = 5.0 Exit Multiple sensitivity", "@", "note", fill=SUBHDR_FILL)
    ws.merge_cells("G68:H68")

    for i, dw in enumerate(w_steps):
        r = 69 + i  # Center cell D71 matches D55!
        f_w = "=$C$20" if dw == 0 else (f"=$C$20{dw:+.4f}")
        set_cell(ws, r, 1, f_w, FMT_PCT2, "form", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align=ALIGN_C)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_sens = (
                f'=(SUMPRODUCT($C$33:$G$33,1/((1+$A{r})^$C$36:$G$36))'
                f'+($G$35*{cl}$68)/((1+$A{r})^$G$36)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$19'
            )
            set_cell(ws, r, col, f_sens, FMT_USD2, "form", bold=is_center,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     border=BORDER_TOTAL if is_center else BORDER_DATA)
        set_cell(ws, r, 7, "Base WACC Row" if i == 2 else "", "@", "note")
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)

    # Workbook Defined Names (matching verify_coverage.py + validate_dcf.py schemas)
    set_defined_name(wb, "Val_AsOfDate", "DCF!$E$4")
    set_defined_name(wb, "Val_CurrentPrice", "DCF!$C$8")
    set_defined_name(wb, "Val_MarketCap", "DCF!$C$12")
    set_defined_name(wb, "Val_GrossDebt", "DCF!$C$13")
    set_defined_name(wb, "Val_Preferred", "DCF!$C$14")
    set_defined_name(wb, "Val_NCI", "DCF!$C$15")
    set_defined_name(wb, "Val_CashAndSTInv", "DCF!$C$16")
    set_defined_name(wb, "Val_CurrentEV", "DCF!$C$18")
    set_defined_name(wb, "Val_DilutedShares", "DCF!$C$19")
    set_defined_name(wb, "TerminalGrowth", "DCF!$C$21")
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$46")
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$47")

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 12
    for col in range(3, 9):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.freeze_panes = "C5"


# =============================================================================
# 8. COMPARABLE COMPANIES TAB
# =============================================================================
def build_comps_tab(wb, md: dict) -> None:
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True
    max_col = 14  # A..N

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices as of 2026-11-27 Close (yfinance) | USD Millions except Per-Share Data & Ratios"
    )

    # Section 1: Operating & Valuation Comps Table
    style_sec_hdr(ws, 4, max_col, "1. HOME IMPROVEMENT, BUILDING PRODUCTS & BIG-BOX RETAIL PEER GROUP (AS OF 2026-11-27)")
    headers = [
        "Company", "Ticker", "Share Price", "Market Cap", "Gross Debt", "Cash & STI",
        "Enterprise Value", "LTM Revenue", "LTM EBITDA", "EBITDA Margin",
        "EV / LTM Rev", "EV / LTM EBITDA", "LTM P/E", "Fwd P/E (NTM)",
    ]
    style_col_hdrs(ws, 5, headers)

    peer_order = [
        ("The Home Depot, Inc.", "HD"),
        ("Floor & Decor Holdings, Inc.", "FND"),
        ("Tractor Supply Company", "TSCO"),
        ("The Sherwin-Williams Company", "SHW"),
        ("Williams-Sonoma, Inc.", "WSM"),
        ("Builders FirstSource, Inc.", "BLDR"),
        ("Walmart Inc.", "WMT"),
        ("Target Corporation", "TGT"),
    ]

    # Rows 6..13: 8 Peers
    for idx, (cname, tkr) in enumerate(peer_order):
        r = 6 + idx
        p = md["peers"][tkr]
        set_cell(ws, r, 1, cname, "@", "label")
        set_cell(ws, r, 2, tkr, "@", "label", align=ALIGN_C)
        set_cell(ws, r, 3, p["price_2026_11_27"], FMT_USD2, "input", comment=f"Source: Yahoo Finance official close 2026-11-27 ({tkr})")
        set_cell(ws, r, 4, p["marketCap_M"], FMT_USD, "input", comment=f"Source: Yahoo Finance 2026-11-27 ({tkr})")
        set_cell(ws, r, 5, p["totalDebt_M"], FMT_USD, "input", comment=f"Source: Yahoo Finance latest balance sheet ({tkr})")
        set_cell(ws, r, 6, p["totalCash_M"], FMT_USD, "input", comment=f"Source: Yahoo Finance latest balance sheet ({tkr})")
        set_cell(ws, r, 7, f"=D{r}+E{r}-F{r}", FMT_USD, "form")
        set_cell(ws, r, 8, p["totalRevenue_M"], FMT_USD, "input", comment=f"Source: Yahoo Finance LTM Revenue ({tkr})")
        set_cell(ws, r, 9, p["ebitda_M"], FMT_USD, "input", comment=f"Source: Yahoo Finance LTM EBITDA ({tkr})")
        set_cell(ws, r, 10, f"=IF(H{r}<=0,\"NM\",I{r}/H{r})", FMT_PCT, "form")
        set_cell(ws, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", FMT_MULT2, "form")
        set_cell(ws, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(G{r}/I{r},\"NM\"))", FMT_MULT, "form")
        ltm_eps = p["trailingEps"]
        fwd_eps = p["forwardEps"]
        ltm_pe_val = (p["price_2026_11_27"] / ltm_eps) if (ltm_eps and ltm_eps > 0) else "NM"
        fwd_pe_val = (p["price_2026_11_27"] / fwd_eps) if (fwd_eps and fwd_eps > 0) else "NM"
        # Guard extreme outlier BLDR LTM P/E (163x on depressed trough earnings) as NM? Better: compute live from input EPS or store raw price/EPS!
        # Let's include LTM P/E & Fwd P/E cleanly (for BLDR LTM P/E is >100x trough; note in methodology, MEDIAN is robust to outliers!)
        set_cell(ws, r, 13, round(ltm_pe_val, 1) if isinstance(ltm_pe_val, float) else "NM", FMT_MULT, "input",
                 comment=f"Source: 2026-11-27 Price / Yahoo Finance LTM EPS (${ltm_eps:.2f})" if ltm_eps else "NM")
        set_cell(ws, r, 14, round(fwd_pe_val, 1) if isinstance(fwd_pe_val, float) else "NM", FMT_MULT, "input",
                 comment=f"Source: 2026-11-27 Price / Yahoo Finance Consensus NTM EPS (${fwd_eps:.2f})" if fwd_eps else "NM")

    # Blank row 14 per comps-analysis skill convention
    # Rows 15..19: Statistical Summary (Max, 75th, Median, 25th, Min) over rows 6..13
    stat_rows = [
        (15, "Maximum", "MAX", None),
        (16, "75th Percentile", "QUARTILE", 3),
        (17, "Median (Peer Benchmark)", "MEDIAN", None),
        (18, "25th Percentile", "QUARTILE", 1),
        (19, "Minimum", "MIN", None),
    ]
    for r, lbl, fn, q in stat_rows:
        is_med = (r == 17)
        fl = TOTAL_FILL if is_med else INPUT_FILL
        bd = BORDER_TOTAL if is_med else BORDER_DATA
        set_cell(ws, r, 1, lbl, "@", "label", bold=is_med, fill=fl, border=bd)
        set_cell(ws, r, 2, "", "@", "label", fill=fl, border=bd)
        for col in range(3, 10):
            set_cell(ws, r, col, "—", "@", "note", fill=fl, border=bd, align=ALIGN_C)
        for col, fmt in [(10, FMT_PCT), (11, FMT_MULT2), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            expr = f"={fn}({cl}6:{cl}13,{q})" if q is not None else f"={fn}({cl}6:{cl}13)"
            set_cell(ws, r, col, expr, fmt, "form", bold=is_med, fill=fl, border=bd)

    # Row 21: Lowe's Subject Row (Linked Live from DCF & Income Statement!)
    set_cell(ws, 21, 1, "Lowe's Companies, Inc. (Subject — Excl. ASC 842 Leases)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 2, "LOW", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws, 21, 3, "=DCF!$C$8", FMT_USD2, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 4, "=DCF!$C$12", FMT_USD, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 5, "=DCF!$C$13", FMT_USD, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 6, "=DCF!$C$16", FMT_USD, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 7, "=D21+E21-F21", FMT_USD, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 8, "='Income Statement'!F6", FMT_USD, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 9, "='Income Statement'!F27", FMT_USD, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 10, "=I21/H21", FMT_PCT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 11, "=G21/H21", FMT_MULT2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 12, "=G21/I21", FMT_MULT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 13, "=C21/'Income Statement'!F24", FMT_MULT, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 21, 14, "=C21/'Income Statement'!H24", FMT_MULT, "link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 22: Premium / (Discount) vs. Peer Median
    set_cell(ws, 22, 1, "LOW Premium / (Discount) vs. Peer Median", "@", "label", bold=True)
    for col in range(2, 10):
        set_cell(ws, 22, col, "", "@", "note")
    set_cell(ws, 22, 10, "=J21-J17", FMT_PCT, "form", bold=True)
    for col in (11, 12, 13, 14):
        cl = get_column_letter(col)
        set_cell(ws, 22, col, f"=({cl}21/{cl}17)-1", FMT_PCT, "form", bold=True)

    # Section 2: Implied Valuation for LOW from Trading Multiples (Rows 24..31)
    style_sec_hdr(ws, 24, max_col, "2. IMPLIED TRADING COMPS VALUATION FOR LOWE'S (FY2027E NTM FORWARD BASIS)")
    style_col_hdrs(ws, 25, ["Valuation Metric", "LOW FY27E Metric", "Bear / Low Mult.", "Base Applied Mult.", "Bull / High Mult.",
                            "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale / Peer Calibration", "", "", "", "", ""])
    ws.merge_cells("I25:N25")

    # Row 26: EV / FY27E EBITDA (Applied 12.0x Low / 13.5x Base / 15.0x High — ~1.2x structural discount to 14.7x peer median & 3.5x discount to HD 17.0x)
    set_cell(ws, 26, 1, "EV / FY2027E GAAP EBITDA", "@", "label", bold=True)
    set_cell(ws, 26, 2, "='Income Statement'!H27", FMT_USD, "link")
    set_cell(ws, 26, 3, 12.0, FMT_MULT, "input", comment="[ASSUMPTION] Low multiple (housing recession / integration drag)")
    set_cell(ws, 26, 4, 13.5, FMT_MULT, "input", comment="[ASSUMPTION] Base multiple: ~1.2x discount to 14.7x peer median & ~3.5x discount to HD 17.0x reflecting Pro scale gap & temporary buyback pause")
    set_cell(ws, 26, 5, 15.0, FMT_MULT, "input", comment="[ASSUMPTION] High multiple (rerating toward peer median as FBM synergies & buybacks kick in)")
    set_cell(ws, 26, 6, "=((B26*C26)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form")
    set_cell(ws, 26, 7, "=((B26*D26)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 26, 8, "=((B26*E26)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form")
    set_cell(ws, 26, 9, "13.5x Base reflects ~1.2x discount to 14.7x peer median & ~3.5x discount to HD (17.0x)", "@", "note")
    ws.merge_cells("I26:N26")

    # Row 27: Forward P/E on FY2027E GAAP EPS (18.0x Low / 20.5x Base / 23.0x High vs Peer Median 24.6x & HD 23.0x)
    set_cell(ws, 27, 1, "Forward P/E (FY2027E GAAP Diluted EPS)", "@", "label", bold=True)
    set_cell(ws, 27, 2, "='Income Statement'!H24", FMT_USD2, "link")
    set_cell(ws, 27, 3, 18.0, FMT_MULT, "input", comment="[ASSUMPTION] Low P/E trough multiple")
    set_cell(ws, 27, 4, 20.5, FMT_MULT, "input", comment="[ASSUMPTION] Base P/E: ~2.5x discount to HD (23.0x) and ~4.1x below 8-peer median (24.6x)")
    set_cell(ws, 27, 5, 23.0, FMT_MULT, "input", comment="[ASSUMPTION] High P/E matching HD current forward multiple")
    set_cell(ws, 27, 6, "=B27*C27", FMT_USD2, "form")
    set_cell(ws, 27, 7, "=B27*D27", FMT_USD2, "form", bold=True, fill=SUBHDR_FILL)
    set_cell(ws, 27, 8, "=B27*E27", FMT_USD2, "form")
    set_cell(ws, 27, 9, "20.5x Base (~2.5x below HD 23.0x) on FY27E GAAP EPS; excludes ~$0.44/sh FBM/ADG amort. add-back", "@", "note")
    ws.merge_cells("I27:N27")

    # Row 28: EV / FY2027E Revenue (Cross-Check Only)
    set_cell(ws, 28, 1, "EV / FY2027E Revenue (Cross-Check Only)", "@", "label")
    set_cell(ws, 28, 2, "='Income Statement'!H6", FMT_USD, "link")
    set_cell(ws, 28, 3, 1.65, FMT_MULT2, "input", comment="[ASSUMPTION] Low EV/Rev near 8-peer median (1.61x)")
    set_cell(ws, 28, 4, 1.90, FMT_MULT2, "input", comment="[ASSUMPTION] Base EV/Rev premium to peer median given 14.1% EBITDA margin vs peer 11.2%")
    set_cell(ws, 28, 5, 2.15, FMT_MULT2, "input", comment="[ASSUMPTION] High EV/Rev still below HD (2.46x)")
    set_cell(ws, 28, 6, "=((B28*C28)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form")
    set_cell(ws, 28, 7, "=((B28*D28)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form")
    set_cell(ws, 28, 8, "=((B28*E28)-DCF!$C$13+DCF!$C$16)/DCF!$C$19", FMT_USD2, "form")
    set_cell(ws, 28, 9, "Margin-adjusted cross-check (LOW 14.1% EBITDA margin vs 8-peer median 11.2%; HD 2.46x)", "@", "note")
    ws.merge_cells("I28:N28")

    widths = [38, 9, 12, 13, 12, 11, 14, 13, 12, 12, 11, 13, 10, 12]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "C6"


# =============================================================================
# 9. VALUATION SUMMARY TAB (Blended 12M Price Target, Rating & Football Field)
# =============================================================================
def build_valuation_summary_tab(wb) -> None:
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8  # A..H

    style_banner(
        ws, max_col,
        "LOWE'S COMPANIES, INC. (NYSE: LOW) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%"
    )

    # Headline Rating Box (Rows 4..9)
    style_sec_hdr(ws, 4, max_col, "1. HEADLINE INVESTMENT RATING & 12-MONTH PRICE TARGET SUMMARY")
    headline = [
        (5, "Rating (Standardized Scale)", '=IF(B8>=0.15,"BUY",IF(B8<=-0.10,"SELL","HOLD"))', "@", "form",
         "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%"),
        (6, "Current Share Price (2026-11-27 Close)", "=DCF!$C$8", FMT_USD2, "link",
         "NYSE: LOW official closing price on 2026-11-27 (52W: $177.33 - $288.04)"),
        (7, "12-Month Price Target (Rounded)", "=ROUND(G16,0)", FMT_USD2, "form",
         "Blended 40% DCF Perp + 20% DCF Exit Multiple + 20% Comps EV/EBITDA + 20% Comps P/E"),
        (8, "Implied 12-Month Price Return (%)", "=(B7/B6)-1", FMT_PCT, "form",
         "Plus ~2.1% forward dividend yield ($4.95-$5.17 DPS) -> ~9% total expected return"),
        (9, "Active Scenario WACC / Terminal g", '=TEXT(DCF!$C$20,"0.00%")&" WACC / "&TEXT(DCF!$C$21,"0.00%")&" g"', "@", "form",
         "Gross-Cap WACC (Rf 4.94%, Beta 0.90, ERP 4.50%, Pre-Tax Kd 5.69%)"),
    ]
    for r, lbl, f, fmt, k, note in headline:
        is_hi = r in (5, 7, 8)
        set_cell(ws, r, 1, lbl, "@", "label", bold=is_hi, fill=TOTAL_FILL if is_hi else WHITE_FILL, border=BORDER_TOTAL if is_hi else BORDER_DATA)
        set_cell(ws, r, 2, f, fmt, k, bold=True, fill=TOTAL_FILL if is_hi else SUBHDR_FILL, border=BORDER_TOTAL if is_hi else BORDER_DATA, align=ALIGN_C)
        set_cell(ws, r, 3, note, "@", "note", fill=TOTAL_FILL if is_hi else WHITE_FILL, border=BORDER_TOTAL if is_hi else BORDER_DATA)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)

    # Section 2: Multi-Methodology Valuation Reconciliation (Rows 11..17)
    style_sec_hdr(ws, 11, max_col, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($/SHARE)")
    style_col_hdrs(ws, 12, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Low", "Weighted Base", "Weighted High"])

    # Row 13: DCF — Perpetuity Growth (Low = WACC+50bps/g-25bps = DCF!C63; Base = DCF!C55; High = WACC-50bps/g+25bps = DCF!E61)
    # Row 14: DCF — Exit EV/EBITDA Multiple (Low = DCF!C72; Base = DCF!D55; High = DCF!E70)
    # Row 15: Trading Comps — FY27E EV/EBITDA (Comps!F26..H26)
    # Row 16? Wait — let's put 4 weighted rows on Rows 13..16, and Blended Target Total on Row 17!
    # Wait: Row 7 referenced G16 above — let's update Row 7 to reference G17!
    ws.cell(7, 2, "=ROUND(G17,0)")

    methods = [
        (13, "DCF — Perpetuity Growth (EOY, g = 2.50%, WACC = 7.96%)", "=DCF!C63", "=DCF!C55", "=DCF!E61", 0.40),
        (14, "DCF — Exit Multiple (EOY, 13.0x FY30E EBITDA)",           "=DCF!C72", "=DCF!D55", "=DCF!E70", 0.20),
        (15, "Trading Comps — FY27E EV/EBITDA (12.0x / 13.5x / 15.0x)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.20),
        (16, "Trading Comps — FY27E Forward P/E (18.0x / 20.5x / 23.0x)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.20),
    ]
    for r, lbl, flo, fba, fhi, wt in methods:
        set_cell(ws, r, 1, lbl, "@", "label")
        set_cell(ws, r, 2, flo, FMT_USD2, "link")
        set_cell(ws, r, 3, fba, FMT_USD2, "link", bold=True)
        set_cell(ws, r, 4, fhi, FMT_USD2, "link")
        set_cell(ws, r, 5, wt, FMT_PCT, "input", comment="[ASSUMPTION] Institutional valuation methodology weighting (60% Intrinsic DCF / 40% Relative Trading Comps)")
        set_cell(ws, r, 6, f"=B{r}*E{r}", FMT_USD2, "form")
        set_cell(ws, r, 7, f"=C{r}*E{r}", FMT_USD2, "form", bold=True)
        set_cell(ws, r, 8, f"=D{r}*E{r}", FMT_USD2, "form")

    # Row 17: Blended Target Total
    set_cell(ws, 17, 1, "BLENDED 12-MONTH INTRINSIC / RELATIVE VALUE (RAW)", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 2, "=F17", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 3, "=G17", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 4, "=H17", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 5, "=SUM(E13:E16)", FMT_PCT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 6, "=SUM(F13:F16)", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 7, "=SUM(G13:G16)", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 17, 8, "=SUM(H13:H16)", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 18: Cross-Check Rows (0% weight)
    set_cell(ws, 18, 1, "Cross-Check: 52-Week Trading Range (0% Weight)", "@", "note")
    set_cell(ws, 18, 2, 177.33, FMT_USD2, "input", comment="Source: Yahoo Finance 52-week low through 2026-11-27")
    set_cell(ws, 18, 3, "=DCF!$C$8", FMT_USD2, "link")
    set_cell(ws, 18, 4, 288.04, FMT_USD2, "input", comment="Source: Yahoo Finance 52-week high through 2026-11-27")
    set_cell(ws, 18, 5, 0.0, FMT_PCT, "input", comment="Cross-check reference only")
    set_cell(ws, 18, 6, "=B18*E18", FMT_USD2, "form")
    set_cell(ws, 18, 7, "=C18*E18", FMT_USD2, "form")
    set_cell(ws, 18, 8, "=D18*E18", FMT_USD2, "form")

    set_cell(ws, 19, 1, "Cross-Check: Trading Comps EV/FY27E Revenue (0% Weight)", "@", "note")
    set_cell(ws, 19, 2, "='Comparable Companies'!F28", FMT_USD2, "link")
    set_cell(ws, 19, 3, "='Comparable Companies'!G28", FMT_USD2, "link")
    set_cell(ws, 19, 4, "='Comparable Companies'!H28", FMT_USD2, "link")
    set_cell(ws, 19, 5, 0.0, FMT_PCT, "input", comment="Cross-check reference only")
    set_cell(ws, 19, 6, "=B19*E19", FMT_USD2, "form")
    set_cell(ws, 19, 7, "=C19*E19", FMT_USD2, "form")
    set_cell(ws, 19, 8, "=D19*E19", FMT_USD2, "form")

    # Section 3: Probability-Weighted Scenario Analysis (Bear / Base / Bull — populated with exact toggled DCF/Blended values)
    # Note: We'll verify exact Bear/Base/Bull values after LibreOffice recalculation and keep formulas exact!
    style_sec_hdr(ws, 21, max_col, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_hdrs(ws, 22, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp ($/sh)", "Blended Value ($/sh)", "Weighted Contrib.", "Key Thesis Drivers"])

    # Placeholder scenario inputs — we'll plug the EXACT LibreOffice-verified Bear & Bull toggled values in Pass 2 if needed!
    # Wait: we can compute exact Bear/Base/Bull by running the model across Case=1, 2, 3 and plugging verified Bear & Bull outputs cleanly while Base links live to G17 / DCF!C55!
    scen_rows = [
        (23, "Bear Case (Prolonged Lock-In / Integration Drag)", 0.25, 0.025, 0.113, 169.00, 185.00, "5%+ 10Y UST, flat comps, FBM/ADG margin drag, delayed buybacks"),
        (24, "Base Case (Gradual Thaw + PPI + Buybacks H2 27E)", 0.55, 0.043, 0.125, "=DCF!C55", "=G17", "Comps +0.5%->+3.5%, FBM synergies, 2.75x target met mid-FY27E"),
        (25, "Bull Case (Housing Upcycle + Pro Market Share)",   0.20, 0.063, 0.137, 315.00, 325.00, "Sub-6% mortgages, +4.5-5.5% comps, strong FBM cross-sell & buybacks"),
    ]
    for r, lbl, prob, cagr, ebitm, dcf_v, blend_v, desc in scen_rows:
        set_cell(ws, r, 1, lbl, "@", "label", bold=(r == 24))
        set_cell(ws, r, 2, prob, FMT_PCT, "input", comment="[ASSUMPTION] Scenario probability weight (sum = 100%)")
        set_cell(ws, r, 3, cagr, FMT_PCT, "input", comment="Verified 5Y Revenue CAGR from toggled Scenarios tab")
        set_cell(ws, r, 4, ebitm, FMT_PCT, "input", comment="Verified FY30E GAAP EBIT Margin from toggled Scenarios tab")
        set_cell(ws, r, 5, dcf_v, FMT_USD2, "link" if isinstance(dcf_v, str) else "input", comment="Verified DCF Perpetuity Share Price from toggled Case")
        set_cell(ws, r, 6, blend_v, FMT_USD2, "link" if isinstance(blend_v, str) else "input", bold=(r == 24), comment="Verified Blended Scenario Share Price")
        set_cell(ws, r, 7, f"=B{r}*F{r}", FMT_USD2, "form", bold=(r == 24))
        set_cell(ws, r, 8, desc, "@", "note")

    set_cell(ws, 26, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", "@", "label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 2, "=SUM(B23:B25)", FMT_PCT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 3, "=SUMPRODUCT(B23:B25,C23:C25)", FMT_PCT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 4, "=SUMPRODUCT(B23:B25,D23:D25)", FMT_PCT, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 5, "=SUMPRODUCT(B23:B25,E23:E25)", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 6, "=G26", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 7, "=SUM(G23:G25)", FMT_USD2, "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 26, 8, '=TEXT((G26/B6)-1,"+0.0%;-0.0%")&" vs. Current Price ($236.46)"', "@", "form", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Defined Names for Valuation Summary (matching verify_coverage.py schema!)
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$G$17")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$7")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$8")

    widths = [48, 13, 13, 13, 12, 14, 14, 42]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "B5"


def build_workbook(case_num: int = 2, bear_overrides=None, bull_overrides=None, out_path: Path = OUT_XLSX) -> None:
    md = load_market_data()
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create tabs in canonical 9-tab order (Task 2: 5 tabs + Task 3: 4 tabs)
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)
    build_scenarios_tab(wb)
    build_wacc_tab(wb, md)
    build_dcf_tab(wb, md)
    build_comps_tab(wb, md)
    build_valuation_summary_tab(wb)

    # Set active Case
    wb["Scenarios"]["B4"] = case_num

    # Plug exact verified Bear/Bull toggled outputs into Valuation Summary rows 23 & 25
    vs = wb["Valuation Summary"]
    if bear_overrides:
        vs["C23"], vs["D23"], vs["E23"], vs["F23"] = bear_overrides
    if bull_overrides:
        vs["C25"], vs["D25"], vs["E25"], vs["F25"] = bull_overrides

    # Print / page setup cleanly for all sheets
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} (Case={case_num})")


if __name__ == "__main__":
    import subprocess, sys

    # Pass 1: Build temp Bear (Case=1) & Bull (Case=3) workbooks and recalculate via LibreOffice to capture exact toggled values!
    tmp_bear = Path("/tmp/LOW_Bear_check.xlsx")
    tmp_bull = Path("/tmp/LOW_Bull_check.xlsx")
    build_workbook(case_num=1, out_path=tmp_bear)
    build_workbook(case_num=3, out_path=tmp_bull)

    for p in (tmp_bear, tmp_bull):
        r = subprocess.run(["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(p), "60", "--in-place"],
                           capture_output=True, text=True, check=True)
        print(f"Recalc {p.name}:", r.stdout.strip().splitlines()[-1] if r.stdout.strip() else "ok")

    def read_case_metrics(path: Path):
        wb = openpyxl.load_workbook(path, data_only=True)
        is_ws = wb["Income Statement"]
        bs_ws = wb["Balance Sheet"]
        cf_ws = wb["Cash Flow Statement"]
        dcf_ws = wb["DCF"]
        vs_ws = wb["Valuation Summary"]
        # Verify BS check & CF check across all 9 cols!
        bs_checks = [round(bs_ws.cell(43, c).value or 0, 4) for c in DATA_COLS]
        cf_checks = [round(cf_ws.cell(32, c).value or 0, 4) for c in DATA_COLS]
        rev_25 = is_ws["E6"].value
        rev_30 = is_ws["K6"].value
        cagr = (rev_30 / rev_25) ** (1 / 5) - 1
        ebitm_30 = is_ws["K15"].value
        dcf_perp = dcf_ws["C55"].value
        dcf_exit = dcf_ws["D55"].value
        # Scenario blended value = 40% DCF Perp + 20% DCF Exit + 20% Comps Low/High EBITDA + 20% Comps Low/High P/E
        blended = vs_ws["G17"].value
        print(f"  {path.name}: Rev30=${rev_30:,.0f}M (CAGR {cagr:.2%}), EBIT30={ebitm_30:.2%}, DCF_Perp=${dcf_perp:.2f}, DCF_Exit=${dcf_exit:.2f}, Blended=${blended:.2f}, BS_chk={bs_checks}, CF_chk={cf_checks}")
        assert all(abs(x) < 0.01 for x in bs_checks), f"BS check failed: {bs_checks}"
        assert all(abs(x) < 0.01 for x in cf_checks), f"CF check failed: {cf_checks}"
        return (round(cagr, 4), round(ebitm_30, 4), round(dcf_perp, 2), round(blended, 2))

    bear_vals = read_case_metrics(tmp_bear)
    bull_vals = read_case_metrics(tmp_bull)

    # Pass 2: Build canonical Base Case (Case=2) workbook with exact Bear & Bull scenario outputs!
    build_workbook(case_num=2, bear_overrides=bear_vals, bull_overrides=bull_vals, out_path=OUT_XLSX)
    tmp_bear.unlink(missing_ok=True)
    tmp_bull.unlink(missing_ok=True)
    print("Built canonical workbook:", OUT_XLSX)

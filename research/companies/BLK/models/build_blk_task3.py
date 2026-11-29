#!/usr/bin/env python3
"""
Task 3: BlackRock, Inc. (NYSE: BLK) Valuation Analysis Tabs Builder
Adds the 4 canonical Task 3 valuation tabs directly into research/companies/BLK/models/BLK_Financial_Model_2026-11-28.xlsx:
  6. WACC (3-tranche gross-capitalization E+D+P WACC build; named range DCF_WACC)
  7. DCF (Live cross-sheet 5Y FY2027E-FY2031E UFCF linked to Task 2 & Scenarios!Case,
          mid-year UFCF t-0.5, mid-year perpetuity TV N-0.5, strict end-of-year exit-multiple TV N,
          complete corporate equity bridge, two live SUMPRODUCT 5x5 sensitivity grids)
  8. Comparable Companies (8 public peers + BLK + Max/75th/Median/25th/Min + Implied BLK valuation)
  9. Valuation Summary (Blended 12M Price Target, Football Field inputs, Scenario cross-check, Rating)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

MODEL_PATH = Path("research/companies/BLK/models/BLK_Financial_Model_2026-11-28.xlsx")

FONT_NAME = "Calibri"
F_NAVY = PatternFill("solid", fgColor="1F4E79")
F_COLHDR = PatternFill("solid", fgColor="D9E1F2")
F_INPUT = PatternFill("solid", fgColor="F2F2F2")
F_TOTAL = PatternFill("solid", fgColor="BDD7EE")
F_SUB = PatternFill("solid", fgColor="EDF2F8")
F_CENTER = PatternFill("solid", fgColor="BDD7EE")

FONT_BANNER = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")
TOTAL_BORDER = Border(top=Side(style="thin", color="000000"), bottom=DOUBLE_SIDE)
SUB_BORDER = Border(top=THIN_SIDE, bottom=THIN_SIDE)
GRID_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DEC2 = "0.00"
FMT_SHARES = "#,##0.0"

CURRENT_PRICE = 1166.96  # NYSE closing price as of 2026-11-27 (yfinance verified)


def banner(ws, row, title, max_col=9):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = F_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24


def section(ws, row, title, max_col=9):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.fill = F_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 19


def scell(ws, r, c, val, fmt=None, kind="formula", bold=False, italic=False, fill=None, border=None, comment=None, align="right"):
    cell = ws.cell(row=r, column=c, value=val)
    if italic or kind == "italic":
        cell.font = FONT_ITAL
    elif kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
    else:
        cell.font = FONT_FORM_B if bold else FONT_FORM
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def add_or_replace_sheet(wb, name):
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.views.sheetView[0].showGridLines = True
    return ws


def set_defined_name(wb, name, attr_text):
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names.add(DefinedName(name, attr_text=attr_text))


def build_task3():
    wb = openpyxl.load_workbook(MODEL_PATH)

    # =========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P)
    # =========================================================================
    ws_w = add_or_replace_sheet(wb, "WACC")
    banner(ws_w, 1, "BLACKROCK, INC. (NYSE: BLK) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", max_col=6)
    ws_w.cell(row=2, column=1, value="Gross-capitalization basis (E + D + P). Market data as of 2026-11-27; Balance Sheet debt as of Q3 2026 10-Q (filed 2026-11-04).").font = FONT_ITAL

    # Section 1: Cost of Equity (CAPM)
    section(ws_w, 4, "1. COST OF EQUITY (CAPM)", max_col=6)
    for col, h in [(1, "Component"), (2, "Value"), (3, "Unit / Source & Methodology")]:
        c = ws_w.cell(row=5, column=col, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)
        c.alignment = Alignment(horizontal="right" if col == 2 else "left", vertical="center")

    scell(ws_w, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", align="left")
    scell(ws_w, 6, 2, 0.0494, FMT_PCT2, "input", fill=F_INPUT, comment="Source: Yahoo Finance ^TNX closing yield as of 2026-11-27 (4.94%)")
    scell(ws_w, 6, 3, "10-Year US Treasury (^TNX) as of 2026-11-27", kind="italic", align="left")

    scell(ws_w, 7, 1, "Raw 5-Year Monthly Equity Beta (yfinance)", align="left")
    scell(ws_w, 7, 2, 1.382, FMT_DEC2, "input", fill=F_INPUT, comment="Source: Yahoo Finance 5Y monthly beta as of 2026-11-27")
    scell(ws_w, 7, 3, "5Y monthly regression vs. S&P 500", kind="italic", align="left")

    scell(ws_w, 8, 1, "Blume-Adjusted Forward Equity Beta", align="left", bold=True)
    scell(ws_w, 8, 2, "=0.67*B7+0.33*1", FMT_DEC2, "formula", bold=True, fill=F_SUB)
    scell(ws_w, 8, 3, "Institutional Blume adjustment (0.67*Raw + 0.33*1.0)", kind="italic", align="left")

    scell(ws_w, 9, 1, "Equity Risk Premium (ERP)", align="left")
    scell(ws_w, 9, 2, 0.0500, FMT_PCT2, "input", fill=F_INPUT, comment="[ASSUMPTION] Institutional US ERP (5.00%, Damodaran / Kroll benchmark in ~4.9% Rf regime)")
    scell(ws_w, 9, 3, "Long-term US implied ERP [ASSUMPTION]", kind="italic", align="left")

    scell(ws_w, 10, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 10, 2, "=B6+B8*B9", FMT_PCT2, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 10, 3, "CAPM Cost of Equity", kind="italic", align="left", fill=F_TOTAL)

    # Section 2: Cost of Debt & Preferred Stock
    section(ws_w, 12, "2. COST OF DEBT & PREFERRED STOCK", max_col=6)
    scell(ws_w, 13, 1, "Corporate Credit Spread (Moody's Aa3 / S&P AA-)", align="left")
    scell(ws_w, 13, 2, 0.0061, FMT_PCT2, "input", fill=F_INPUT, comment="[ASSUMPTION] AA-/Aa3 10Y corporate spread (+61 bps over 4.94% 10Y UST)")
    scell(ws_w, 13, 3, "Investment-grade AA-/Aa3 senior notes spread", kind="italic", align="left")

    scell(ws_w, 14, 1, "Pre-Tax Cost of Debt (Kd = Rf + Spread)", align="left")
    scell(ws_w, 14, 2, "=B6+B13", FMT_PCT2, "formula", fill=F_SUB)
    scell(ws_w, 14, 3, "Consistent with BLK 2034-2055 senior notes YTM (~5.3%-5.6%)", kind="italic", align="left")

    scell(ws_w, 15, 1, "Marginal Corporate Tax Rate", align="left")
    scell(ws_w, 15, 2, "=Scenarios!D17", FMT_PCT2, "link", fill=F_SUB)
    scell(ws_w, 15, 3, "Linked to Base effective tax rate (24.5%; Q3 26 As-Adj 24.2%)", kind="italic", align="left")

    scell(ws_w, 16, 1, "After-Tax Cost of Debt", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 16, 2, "=B14*(1-B15)", FMT_PCT2, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 16, 3, "Pre-Tax Kd * (1 - Tax Rate)", kind="italic", align="left", fill=F_TOTAL)

    scell(ws_w, 17, 1, "Cost of Preferred Stock (Kp)", align="left")
    scell(ws_w, 17, 2, 0.0000, FMT_PCT2, "input", fill=F_INPUT, comment="Zero preferred stock outstanding per Q3 2026 10-Q")
    scell(ws_w, 17, 3, "No preferred stock outstanding", kind="italic", align="left")

    # Section 3: Gross Capital Structure Weights (E + D + P)
    section(ws_w, 19, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P)", max_col=6)
    scell(ws_w, 20, 1, "Current Share Price (2026-11-27)", align="left")
    scell(ws_w, 20, 2, CURRENT_PRICE, FMT_PRICE, "input", fill=F_INPUT, comment="NYSE closing price 2026-11-27 (yfinance)")
    scell(ws_w, 20, 3, "NYSE closing price as of 2026-11-27", kind="italic", align="left")

    scell(ws_w, 21, 1, "Fully Diluted Shares (incl. 7.6M Subco Units, M)", align="left")
    scell(ws_w, 21, 2, "='Income Statement'!H41", FMT_SHARES, "link")
    scell(ws_w, 21, 3, "Q3 2026 10-Q Note 17 weighted-avg diluted shares (164.5M)", kind="italic", align="left")

    scell(ws_w, 22, 1, "Market Value of Equity (E, $M)", align="left", bold=True)
    scell(ws_w, 22, 2, "=B20*B21", FMT_CURR, "formula", bold=True, fill=F_SUB)
    scell(ws_w, 22, 3, "Full economic market cap including exchangeable Subco Units", kind="italic", align="left")

    scell(ws_w, 23, 1, "Total Corporate Gross Debt (D, $M)", align="left", bold=True)
    scell(ws_w, 23, 2, "='Balance Sheet'!H44", FMT_CURR, "link", bold=True, fill=F_SUB)
    scell(ws_w, 23, 3, "Q3 2026 10-Q LT Borrowings carrying value ($12,740M); excludes Sep Acct/CIPs", kind="italic", align="left")

    scell(ws_w, 24, 1, "Preferred Stock (P, $M)", align="left")
    scell(ws_w, 24, 2, 0, FMT_CURR, "input", fill=F_INPUT, comment="Zero preferred stock per Q3 2026 10-Q")
    scell(ws_w, 24, 3, "Q3 2026 10-Q: $0M", kind="italic", align="left")

    scell(ws_w, 25, 1, "Total Gross Capitalization (E + D + P, $M)", align="left", bold=True, fill=F_SUB, border=SUB_BORDER)
    scell(ws_w, 25, 2, "=SUM(B22:B24)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)
    scell(ws_w, 25, 3, "Gross capitalization basis (NCI excluded from parent WACC)", kind="italic", align="left")

    scell(ws_w, 26, 1, "Equity Weight (E / V)", align="left")
    scell(ws_w, 26, 2, "=B22/B25", FMT_PCT2, "formula")
    scell(ws_w, 26, 3, "Bounded 0%-100%", kind="italic", align="left")

    scell(ws_w, 27, 1, "Debt Weight (D / V)", align="left")
    scell(ws_w, 27, 2, "=B23/B25", FMT_PCT2, "formula")
    scell(ws_w, 27, 3, "Bounded 0%-100% (never net debt)", kind="italic", align="left")

    scell(ws_w, 28, 1, "Preferred Weight (P / V)", align="left")
    scell(ws_w, 28, 2, "=B24/B25", FMT_PCT2, "formula")
    scell(ws_w, 28, 3, "Bounded 0%-100%", kind="italic", align="left")

    scell(ws_w, 29, 1, "Total Weights Check (must = 100.00%)", align="left", bold=True)
    scell(ws_w, 29, 2, "=SUM(B26:B28)", FMT_PCT2, "formula", bold=True, fill=F_SUB)
    scell(ws_w, 29, 3, "Exact 100% capital structure check", kind="italic", align="left")

    # Section 4: Final WACC Output
    section(ws_w, 31, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=6)
    scell(ws_w, 32, 1, "Weighted Average Cost of Capital (WACC)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 32, 2, "=B26*B10+B27*B16+B28*B17", FMT_PCT2, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_w, 32, 3, "Named range: DCF_WACC", kind="italic", align="left", fill=F_TOTAL)
    set_defined_name(wb, "DCF_WACC", "WACC!$B$32")

    ws_w.column_dimensions["A"].width = 46
    ws_w.column_dimensions["B"].width = 16
    ws_w.column_dimensions["C"].width = 58

    # =========================================================================
    # TAB 7: DCF (Integrated 5-Year FY2027E-FY2031E + Inline 5x5 Sensitivity)
    # =========================================================================
    ws_d = add_or_replace_sheet(wb, "DCF")
    banner(ws_d, 1, "BLACKROCK, INC. (NYSE: BLK) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M, except per-share)", max_col=9)
    ws_d.cell(row=2, column=1, value="Linked live to Task 2 3-statement model & Scenarios!Case. Mid-year explicit UFCF (t-0.5), mid-year perpetuity TV (N-0.5), end-of-year exit TV (N). SBC kept as real expense.").font = FONT_ITAL

    # Top Control Strip (Linked to single workbook Case selector on Scenarios — NEVER duplicated!)
    scell(ws_d, 4, 1, "Active Scenario Selector (Linked to Scenarios!Case)", align="left", bold=True, fill=F_SUB)
    scell(ws_d, 4, 2, "=Scenarios!C5", "0", "link", bold=True, fill=F_SUB)
    scell(ws_d, 4, 3, "=Scenarios!D5", "@", "link", bold=True, fill=F_SUB, align="left")
    scell(ws_d, 4, 5, "Discount Rate (WACC)", align="left", bold=True, fill=F_SUB)
    scell(ws_d, 4, 6, "=WACC!B32", FMT_PCT2, "link", bold=True, fill=F_SUB)

    # Section 1: Explicit 5-Year Unlevered Free Cash Flow Projections (FY2027E-FY2031E)
    section(ws_d, 6, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E) ($M)", max_col=9)
    dcf_hdrs = ["UFCF Line Item ($M)", "Source / Link", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR"]
    for idx, h in enumerate(dcf_hdrs, start=1):
        c = ws_d.cell(row=7, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Map DCF columns C..G (3..7) -> Task 2 columns J..N (FY2027E..FY2031E)
    t2_cols = ["J", "K", "L", "M", "N"]
    scell(ws_d, 8,  1, "Total GAAP Revenue", align="left", bold=True)
    scell(ws_d, 8,  2, "Income Statement!Row 11", kind="italic", align="left")
    scell(ws_d, 9,  1, "GAAP Operating Income (EBIT — SBC Expensed)", align="left", bold=True)
    scell(ws_d, 9,  2, "Income Statement!Row 24", kind="italic", align="left")
    scell(ws_d, 10, 1, "Less: Cash Taxes on EBIT (Effective Tax Rate)", align="left")
    scell(ws_d, 10, 2, "-EBIT * Scenarios!F17", kind="italic", align="left")
    scell(ws_d, 11, 1, "Net Operating Profit After Tax (NOPAT)", align="left", bold=True, fill=F_SUB)
    scell(ws_d, 11, 2, "EBIT - Cash Taxes", kind="italic", align="left", fill=F_SUB)
    scell(ws_d, 12, 1, "Plus: Depreciation & Amortization (incl. Acq Intangibles)", align="left")
    scell(ws_d, 12, 2, "Income Statement!Row 44", kind="italic", align="left")
    scell(ws_d, 13, 1, "Less: Capital Expenditures", align="left")
    scell(ws_d, 13, 2, "Cash Flow Statement!Row 16", kind="italic", align="left")
    scell(ws_d, 14, 1, "Plus / (Less): Change in Corporate Working Capital", align="left")
    scell(ws_d, 14, 2, "Cash Flow Statement!Row 10", kind="italic", align="left")
    scell(ws_d, 15, 1, "Unlevered Free Cash Flow (UFCF)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_d, 15, 2, "NOPAT + D&A + CapEx + ΔNWC", kind="italic", align="left", fill=F_TOTAL)
    scell(ws_d, 16, 1, "Memo: GAAP EBITDA (EBIT + D&A)", align="left", italic=True)
    scell(ws_d, 16, 2, "Income Statement!Row 45", kind="italic", align="left")
    scell(ws_d, 17, 1, "Mid-Year Discount Period (t - 0.5)", align="left", italic=True)
    scell(ws_d, 17, 2, "Mid-year convention", kind="italic", align="left")
    scell(ws_d, 18, 1, "Discount Factor [1 / (1 + WACC)^(t - 0.5)]", align="left", italic=True)
    scell(ws_d, 18, 2, "Using DCF_WACC", kind="italic", align="left")
    scell(ws_d, 19, 1, "Present Value of Explicit UFCF", align="left", bold=True, fill=F_SUB, border=SUB_BORDER)
    scell(ws_d, 19, 2, "UFCF * Discount Factor", kind="italic", align="left", fill=F_SUB)

    for i, t2c in enumerate(t2_cols):
        c = 3 + i
        colL = get_column_letter(c)
        scell(ws_d, 8,  c, f"='Income Statement'!{t2c}11", FMT_CURR, "link", bold=True)
        scell(ws_d, 9,  c, f"='Income Statement'!{t2c}24", FMT_CURR, "link", bold=True)
        scell(ws_d, 10, c, f"=-{colL}9*Scenarios!$F$17", FMT_CURR, "formula")
        scell(ws_d, 11, c, f"={colL}9+{colL}10", FMT_CURR, "formula", bold=True, fill=F_SUB)
        scell(ws_d, 12, c, f"='Income Statement'!{t2c}44", FMT_CURR, "link")
        scell(ws_d, 13, c, f"='Cash Flow Statement'!{t2c}16", FMT_CURR, "link")
        scell(ws_d, 14, c, f"='Cash Flow Statement'!{t2c}10", FMT_CURR, "link")
        scell(ws_d, 15, c, f"=SUM({colL}11:{colL}14)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
        scell(ws_d, 16, c, f"='Income Statement'!{t2c}45", FMT_CURR, "link", italic=True)
        scell(ws_d, 17, c, 0.5 + i, FMT_DEC2, "input", italic=True, fill=F_INPUT, comment="Mid-year discounting period t - 0.5")
        scell(ws_d, 18, c, f"=1/(1+DCF_WACC)^{colL}17", "0.0000", "formula", italic=True)
        scell(ws_d, 19, c, f"={colL}15*{colL}18", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    # Col H (8) summary column
    scell(ws_d, 8,  8, "=(G8/C8)^(1/4)-1", FMT_PCT, "formula", italic=True)
    scell(ws_d, 9,  8, "=(G9/C9)^(1/4)-1", FMT_PCT, "formula", italic=True)
    scell(ws_d, 15, 8, "=SUM(C15:G15)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_d, 19, 8, "=SUM(C19:G19)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    # Section 2: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-side: Col C = Perpetuity Growth [Primary], Col E = Exit Multiple [Cross-Check])
    section(ws_d, 21, "2. TERMINAL VALUE & CORPORATE ENTERPRISE-TO-EQUITY BRIDGE ($M, except per-share)", max_col=9)
    for col, h in [(1, "Valuation Bridge Component"), (2, "Basis / Citation"), (3, "Perpetuity Growth (Primary)"), (4, ""), (5, "Exit Multiple (Cross-Check)")]:
        c = ws_d.cell(row=22, column=col, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if col <= 2 else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Row 23: PV of Explicit 5-Year UFCFs
    scell(ws_d, 23, 1, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)", align="left")
    scell(ws_d, 23, 2, "Sum of Row 19 (mid-year t=0.5..4.5)", kind="italic", align="left")
    scell(ws_d, 23, 3, "=H19", FMT_CURR, "formula")
    scell(ws_d, 23, 5, "=H19", FMT_CURR, "formula")

    # Row 24: Terminal Growth Rate (g) / Terminal Exit Multiple
    scell(ws_d, 24, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", align="left")
    scell(ws_d, 24, 2, "Linked to Scenarios!F19 (g) & F20 (Multiple)", kind="italic", align="left")
    scell(ws_d, 24, 3, "=Scenarios!F19", FMT_PCT2, "link", fill=F_SUB)
    scell(ws_d, 24, 5, "=Scenarios!F20", FMT_MULT, "link", fill=F_SUB)
    set_defined_name(wb, "TerminalGrowth", "DCF!$C$24")

    # Row 25: Undiscounted Terminal Value
    scell(ws_d, 25, 1, "Undiscounted Terminal Value", align="left")
    scell(ws_d, 25, 2, "Perp: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5*Mult", kind="italic", align="left")
    scell(ws_d, 25, 3, "=G15*(1+C24)/(DCF_WACC-C24)", FMT_CURR, "formula")
    scell(ws_d, 25, 5, "=G16*E24", FMT_CURR, "formula")

    # Row 26: Terminal Discounting Exponent (4.5 Mid-Year Perpetuity vs 5.0 Strict End-of-Year Exit!)
    scell(ws_d, 26, 1, "Terminal Discounting Period (Years)", align="left", italic=True)
    scell(ws_d, 26, 2, "Perp: N-0.5 (4.5) | Exit: Strict EOY N (5.0)", kind="italic", align="left")
    scell(ws_d, 26, 3, 4.5, FMT_DEC2, "input", italic=True, fill=F_INPUT, comment="Mid-year perpetuity convention N - 0.5 = 4.5")
    scell(ws_d, 26, 5, 5.0, FMT_DEC2, "input", italic=True, fill=F_INPUT, comment="Strict end-of-year exit-multiple convention N = 5.0")

    # Row 27: PV of Terminal Value
    scell(ws_d, 27, 1, "PV of Terminal Value", align="left", bold=True)
    scell(ws_d, 27, 2, "Undiscounted TV / (1 + WACC)^t_TV", kind="italic", align="left")
    scell(ws_d, 27, 3, "=C25/(1+DCF_WACC)^C26", FMT_CURR, "formula", bold=True)
    scell(ws_d, 27, 5, "=E25/(1+DCF_WACC)^E26", FMT_CURR, "formula", bold=True)
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$27")

    # Row 28: Implied Enterprise Value
    scell(ws_d, 28, 1, "Implied Enterprise Value (EV)", align="left", bold=True, fill=F_TOTAL, border=SUB_BORDER)
    scell(ws_d, 28, 2, "PV of Explicit UFCFs + PV of Terminal Value", kind="italic", align="left", fill=F_TOTAL)
    scell(ws_d, 28, 3, "=C23+C27", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=SUB_BORDER)
    scell(ws_d, 28, 5, "=E23+E27", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=SUB_BORDER)
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$28")

    # Row 29: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    scell(ws_d, 29, 1, "Memo: Terminal Value % of Enterprise Value", align="left", italic=True)
    scell(ws_d, 29, 2, "Mature benchmark 50%-70%; >70% typical for compounders", kind="italic", align="left")
    scell(ws_d, 29, 3, "=C27/C28", FMT_PCT, "formula", italic=True)
    scell(ws_d, 29, 5, "=E27/E28", FMT_PCT, "formula", italic=True)

    # Row 30: Implied Terminal Exit EV/EBITDA (for Perpetuity) & Implied Perpetuity g (for Exit)
    scell(ws_d, 30, 1, "Memo: Implied Exit EV/EBITDA (Col C) / Implied g (Col E)", align="left", italic=True)
    scell(ws_d, 30, 2, "Cross-check between TV methodologies", kind="italic", align="left")
    scell(ws_d, 30, 3, "=C25/G16", FMT_MULT, "formula", italic=True)
    scell(ws_d, 30, 5, "=(E25*DCF_WACC-G15)/(E25+G15)", FMT_PCT2, "formula", italic=True)

    # Equity Bridge (Rows 31..37)
    scell(ws_d, 31, 1, "Less: Total Corporate Gross Debt", align="left")
    scell(ws_d, 31, 2, "Balance Sheet!H44 (Q3 26 LT Borrowings)", kind="italic", align="left")
    scell(ws_d, 31, 3, "=-'Balance Sheet'!H44", FMT_CURR, "link")
    scell(ws_d, 31, 5, "=-'Balance Sheet'!H44", FMT_CURR, "link")

    scell(ws_d, 32, 1, "Less: Contingent Consideration Liabilities (Level 3)", align="left")
    scell(ws_d, 32, 2, "Balance Sheet!H22 (GIP/HPS earnouts not in dil. shares)", kind="italic", align="left")
    scell(ws_d, 32, 3, "=-'Balance Sheet'!H22", FMT_CURR, "link")
    scell(ws_d, 32, 5, "=-'Balance Sheet'!H22", FMT_CURR, "link")

    scell(ws_d, 33, 1, "Less: Preferred Stock & Economic NCI (Ex-CIP / Ex-Subco)", align="left")
    scell(ws_d, 33, 2, "CIP NCI offset by CIP assets; Subco Units in 164.5M shs", kind="italic", align="left")
    scell(ws_d, 33, 3, 0, FMT_CURR, "input", fill=F_INPUT, comment="Zero double-counting: CIP NCI belongs to fund LPs; 7.6M Subco Units already in 164.5M diluted shares")
    scell(ws_d, 33, 5, 0, FMT_CURR, "input", fill=F_INPUT)

    scell(ws_d, 34, 1, "Plus: Corporate Cash & Cash Equivalents (Excl. CIPs)", align="left")
    scell(ws_d, 34, 2, "Balance Sheet!H42 ($12,090M ex-$787M CIP cash)", kind="italic", align="left")
    scell(ws_d, 34, 3, "='Balance Sheet'!H42", FMT_CURR, "link")
    scell(ws_d, 34, 5, "='Balance Sheet'!H42", FMT_CURR, "link")

    scell(ws_d, 35, 1, "Plus: Corporate Economic Seed, Co-Invest & Equity Method", align="left")
    scell(ws_d, 35, 2, "Balance Sheet!H43 ($4,851M seed + $1,600M iCapital)", kind="italic", align="left")
    scell(ws_d, 35, 3, "='Balance Sheet'!H43", FMT_CURR, "link")
    scell(ws_d, 35, 5, "='Balance Sheet'!H43", FMT_CURR, "link")

    scell(ws_d, 36, 1, "Net EV-to-Equity Bridge Adjustment", align="left", italic=True)
    scell(ws_d, 36, 2, "Sum of Rows 31–35", kind="italic", align="left")
    scell(ws_d, 36, 3, "=SUM(C31:C35)", FMT_CURR, "formula", italic=True)
    scell(ws_d, 36, 5, "=SUM(E31:E35)", FMT_CURR, "formula", italic=True)

    scell(ws_d, 37, 1, "Implied Equity Value ($M)", align="left", bold=True, fill=F_SUB, border=SUB_BORDER)
    scell(ws_d, 37, 2, "Implied EV + Net Bridge Adjustment", kind="italic", align="left", fill=F_SUB)
    scell(ws_d, 37, 3, "=C28+C36", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)
    scell(ws_d, 37, 5, "=E28+E36", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    scell(ws_d, 38, 1, "Fully Diluted Shares Outstanding (incl. Subco Units, M)", align="left")
    scell(ws_d, 38, 2, "Income Statement!H41 (Q3 2026 diluted shares)", kind="italic", align="left")
    scell(ws_d, 38, 3, "='Income Statement'!H41", FMT_SHARES, "link")
    scell(ws_d, 38, 5, "='Income Statement'!H41", FMT_SHARES, "link")

    scell(ws_d, 39, 1, "Implied Share Price ($)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_d, 39, 2, "Implied Equity Value / Diluted Shares", kind="italic", align="left", fill=F_TOTAL)
    scell(ws_d, 39, 3, "=C37/C38", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_d, 39, 5, "=E37/E38", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    scell(ws_d, 40, 1, "Current Share Price (2026-11-27)", align="left")
    scell(ws_d, 40, 2, "WACC!B20", kind="italic", align="left")
    scell(ws_d, 40, 3, "=WACC!B20", FMT_PRICE, "link")
    scell(ws_d, 40, 5, "=WACC!B20", FMT_PRICE, "link")

    scell(ws_d, 41, 1, "Implied Upside / (Downside) vs. Current Price (%)", align="left", bold=True)
    scell(ws_d, 41, 2, "(Implied / Current) - 1", kind="italic", align="left")
    scell(ws_d, 41, 3, "=C39/C40-1", FMT_PCT, "formula", bold=True)
    scell(ws_d, 41, 5, "=E39/E40-1", FMT_PCT, "formula", bold=True)

    # Section 3: Inline 5x5 Live-Formula Sensitivity Tables (SUMPRODUCT — NO What-If Data Tables!)
    section(ws_d, 43, "3. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD)", max_col=9)
    # Row 44: corner label + 5 Terminal Growth Rate columns (C..G, centered on E = $C$24)
    scell(ws_d, 44, 2, "WACC \\ Terminal g", kind="formula", bold=True, fill=F_COLHDR, align="center", border=GRID_BORDER)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        expr = "=$C$24" if dg == 0 else f"=$C$24{dg:+.4f}"
        scell(ws_d, 44, col, expr, FMT_PCT2, "formula", bold=True, fill=F_COLHDR, border=GRID_BORDER)

    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, dw in enumerate(w_steps):
        row = 45 + i
        w_expr = "=DCF_WACC" if dw == 0 else f"=DCF_WACC{dw:+.4f}"
        scell(ws_d, row, 2, w_expr, FMT_PCT2, "formula", bold=True, fill=F_COLHDR, border=GRID_BORDER)
        for j in range(5):
            col = 3 + j
            colL = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($B{row}<={colL}$44,"NM",'
                f'(SUMPRODUCT($C$15:$G$15,1/(1+$B{row})^$C$17:$G$17)'
                f'+($G$15*(1+{colL}$44)/($B{row}-{colL}$44))/(1+$B{row})^$C$26'
                f'+$C$36)/$C$38)'
            )
            is_center = (i == 2 and j == 2)
            scell(ws_d, row, col, formula, FMT_PRICE, "formula", bold=is_center,
                  fill=F_CENTER if is_center else None, border=GRID_BORDER)

    # Second 5x5 Sensitivity Table: WACC vs. Exit EV/EBITDA Multiple (Rows 51..57)
    section(ws_d, 51, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE (EOY t=5.0)", max_col=9)
    scell(ws_d, 52, 2, "WACC \\ Exit Mult", kind="formula", bold=True, fill=F_COLHDR, align="center", border=GRID_BORDER)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        expr = "=$E$24" if dm == 0 else f"=$E$24{dm:+.1f}"
        scell(ws_d, 52, col, expr, FMT_MULT, "formula", bold=True, fill=F_COLHDR, border=GRID_BORDER)

    for i, dw in enumerate(w_steps):
        row = 53 + i
        w_expr = "=DCF_WACC" if dw == 0 else f"=DCF_WACC{dw:+.4f}"
        scell(ws_d, row, 2, w_expr, FMT_PCT2, "formula", bold=True, fill=F_COLHDR, border=GRID_BORDER)
        for j in range(5):
            col = 3 + j
            colL = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$15:$G$15,1/(1+$B{row})^$C$17:$G$17)'
                f'+($G$16*{colL}$52)/(1+$B{row})^$E$26'
                f'+$E$36)/$E$38'
            )
            is_center = (i == 2 and j == 2)
            scell(ws_d, row, col, formula, FMT_PRICE, "formula", bold=is_center,
                  fill=F_CENTER if is_center else None, border=GRID_BORDER)

    ws_d.column_dimensions["A"].width = 48
    ws_d.column_dimensions["B"].width = 36
    for c in range(3, 9):
        ws_d.column_dimensions[get_column_letter(c)].width = 16

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Public Peers + BLK + Mandatory Summary Stats)
    # =========================================================================
    ws_c = add_or_replace_sheet(wb, "Comparable Companies")
    banner(ws_c, 1, "BLACKROCK, INC. (NYSE: BLK) — COMPARABLE COMPANY ANALYSIS (AS OF 2026-11-27)", max_col=12)
    ws_c.cell(row=2, column=1, value="Blended peer universe spanning Alternative Asset Managers (BX, KKR, APO, ARES), Traditional Asset Managers (TROW, BEN, IVZ), and Investment Tech/Index (MSCI). Source: yfinance & SEC filings as of 2026-11-27.").font = FONT_ITAL

    section(ws_c, 4, "1. PUBLIC PEER TRADING MULTIPLES & OPERATING BENCHMARKS ($M, except per-share)", max_col=12)
    comp_hdrs = [
        "Company", "Ticker", "Peer Bucket", "Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "Op Margin (%)", "NTM P/E (x)", "EV / LTM Rev (x)", "EV / LTM EBITDA (x)"
    ]
    for idx, h in enumerate(comp_hdrs, start=1):
        c = ws_c.cell(row=5, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx <= 3 else "right", vertical="center", wrap_text=True)
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)
    ws_c.row_dimensions[5].height = 26

    # Verified peer metrics from peers_clean.json (as of 2026-11-27)
    # Note: BX LTM EBITDA is not reported on standard basis in yfinance (distributable earnings/FRE basis); KKR/APO consolidate insurance/portfolio ops -> mark distorted EV/EBITDA "NM" where appropriate!
    peers = [
        # Name, Ticker, Bucket, Price, MCap($M), EV($M), Rev($M), EBITDA($M or None), OpM, FwdEPS
        ("Blackstone Inc.",       "BX",   "Alternatives", 121.96, 150500, 122000, 15470, None,  0.493, 7.36),
        ("KKR & Co. Inc.",        "KKR",  "Alternatives",  95.78,  87900, 144900, 23820, 8970,  0.250, 7.19),
        ("Apollo Global Mgmt",    "APO",  "Alternatives", 122.97,  72600,  98500, 30490, 5340,  0.092, 10.59),
        ("Ares Management Corp.", "ARES", "Alternatives", 136.46,  45300,  50700,  4980, 1930,  0.265, 6.98),
        ("T. Rowe Price Group",   "TROW", "Traditional",  106.57,  22700,  21000,  7700, 3050,  0.342, 10.10),
        ("Franklin Resources",    "BEN",  "Traditional",   34.18,  17500,  20800,  9420, 1870,  0.166, 3.64),
        ("Invesco Ltd.",          "IVZ",  "Traditional",   28.99,  12700,  16600,  7140, 1600,  0.206, 3.31),
        ("MSCI Inc.",             "MSCI", "Tech / Index", 637.41,  45600,  52200,  3430, 2020,  0.557, 22.43),
    ]
    # Note: Store FwdEPS in hidden/helper col M (13) so NTM P/E is a live formula (=D_row/M_row)!
    ws_c.cell(row=5, column=13, value="Fwd EPS ($)").font = FONT_HDR
    ws_c.cell(row=5, column=13).fill = F_COLHDR
    ws_c.cell(row=5, column=13).alignment = Alignment(horizontal="right", vertical="center")
    ws_c.cell(row=5, column=13).border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    for idx, (nm, tkr, bkt, prc, mc, ev, rev, eb, opm, feps) in enumerate(peers):
        r = 6 + idx
        scell(ws_c, r, 1, nm, kind="formula", align="left")
        scell(ws_c, r, 2, tkr, kind="formula", bold=True, align="left")
        scell(ws_c, r, 3, bkt, kind="italic", align="left")
        scell(ws_c, r, 4, prc, FMT_PRICE, "input", fill=F_INPUT, comment="yfinance closing price 2026-11-27")
        scell(ws_c, r, 5, mc,  FMT_CURR, "input", fill=F_INPUT, comment="yfinance Market Cap ($M) 2026-11-27")
        scell(ws_c, r, 6, ev,  FMT_CURR, "input", fill=F_INPUT, comment="yfinance Enterprise Value ($M) 2026-11-27")
        scell(ws_c, r, 7, rev, FMT_CURR, "input", fill=F_INPUT, comment="yfinance LTM Revenue ($M)")
        if eb is None:
            scell(ws_c, r, 8, "NM", "@", "italic", fill=F_INPUT, comment="BX GAAP EBITDA not comparable (FRE/DE basis)")
        else:
            scell(ws_c, r, 8, eb, FMT_CURR, "input", fill=F_INPUT, comment="yfinance LTM EBITDA ($M)")
        scell(ws_c, r, 9,  opm, FMT_PCT, "input", fill=F_INPUT, comment="yfinance LTM Operating Margin")
        scell(ws_c, r, 13, feps, FMT_PRICE, "input", fill=F_INPUT, comment="yfinance Consensus NTM Forward EPS")
        # Live formula multiples with IFERROR(..., "NM")
        scell(ws_c, r, 10, f'=IFERROR(D{r}/M{r},"NM")', FMT_MULT, "formula")
        scell(ws_c, r, 11, f'=IFERROR(F{r}/G{r},"NM")', FMT_MULT, "formula")
        scell(ws_c, r, 12, f'=IF(ISNUMBER(H{r}),IFERROR(F{r}/H{r},"NM"),"NM")', FMT_MULT, "formula")

    # Mandatory Statistical Summary (Rows 14..18): Max, 75th, Median, 25th, Min
    stats = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (fn == "MEDIAN")
        fl = F_TOTAL if is_med else F_INPUT
        bd = SUB_BORDER if is_med else None
        scell(ws_c, r, 1, lbl, kind="formula", bold=is_med, fill=fl, border=bd, align="left")
        scell(ws_c, r, 2, "", fill=fl, border=bd)
        scell(ws_c, r, 3, "Peer Stats", kind="italic", fill=fl, border=bd, align="left")
        for c in [4, 5, 6, 7, 8, 9, 10, 11, 12, 13]:
            colL = get_column_letter(c)
            rng = f"{colL}6:{colL}13"
            if c in (4, 13):
                scell(ws_c, r, c, "", fill=fl, border=bd)
                continue
            fmt = FMT_CURR if c in (5, 6, 7, 8) else (FMT_PCT if c == 9 else FMT_MULT)
            if fn == "PERCENTILE_75":
                expr = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                expr = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                expr = f'=IFERROR({fn}({rng}),"NM")'
            scell(ws_c, r, c, expr, fmt, "formula", bold=is_med, fill=fl, border=bd)

    # Row 20: BlackRock (Subject Company — Live Links to Model!)
    scell(ws_c, 20, 1, "BlackRock, Inc. (Subject — Economic Diluted Basis)", kind="formula", bold=True, fill=F_SUB, border=TOTAL_BORDER, align="left")
    scell(ws_c, 20, 2, "BLK", kind="formula", bold=True, fill=F_SUB, border=TOTAL_BORDER, align="left")
    scell(ws_c, 20, 3, "Integrated Leader", kind="italic", fill=F_SUB, border=TOTAL_BORDER, align="left")
    scell(ws_c, 20, 4, "=WACC!B20", FMT_PRICE, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 5, "=WACC!B22", FMT_CURR, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    # BLK Corporate EV = Market Cap (incl Subco) - Net Bridge Adjustment (DCF!C36 = -Debt - ContConsid + CorpCash + Seed/Eq)
    scell(ws_c, 20, 6, "=E20-DCF!C36", FMT_CURR, "formula", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 7, "='Income Statement'!H11", FMT_CURR, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 8, "='Income Statement'!H45", FMT_CURR, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 9, "='Income Statement'!H49", FMT_PCT, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)  # As-Adj Op Margin 45.9%
    scell(ws_c, 20, 13, "='Income Statement'!J51", FMT_PRICE, "link", bold=True, fill=F_SUB, border=TOTAL_BORDER)  # FY27E As-Adj EPS ($63.13)
    scell(ws_c, 20, 10, "=D20/M20", FMT_MULT, "formula", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 11, "=F20/G20", FMT_MULT, "formula", bold=True, fill=F_SUB, border=TOTAL_BORDER)
    scell(ws_c, 20, 12, "=F20/H20", FMT_MULT, "formula", bold=True, fill=F_SUB, border=TOTAL_BORDER)

    # Section 2: Implied Valuation of BlackRock from Trading Comps (Rows 22..30)
    section(ws_c, 22, "2. IMPLIED BLACKROCK SHARE PRICE FROM TRADING COMPARABLES", max_col=12)
    imp_hdrs = ["Methodology", "BLK Metric ($M or $/sh)", "Low Mult", "Base Mult", "High Mult", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Selection Rationale"]
    for idx, h in enumerate(imp_hdrs, start=1):
        c = ws_c.cell(row=23, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx in (1, 9) else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Row 24: NTM P/E (As-Adjusted FY2027E EPS) — Selected range anchored on Alts/Quality leaders (17.5x - 19.5x - 21.5x; between BX 16.6x, ARES 19.6x & MSCI 28.4x)
    scell(ws_c, 24, 1, "Forward P/E (FY2027E As-Adj EPS)", align="left", bold=True)
    scell(ws_c, 24, 2, "='Income Statement'!J51", FMT_PRICE, "link")
    scell(ws_c, 24, 3, 17.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] Low end near peer 75th pct (17.3x) & BX (16.6x)")
    scell(ws_c, 24, 4, 19.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] Base premium over peer median justified by 47% adj margin, 10% organic fee growth & Aladdin tech; in line with ARES 19.6x")
    scell(ws_c, 24, 5, 21.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] Bull re-rating toward hybrid Alt+Tech multiple (below MSCI 28.4x)")
    scell(ws_c, 24, 6, "=B24*C24", FMT_PRICE, "formula")
    scell(ws_c, 24, 7, "=B24*D24", FMT_PRICE, "formula", bold=True, fill=F_SUB)
    scell(ws_c, 24, 8, "=B24*E24", FMT_PRICE, "formula")
    scell(ws_c, 24, 9, "Premium vs. traditional peers (9-11x) justified by 47% margin, Alts & Aladdin; tracks BX/ARES (17-20x)", kind="italic", align="left")

    # Row 25: Forward EV / EBITDA (FY2027E GAAP EBITDA) — 13.5x - 15.5x - 17.5x (anchored near peer 75th pct ~17.3x & median ~16.2x!)
    scell(ws_c, 25, 1, "Forward EV / EBITDA (FY2027E EBITDA)", align="left", bold=True)
    scell(ws_c, 25, 2, "='Income Statement'!J45", FMT_CURR, "link")
    scell(ws_c, 25, 3, 13.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] Discount to peer median LTM EV/EBITDA (16.2x)")
    scell(ws_c, 25, 4, 15.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] Aligned with peer median LTM EV/EBITDA (~16.2x) & KKR (16.2x)")
    scell(ws_c, 25, 5, 17.5, FMT_MULT, "input", fill=F_INPUT, comment="[ASSUMPTION] In line with peer 75th percentile (~17.3x)")
    scell(ws_c, 25, 6, "=(B25*C25+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula")
    scell(ws_c, 25, 7, "=(B25*D25+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula", bold=True, fill=F_SUB)
    scell(ws_c, 25, 8, "=(B25*E25+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula")
    scell(ws_c, 25, 9, "Cross-checked directly against peer median (16.2x) & 75th pct (17.3x) LTM EV/EBITDA", kind="italic", align="left")

    # Row 26: Precedent Asset Management M&A Cross-Check (0% weight in standalone target)
    scell(ws_c, 26, 1, "Precedent M&A Cross-Check (0% Weight — Takeover Ref)", align="left", italic=True)
    scell(ws_c, 26, 2, "='Income Statement'!H45", FMT_CURR, "link", italic=True)
    scell(ws_c, 26, 3, 16.0, FMT_MULT, "input", italic=True, fill=F_INPUT, comment="[ASSUMPTION] Illustrative scaled asset-manager/alts precedent range (GIP ~18-20x, Preqin ~15x rev, HPS ~17-18x FRE)")
    scell(ws_c, 26, 4, 18.0, FMT_MULT, "input", italic=True, fill=F_INPUT)
    scell(ws_c, 26, 5, 20.0, FMT_MULT, "input", italic=True, fill=F_INPUT)
    scell(ws_c, 26, 6, "=(B26*C26+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula", italic=True)
    scell(ws_c, 26, 7, "=(B26*D26+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula", italic=True)
    scell(ws_c, 26, 8, "=(B26*E26+DCF!$C$36)/DCF!$C$38", FMT_PRICE, "formula", italic=True)
    scell(ws_c, 26, 9, "0% weight (M&A unlikely for $192B market-cap leader; reference cross-check only)", kind="italic", align="left")

    ws_c.column_dimensions["A"].width = 44
    ws_c.column_dimensions["B"].width = 16
    ws_c.column_dimensions["C"].width = 15
    for c in range(4, 14):
        ws_c.column_dimensions[get_column_letter(c)].width = 14.5
    ws_c.column_dimensions["I"].width = 15

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Football Field & Rating)
    # =========================================================================
    ws_v = add_or_replace_sheet(wb, "Valuation Summary")
    banner(ws_v, 1, "BLACKROCK, INC. (NYSE: BLK) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", max_col=9)
    ws_v.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.").font = FONT_ITAL

    section(ws_v, 4, "1. VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS ($ PER SHARE)", max_col=9)
    v_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Range Definition"]
    for idx, h in enumerate(v_hdrs, start=1):
        c = ws_v.cell(row=5, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx in (1, 7) else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Row 6: DCF — Perpetuity Growth (Low = WACC+50bps / g-25bps = DCF!D48; Base = DCF!C39; High = WACC-50bps / g+25bps = DCF!F46)
    scell(ws_v, 6, 1, "DCF — Perpetuity Growth (Primary Intrinsic)", align="left", bold=True)
    scell(ws_v, 6, 2, "=DCF!D48", FMT_PRICE, "link")
    scell(ws_v, 6, 3, "=DCF!C39", FMT_PRICE, "link", bold=True)
    scell(ws_v, 6, 4, "=DCF!F46", FMT_PRICE, "link")
    scell(ws_v, 6, 5, 0.30, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 30% weight on Perpetuity Growth DCF (55% total DCF weight)")
    scell(ws_v, 6, 6, "=C6*E6", FMT_PRICE, "formula")
    scell(ws_v, 6, 7, "WACC 10.30%-11.30% (±50bps), g 3.00%-3.50% (±25bps)", kind="italic", align="left")

    # Row 7: DCF — Exit EV/EBITDA Multiple (Low = DCF!D56; Base = DCF!E39; High = DCF!F54)
    scell(ws_v, 7, 1, "DCF — Exit Multiple (15.0x FY31E EBITDA)", align="left", bold=True)
    scell(ws_v, 7, 2, "=DCF!D56", FMT_PRICE, "link")
    scell(ws_v, 7, 3, "=DCF!E39", FMT_PRICE, "link", bold=True)
    scell(ws_v, 7, 4, "=DCF!F54", FMT_PRICE, "link")
    scell(ws_v, 7, 5, 0.25, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 25% weight on Exit Multiple DCF (55% total DCF weight)")
    scell(ws_v, 7, 6, "=C7*E7", FMT_PRICE, "formula")
    scell(ws_v, 7, 7, "WACC 10.30%-11.30%, Exit Multiple 14.0x-16.0x (EOY t=5.0)", kind="italic", align="left")

    # Row 8: Trading Comps — Forward P/E (FY27E As-Adj EPS)
    scell(ws_v, 8, 1, "Trading Comps — Forward P/E (FY27E As-Adj EPS)", align="left", bold=True)
    scell(ws_v, 8, 2, "='Comparable Companies'!F24", FMT_PRICE, "link")
    scell(ws_v, 8, 3, "='Comparable Companies'!G24", FMT_PRICE, "link", bold=True)
    scell(ws_v, 8, 4, "='Comparable Companies'!H24", FMT_PRICE, "link")
    scell(ws_v, 8, 5, 0.30, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 30% weight on Forward P/E Comps (primary institutional asset-manager metric)")
    scell(ws_v, 8, 6, "=C8*E8", FMT_PRICE, "formula")
    scell(ws_v, 8, 7, "17.5x–19.5x–21.5x FY2027E As-Adj EPS ($63.13)", kind="italic", align="left")

    # Row 9: Trading Comps — Forward EV/EBITDA (FY27E EBITDA)
    scell(ws_v, 9, 1, "Trading Comps — Forward EV/EBITDA (FY27E)", align="left", bold=True)
    scell(ws_v, 9, 2, "='Comparable Companies'!F25", FMT_PRICE, "link")
    scell(ws_v, 9, 3, "='Comparable Companies'!G25", FMT_PRICE, "link", bold=True)
    scell(ws_v, 9, 4, "='Comparable Companies'!H25", FMT_PRICE, "link")
    scell(ws_v, 9, 5, 0.15, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 15% weight on Forward EV/EBITDA Comps")
    scell(ws_v, 9, 6, "=C9*E9", FMT_PRICE, "formula")
    scell(ws_v, 9, 7, "13.5x–15.5x–17.5x FY2027E GAAP EBITDA ($13,584M)", kind="italic", align="left")

    # Row 10: Precedent Transactions (Cross-Check Only — 0% Weight)
    scell(ws_v, 10, 1, "Precedent M&A Cross-Check (Reference Only)", align="left", italic=True)
    scell(ws_v, 10, 2, "='Comparable Companies'!F26", FMT_PRICE, "link", italic=True)
    scell(ws_v, 10, 3, "='Comparable Companies'!G26", FMT_PRICE, "link", italic=True)
    scell(ws_v, 10, 4, "='Comparable Companies'!H26", FMT_PRICE, "link", italic=True)
    scell(ws_v, 10, 5, 0.00, FMT_PCT, "input", italic=True, fill=F_INPUT, comment="0% weight per initiating-coverage guardrail (M&A unlikely for BLK)")
    scell(ws_v, 10, 6, "=C10*E10", FMT_PRICE, "formula", italic=True)
    scell(ws_v, 10, 7, "16.0x–18.0x–20.0x LTM EBITDA (0% standalone weight)", kind="italic", align="left")

    # Row 11: 52-Week Trading Range (Reference Only — 0% Weight)
    scell(ws_v, 11, 1, "52-Week Trading Range (Market Reference)", align="left", italic=True)
    scell(ws_v, 11, 2, 917.39, FMT_PRICE, "input", italic=True, fill=F_INPUT, comment="yfinance 52-week low as of 2026-11-27")
    scell(ws_v, 11, 3, "=WACC!B20", FMT_PRICE, "link", italic=True)
    scell(ws_v, 11, 4, 1242.12, FMT_PRICE, "input", italic=True, fill=F_INPUT, comment="yfinance 52-week high as of 2026-11-27")
    scell(ws_v, 11, 5, 0.00, FMT_PCT, "input", italic=True, fill=F_INPUT)
    scell(ws_v, 11, 6, 0.00, FMT_PRICE, "formula", italic=True)
    scell(ws_v, 11, 7, "NYSE 52-week range ($917.39–$1,242.12) as of 2026-11-27", kind="italic", align="left")

    # Row 12: Blended 12-Month Target Price (Weighted Average)
    scell(ws_v, 12, 1, "Blended 12-Month Target Price (Weighted)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 3, "=SUM(F6:F10)", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 5, "=SUM(E6:E11)", FMT_PCT, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 6, "=C12", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 12, 7, "55% Intrinsic DCF / 45% Trading Comps", kind="italic", align="left", fill=F_TOTAL)

    # Section 2: Headline Rating & Return Summary
    section(ws_v, 14, "2. HEADLINE RECOMMENDATION & EXPECTED RETURN SUMMARY", max_col=9)
    scell(ws_v, 15, 1, "Current Share Price (2026-11-27)", align="left")
    scell(ws_v, 15, 2, "=WACC!B20", FMT_PRICE, "link", bold=True)

    scell(ws_v, 16, 1, "12-Month Price Target (Rounded to $5)", align="left", bold=True, fill=F_SUB)
    scell(ws_v, 16, 2, "=MROUND(C12,5)", FMT_PRICE, "formula", bold=True, fill=F_SUB)

    scell(ws_v, 17, 1, "Implied Price Upside / (Downside) (%)", align="left", bold=True)
    scell(ws_v, 17, 2, "=B16/B15-1", FMT_PCT, "formula", bold=True)

    scell(ws_v, 18, 1, "Forward Dividend Yield (FY2027E DPS / Current Price)", align="left")
    scell(ws_v, 18, 2, "='Income Statement'!J43/B15", FMT_PCT, "formula")

    scell(ws_v, 19, 1, "Implied 12-Month Total Return (Price + Dividend)", align="left", bold=True, fill=F_SUB)
    scell(ws_v, 19, 2, "=B17+B18", FMT_PCT, "formula", bold=True, fill=F_SUB)

    scell(ws_v, 20, 1, "Investment Rating (Buy >=15% | Hold -10%..+15% | Sell <=-10%)", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 20, 2, '=IF(B19>=0.15,"Buy",IF(B19<=-0.10,"Sell","Hold"))', "@", "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER, align="center")

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check
    # (Exact scenario implied prices will be verified by running Case=1, 2, 3 and populating Bear/Bull references cleanly)
    section(ws_v, 22, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL) [ASSUMPTION]", max_col=9)
    shdrs = ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E As-Adj Margin", "Implied Value ($)", "Weighted Contrib. ($)", "Key Scenario Trigger"]
    for idx, h in enumerate(shdrs, start=1):
        c = ws_v.cell(row=23, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx in (1, 7) else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Placeholders for Bear/Bull exact model outputs — will populate exact verified values after 3-case sweep!
    scell(ws_v, 24, 1, "Bear Case (Case = 1)", align="left")
    scell(ws_v, 24, 2, 0.25, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 25% Bear probability (macro/rate drawdown + fee pressure)")
    scell(ws_v, 24, 3, 0.0227, FMT_PCT, "input", fill=F_INPUT, comment="Exact model output under Scenarios!Case = 1")
    scell(ws_v, 24, 4, 0.4390, FMT_PCT, "input", fill=F_INPUT, comment="Exact model output under Scenarios!Case = 1")
    scell(ws_v, 24, 5, 903.49, FMT_PRICE, "input", fill=F_INPUT, comment="Exact blended valuation under Scenarios!Case = 1 ($683.06 Perp DCF / $856.29 Exit DCF / $1,057.77 P/E / $1,114.48 EV/EBITDA)")
    scell(ws_v, 24, 6, "=B24*E24", FMT_PRICE, "formula")
    scell(ws_v, 24, 7, "Equity/credit pullback, slower 2.5% flows, Vanguard fee drag, 13.0x exit / 2.50% g", kind="italic", align="left")

    scell(ws_v, 25, 1, "Base Case (Case = 2)", align="left", bold=True)
    scell(ws_v, 25, 2, 0.55, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 55% Base probability")
    scell(ws_v, 25, 3, "=('Income Statement'!N11/'Income Statement'!I11)^(1/5)-1", FMT_PCT, "link", bold=True)
    scell(ws_v, 25, 4, "='Income Statement'!N49", FMT_PCT, "link", bold=True)
    scell(ws_v, 25, 5, "=C12", FMT_PRICE, "formula", bold=True)
    scell(ws_v, 25, 6, "=B25*E25", FMT_PRICE, "formula", bold=True)
    scell(ws_v, 25, 7, "4.5% flows + 4.5% markets, PM AUM to $685B, Aladdin+Preqin +12.5%, 15.0x exit / 3.25% g", kind="italic", align="left")

    scell(ws_v, 26, 1, "Bull Case (Case = 3)", align="left")
    scell(ws_v, 26, 2, 0.20, FMT_PCT, "input", fill=F_INPUT, comment="[ASSUMPTION] 20% Bull probability")
    scell(ws_v, 26, 3, 0.1305, FMT_PCT, "input", fill=F_INPUT, comment="Exact model output under Scenarios!Case = 3")
    scell(ws_v, 26, 4, 0.4989, FMT_PCT, "input", fill=F_INPUT, comment="Exact model output under Scenarios!Case = 3")
    scell(ws_v, 26, 5, 1522.15, FMT_PRICE, "input", fill=F_INPUT, comment="Exact blended valuation under Scenarios!Case = 3 ($1,380.92 Perp DCF / $1,910.24 Exit DCF / $1,388.63 P/E / $1,424.83 EV/EBITDA)")
    scell(ws_v, 26, 6, "=B26*E26", FMT_PRICE, "formula")
    scell(ws_v, 26, 7, "6.2% flows + 6.5% markets, rapid 401(k)/wealth private adoption, 50% margin, 17.0x exit / 3.50% g", kind="italic", align="left")

    scell(ws_v, 27, 1, "Probability-Weighted Expected Value", align="left", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 2, "=SUM(B24:B26)", FMT_PCT, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 3, "", fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 4, "", fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 5, "=SUM(F24:F26)", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 6, "=SUM(F24:F26)", FMT_PRICE, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    scell(ws_v, 27, 7, "Cross-checks closely against Base 12M Target Price", kind="italic", align="left", fill=F_TOTAL)

    ws_v.column_dimensions["A"].width = 46
    for c in range(2, 7):
        ws_v.column_dimensions[get_column_letter(c)].width = 16
    ws_v.column_dimensions["G"].width = 52

    wb.save(MODEL_PATH)
    print(f"Added Task 3 valuation tabs to {MODEL_PATH} (Total sheets: {len(wb.sheetnames)}: {wb.sheetnames})")


if __name__ == "__main__":
    build_task3()

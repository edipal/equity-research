#!/usr/bin/env python3
"""
Hilton Worldwide Holdings Inc. (HLT) — Task 3 Valuation Tabs Builder
Adds the 4 canonical live-formula valuation tabs to Task 2's 5-tab workbook:
  6. WACC                  (Gross-Capitalization E+D+P WACC build)
  7. DCF                   (Live-linked to Task 2 statements & Scenarios `Case`, mid-year UFCF & Perpetuity TV,
                            end-of-year Exit Multiple TV, full equity bridge, live 5x5 SUMPRODUCT sensitivity grids)
  8. Comparable Companies  (7 hospitality/travel peers + HLT, Max/75th/Median/25th/Min statistics)
  9. Valuation Summary     (Multi-methodology reconciliation, 12M Target Price, Bear/Base/Bull & Football Field)

Market data as of November 27, 2026 (Yahoo Finance / SEC Q3 2026 Form 10-Q & ER).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

# Reuse Task 2 styling constants cleanly
FONT_FAMILY = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
CENTER_FILL = PatternFill("solid", fgColor="9BC2E6")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""


def style_banner(ws, row, title, max_col=10):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26


def style_subtitle(ws, row, text, max_col=10):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_NOTE
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 17


def style_section(ws, row, title, max_col=10):
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SECTION
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def set_label(ws, row, text, col=1, bold=False, italic=False, indent=0, fill=None, border=BORDER_DATA):
    c = ws.cell(row=row, column=col, value=text)
    if italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def set_cell(ws, row, col, val, num_fmt=FMT_CURR, kind="formula", bold=False,
             italic=False, fill=None, border=BORDER_DATA, comment=None, align="right"):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORMULA_ITALIC if italic else (FONT_FORMULA_BOLD if bold else FONT_FORMULA)
    if fill:
        c.fill = fill
    elif kind == "input":
        c.fill = INPUT_FILL
    if border:
        c.border = border
    if num_fmt:
        c.number_format = num_fmt
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def set_note(ws, row, col, text):
    c = ws.cell(row=row, column=col, value=text)
    c.font = FONT_NOTE
    c.alignment = Alignment(horizontal="left", vertical="center")
    return c


def configure_sheet(ws, col_widths, freeze="B5"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_defined_name(wb, name, attr_text):
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names.add(DefinedName(name, attr_text=attr_text))


# ==============================================================================
# TAB 6: WACC (Gross Capitalization E + D + P)
# ==============================================================================
def build_wacc_tab(wb):
    if "WACC" in wb.sheetnames:
        del wb["WACC"]
    ws = wb.create_sheet("WACC")
    configure_sheet(ws, {1: 44, 2: 16, 3: 16, 4: 52}, freeze="B5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=4)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization (E + D + P) Basis | Market Data as of Nov 27, 2026", max_col=4)

    # Header Row 4
    for col, txt, al in [(1, "Component", "left"), (2, "Value", "right"), (3, "Unit", "center"), (4, "Source / Methodology Notes", "left")]:
        c = ws.cell(row=4, column=col, value=txt)
        c.font = FONT_HEADER
        c.fill = SUBHEADER_FILL
        c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal=al, vertical="center", indent=1 if al == "left" else 0)

    # Section 1: Cost of Equity (CAPM)
    style_section(ws, 5, "1. COST OF EQUITY (CAPM)", max_col=4)
    set_label(ws, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield)", indent=1)
    set_cell(ws, 6, 2, 0.0494, FMT_PCT2, "input", comment="Source: CBOE 10-Year Treasury Yield (^TNX) closing 4.936% on Nov 27, 2026.")
    set_note(ws, 6, 3, "%"); set_note(ws, 6, 4, "10-Year U.S. Treasury Yield (^TNX) as of Nov 27, 2026")

    set_label(ws, 7, "Equity Beta (5-Year Monthly)", indent=1)
    set_cell(ws, 7, 2, 1.07, FMT_DEC2, "input", comment="Source: Yahoo Finance 5Y monthly beta (1.071) as of Nov 27, 2026; peer range 0.96-1.36.")
    set_note(ws, 7, 3, "x"); set_note(ws, 7, 4, "5Y monthly beta (Yahoo Finance: 1.071; MAR 1.14, IHG 0.96)")

    set_label(ws, 8, "Equity Risk Premium (ERP)", indent=1)
    set_cell(ws, 8, 2, 0.0500, FMT_PCT2, "input", comment="[ASSUMPTION] Institutional U.S. implied ERP benchmark (Damodaran / Duff & Phelps 5.0%).")
    set_note(ws, 8, 3, "%"); set_note(ws, 8, 4, "Institutional U.S. implied equity risk premium [ASSUMPTION]")

    set_label(ws, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 9, 2, "=B6+B7*B8", FMT_PCT2, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_note(ws, 9, 3, "%"); set_note(ws, 9, 4, "CAPM Cost of Equity")

    # Section 2: Cost of Debt & Preferred Stock
    style_section(ws, 11, "2. COST OF DEBT & PREFERRED STOCK", max_col=4)
    set_label(ws, 12, "Pre-Tax Cost of Debt (Kd)", indent=1)
    set_cell(ws, 12, 2, 0.0575, FMT_PCT2, "input", comment="Reflects Hilton 5.50% 2031/2034 notes, 5.65% Term Loan & ~80bps credit spread over 4.94% 10Y UST.")
    set_note(ws, 12, 3, "%"); set_note(ws, 12, 4, "Blended marginal debt YTM (~80bps spread over 4.94% 10Y UST)")

    set_label(ws, 13, "Marginal Corporate Tax Rate", indent=1)
    set_cell(ws, 13, 2, "='Income Statement'!H35", FMT_PCT2, "link", comment="Linked to Income Statement normalized effective tax rate (26.5%).")
    set_note(ws, 13, 3, "%"); set_note(ws, 13, 4, "Linked to Income Statement FY2027E normalized tax rate")

    set_label(ws, 14, "After-Tax Cost of Debt (Kd × (1 - Tax Rate))", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 14, 2, "=B12*(1-B13)", FMT_PCT2, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_note(ws, 14, 3, "%"); set_note(ws, 14, 4, "Tax-shielded marginal cost of debt")

    set_label(ws, 15, "Cost of Preferred Stock (Kp)", indent=1)
    set_cell(ws, 15, 2, 0.0000, FMT_PCT2, "input", comment="Hilton has $0 preferred stock outstanding as of Q3 2026 10-Q.")
    set_note(ws, 15, 3, "%"); set_note(ws, 15, 4, "No preferred equity outstanding")

    # Section 3: Gross Capital Structure Weights (E + D + P)
    style_section(ws, 17, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; NCI EXCLUDED FROM PARENT WACC)", max_col=4)
    set_label(ws, 18, "Current Share Price (Nov 27, 2026 Close)", indent=1)
    set_cell(ws, 18, 2, 369.94, FMT_EPS, "input", comment="Source: Nasdaq: HLT closing share price on November 27, 2026 (Yahoo Finance).")
    set_note(ws, 18, 3, "$/sh"); set_note(ws, 18, 4, "Nasdaq: HLT closing price as of Nov 27, 2026")

    set_label(ws, 19, "Fully Diluted Shares Outstanding (TSM, M)", indent=1)
    set_cell(ws, 19, 2, "=DCF!C32", FMT_DEC2, "link", comment="Linked to DCF Treasury Stock Method diluted share count (222.50M basic + 2.00M dilutive).")
    set_note(ws, 19, 3, "M shs"); set_note(ws, 19, 4, "Q3 2026 10-Q Oct 22 basic shares (222.50M) + 2.00M TSM dilutive")

    set_label(ws, 20, "Market Value of Equity (E)", bold=True, indent=1)
    set_cell(ws, 20, 2, "=B18*B19", FMT_CURR1, "formula", bold=True)
    set_note(ws, 20, 3, "$M"); set_note(ws, 20, 4, "Diluted equity market capitalization")

    set_label(ws, 21, "Total Gross Debt — Principal Face Value (D)", bold=True, indent=1)
    set_cell(ws, 21, 2, "='Balance Sheet'!F45", FMT_CURR1, "link", bold=True, comment="Linked to Q3 2026 Balance Sheet Principal Gross Debt ($13,453M incl. finance leases, excl. op leases).")
    set_note(ws, 21, 3, "$M"); set_note(ws, 21, 4, "Q3 2026 principal debt ($13,357M carrying + $96M unamort. costs)")

    set_label(ws, 22, "Preferred Stock (P)", indent=1)
    set_cell(ws, 22, 2, 0.0, FMT_CURR1, "input")
    set_note(ws, 22, 3, "$M"); set_note(ws, 22, 4, "Zero preferred stock per Q3 2026 10-Q")

    set_label(ws, 23, "Total Gross Capitalization (E + D + P)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 23, 2, "=B20+B21+B22", FMT_CURR1, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_note(ws, 23, 3, "$M"); set_note(ws, 23, 4, "Gross capitalization denominator (never Net Debt / EV)")

    set_label(ws, 24, "Equity Weight (E / (E + D + P))", indent=1)
    set_cell(ws, 24, 2, "=B20/B23", FMT_PCT2, "formula")
    set_note(ws, 24, 3, "%"); set_note(ws, 24, 4, "Bounded 0%-100%")

    set_label(ws, 25, "Debt Weight (D / (E + D + P))", indent=1)
    set_cell(ws, 25, 2, "=B21/B23", FMT_PCT2, "formula")
    set_note(ws, 25, 3, "%"); set_note(ws, 25, 4, "Bounded 0%-100%")

    set_label(ws, 26, "Preferred Weight (P / (E + D + P))", indent=1)
    set_cell(ws, 26, 2, "=B22/B23", FMT_PCT2, "formula")
    set_note(ws, 26, 3, "%"); set_note(ws, 26, 4, "Bounded 0%-100%")

    set_label(ws, 27, "Total Weights Check (= 100.00%)", italic=True, indent=2)
    set_cell(ws, 27, 2, "=SUM(B24:B26)", FMT_PCT2, "formula", italic=True)
    set_note(ws, 27, 3, "%"); set_note(ws, 27, 4, "Must equal 100.00%")

    # Section 4: WACC Output
    style_section(ws, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", max_col=4)
    set_label(ws, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 30, 2, "=B24*B9+B25*B14+B26*B15", FMT_PCT2, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws, 30, 3, "%"); set_note(ws, 30, 4, "Named range `DCF_WACC` referenced by DCF tab")

    add_defined_name(wb, "DCF_WACC", "WACC!$B$30")
    return ws


# ==============================================================================
# TAB 7: DCF (Linked Live to Task 2 Statements & Scenarios `Case`)
# ==============================================================================
def build_dcf_tab(wb):
    if "DCF" in wb.sheetnames:
        del wb["DCF"]
    ws = wb.create_sheet("DCF")
    configure_sheet(ws, {1: 44, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 22}, freeze="B5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — DISCOUNTED CASH FLOW (DCF) VALUATION", max_col=8)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Forecast (FY2027E-FY2031E) | Mid-Year UFCF & Perpetuity TV, End-of-Year Exit Multiple TV", max_col=8)

    # Row 4: Active Scenario Link (Single Workbook Case Selector from Scenarios!)
    set_label(ws, 4, "Active Scenario (Linked to Scenarios `Case`)", bold=True, fill=TOTAL_FILL, border=BORDER_BOX)
    set_cell(ws, 4, 2, "=Scenarios!B4", "0", "link", bold=True, fill=TOTAL_FILL, border=BORDER_BOX, align="center")
    c_case_lbl = ws.cell(row=4, column=3, value="=Scenarios!C4")
    c_case_lbl.font = FONT_LINK_BOLD; c_case_lbl.fill = TOTAL_FILL; c_case_lbl.border = BORDER_BOX
    c_case_lbl.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("C4:E4")
    for cc in range(3, 6):
        ws.cell(row=4, column=cc).fill = TOTAL_FILL; ws.cell(row=4, column=cc).border = BORDER_BOX

    # Section 1: Valuation Assumptions (WACC + Bear/Base/Bull Terminal Growth & Exit Multiple)
    style_section(ws, 6, "1. DISCOUNT RATE & TERMINAL VALUE ASSUMPTIONS [ASSUMPTION]", max_col=8)
    headers_s1 = [(1, "Valuation Parameter"), (2, "Bear (1)"), (3, "Base (2)"), (4, "Bull (3)"), (5, "Active Case"), (6, "Notes")]
    for col, txt in headers_s1:
        c = ws.cell(row=7, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col in (1, 6) else "right", vertical="center")
    ws.merge_cells("F7:H7")
    for cc in range(6, 9):
        ws.cell(row=7, column=cc).fill = SUBHEADER_FILL; ws.cell(row=7, column=cc).border = BORDER_SUBTOTAL

    # Row 8: WACC (Linked from WACC tab)
    set_label(ws, 8, "Weighted Average Cost of Capital (WACC)", bold=True, indent=1)
    set_cell(ws, 8, 2, "=WACC!B30", FMT_PCT2, "link")
    set_cell(ws, 8, 3, "=WACC!B30", FMT_PCT2, "link")
    set_cell(ws, 8, 4, "=WACC!B30", FMT_PCT2, "link")
    set_cell(ws, 8, 5, "=WACC!B30", FMT_PCT2, "link", bold=True, fill=TOTAL_FILL)
    set_note(ws, 8, 6, "Gross-debt WACC (E+D+P) from WACC tab")

    # Row 9: Terminal Growth Rate (g) — strictly < WACC and <= 3.5%
    set_label(ws, 9, "Terminal Growth Rate (g)", bold=True, indent=1)
    set_cell(ws, 9, 2, 0.0250, FMT_PCT2, "input", comment="[ASSUMPTION] Bear terminal growth 2.50%.")
    set_cell(ws, 9, 3, 0.0300, FMT_PCT2, "input", comment="[ASSUMPTION] Base terminal growth 3.00% (< WACC 9.44% & < 4.94% 10Y UST).")
    set_cell(ws, 9, 4, 0.0350, FMT_PCT2, "input", comment="[ASSUMPTION] Bull terminal growth 3.50% (upper institutional bound).")
    set_cell(ws, 9, 5, "=CHOOSE(INT(Case),B9,C9,D9)", FMT_PCT2, "formula", bold=True, fill=TOTAL_FILL)
    set_note(ws, 9, 6, "Mid-year Perpetuity TV discounted at (1+WACC)^4.5")

    add_defined_name(wb, "TerminalGrowth_Bear", "DCF!$B$9")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF!$C$9")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF!$D$9")
    add_defined_name(wb, "TerminalGrowth",      "DCF!$E$9")

    # Row 10: Terminal Exit EV/EBITDA Multiple (FY2031E Adjusted EBITDA)
    set_label(ws, 10, "Terminal Exit EV / Adjusted EBITDA Multiple", bold=True, indent=1)
    set_cell(ws, 10, 2, 17.0, FMT_MULT, "input", comment="[ASSUMPTION] Bear exit multiple 17.0x (re-rating toward midscale franchisors).")
    set_cell(ws, 10, 3, 20.0, FMT_MULT, "input", comment="[ASSUMPTION] Base exit multiple 20.0x (4-turn compression from current 24.0x).")
    set_cell(ws, 10, 4, 22.5, FMT_MULT, "input", comment="[ASSUMPTION] Bull exit multiple 22.5x (sustained premier compounder multiple).")
    set_cell(ws, 10, 5, "=CHOOSE(INT(Case),B10,C10,D10)", FMT_MULT, "formula", bold=True, fill=TOTAL_FILL)
    set_note(ws, 10, 6, "End-of-year Exit Multiple TV discounted at (1+WACC)^5.0")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Build (FY2027E - FY2031E)
    # Linked LIVE from Task 2 Statement Columns H, I, J, K, L (Cols 8..12) into DCF Columns C, D, E, F, G (Cols 3..7)!
    style_section(ws, 12, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M) — SBC KEPT AS REAL EXPENSE", max_col=8)
    for col, txt in [(1, "Line Item ($M)"), (2, "FY2026E (Base)"), (3, "FY2027E (Y1)"), (4, "FY2028E (Y2)"),
                     (5, "FY2029E (Y3)"), (6, "FY2030E (Y4)"), (7, "FY2031E (Y5)"), (8, "5Y CAGR / Sum")]:
        c = ws.cell(row=13, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center")

    # Map DCF Cols B..G (2..7) -> Statement Cols G..L (7..12)
    stmt_cols = {2: "G", 3: "H", 4: "I", 5: "J", 6: "K", 7: "L"}
    ufcf_rows = [
        (14, "Revenues Excluding Cost Reimbursements",         lambda s: f"='Income Statement'!{s}11", FMT_CURR, "link", False),
        (15, "GAAP Operating Income (EBIT — incl. SBC Expense)",lambda s: f"='Income Statement'!{s}25", FMT_CURR, "link", True),
        (16, "Less: Cash Taxes on EBIT (at Effective Tax Rate)",lambda s: f"=-'Income Statement'!{s}25*'Income Statement'!{s}35", FMT_CURR, "formula", False),
        (17, "NOPAT (Net Operating Profit After Tax)",         None, FMT_CURR, "formula", True),
        (18, "Plus: Depreciation & Amortization",              lambda s: f"='Income Statement'!{s}17", FMT_CURR, "link", False),
        (19, "Plus: Amortization of Contract Acquisition Costs",lambda s: f"='Income Statement'!{s}53", FMT_CURR, "link", False),
        (20, "Less: Total Capital Expenditures (PP&E + Software)",lambda s: f"=-'Cash Flow Statement'!{s}37", FMT_CURR, "link", False),
        (21, "Less: Contract Acquisition Costs Paid (Key Money)",lambda s: f"='Cash Flow Statement'!{s}10", FMT_CURR, "link", False),
        (22, "Less: Change in Operating NWC (Inflow = Positive)",lambda s: f"=-'Balance Sheet'!{s}49", FMT_CURR, "link", False),
        (23, "UNLEVERED FREE CASH FLOW (UFCF)",                None, FMT_CURR, "formula", True),
    ]

    for r, lbl, fn, fmt, kind, bld in ufcf_rows:
        fill = TOTAL_FILL if r == 23 else (SUBHEADER_FILL if r == 17 else None)
        bdr = BORDER_TOTAL if r == 23 else (BORDER_SUBTOTAL if r == 17 else BORDER_DATA)
        set_label(ws, r, lbl, bold=bld, indent=0 if bld else 1, fill=fill, border=bdr)
        for dcol, scol in stmt_cols.items():
            dcl = get_column_letter(dcol)
            if r == 17:
                set_cell(ws, r, dcol, f"={dcl}15+{dcl}16", fmt, "formula", bold=True, fill=fill, border=bdr)
            elif r == 23:
                set_cell(ws, r, dcol, f"=SUM({dcl}17:{dcl}22)", fmt, "formula", bold=True, fill=fill, border=bdr)
            else:
                set_cell(ws, r, dcol, fn(scol), fmt, kind, bold=bld)
        # Col 8 (H): 5Y CAGR for Rev/EBIT/UFCF, or 5Y Sum
        if r in (14, 15, 23):
            set_cell(ws, r, 8, f"=(G{r}/B{r})^(1/5)-1", FMT_PCT, "formula", bold=True, fill=fill)
        else:
            set_cell(ws, r, 8, f"=SUM(C{r}:G{r})", FMT_CURR, "formula", italic=True)

    # Row 24: Memo — Non-GAAP Adjusted EBITDA (for Exit Multiple TV)
    set_label(ws, 24, "Memo: Non-GAAP Adjusted EBITDA (for Exit Multiple TV)", italic=True, indent=1)
    for dcol, scol in stmt_cols.items():
        set_cell(ws, 24, dcol, f"='Income Statement'!{scol}56", FMT_CURR, "link", italic=True)
    set_cell(ws, 24, 8, "=(G24/B24)^(1/5)-1", FMT_PCT, "formula", italic=True)

    # Discounting Rows (Rows 25-27)
    set_label(ws, 25, "Mid-Year Discount Period (t - 0.5)", italic=True, indent=1)
    set_label(ws, 26, "Discount Factor (1 / (1 + WACC)^(t - 0.5))", italic=True, indent=1)
    set_label(ws, 27, "Present Value of Explicit UFCF ($M)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws, 25, 2, "-", "@", "formula", italic=True)
    set_cell(ws, 26, 2, "-", "@", "formula", italic=True)
    set_cell(ws, 27, 2, "-", "@", "formula", italic=True)
    for idx, dcol in enumerate([3, 4, 5, 6, 7]):
        dcl = get_column_letter(dcol)
        t_mid = idx + 0.5
        set_cell(ws, 25, dcol, t_mid, FMT_DEC1, "input", italic=True)
        set_cell(ws, 26, dcol, f"=1/((1+$E$8)^{dcl}25)", "0.0000", "formula", italic=True)
        set_cell(ws, 27, dcol, f"={dcl}23*{dcl}26", FMT_CURR, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 27, 8, "=SUM(C27:G27)", FMT_CURR, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Enterprise Value to Equity Value Bridge (Side-by-Side: Perpetuity Growth vs. Exit Multiple)
    style_section(ws, 29, "3. ENTERPRISE VALUE TO EQUITY VALUE BRIDGE & IMPLIED SHARE PRICE", max_col=8)
    for col, txt in [(1, "Valuation Bridge Component"), (3, "Perpetuity Growth"), (4, "Exit Multiple"), (5, "50/50 Blended DCF"), (6, "Methodology / Source Notes")]:
        c = ws.cell(row=30, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col in (1, 6) else "right", vertical="center")
    ws.cell(row=30, column=2).fill = SUBHEADER_FILL; ws.cell(row=30, column=2).border = BORDER_SUBTOTAL
    ws.merge_cells("F30:H30")
    for cc in range(6, 9):
        ws.cell(row=30, column=cc).fill = SUBHEADER_FILL; ws.cell(row=30, column=cc).border = BORDER_SUBTOTAL

    # Exact bridge rows (Rows 31-45):
    # Row 31: PV of Explicit UFCFs (FY2027E-FY2031E)
    set_label(ws, 31, "PV of Explicit UFCFs (FY2027E-FY2031E)", indent=1)
    set_cell(ws, 31, 3, "=H27", FMT_CURR, "formula")
    set_cell(ws, 31, 4, "=H27", FMT_CURR, "formula")
    set_cell(ws, 31, 5, "=AVERAGE(C31:D31)", FMT_CURR, "formula")
    set_note(ws, 31, 6, "Mid-year discounted FY27E-FY31E UFCFs")

    # Row 32: Fully Diluted Shares Outstanding (placed cleanly in Row 42 below — wait: WACC!B19 linked to DCF!C32! Let's fix WACC link to exact row or put Diluted Shares cleanly at Row 42 and update WACC!B19!)
    # Let's place rows sequentially 31..46 and update WACC!B19 cleanly at end of build!

    # Row 32: Undiscounted Terminal Value
    set_label(ws, 32, "Undiscounted Terminal Value (FY2031E)", indent=1)
    set_cell(ws, 32, 3, "=G23*(1+E9)/(E8-E9)", FMT_CURR, "formula")
    set_cell(ws, 32, 4, "=G24*E10", FMT_CURR, "formula")
    set_cell(ws, 32, 5, "=AVERAGE(C32:D32)", FMT_CURR, "formula")
    set_note(ws, 32, 6, "Perp: UFCF5*(1+g)/(WACC-g) | Mult: FY31E Adj EBITDA × Exit Mult")

    # Row 33: PV of Terminal Value
    set_label(ws, 33, "PV of Terminal Value", bold=True, indent=1)
    set_cell(ws, 33, 3, "=C32/((1+E8)^4.5)", FMT_CURR, "formula", bold=True)   # Mid-year consistent (N - 0.5 = 4.5)!
    set_cell(ws, 33, 4, "=D32/((1+E8)^5)", FMT_CURR, "formula", bold=True)     # STRICT end-of-year (N = 5.0)!
    set_cell(ws, 33, 5, "=AVERAGE(C33:D33)", FMT_CURR, "formula", bold=True)
    set_note(ws, 33, 6, "Perp discounted at (1+WACC)^4.5; Exit Mult strictly at (1+WACC)^5.0")

    # Row 34: Implied Enterprise Value (EV)
    set_label(ws, 34, "Implied Enterprise Value (EV)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 34, 3, "=C31+C33", FMT_CURR, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 34, 4, "=D31+D33", FMT_CURR, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 34, 5, "=AVERAGE(C34:D34)", FMT_CURR, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws, 34, 6, "Sum of PV(UFCFs) + PV(Terminal Value)")

    # Bind named ranges for validate_dcf.py (Perpetuity Growth primary EV & PV_TV)
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$33")
    add_defined_name(wb, "EnterpriseValue",  "DCF!$C$34")

    # Row 35: Terminal Value % of Enterprise Value (Diagnostic check — disclosed, never tuned!)
    set_label(ws, 35, "Memo: PV of Terminal Value as % of EV", italic=True, indent=2)
    set_cell(ws, 35, 3, "=C33/C34", FMT_PCT, "formula", italic=True)
    set_cell(ws, 35, 4, "=D33/D34", FMT_PCT, "formula", italic=True)
    set_cell(ws, 35, 5, "=E33/E34", FMT_PCT, "formula", italic=True)
    set_note(ws, 35, 6, "Elevated >70% reflects durable asset-light compounding runway")

    # Row 36: Implied Terminal EV / FY2031E Adjusted EBITDA (Cross-check)
    set_label(ws, 36, "Memo: Implied Terminal EV / FY2031E Adj. EBITDA", italic=True, indent=2)
    set_cell(ws, 36, 3, "=C32/G24", FMT_MULT, "formula", italic=True)
    set_cell(ws, 36, 4, "=D32/G24", FMT_MULT, "formula", italic=True)
    set_cell(ws, 36, 5, "=E32/G24", FMT_MULT, "formula", italic=True)
    set_note(ws, 36, 6, "Perpetuity g=3.0% implies ~11.5x exit vs. 20.0x exit multiple")

    # Complete Equity Bridge (Rows 37-44):
    set_label(ws, 37, "Less: Total Gross Debt (Principal Face Value, Q3'26)", indent=1)
    set_cell(ws, 37, 3, "=-'Balance Sheet'!F45", FMT_CURR, "link")
    set_cell(ws, 37, 4, "=C37", FMT_CURR, "formula")
    set_cell(ws, 37, 5, "=C37", FMT_CURR, "formula")
    set_note(ws, 37, 6, "Includes finance leases; excludes ASC 842 op leases (rent in EBIT)")

    set_label(ws, 38, "Less: Preferred Stock & Noncontrolling Interests (NCI)", indent=1)
    set_cell(ws, 38, 3, "=-('Balance Sheet'!F32+'Balance Sheet'!F39)", FMT_CURR, "link")
    set_cell(ws, 38, 4, "=C38", FMT_CURR, "formula")
    set_cell(ws, 38, 5, "=C38", FMT_CURR, "formula")
    set_note(ws, 38, 6, "Redeemable NCI ($4M) + Noncontrolling Interests ($30M) per Q3'26 10-Q")

    set_label(ws, 39, "Plus: Unrestricted Cash & Equivalents (Q3'26)", indent=1)
    set_cell(ws, 39, 3, "='Balance Sheet'!F6", FMT_CURR, "link")
    set_cell(ws, 39, 4, "=C39", FMT_CURR, "formula")
    set_cell(ws, 39, 5, "=C39", FMT_CURR, "formula")
    set_note(ws, 39, 6, "Unrestricted cash ($774M); excludes $56M restricted cash")

    set_label(ws, 40, "Implied Equity Value ($M)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 40, 3, "=C34+C37+C38+C39", FMT_CURR, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 40, 4, "=D34+D37+D38+D39", FMT_CURR, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws, 40, 5, "=AVERAGE(C40:D40)", FMT_CURR, "formula", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_note(ws, 40, 6, "EV - Gross Debt - NCI + Unrestricted Cash")

    # Diluted Shares TSM Build (Rows 41-43):
    set_label(ws, 41, "Basic Shares Outstanding (as of Oct 22, 2026, M)", indent=1)
    set_cell(ws, 41, 3, 222.504, FMT_DEC2, "input", comment="Source: Q3 2026 Form 10-Q cover page (222,504,355 shares as of Oct 22, 2026).")
    set_cell(ws, 41, 4, "=C41", FMT_DEC2, "formula"); set_cell(ws, 41, 5, "=C41", FMT_DEC2, "formula")
    set_note(ws, 41, 6, "Q3 2026 10-Q cover page actual shares")

    set_label(ws, 42, "Plus: Dilutive Unvested RSUs & ITM Options (TSM, M)", indent=1)
    set_cell(ws, 42, 3, 2.000, FMT_DEC2, "input", comment="Matches Q3 2026 10-Q Table 16 diluted-minus-basic spread (226M - 224M = 2.0M).")
    set_cell(ws, 42, 4, "=C42", FMT_DEC2, "formula"); set_cell(ws, 42, 5, "=C42", FMT_DEC2, "formula")
    set_note(ws, 42, 6, "Treasury Stock Method dilution per Q3 2026 10-Q Note 10")

    set_label(ws, 43, "Fully Diluted Shares Outstanding (M)", bold=True, indent=1)
    set_cell(ws, 43, 3, "=C41+C42", FMT_DEC2, "formula", bold=True)
    set_cell(ws, 43, 4, "=C43", FMT_DEC2, "formula", bold=True)
    set_cell(ws, 43, 5, "=C43", FMT_DEC2, "formula", bold=True)
    set_note(ws, 43, 6, "Linked to WACC!B19 for consistent diluted market cap")

    # Fix WACC!B19 pointer to DCF!C43!
    wb["WACC"]["B19"].value = "=DCF!C43"

    set_label(ws, 44, "IMPLIED SHARE PRICE ($/share)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 44, 3, "=C40/C43", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 44, 4, "=D40/D43", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 44, 5, "=E40/E43", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws, 44, 6, "Implied Equity Value / Fully Diluted Shares")

    set_label(ws, 45, "Implied Upside / (Downside) vs. Current Price ($369.94)", bold=True, indent=1)
    set_cell(ws, 45, 3, "=C44/WACC!$B$18-1", FMT_PCT, "formula", bold=True)
    set_cell(ws, 45, 4, "=D44/WACC!$B$18-1", FMT_PCT, "formula", bold=True)
    set_cell(ws, 45, 5, "=E44/WACC!$B$18-1", FMT_PCT, "formula", bold=True)
    set_note(ws, 45, 6, "Current Price = $369.94 (Nov 27, 2026 close)")

    # ==========================================================================
    # Section 4: INLINE 5x5 LIVE-FORMULA SENSITIVITY TABLES (SUMPRODUCT — ZERO WHAT-IF TABLES!)
    # ==========================================================================
    style_section(ws, 47, "4. SENSITIVITY ANALYSIS — LIVE 5x5 SUMPRODUCT GRIDS (NO WHAT-IF DATA TABLES)", max_col=8)

    # Grid A: Perpetuity Growth Method — WACC vs. Terminal Growth Rate (g) (Rows 49..54)
    set_label(ws, 48, "Table 4A: Implied Share Price ($) — WACC vs. Terminal Growth Rate (Perpetuity Growth Method)", bold=True, fill=SUBHEADER_FILL)
    ws.merge_cells("A48:G48")
    for cc in range(1, 8):
        ws.cell(row=48, column=cc).fill = SUBHEADER_FILL

    set_label(ws, 49, "WACC \\ Terminal g", col=2, bold=True, fill=SUBHEADER_FILL, border=BORDER_BOX)
    # 5 centered g columns in Cols C..G (3..7): Base g -1.0%, -0.5%, Base g, +0.5%, +1.0%
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, step in enumerate(g_steps):
        col = 3 + idx
        expr = f"=$E$9+{step:+.3f}" if step != 0 else "=$E$9"
        set_cell(ws, 49, col, expr, FMT_PCT2, "formula", bold=True, fill=CENTER_FILL if step == 0 else SUBHEADER_FILL, border=BORDER_BOX)

    # 5 centered WACC rows in Rows 50..54: Base WACC -1.0%, -0.5%, Base WACC, +0.5%, +1.0%
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for r_idx, w_step in enumerate(w_steps):
        rr = 50 + r_idx
        w_expr = f"=$E$8+{w_step:+.3f}" if w_step != 0 else "=$E$8"
        set_cell(ws, rr, 2, w_expr, FMT_PCT2, "formula", bold=True, fill=CENTER_FILL if w_step == 0 else SUBHEADER_FILL, border=BORDER_BOX)
        for c_idx, g_step in enumerate(g_steps):
            cc = 3 + c_idx
            ccl = get_column_letter(cc)
            is_center = (w_step == 0 and g_step == 0)
            # Live SUMPRODUCT discounting UFCFs (C23:G23) at mid-year periods (C25:G25) + mid-year Perpetuity TV at 4.5!
            formula = (
                f'=IF($B{rr}<={ccl}$49,"NM",'
                f'(SUMPRODUCT($C$23:$G$23,1/((1+$B{rr})^$C$25:$G$25))'
                f'+($G$23*(1+{ccl}$49)/($B{rr}-{ccl}$49))/((1+$B{rr})^4.5)'
                f'+$C$37+$C$38+$C$39)/$C$43)'
            )
            set_cell(ws, rr, cc, formula, FMT_EPS, "formula", bold=is_center,
                     fill=CENTER_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    # Grid B: Exit Multiple Method — WACC vs. Terminal Exit EV/EBITDA Multiple (Rows 56..62)
    set_label(ws, 56, "Table 4B: Implied Share Price ($) — WACC vs. Terminal Exit EV / Adjusted EBITDA Multiple", bold=True, fill=SUBHEADER_FILL)
    ws.merge_cells("A56:G56")
    for cc in range(1, 8):
        ws.cell(row=56, column=cc).fill = SUBHEADER_FILL

    set_label(ws, 57, "WACC \\ Exit Mult", col=2, bold=True, fill=SUBHEADER_FILL, border=BORDER_BOX)
    m_steps = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for idx, step in enumerate(m_steps):
        col = 3 + idx
        expr = f"=$E$10+{step:+.1f}" if step != 0 else "=$E$10"
        set_cell(ws, 57, col, expr, FMT_MULT, "formula", bold=True, fill=CENTER_FILL if step == 0 else SUBHEADER_FILL, border=BORDER_BOX)

    for r_idx, w_step in enumerate(w_steps):
        rr = 58 + r_idx
        w_expr = f"=$E$8+{w_step:+.3f}" if w_step != 0 else "=$E$8"
        set_cell(ws, rr, 2, w_expr, FMT_PCT2, "formula", bold=True, fill=CENTER_FILL if w_step == 0 else SUBHEADER_FILL, border=BORDER_BOX)
        for c_idx, m_step in enumerate(m_steps):
            cc = 3 + c_idx
            ccl = get_column_letter(cc)
            is_center = (w_step == 0 and m_step == 0)
            # Live SUMPRODUCT mid-year UFCFs + STRICT end-of-year (t=5.0) Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$23:$G$23,1/((1+$B{rr})^$C$25:$G$25))'
                f'+($G$24*{ccl}$57)/((1+$B{rr})^5)'
                f'+$C$37+$C$38+$C$39)/$C$43'
            )
            set_cell(ws, rr, cc, formula, FMT_EPS, "formula", bold=is_center,
                     fill=CENTER_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    return ws


# ==============================================================================
# TAB 8: COMPARABLE COMPANIES (7 Peers + HLT, Max/75th/Median/25th/Min)
# ==============================================================================
def build_comps_tab(wb):
    if "Comparable Companies" in wb.sheetnames:
        del wb["Comparable Companies"]
    ws = wb.create_sheet("Comparable Companies")
    configure_sheet(ws, {
        1: 30, 2: 9, 3: 11, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12,
        9: 11, 10: 11, 11: 11, 12: 11, 13: 11, 14: 11
    }, freeze="C5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — COMPARABLE COMPANY ANALYSIS", max_col=14)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (Yahoo Finance / SEC Filings) | Ex-Reimbursement / Net Revenue Basis", max_col=14)

    headers = [
        "Company Name", "Ticker", "Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "LTM EV/Rev", "LTM EV/EBITDA",
        "NTM P/E (x)", "LTM P/E (x)", "Div Yield (%)"
    ]
    for col, txt in enumerate(headers, 1):
        c = ws.cell(row=4, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col <= 2 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 26

    # Section A: Pure-Play Global & Regional Hotel Franchisors (Primary Peer Group: Rows 6..10)
    style_section(ws, 5, "A. PRIMARY PEER GROUP — PUBLIC HOTEL FRANCHISORS & OPERATORS", max_col=14)
    # Verified Nov 27, 2026 market data from peers_verified.json (USD-normalized, exact EV = MCap + Debt - Cash):
    # (Name, Ticker, Price, MCap, NetDebt, LTM_Rev, LTM_EBITDA, Fwd_PE, Trail_PE, DivYield)
    primary_peers = [
        ("Marriott International",        "MAR",  421.01, 108411.9, 17225.0,  7581.0, 4940.0, 31.22, 41.98, 0.0069),
        ("IHG Hotels & Resorts",          "IHG",  176.55,  25591.8,  3720.0,  5329.0, 1286.0, 26.40, 37.48, 0.0108),
        ("Hyatt Hotels Corporation",      "H",    187.87,  17545.2,  4153.0,  3251.0,  912.0, 37.82, 97.34, 0.0032),
        ("Wyndham Hotels & Resorts",      "WH",    81.71,   5956.7,  2656.0,  1446.0,  555.0, 15.27, 29.61, 0.0211),
        ("Choice Hotels International",   "CHH",  122.90,   5470.1,  2108.8,  1013.7,  472.4, 16.05, 27.07, 0.0094),
    ]

    # Section B: Adjacent Asset-Light Travel & Accommodations Platforms (Rows 13..14)
    adj_peers = [
        ("Airbnb, Inc.",                  "ABNB", 179.16, 106912.3, -10075.0, 13933.0, 3149.0, 28.17, 33.61, 0.0000),
        ("Booking Holdings Inc.",         "BKNG", 150.39, 111845.2,   5505.0, 28126.0, 9832.0, 12.29, 16.22, 0.0112),
    ]

    def write_peer_row(r, tup, is_subject=False):
        name, tk, px, mcap, nd, rev, ebitda, fpe, tpe, dy = tup
        fill = TOTAL_FILL if is_subject else None
        set_label(ws, r, name, col=1, bold=is_subject, indent=1, fill=fill)
        set_cell(ws, r, 2, tk, "@", "input" if not is_subject else "formula", bold=is_subject, fill=fill, align="center")
        if is_subject:
            set_cell(ws, r, 3, "=WACC!B18", FMT_EPS, "link", bold=True, fill=fill)
            set_cell(ws, r, 4, "=WACC!B20", FMT_CURR1, "link", bold=True, fill=fill)
            set_cell(ws, r, 5, "='Balance Sheet'!F46+'Balance Sheet'!F32+'Balance Sheet'!F39", FMT_CURR1, "link", bold=True, fill=fill)
            set_cell(ws, r, 6, f"=D{r}+E{r}", FMT_CURR1, "formula", bold=True, fill=fill)
            set_cell(ws, r, 7, "='Income Statement'!F11", FMT_CURR1, "link", bold=True, fill=fill)
            set_cell(ws, r, 8, "='Income Statement'!F56", FMT_CURR1, "link", bold=True, fill=fill)
            set_cell(ws, r, 9, f"=IFERROR(H{r}/G{r},\"NM\")", FMT_PCT, "formula", bold=True, fill=fill)
            set_cell(ws, r, 10, f"=IFERROR(F{r}/G{r},\"NM\")", FMT_MULT, "formula", bold=True, fill=fill)
            set_cell(ws, r, 11, f"=IFERROR(F{r}/H{r},\"NM\")", FMT_MULT, "formula", bold=True, fill=fill)
            set_cell(ws, r, 12, f"=IFERROR(C{r}/'Income Statement'!H58,\"NM\")", FMT_MULT, "formula", bold=True, fill=fill)
            set_cell(ws, r, 13, f"=IFERROR(C{r}/'Income Statement'!F58,\"NM\")", FMT_MULT, "formula", bold=True, fill=fill)
            set_cell(ws, r, 14, f"=IFERROR('Income Statement'!G46/C{r},\"NM\")", FMT_PCT2, "formula", bold=True, fill=fill)
        else:
            cmt = "Source: Yahoo Finance market data as of Nov 27, 2026 (USD-normalized EV = Market Cap + Debt - Cash)." if tk in ("MAR", "ABNB") else None
            set_cell(ws, r, 3, px, FMT_EPS, "input", comment=cmt)
            set_cell(ws, r, 4, mcap, FMT_CURR1, "input")
            set_cell(ws, r, 5, nd, FMT_CURR1, "input")
            set_cell(ws, r, 6, f"=D{r}+E{r}", FMT_CURR1, "formula", bold=True)
            set_cell(ws, r, 7, rev, FMT_CURR1, "input")
            set_cell(ws, r, 8, ebitda, FMT_CURR1, "input")
            set_cell(ws, r, 9, f"=IFERROR(H{r}/G{r},\"NM\")", FMT_PCT, "formula")
            set_cell(ws, r, 10, f"=IFERROR(F{r}/G{r},\"NM\")", FMT_MULT, "formula")
            set_cell(ws, r, 11, f"=IFERROR(F{r}/H{r},\"NM\")", FMT_MULT, "formula", bold=True)
            set_cell(ws, r, 12, fpe, FMT_MULT, "input")
            set_cell(ws, r, 13, tpe, FMT_MULT, "input")
            set_cell(ws, r, 14, dy, FMT_PCT2, "input")

    for i, p in enumerate(primary_peers):
        write_peer_row(6 + i, p, is_subject=False)

    # Mandatory Statistical Summary for Primary Hotel Franchisors (Rows 11..15)
    stats_defs = [
        (11, "Primary Hotel Peers — Max",             "MAX",        "D6:D10"),
        (12, "Primary Hotel Peers — 75th Percentile", "PERCENTILE", "D6:D10"),
        (13, "Primary Hotel Peers — Median",          "MEDIAN",     "D6:D10"),
        (14, "Primary Hotel Peers — 25th Percentile", "PERCENTILE", "D6:D10"),
        (15, "Primary Hotel Peers — Min",             "MIN",        "D6:D10"),
    ]
    for r, lbl, fn, _ in stats_defs:
        bld = (fn == "MEDIAN")
        fill = TOTAL_FILL if bld else INPUT_FILL
        bdr = BORDER_SUBTOTAL if bld else BORDER_DATA
        set_label(ws, r, lbl, bold=bld, fill=fill, border=bdr)
        for col in [2, 3]:
            ws.cell(row=r, column=col).fill = fill; ws.cell(row=r, column=col).border = bdr
        for col in range(4, 15):
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}10"
            if fn == "PERCENTILE":
                q = 0.75 if r == 12 else 0.25
                f_str = f'=IFERROR(PERCENTILE({rng},{q}),"NM")'
            else:
                f_str = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_CURR1 if col <= 8 else (FMT_PCT if col == 9 else (FMT_PCT2 if col == 14 else FMT_MULT))
            set_cell(ws, r, col, f_str, fmt, "formula", bold=bld, fill=fill, border=bdr)

    # Section B: Adjacent Travel Platforms (Rows 17..19)
    style_section(ws, 17, "B. ADJACENT TRAVEL & ALTERNATIVE ACCOMMODATIONS PLATFORMS (REFERENCE)", max_col=14)
    for i, p in enumerate(adj_peers):
        write_peer_row(18 + i, p, is_subject=False)

    # All 7 Peers Summary (Rows 20..24) — Max / 75th / Median / 25th / Min across ALL 7 peers (Rows 6..10 & 18..19)
    all_stats = [
        (20, "All 7 Peers — Max",             "MAX"),
        (21, "All 7 Peers — 75th Percentile", "PERCENTILE_75"),
        (22, "All 7 Peers — Median",          "MEDIAN"),
        (23, "All 7 Peers — 25th Percentile", "PERCENTILE_25"),
        (24, "All 7 Peers — Min",             "MIN"),
    ]
    for r, lbl, fn in all_stats:
        bld = (fn == "MEDIAN")
        fill = SUBHEADER_FILL if bld else INPUT_FILL
        bdr = BORDER_SUBTOTAL if bld else BORDER_DATA
        set_label(ws, r, lbl, bold=bld, fill=fill, border=bdr)
        for col in [2, 3]:
            ws.cell(row=r, column=col).fill = fill; ws.cell(row=r, column=col).border = bdr
        for col in range(4, 15):
            cl = get_column_letter(col)
            rng_union = f"({cl}6:{cl}10,{cl}18:{cl}19)"
            if fn == "PERCENTILE_75":
                f_str = f'=IFERROR(PERCENTILE({rng_union},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                f_str = f'=IFERROR(PERCENTILE({rng_union},0.25),"NM")'
            else:
                f_str = f'=IFERROR({fn}({cl}6:{cl}10,{cl}18:{cl}19),"NM")'
            fmt = FMT_CURR1 if col <= 8 else (FMT_PCT if col == 9 else (FMT_PCT2 if col == 14 else FMT_MULT))
            set_cell(ws, r, col, f_str, fmt, "formula", bold=bld, fill=fill, border=bdr)

    # Section C: Subject Company (Hilton Worldwide Holdings Inc.)
    style_section(ws, 26, "C. SUBJECT COMPANY — HILTON WORLDWIDE HOLDINGS INC. (LIVE MODEL METRICS)", max_col=14)
    write_peer_row(27, ("Hilton Worldwide Holdings Inc.", "HLT", 0, 0, 0, 0, 0, 0, 0, 0), is_subject=True)

    # Section D: Implied Trading Comps Valuation for HLT (Rows 29..36)
    style_section(ws, 29, "D. TRADING COMPS IMPLIED VALUATION FOR HILTON (FY2027E NTM METRICS)", max_col=14)
    for col, txt in [(1, "Comps Valuation Methodology"), (3, "HLT NTM Metric"), (4, "Low Multiple"), (5, "Base Multiple"),
                     (6, "High Multiple"), (7, "Low Price ($)"), (8, "Base Price ($)"), (9, "High Price ($)"), (10, "Benchmark Rationale")]:
        c = ws.cell(row=30, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col in (1, 10) else "right", vertical="center")
    ws.cell(row=30, column=2).fill = SUBHEADER_FILL; ws.cell(row=30, column=2).border = BORDER_SUBTOTAL
    ws.merge_cells("J30:N30")
    for cc in range(10, 15):
        ws.cell(row=30, column=cc).fill = SUBHEADER_FILL; ws.cell(row=30, column=cc).border = BORDER_SUBTOTAL

    # Row 31: NTM EV / Adjusted EBITDA (FY2027E Adj EBITDA = IS!H56)
    # Applied multiples: Low 19.0x (below hotel median), Base 22.5x (near Global Hotel Franchisor Median 22.8x & MAR/IHG/H tier), High 25.0x (near MAR 25.4x)
    set_label(ws, 31, "NTM EV / Adjusted EBITDA (FY2027E)", bold=True, indent=1)
    set_cell(ws, 31, 3, "='Income Statement'!H56", FMT_CURR1, "link", bold=True)
    set_cell(ws, 31, 4, 19.0, FMT_MULT, "input", comment="[ASSUMPTION] Low: 19.0x EV/EBITDA (downside re-rating between midscale & global peers).")
    set_cell(ws, 31, 5, 22.5, FMT_MULT, "input", comment="[ASSUMPTION] Base: 22.5x EV/EBITDA (in line with Primary Hotel Peers Median 22.8x).")
    set_cell(ws, 31, 6, 25.0, FMT_MULT, "input", comment="[ASSUMPTION] High: 25.0x EV/EBITDA (in line with Marriott 25.4x premium).")
    for src_col, dst_col in [(4, 7), (5, 8), (6, 9)]:
        sc = get_column_letter(src_col)
        set_cell(ws, 31, dst_col, f"=($C$31*{sc}31+DCF!$C$37+DCF!$C$38+DCF!$C$39)/DCF!$C$43", FMT_EPS, "formula", bold=(dst_col == 8))
    set_note(ws, 31, 10, "Primary Hotel Median 22.8x (MAR 25.4x, H 23.8x, IHG 22.8x)")

    # Row 32: NTM P / Adjusted EPS (FY2027E Adjusted Diluted EPS = IS!H58)
    # Applied multiples: Low 26.0x (IHG), Base 31.0x (MAR 31.2x forward P/E), High 35.0x (current HLT multiple)
    set_label(ws, 32, "NTM P / Adjusted Diluted EPS (FY2027E)", bold=True, indent=1)
    set_cell(ws, 32, 3, "='Income Statement'!H58", FMT_EPS, "link", bold=True)
    set_cell(ws, 32, 4, 26.0, FMT_MULT, "input", comment="[ASSUMPTION] Low: 26.0x NTM P/E (IHG 26.4x).")
    set_cell(ws, 32, 5, 31.0, FMT_MULT, "input", comment="[ASSUMPTION] Base: 31.0x NTM P/E (aligned with MAR 31.2x).")
    set_cell(ws, 32, 6, 35.0, FMT_MULT, "input", comment="[ASSUMPTION] High: 35.0x NTM P/E (current HLT multiple).")
    for src_col, dst_col in [(4, 7), (5, 8), (6, 9)]:
        sc = get_column_letter(src_col)
        set_cell(ws, 32, dst_col, f"=$C$32*{sc}32", FMT_EPS, "formula", bold=(dst_col == 8))
    set_note(ws, 32, 10, "Aligned with MAR (31.2x) & IHG (26.4x) forward P/E")

    return ws


# ==============================================================================
# TAB 9: VALUATION SUMMARY (Reconciliation, Target Price, Rating & Football Field)
# ==============================================================================
def build_valuation_summary_tab(wb):
    if "Valuation Summary" in wb.sheetnames:
        del wb["Valuation Summary"]
    ws = wb.create_sheet("Valuation Summary")
    configure_sheet(ws, {1: 42, 2: 14, 3: 14, 4: 14, 5: 12, 6: 16, 7: 38}, freeze="B5")
    style_banner(ws, 1, "HILTON WORLDWIDE HOLDINGS INC. (HLT) — VALUATION SUMMARY & TARGET PRICE", max_col=7)
    style_subtitle(ws, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%", max_col=7)

    # Section 1: Investment Rating & Target Price Box
    style_section(ws, 4, "1. EXECUTIVE VALUATION SNAPSHOT (AS OF NOVEMBER 28, 2026)", max_col=7)
    snap_rows = [
        (5,  "Current Share Price (Nov 27, 2026 Close)",  "=WACC!B18", FMT_EPS, "link", True),
        (6,  "12-Month Blended Target Price (Exact)",     "=F18",      FMT_EPS, "formula", True),
        (7,  "12-Month Target Price (Rounded to $1)",     "=ROUND(B6,0)", FMT_EPS, "formula", True),
        (8,  "Implied 12-Month Price Return (%)",         "=B7/B5-1",  FMT_PCT, "formula", True),
        (9,  "Dividend Yield (Forward $0.60 / Price)",    "='Income Statement'!G46/B5", FMT_PCT2, "link", False),
        (10, "Implied 12-Month Total Return (%)",         "=B8+B9",    FMT_PCT, "formula", True),
        (11, "Standardized Investment Rating",            '=IF(B10>=0.15,"BUY",IF(B10<=-0.10,"SELL","HOLD"))', "@", "formula", True),
    ]
    for r, lbl, expr, fmt, kind, bld in snap_rows:
        fill = TOTAL_FILL if r in (7, 11) else (SUBHEADER_FILL if r == 8 else None)
        set_label(ws, r, lbl, bold=bld, indent=1, fill=fill)
        set_cell(ws, r, 2, expr, fmt, kind, bold=bld, fill=fill)

    # Section 2: Multi-Methodology Valuation Reconciliation (50% DCF / 50% Trading Comps)
    style_section(ws, 13, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD DATA)", max_col=7)
    for col, txt in [(1, "Valuation Methodology"), (2, "Low ($)"), (3, "Base ($)"), (4, "High ($)"),
                     (5, "Weight"), (6, "Weighted Base ($)"), (7, "Key Assumptions / Notes")]:
        c = ws.cell(row=14, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col in (1, 7) else "right", vertical="center")

    # Row 15: DCF — Perpetuity Growth (Low = +50bps WACC/-50bps g -> DCF!D53; Base = DCF!C44; High = -50bps WACC/+50bps g -> DCF!F51)
    # Wait: verify DCF sensitivity coordinates!
    # Row 49: Col C=g-1.0%, D=g-0.5%, E=Base g, F=g+0.5%, G=g+1.0%
    # Rows 50..54: R50=W-1.0%, R51=W-0.5%, R52=Base W, R53=W+0.5%, R54=W+1.0%
    # So +/-50bps range is Low = D53 (W+0.5%, g-0.5%), Center = E52 (=C44), High = F51 (W-0.5%, g+0.5%)!
    # For Exit Multiple Grid (Rows 57..62): R58=W-1.0%, R59=W-0.5%, R60=Base W, R61=W+0.5%, R62=W+1.0%
    # Cols C=-3.0x, D=-1.5x, E=Base Mult, F=+1.5x, G=+3.0x -> Low = D61 (W+0.5%, M-1.5x), Center = E60 (=D44), High = F59 (W-0.5%, M+1.5x)!
    methods = [
        (15, "DCF — Perpetuity Growth (WACC 9.44%, g 3.0%)",     "=DCF!D53", "=DCF!C44", "=DCF!F51", 0.15, "5Y explicit UFCF; ±50bps WACC & g range; conservative 11.5x implied exit"),
        (16, "DCF — Exit Multiple (20.0x FY31E Adj. EBITDA)",    "=DCF!D61", "=DCF!D44", "=DCF!F59", 0.35, "End-of-year (1+WACC)^5.0; ±50bps WACC & ±1.5x exit mult range"),
        (17, "Trading Comps — NTM EV / Adj. EBITDA (19x-25x)",   "='Comparable Companies'!G31", "='Comparable Companies'!H31", "='Comparable Companies'!I31", 0.35, "Base 22.5x FY27E Adj EBITDA ($4,398M) vs. Hotel Peer Median 22.8x"),
        (18, "Trading Comps — NTM P / Adj. EPS (26x-35x)",       "='Comparable Companies'!G32", "='Comparable Companies'!H32", "='Comparable Companies'!I32", 0.15, "Base 31.0x FY27E Adj EPS ($10.68) vs. Marriott 31.2x forward P/E"),
    ]
    # Wait: total row will be Row 19! Update B6 formula to `=F19`!
    for r, lbl, low_f, base_f, high_f, wt, note in methods:
        set_label(ws, r, lbl, indent=1)
        set_cell(ws, r, 2, low_f, FMT_EPS, "link")
        set_cell(ws, r, 3, base_f, FMT_EPS, "link", bold=True)
        set_cell(ws, r, 4, high_f, FMT_EPS, "link")
        set_cell(ws, r, 5, wt, FMT_PCT, "input", comment="[ASSUMPTION] 50% Intrinsic DCF (15% Perp + 35% Exit Mult) / 50% Relative Comps (35% EV/EBITDA + 15% P/E).")
        set_cell(ws, r, 6, f"=C{r}*E{r}", FMT_EPS, "formula", bold=True)
        set_note(ws, r, 7, note)

    # Row 19: Blended Valuation Total
    set_label(ws, 19, "BLENDED 12-MONTH TARGET PRICE (50% DCF / 50% COMPS)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 19, 2, "=SUMPRODUCT(B15:B18,E15:E18)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 19, 3, "=SUMPRODUCT(C15:C18,E15:E18)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 19, 4, "=SUMPRODUCT(D15:D18,E15:E18)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 19, 5, "=SUM(E15:E18)", FMT_PCT, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 19, 6, "=SUM(F15:F18)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws, 19, 7, "Weights sum to 100.0%; Precedent M&A excluded (0% weight, M&A unlikely)")

    # Fix B6 reference to F19!
    ws["B6"].value = "=F19"

    # Cross-check Reference Rows (0% weight — Football Field reference bars)
    set_label(ws, 20, "Memo: 52-Week Trading Range (Nov 2025 - Nov 2026)", italic=True, indent=1)
    set_cell(ws, 20, 2, 267.19, FMT_EPS, "input", italic=True, comment="Source: Yahoo Finance 52-week low ($267.19) and high ($381.34) as of Nov 27, 2026.")
    set_cell(ws, 20, 3, "=WACC!B18", FMT_EPS, "link", italic=True)
    set_cell(ws, 20, 4, 381.34, FMT_EPS, "input", italic=True)
    set_cell(ws, 20, 5, 0.0, FMT_PCT, "input", italic=True)
    set_cell(ws, 20, 6, 0.0, FMT_EPS, "formula", italic=True)
    set_note(ws, 20, 7, "0% weight — market reference only (currently near 52W high)")

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (12-Month Scenarios)
    style_section(ws, 22, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (12-MONTH HORIZON) [ASSUMPTION]", max_col=7)
    for col, txt in [(1, "Scenario"), (2, "Probability"), (3, "Implied Target ($)"), (4, "vs. Current (%)"),
                     (5, "Weighted Contrib."), (6, "Key Driver Summary"), (7, "")]:
        c = ws.cell(row=23, column=col, value=txt)
        c.font = FONT_HEADER; c.fill = SUBHEADER_FILL; c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if col in (1, 6) else "right", vertical="center")
    ws.merge_cells("F23:G23")
    ws.cell(row=23, column=7).fill = SUBHEADER_FILL; ws.cell(row=23, column=7).border = BORDER_SUBTOTAL

    # Bear / Base / Bull 12M targets anchored to Bear/Base/Bull valuation outputs:
    # Bear (~$255: ~17x Bear EBITDA / slower NUG & RevPAR -1.5% in FY27E)
    # Base (=B7 ~$341)
    # Bull (~$445: ~23.5x Bull EBITDA / 7% NUG & +4.2% RevPAR)
    scen_rows = [
        (24, "Bear Case (Downside — Macro RevPAR Contraction)", 0.25, 255.00, "FY27E RevPAR -1.5%, NUG 4.5%-5.0%, multiple compresses to ~17x-18x"),
        (25, "Base Case (Central — Guidance & Normalized Growth)", 0.55, "=B7",  "FY27E RevPAR +2.8%, NUG 5.2%-6.2%, 20.0x exit / 22.5x NTM EBITDA"),
        (26, "Bull Case (Upside — Conversion & Corporate Boom)", 0.20, 445.00, "FY27E RevPAR +4.2%, NUG 6.5%-7.0%, sustained ~24x-25x compounder mult"),
    ]
    for r, lbl, prob, tgt, desc in scen_rows:
        set_label(ws, r, lbl, indent=1)
        set_cell(ws, r, 2, prob, FMT_PCT, "input")
        if isinstance(tgt, str):
            set_cell(ws, r, 3, tgt, FMT_EPS, "formula", bold=True)
        else:
            set_cell(ws, r, 3, tgt, FMT_EPS, "input", bold=True)
        set_cell(ws, r, 4, f"=C{r}/$B$5-1", FMT_PCT, "formula")
        set_cell(ws, r, 5, f"=B{r}*C{r}", FMT_EPS, "formula", bold=True)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        set_note(ws, r, 6, desc)

    set_label(ws, 27, "Probability-Weighted Expected Value (12M)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 27, 2, "=SUM(B24:B26)", FMT_PCT, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 27, 3, "=SUM(E24:E26)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 27, 4, "=C27/$B$5-1", FMT_PCT, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws, 27, 5, "=SUM(E24:E26)", FMT_EPS, "formula", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws.merge_cells("F27:G27")
    set_note(ws, 27, 6, "Aligns closely with Blended 12M Target Price (Skewed modestly downside at $369.94)")

    return ws


def main():
    model_path = Path("research/companies/HLT/models/HLT_Financial_Model_2026-11-28.xlsx")
    wb = openpyxl.load_workbook(model_path)

    build_wacc_tab(wb)
    build_dcf_tab(wb)
    build_comps_tab(wb)
    build_valuation_summary_tab(wb)

    # Ensure canonical 9-tab ordering
    order = [
        "Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet", "Scenarios",
        "WACC", "DCF", "Comparable Companies", "Valuation Summary"
    ]
    wb._sheets = [wb[name] for name in order]

    wb.save(model_path)
    print(f"Added 4 valuation tabs -> {model_path} ({len(wb.sheetnames)} tabs total: {wb.sheetnames})")


if __name__ == "__main__":
    main()

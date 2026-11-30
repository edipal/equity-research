#!/usr/bin/env python3
"""
Build Walmart Inc. (NASDAQ: WMT) Integrated 9-Tab Initiating Coverage Model.
Tabs:
  Task 2 (Core 3-Statement + Scenarios):
    1. Scenarios
    2. Revenue Model
    3. Income Statement
    4. Cash Flow Statement
    5. Balance Sheet
  Task 3 (Valuation):
    6. WACC
    7. DCF (linked live to Task 2 statements + Scenarios!Case, inline 5x5 SUMPRODUCT sensitivities)
    8. Comparable Companies
    9. Valuation Summary

All projections, margins, growth rates, subtotals, cash flows, balance sheet roll-forwards,
WACC, UFCFs, terminal values, equity bridge, comps multiples, and sensitivity cells are live Excel formulas.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/WMT/models/WMT_Financial_Model_2026-11-28.xlsx")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_SUBHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="1F4E79")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB = PatternFill("solid", fgColor="EDF2F8")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

B_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD_M = "#,##0;(#,##0);\"-\""
FMT_USD_1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"


def add_comment(cell, text: str):
    c = Comment(text, "Equity Research Harness")
    c.width = 320
    c.height = 80
    cell.comment = c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=2, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=2, value=subtitle)
        s.font = F_ITALIC
        s.fill = FILL_SUB
        s.alignment = AL_L
        ws.row_dimensions[row + 1].height = 18
        for col in range(2, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = FILL_SUB


def style_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 2):
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row=row, column=col, value=text)
        cell.font = F_COLHDR
        cell.fill = FILL_COLHDR
        cell.border = B_HDR
        cell.alignment = AL_L if idx == 0 else AL_C


def set_cell(ws, row: int, col: int, val, font=F_FORM, fmt=None, fill=None, border=None, align=None, comment=None):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align if align else (AL_L if col == 2 else AL_R)
    if comment:
        add_comment(cell, comment)
    return cell


def set_named_range(wb, name: str, sheet_title: str, coord: str):
    safe_sheet = f"'{sheet_title}'" if (" " in sheet_title or "'" in sheet_title) else sheet_title
    # absolute coordinate
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!${col_part}${row_part}")
    wb.defined_names.add(dn)


def finalize_sheet(ws, col_widths: dict[int, float], freeze: str = "C7"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for c_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = width


# ---------------------------------------------------------------------------
# Build Workbook
# ---------------------------------------------------------------------------
def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean order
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

    # =========================================================================
    # 1. SCENARIOS TAB (Single Workbook Case Selector + Bear/Base/Bull Drivers)
    # =========================================================================
    # Columns: B=Driver, C=FY27E, D=FY28E, E=FY29E, F=FY30E, G=FY31E, H=Notes
    style_banner(
        ws_scen, 1, 8,
        "WALMART INC. (NASDAQ: WMT) — SCENARIO CONTROL & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions | FY Ends January 31 | Model Date: 2026-11-28"
    )

    # Single workbook-wide Case selector at Scenarios!C4
    set_cell(ws_scen, 4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_CELL)
    set_cell(
        ws_scen, 4, 3, 2, F_INPUT_BOLD, fmt="0", fill=FILL_TOTAL, border=B_CELL, align=AL_C,
        comment="Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull). Drives all 3-statement projections and DCF valuation."
    )
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_FORM_BOLD, fill=FILL_TOTAL, border=B_CELL, align=AL_C)
    set_cell(ws_scen, 4, 5, "Toggling C4 updates Revenue, IS, CF, BS & DCF live", F_ITALIC, align=AL_L)

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    set_named_range(wb, "Case", "Scenarios", "C4")

    # Scenario blocks: uniform 14-row stride per case!
    # Bear: header R7, rows R8..R19 (12 driver rows)
    # Base: header R22, rows R23..R34
    # Bull: header R37, rows R38..R49
    # Active Case Consolidated: header R52, rows R53..R64 (using INDEX with stride 15!)
    # Check stride: Bear R8, Base R23 (+15), Bull R38 (+30)!
    SCEN_HEADERS = ["Operating & Valuation Driver [ASSUMPTION]", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Calibration"]
    SCEN_BLOCKS = [
        ("BEAR CASE ASSUMPTIONS (Case = 1)", 7, [
            ("Walmart U.S. Net Sales Growth (%)",        [0.035, 0.025, 0.025, 0.023, 0.022], FMT_PCT, "Slower comps on consumer fatigue & Aldi/AMZN pressure"),
            ("Walmart International Net Sales Growth (%)",[0.090, 0.035, 0.035, 0.032, 0.030], FMT_PCT, "FX headwinds & softer China/Mexico growth"),
            ("Sam's Club U.S. Net Sales Growth (%)",     [0.060, 0.030, 0.028, 0.025, 0.025], FMT_PCT, "Lower fuel & slower club traffic"),
            ("Membership & Other Income Growth (%)",     [0.150, 0.070, 0.060, 0.050, 0.045], FMT_PCT, "Bundle cannibalization persists; slower W+ adds"),
            ("Gross Margin (% of Net Sales)",            [0.2440, 0.2435, 0.2430, 0.2430, 0.2430], FMT_PCT2, "Aggressive Rollbacks & tariff absorption limit GP gains"),
            ("OSG&A Expense (% of Total Revenues)",      [0.2090, 0.2095, 0.2095, 0.2095, 0.2095], FMT_PCT2, "Higher depreciation, wages & claims offset automation"),
            ("Depreciation & Amortization (% of Net Sales)",[0.0218, 0.0230, 0.0242, 0.0250, 0.0255], FMT_PCT2, "Elevated D&A from ongoing automation CapEx"),
            ("Capital Expenditures (% of Net Sales)",    [0.0410, 0.0390, 0.0380, 0.0370, 0.0360], FMT_PCT2, "Automation & remodel spend stays elevated"),
            ("Stock-Based Compensation (% of Total Rev)",[0.0052, 0.0052, 0.0052, 0.0052, 0.0052], FMT_PCT2, "Steady equity comp (~0.52% of revenue)"),
            ("Effective Tax Rate (%)",                   [0.235, 0.245, 0.245, 0.245, 0.245], FMT_PCT, "Top end of guidance; fewer discrete tax benefits"),
            ("Annual Share Repurchases ($M)",            [9500, 6000, 6000, 6000, 6000], FMT_USD_M, "More conservative buybacks under lower FCF"),
            ("Terminal Growth Rate (g) / Exit Multiple (Y5)", [0.0225, None, None, None, 15.0], "MIXED", "Bear g=2.25% (C19); Bear Exit EV/EBITDA=15.0x (G19)"),
        ]),
        ("BASE CASE ASSUMPTIONS (Case = 2)", 22, [
            ("Walmart U.S. Net Sales Growth (%)",        [0.040, 0.042, 0.040, 0.038, 0.036], FMT_PCT, "Q3 FY27 +3.8% YTD; steady ~3.5-4% comp + eComm"),
            ("Walmart International Net Sales Growth (%)",[0.105, 0.065, 0.062, 0.060, 0.055], FMT_PCT, "9M FY27 +12.4% & Q4 BBD; China/India/Walmex"),
            ("Sam's Club U.S. Net Sales Growth (%)",     [0.072, 0.048, 0.045, 0.042, 0.040], FMT_PCT, "9M FY27 +8.3%; strong traffic & Scan & Go"),
            ("Membership & Other Income Growth (%)",     [0.180, 0.130, 0.110, 0.095, 0.085], FMT_PCT, "9M +19.5%; W+/Sam's $120 bundle scales households"),
            ("Gross Margin (% of Net Sales)",            [0.2455, 0.2470, 0.2485, 0.2500, 0.2512], FMT_PCT2, "Walmart Connect (+37% U.S.), VIZIO/Vibe & 3P mix"),
            ("OSG&A Expense (% of Total Revenues)",      [0.2088, 0.2082, 0.2078, 0.2075, 0.2072], FMT_PCT2, "Symbotic automation & AI offset higher D&A"),
            ("Depreciation & Amortization (% of Net Sales)",[0.0215, 0.0225, 0.0235, 0.0242, 0.0245], FMT_PCT2, "Reflects FY25-FY27 automation CapEx wave"),
            ("Capital Expenditures (% of Net Sales)",    [0.0400, 0.0365, 0.0335, 0.0310, 0.0290], FMT_PCT2, "FY27 4.0% guide tapering toward 2.9% steady state"),
            ("Stock-Based Compensation (% of Total Rev)",[0.0050, 0.0050, 0.0050, 0.0050, 0.0050], FMT_PCT2, "FY26 0.50% of rev (incl. PhonePe); real expense"),
            ("Effective Tax Rate (%)",                   [0.230, 0.240, 0.240, 0.240, 0.240], FMT_PCT, "FY27 9M 21.9% / FY guide 23.5-24.5%; 24.0% steady"),
            ("Annual Share Repurchases ($M)",            [10000, 9000, 9500, 10000, 10500], FMT_USD_M, "$7.8B YTD Q3 FY27 under $30B Feb 2026 authorization"),
            ("Terminal Growth Rate (g) / Exit Multiple (Y5)", [0.0300, None, None, None, 18.5], "MIXED", "Base g=3.00% (C34); Base Exit EV/EBITDA=18.5x (G34)"),
        ]),
        ("BULL CASE ASSUMPTIONS (Case = 3)", 37, [
            ("Walmart U.S. Net Sales Growth (%)",        [0.045, 0.052, 0.050, 0.048, 0.045], FMT_PCT, "Continued affluent share gains & 25%+ eComm"),
            ("Walmart International Net Sales Growth (%)",[0.115, 0.085, 0.082, 0.078, 0.072], FMT_PCT, "Sam's China & Flipkart/PhonePe outperformance"),
            ("Sam's Club U.S. Net Sales Growth (%)",     [0.080, 0.060, 0.055, 0.052, 0.050], FMT_PCT, "Rapid club & digital delivery expansion"),
            ("Membership & Other Income Growth (%)",     [0.200, 0.170, 0.150, 0.130, 0.115], FMT_PCT, "Breakout $120 bundle adoption toward 50M+ HH"),
            ("Gross Margin (% of Net Sales)",            [0.2465, 0.2495, 0.2525, 0.2550, 0.2575], FMT_PCT2, "Ads scale toward $18B+ & 3P marketplace surges"),
            ("OSG&A Expense (% of Total Revenues)",      [0.2080, 0.2070, 0.2060, 0.2052, 0.2045], FMT_PCT2, "Strong AI + Symbotic fixed-cost leverage"),
            ("Depreciation & Amortization (% of Net Sales)",[0.0212, 0.0220, 0.0228, 0.0233, 0.0235], FMT_PCT2, "Faster top-line leverage over automation asset base"),
            ("Capital Expenditures (% of Net Sales)",    [0.0395, 0.0350, 0.0310, 0.0285, 0.0270], FMT_PCT2, "Faster CapEx normalization drives FCF inflection"),
            ("Stock-Based Compensation (% of Total Rev)",[0.0048, 0.0048, 0.0048, 0.0048, 0.0048], FMT_PCT2, "Disciplined equity dilution"),
            ("Effective Tax Rate (%)",                   [0.225, 0.235, 0.235, 0.235, 0.235], FMT_PCT, "Low end of management tax rate guidance"),
            ("Annual Share Repurchases ($M)",            [10500, 11000, 12500, 14000, 15500], FMT_USD_M, "Accelerated buybacks from higher FCF generation"),
            ("Terminal Growth Rate (g) / Exit Multiple (Y5)", [0.0325, None, None, None, 21.5], "MIXED", "Bull g=3.25% (C49); Bull Exit EV/EBITDA=21.5x (G49)"),
        ]),
    ]

    for sec_title, start_row, rows in SCEN_BLOCKS:
        style_section(ws_scen, start_row - 1, 8, sec_title)
        style_col_headers(ws_scen, start_row, SCEN_HEADERS, start_col=2)
        for idx, (label, vals, fmt, note) in enumerate(rows):
            r = start_row + 1 + idx
            set_cell(ws_scen, r, 2, label, F_FORM)
            for j, v in enumerate(vals):
                col = 3 + j
                if v is None:
                    set_cell(ws_scen, r, col, "", F_FORM)
                else:
                    use_fmt = (FMT_PCT2 if j == 0 else FMT_MULT) if fmt == "MIXED" else fmt
                    set_cell(
                        ws_scen, r, col, v, F_INPUT, fmt=use_fmt, fill=FILL_INPUT, border=B_CELL,
                        comment=f"[ASSUMPTION] {sec_title}: {note}"
                    )
            set_cell(ws_scen, r, 8, note, F_NOTE, align=AL_L)

    # Bind Bear/Base/Bull terminal growth named ranges for validate_dcf.py
    set_named_range(wb, "TerminalGrowth_Bear", "Scenarios", "C19")
    set_named_range(wb, "TerminalGrowth_Base", "Scenarios", "C34")
    set_named_range(wb, "TerminalGrowth_Bull", "Scenarios", "C49")

    # Active Case Consolidated Block (rows 52..64)
    style_section(ws_scen, 51, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (Live Formulas Driven by Case Selector C4)")
    style_col_headers(ws_scen, 52, ["Active Driver (Auto-Selected)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Active Case Link"], start_col=2)
    ACTIVE_ROWS = {}
    for idx, (label, vals, fmt, note) in enumerate(SCEN_BLOCKS[1][2]):
        r = 53 + idx
        ACTIVE_ROWS[idx] = r
        bear_r = 8 + idx
        base_r = 23 + idx
        bull_r = 38 + idx
        set_cell(ws_scen, r, 2, label, F_FORM_BOLD if idx in (4, 5, 11) else F_FORM)
        for j, v in enumerate(vals):
            col = 3 + j
            col_l = get_column_letter(col)
            if v is None:
                set_cell(ws_scen, r, col, "", F_FORM)
            else:
                use_fmt = (FMT_PCT2 if j == 0 else FMT_MULT) if fmt == "MIXED" else fmt
                formula = f"=CHOOSE(INT($C$4),{col_l}{bear_r},{col_l}{base_r},{col_l}{bull_r})"
                set_cell(ws_scen, r, col, formula, F_FORM_BOLD if idx == 11 else F_FORM, fmt=use_fmt, fill=FILL_SUB if idx == 11 else None, border=B_CELL)
        set_cell(ws_scen, r, 8, '=CHOOSE(INT($C$4),"Bear Case Active","Base Case Active","Bull Case Active")', F_NOTE, align=AL_L)

    # Scenario Output Summary (live links to IS, CF, DCF for active case — populated after those sheets exist!)
    # Reserve Rows 67..78 for Active Case Output Dashboard + Bear/Base/Bull Static Summary Cross-Check
    style_section(ws_scen, 67, 8, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (Live Cross-Sheet Links)")
    style_col_headers(ws_scen, 68, ["Output Metric ($M except per-share)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=2)

    # =========================================================================
    # 2. REVENUE MODEL TAB
    # =========================================================================
    # Columns: B=Line Item, C=FY2024A, D=FY2025A, E=FY2026A, F=LTM Q3 FY27, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
    style_banner(
        ws_rev, 1, 11,
        "WALMART INC. (NASDAQ: WMT) — REVENUE MODEL (SEGMENTS, GEOGRAPHY & DISAGGREGATED MIX)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2026 Form 10-K (filed 2026-03-13), Q3 FY2027 Form 8-K (filed 2026-11-19)"
    )
    REV_COLS = ["Line Item ($M)", "FY2024A", "FY2025A", "FY2026A", "LTM Q3 FY27", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_section(ws_rev, 4, 11, "SECTION A: CONSOLIDATED REVENUE BUILD BY OPERATING SEGMENT")
    style_col_headers(ws_rev, 5, REV_COLS, start_col=2)

    # Historical Segment Net Sales & Membership/Other (FY24A, FY25A, FY26A from FY26 10-K Note 11; LTM Q3 FY27 = FY26 + 9M27 - 9M26 from Q3 FY27 8-K)
    # Exact verified numbers ($M):
    # Walmart U.S. Net Sales: 441,817 | 462,415 | 482,975 | LTM: 482975+367327-353752 = 496,550
    # Walmart Intl Net Sales: 114,641 | 121,885 | 130,423 | LTM: 130423+106184-94496 = 142,111
    # Sam's Club U.S. Net Sales: 86,179 | 90,238 | 93,015 | LTM: 93015+75030-69252 = 98,793
    # Membership & Other Income: 5,488 | 6,447 | 6,750 | LTM: 6750+5982-5007 = 7,725
    # Total Revenues: 648,125 | 680,985 | 713,163 | LTM: 745,179

    # Row map for Revenue Model:
    # R6: Walmart U.S. Net Sales
    # R7:   YoY Growth %
    # R8: Walmart International Net Sales
    # R9:   YoY Growth %
    # R10: Sam's Club U.S. Net Sales
    # R11:   YoY Growth %
    # R12: Total Net Sales
    # R13:   Net Sales YoY Growth %
    # R14: Membership and Other Income
    # R15:   YoY Growth %
    # R16: TOTAL CONSOLIDATED REVENUES
    # R17:   Total Revenues YoY Growth %
    seg_data = [
        (6,  "Walmart U.S. Net Sales",          [441817, 462415, 482975, 496550], 53, "FY26 10-K Note 11; LTM = FY26 + 9M27 ($367,327M) - 9M26 ($353,752M)"),
        (8,  "Walmart International Net Sales", [114641, 121885, 130423, 142111], 54, "FY26 10-K Note 11; LTM = FY26 + 9M27 ($106,184M) - 9M26 ($94,496M)"),
        (10, "Sam's Club U.S. Net Sales",       [86179,  90238,  93015,  98793],  55, "FY26 10-K Note 11; LTM = FY26 + 9M27 ($75,030M) - 9M26 ($69,252M)"),
    ]
    for r, label, hist, scen_r, src in seg_data:
        set_cell(ws_rev, r, 2, label, F_FORM)
        set_cell(ws_rev, r + 1, 2, "   % YoY Growth", F_ITALIC)
        for i, val in enumerate(hist):
            c = 3 + i
            set_cell(ws_rev, r, c, val, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {src}")
            if i in (1, 2):
                prev_l = get_column_letter(c - 1)
                cur_l = get_column_letter(c)
                set_cell(ws_rev, r + 1, c, f"=({cur_l}{r}/{prev_l}{r})-1", F_ITALIC, fmt=FMT_PCT)
            elif i == 3:
                set_cell(ws_rev, r + 1, c, f"=(F{r}/E{r})-1", F_ITALIC, fmt=FMT_PCT)
            else:
                set_cell(ws_rev, r + 1, c, "", F_ITALIC)
        # Forecast FY27E..FY31E (cols G..K -> 7..11, referencing FY26A E for FY27E, then prior col)
        for j in range(5):
            col = 7 + j
            scen_col_l = get_column_letter(3 + j)  # C..G on Scenarios
            base_col_l = "E" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"={base_col_l}{r}*(1+Scenarios!{scen_col_l}{scen_r})", F_LINK, fmt=FMT_USD_M)
            set_cell(ws_rev, r + 1, col, f"=Scenarios!{scen_col_l}{scen_r}", F_LINK, fmt=FMT_PCT)

    # Row 12: Total Net Sales
    set_cell(ws_rev, 12, 2, "Total Net Sales", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_rev, 13, 2, "   % YoY Growth (Net Sales)", F_ITALIC)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"={cl}6+{cl}8+{cl}10", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        if col in (4, 5):
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 13, col, f"=({cl}12/{pl}12)-1", F_ITALIC, fmt=FMT_PCT)
        elif col == 6:
            set_cell(ws_rev, 13, col, "=(F12/E12)-1", F_ITALIC, fmt=FMT_PCT)
        elif col == 7:
            set_cell(ws_rev, 13, col, "=(G12/E12)-1", F_ITALIC, fmt=FMT_PCT)
        elif col > 7:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 13, col, f"=({cl}12/{pl}12)-1", F_ITALIC, fmt=FMT_PCT)

    # Row 14: Membership and Other Income
    set_cell(ws_rev, 14, 2, "Membership and Other Income", F_FORM)
    set_cell(ws_rev, 15, 2, "   % YoY Growth", F_ITALIC)
    for i, val in enumerate([5488, 6447, 6750, 7725]):
        c = 3 + i
        set_cell(ws_rev, 14, c, val, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                 comment="Source: FY26 10-K IS; LTM = FY26 ($6,750M) + 9M27 ($5,982M) - 9M26 ($5,007M)")
        if i in (1, 2):
            pl = get_column_letter(c - 1)
            cl = get_column_letter(c)
            set_cell(ws_rev, 15, c, f"=({cl}14/{pl}14)-1", F_ITALIC, fmt=FMT_PCT)
        elif i == 3:
            set_cell(ws_rev, 15, c, "=(F14/E14)-1", F_ITALIC, fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        sc_l = get_column_letter(3 + j)
        base_l = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, 14, col, f"={base_l}14*(1+Scenarios!{sc_l}56)", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_rev, 15, col, f"=Scenarios!{sc_l}56", F_LINK, fmt=FMT_PCT)

    # Row 16: TOTAL CONSOLIDATED REVENUES
    set_cell(ws_rev, 16, 2, "TOTAL CONSOLIDATED REVENUES", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 17, 2, "   % YoY Growth (Total Revenues)", F_FORM_BOLD)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 16, col, f"={cl}12+{cl}14", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        if col in (4, 5):
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 17, col, f"=({cl}16/{pl}16)-1", F_FORM_BOLD, fmt=FMT_PCT)
        elif col == 6:
            set_cell(ws_rev, 17, col, "=(F16/E16)-1", F_FORM_BOLD, fmt=FMT_PCT)
        elif col == 7:
            set_cell(ws_rev, 17, col, "=(G16/E16)-1", F_FORM_BOLD, fmt=FMT_PCT)
        elif col > 7:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 17, col, f"=({cl}16/{pl}16)-1", F_FORM_BOLD, fmt=FMT_PCT)

    # Section B: Segment Mix % of Net Sales
    style_section(ws_rev, 19, 11, "SECTION B: SEGMENT MIX (% OF TOTAL NET SALES) & GEOGRAPHIC RECONCILIATION")
    style_col_headers(ws_rev, 20, REV_COLS, start_col=2)
    for idx, (lbl, src_r) in enumerate([
        ("Walmart U.S. (% of Net Sales)", 6),
        ("Walmart International (% of Net Sales)", 8),
        ("Sam's Club U.S. (% of Net Sales)", 10),
    ]):
        r = 21 + idx
        set_cell(ws_rev, r, 2, lbl, F_FORM)
        for col in range(3, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}$12", F_FORM, fmt=FMT_PCT)

    # Geographic Revenue Split (United States vs International) — exact reconciliation = 0!
    set_cell(ws_rev, 25, 2, "United States Net Sales (Walmart U.S. + Sam's Club)", F_FORM)
    set_cell(ws_rev, 26, 2, "International Net Sales (18 Countries)", F_FORM)
    set_cell(ws_rev, 27, 2, "Total Net Sales by Geography", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_rev, 28, 2, "Geographic vs. Segment Reconciliation Check (Must = 0)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_CELL)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}6+{cl}10", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_rev, 26, col, f"={cl}8", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_rev, 27, col, f"={cl}25+{cl}26", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_rev, 28, col, f"={cl}27-{cl}12", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_CELL)

    # Section C: Disaggregated Historical Revenue (10-K Note 11 Audited — No Fabricated LTM/Future Sub-Splits)
    style_section(ws_rev, 30, 11, "SECTION C: AUDITED 10-K DISAGGREGATED MERCHANDISE, INTERNATIONAL MARKETS & E-COMMERCE (FY24A–FY26A)")
    style_col_headers(ws_rev, 31, ["Disaggregated Category / Market ($M)", "FY2024A", "FY2025A", "FY2026A", "FY26 Mix %", "2Y CAGR", "Disclosure Note", "", "", ""], start_col=2)
    disagg_rows = [
        ("Walmart U.S. — Grocery", 264210, 276003, 285482, "E6", "FY26 10-K Note 11 (59.1% of WMT U.S. net sales)"),
        ("Walmart U.S. — General Merchandise", 113985, 113921, 115060, "E6", "FY26 10-K Note 11 (apparel, home, hardlines, electronics)"),
        ("Walmart U.S. — Health & Wellness", 54898, 62092, 69547, "E6", "FY26 10-K Note 11 (pharmacy, GLP-1 volume, optical)"),
        ("Walmart U.S. — Other", 8724, 10399, 12886, "E6", "FY26 10-K Note 11 (fuel, financial, ecosystem net sales)"),
        ("Walmart International — Mexico & Central America", 49726, 51970, 52492, "E8", "FY26 10-K Note 11 (Walmex ~40.2% of Intl)"),
        ("Walmart International — China", 17011, 19975, 24623, "E8", "FY26 10-K Note 11 (Sam's Club China rapid growth)"),
        ("Walmart International — Canada", 22639, 23035, 23724, "E8", "FY26 10-K Note 11"),
        ("Walmart International — Other (Flipkart/India, Chile, Africa)", 25265, 26905, 29584, "E8", "FY26 10-K Note 11"),
        ("Sam's Club U.S. — Grocery", 57565, 61253, 64706, "E10", "FY26 10-K Note 11 (69.6% of Sam's Club net sales)"),
        ("Sam's Club U.S. — Fuel & Other", 13707, 12960, 11570, "E10", "FY26 10-K Note 11"),
        ("Sam's Club U.S. — General Merchandise", 10947, 11215, 11549, "E10", "FY26 10-K Note 11"),
        ("Sam's Club U.S. — Health & Wellness", 3960, 4810, 5190, "E10", "FY26 10-K Note 11"),
        ("Memo: Global eCommerce Net Sales ($M)", 100100, 120900, 150400, "E12", "FY26 10-K Note 11: U.S. $99.6B + Intl $35.8B + Sam's $15.0B"),
        ("Memo: Global Advertising Business ($M)", 3400, 4380, 6400, "E12", "Q4 FY26 Earnings Release: ~$6.4B (+46% YoY); FY24 est. from +29%/+46% disclosures"),
    ]
    for idx, (lbl, v24, v25, v26, denom_ref, note) in enumerate(disagg_rows):
        r = 32 + idx
        is_memo = lbl.startswith("Memo:")
        set_cell(ws_rev, r, 2, lbl, F_FORM_BOLD if is_memo else F_FORM, fill=FILL_SUB if is_memo else None)
        for ci, val in enumerate([v24, v25, v26], start=3):
            set_cell(ws_rev, r, ci, val, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {note}")
        set_cell(ws_rev, r, 6, f"=E{r}/{denom_ref}", F_FORM, fmt=FMT_PCT)
        set_cell(ws_rev, r, 7, f"=(E{r}/C{r})^(1/2)-1", F_FORM, fmt=FMT_PCT)
        set_cell(ws_rev, r, 8, note, F_NOTE, align=AL_L)

    # =========================================================================
    # 3. INCOME STATEMENT TAB
    # =========================================================================
    # Columns: B=Line Item, C=FY2024A, D=FY2025A, E=FY2026A, F=LTM Q3 FY27, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
    style_banner(
        ws_is, 1, 11,
        "WALMART INC. (NASDAQ: WMT) — CONSOLIDATED STATEMENTS OF INCOME (U.S. GAAP + NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | FY Ends Jan 31 | Sources: FY2026 10-K & Q3 FY2027 8-K"
    )
    style_section(ws_is, 4, 11, "CONSOLIDATED INCOME STATEMENT (U.S. GAAP)")
    style_col_headers(ws_is, 5, REV_COLS, start_col=2)

    # Row map for Income Statement:
    # R6:  Net Sales (link Revenue Model!R12)
    # R7:  Membership and Other Income (link Revenue Model!R14)
    # R8:  TOTAL REVENUES (=R6+R7)
    # R9:    % YoY Growth
    # R10: Cost of Sales (hist input; proj = Net Sales * (1 - Active GM%))
    # R11: Gross Profit (Net Sales - Cost of Sales, per WMT 10-K convention)
    # R12:   Gross Profit Rate (% of Net Sales)
    # R13: Operating, Selling, General & Administrative Expenses (OSG&A)
    # R14:   OSG&A (% of Total Revenues)
    # R15: OPERATING INCOME (GAAP EBIT) (=R8-R10-R13)
    # R16:   GAAP Operating Margin (% of Total Revenues)
    # R17:   YoY Operating Income Growth %
    # R18: Interest Expense — Debt
    # R19: Interest Expense — Finance Leases
    # R20: Interest Income (negative expense)
    # R21: Interest, Net (=R18+R19+R20)
    # R22: Other (Gains) and Losses (negative = gain; positive = loss per WMT 10-K)
    # R23: INCOME BEFORE INCOME TAXES (EBT) (=R15-R21-R22)
    # R24: Provision for Income Taxes
    # R25:   Effective Tax Rate (%)
    # R26: CONSOLIDATED NET INCOME (=R23-R24)
    # R27: Net Income Attributable to Noncontrolling Interest (negative = deduction)
    # R28: NET INCOME ATTRIBUTABLE TO WALMART (=R26+R27)
    # R29:   Net Margin (% of Total Revenues)
    # R30: Weighted-Average Basic Shares (M)
    # R31: Weighted-Average Diluted Shares (M)
    # R32: GAAP Basic EPS ($)
    # R33: GAAP Diluted EPS ($)
    # R34: Dividends Declared per Share ($)
    # Section B (R36+): Memo — D&A, GAAP EBITDA, SBC & Non-GAAP Adjusted Reconciliation
    # R38: Depreciation & Amortization (embedded in COGS/OSG&A)
    # R39: GAAP EBITDA (=R15+R38)
    # R40:   GAAP EBITDA Margin (% of Total Revenues)
    # R41: Stock-Based Compensation (embedded in OSG&A; real economic expense)
    # R42: Memo: Non-GAAP Adjusted Operating Income
    # R43: Memo: Non-GAAP Adjusted Diluted EPS ($)

    is_labels = [
        (6, "Net Sales", F_LINK, None, None),
        (7, "Membership and Other Income", F_LINK, None, None),
        (8, "Total Revenues", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (9, "   % YoY Growth", F_ITALIC, None, None),
        (10, "Cost of Sales", F_FORM, None, None),
        (11, "Gross Profit (Net Sales less Cost of Sales)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (12, "   Gross Margin (% of Net Sales)", F_ITALIC, None, None),
        (13, "Operating, Selling, General & Administrative Expenses (OSG&A)", F_FORM, None, None),
        (14, "   OSG&A (% of Total Revenues)", F_ITALIC, None, None),
        (15, "Operating Income (GAAP EBIT)", F_FORM_BOLD, FILL_TOTAL, B_SUBTOTAL),
        (16, "   GAAP Operating Margin (% of Total Revenues)", F_FORM_BOLD, None, None),
        (17, "   % YoY EBIT Growth", F_ITALIC, None, None),
        (18, "Interest: Debt", F_FORM, None, None),
        (19, "Interest: Finance Leases", F_FORM, None, None),
        (20, "Interest Income", F_FORM, None, None),
        (21, "Interest, Net", F_FORM_BOLD, None, B_SUBTOTAL),
        (22, "Other (Gains) and Losses", F_FORM, None, None),
        (23, "Income Before Income Taxes (EBT)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (24, "Provision for Income Taxes", F_FORM, None, None),
        (25, "   Effective Tax Rate (%)", F_ITALIC, None, None),
        (26, "Consolidated Net Income", F_FORM_BOLD, None, B_SUBTOTAL),
        (27, "Less: Net Income Attributable to Noncontrolling Interest", F_FORM, None, None),
        (28, "Net Income Attributable to Walmart", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
        (29, "   Net Margin (% of Total Revenues)", F_ITALIC, None, None),
        (30, "Weighted-Average Basic Shares (M)", F_FORM, None, None),
        (31, "Weighted-Average Diluted Shares (M)", F_FORM, None, None),
        (32, "GAAP Basic EPS ($)", F_FORM, None, None),
        (33, "GAAP Diluted EPS ($)", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
        (34, "Dividends Declared per Common Share ($)", F_FORM, None, None),
    ]
    for r, lbl, fnt, fl, bd in is_labels:
        set_cell(ws_is, r, 2, lbl, fnt, fill=fl, border=bd)

    # Historical IS actuals (FY24A, FY25A, FY26A from FY26 10-K; LTM Q3 FY27 = FY26 + 9M27 - 9M26 from Q3 FY27 8-K)
    hist_is = {
        10: [490142, 511753, 535395, 556480],   # Cost of sales
        13: [130971, 139884, 147943, 155345],   # OSG&A
        18: [2259,   2249,   2318,   1944],     # Debt interest (LTM: 2318+1359-1733=1944)
        19: [424,    479,    481,    501],      # Finance lease interest (LTM: 481+377-357=501)
        20: [-546,   -483,   -368,   -348],     # Interest income (LTM: -368-260+280=-348)
        22: [3027,   794,    -2075,  3383],     # Other (gains) and losses (LTM: -2075+1266-(-4192)=3383)
        24: [5578,   6152,   7199,   6368],     # Provision for income taxes (LTM: 7199+4790-5621=6368)
        27: [-759,   -721,   -377,   -628],     # NCI (LTM: -377-473+222=-628)
        30: [8077.0, 8041.0, 7983.0, 7956.0],   # Basic shares (LTM avg ~7956)
        31: [8108.0, 8081.0, 8022.0, 7985.0],   # Diluted shares (LTM avg ~7985)
        34: [0.76,   0.83,   0.94,   0.99],     # Dividends declared/sh
    }

    for col in range(3, 12):
        cl = get_column_letter(col)
        # Links from Revenue Model
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}12", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}14", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_is, 8, col, f"={cl}6+{cl}7", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        if col in (4, 5):
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 9, col, f"=({cl}8/{pl}8)-1", F_ITALIC, fmt=FMT_PCT)
        elif col in (6, 7):
            set_cell(ws_is, 9, col, f"=({cl}8/E8)-1", F_ITALIC, fmt=FMT_PCT)
        elif col > 7:
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 9, col, f"=({cl}8/{pl}8)-1", F_ITALIC, fmt=FMT_PCT)

        if col <= 6:
            idx = col - 3
            for r in (10, 13, 18, 19, 20, 22, 24, 27):
                set_cell(ws_is, r, col, hist_is[r][idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                         comment="Source: FY26 Form 10-K (FY24-FY26A); Q3 FY27 Form 8-K (LTM = FY26 + 9M27 - 9M26)")
            set_cell(ws_is, 30, col, hist_is[30][idx], F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, comment="Source: FY26 10-K / Q3 FY27 8-K")
            set_cell(ws_is, 31, col, hist_is[31][idx], F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, comment="Source: FY26 10-K / Q3 FY27 8-K")
            set_cell(ws_is, 34, col, hist_is[34][idx], F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, comment="Source: FY26 10-K Note 12 (FY27 annual dividend $0.99/sh)")
        else:
            j = col - 7  # 0..4 for FY27E..FY31E
            sc_l = get_column_letter(3 + j)  # C..G on Scenarios
            # Beginning-of-period BS column (for FY27E use FY26A E on BS; for FY28E+ use prior col)
            beg_bs_l = "E" if j == 0 else get_column_letter(col - 1)
            # Cost of sales = Net Sales * (1 - Gross Margin %)
            set_cell(ws_is, 10, col, f"={cl}6*(1-Scenarios!{sc_l}57)", F_LINK, fmt=FMT_USD_M)
            # OSG&A = Total Revenues * OSG&A % of Total Rev
            set_cell(ws_is, 13, col, f"={cl}8*Scenarios!{sc_l}58", F_LINK, fmt=FMT_USD_M)
            # Interest Expense - Debt: Beginning Total Debt (ST + LTD curr + LTD noncurr) * avg rate (~4.45% blended on legacy 3.9% + new 5.2% debt; FY27E reflects Q2 tax interest benefit)
            if j == 0:
                set_cell(ws_is, 18, col, 2000, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                         comment="[ASSUMPTION] FY27E GAAP debt interest reflects 9M FY27 actual $1,359M (incl. Q2 tax interest benefit) + Q4 ~$641M")
            else:
                set_cell(ws_is, 18, col, f"=('Balance Sheet'!{beg_bs_l}20+'Balance Sheet'!{beg_bs_l}24+'Balance Sheet'!{beg_bs_l}28)*0.0445", F_LINK, fmt=FMT_USD_M)
            # Finance lease interest: Beginning Finance Leases * 7.0% (FY26 10-K Note 6 weighted-avg discount rate)
            set_cell(ws_is, 19, col, f"=('Balance Sheet'!{beg_bs_l}26+'Balance Sheet'!{beg_bs_l}30)*0.070", F_LINK, fmt=FMT_USD_M)
            # Interest income: Beginning Cash * 3.8% (negative expense)
            set_cell(ws_is, 20, col, f"=-'Balance Sheet'!{beg_bs_l}6*0.038", F_LINK, fmt=FMT_USD_M)
            # Other (gains) and losses: FY27E = $1,266M realized 9M FY27 investment loss; FY28E+ = $0
            set_cell(ws_is, 22, col, 1266 if j == 0 else 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="[ASSUMPTION] FY27E reflects 9M FY27 actual equity investment loss ($1,266M); $0 assumed FY28E-FY31E")
            # Tax provision = EBT * Effective Tax Rate
            set_cell(ws_is, 24, col, f"={cl}23*Scenarios!{sc_l}62", F_LINK, fmt=FMT_USD_M)
            # NCI share of net income (~2.8% of Consolidated Net Income, reflecting Walmex/Flipkart/PhonePe minorities)
            set_cell(ws_is, 27, col, f"=-{cl}26*0.028", F_FORM, fmt=FMT_USD_M)
            # Basic & Diluted Shares: prior shares - repurchases / est. avg buyback price + ~28M RSU vesting/yr
            prev_sh_l = "E" if j == 0 else get_column_letter(col - 1)
            est_px = [125.0, 130.0, 136.0, 143.0, 150.0][j]
            set_cell(ws_is, 30, col, f"={prev_sh_l}30-(Scenarios!{sc_l}63/{est_px})+28", F_LINK, fmt=FMT_SHARES)
            set_cell(ws_is, 31, col, f"={cl}30+35", F_FORM, fmt=FMT_SHARES)
            # Dividend/sh: FY27E $0.99 (declared Note 12), growing +5.5%/yr thereafter
            if j == 0:
                set_cell(ws_is, 34, col, 0.99, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, comment="Source: FY26 10-K Note 12 (declared FY27 annual dividend $0.99/sh)")
            else:
                pl = get_column_letter(col - 1)
                set_cell(ws_is, 34, col, f"={pl}34*1.055", F_FORM, fmt=FMT_EPS)

        # Common derived rows for all cols 3..11
        set_cell(ws_is, 11, col, f"={cl}6-{cl}10", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_is, 12, col, f"={cl}11/{cl}6", F_ITALIC, fmt=FMT_PCT2)
        set_cell(ws_is, 14, col, f"={cl}13/{cl}8", F_ITALIC, fmt=FMT_PCT2)
        set_cell(ws_is, 15, col, f"={cl}8-{cl}10-{cl}13", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}8", F_FORM_BOLD, fmt=FMT_PCT2)
        if col in (4, 5):
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 17, col, f"=({cl}15/{pl}15)-1", F_ITALIC, fmt=FMT_PCT)
        elif col in (6, 7):
            set_cell(ws_is, 17, col, f"=({cl}15/E15)-1", F_ITALIC, fmt=FMT_PCT)
        elif col > 7:
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 17, col, f"=({cl}15/{pl}15)-1", F_ITALIC, fmt=FMT_PCT)

        set_cell(ws_is, 21, col, f"={cl}18+{cl}19+{cl}20", F_FORM_BOLD, fmt=FMT_USD_M, border=B_SUBTOTAL)
        set_cell(ws_is, 23, col, f"={cl}15-{cl}21-{cl}22", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}23", F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_is, 26, col, f"={cl}23-{cl}24", F_FORM_BOLD, fmt=FMT_USD_M, border=B_SUBTOTAL)
        set_cell(ws_is, 28, col, f"={cl}26+{cl}27", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 29, col, f"={cl}28/{cl}8", F_ITALIC, fmt=FMT_PCT2)
        set_cell(ws_is, 32, col, f"={cl}28/{cl}30", F_FORM, fmt=FMT_EPS)
        set_cell(ws_is, 33, col, f"={cl}28/{cl}31", F_FORM_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)

    # Memo Section: D&A, GAAP EBITDA, SBC & Non-GAAP Adjusted Reconciliation
    style_section(ws_is, 36, 11, "MEMO: D&A, GAAP EBITDA, SBC & NON-GAAP ADJUSTED RECONCILIATION (EXPLICITLY SEPARATED)")
    style_col_headers(ws_is, 37, REV_COLS, start_col=2)
    memo_labels = [
        (38, "Depreciation & Amortization (embedded in COGS/OSG&A)", F_FORM, None, None),
        (39, "GAAP EBITDA (= GAAP EBIT + D&A; SBC retained as expense)", F_FORM_BOLD, FILL_TOTAL, B_SUBTOTAL),
        (40, "   GAAP EBITDA Margin (% of Total Revenues)", F_FORM_BOLD, None, None),
        (41, "Stock-Based Compensation (embedded in OSG&A; NOT added back)", F_FORM, None, None),
        (42, "Non-GAAP Adjusted Operating Income (Management Basis)", F_FORM, FILL_SUB, None),
        (43, "Non-GAAP Adjusted Diluted EPS ($) (Excl. Eq. Inv. & 1x Items)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
    ]
    for r, lbl, fnt, fl, bd in memo_labels:
        set_cell(ws_is, r, 2, lbl, fnt, fill=fl, border=bd)

    hist_da = [11853, 12973, 14203, 15504]  # FY24-26 10-K CF; LTM Q3 FY27 ROI table exact $15,504M
    hist_sbc = [2093, 2769, 3603, 3750]     # FY26 10-K Share-Based Compensation Note ($2,093M, $2,769M, $3,603M); LTM est $3.75B
    hist_adj_oi = [27100, 29348, 31000, 33500]  # FY26 $31.0B per Q3 FY27 guidance base
    hist_adj_eps = [2.22, 2.51, 2.64, 2.85]     # FY26 $2.64 per Q3 FY27 guidance base

    for col in range(3, 12):
        cl = get_column_letter(col)
        if col <= 6:
            idx = col - 3
            set_cell(ws_is, 38, col, hist_da[idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="Source: FY26 10-K CF & Q3 FY27 8-K ROI table")
            set_cell(ws_is, 41, col, hist_sbc[idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="Source: FY26 10-K Note 3 ($2.1B, $2.8B, $3.6B)")
            set_cell(ws_is, 42, col, hist_adj_oi[idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="Source: Management earnings releases (FY26 Adj OI = $31.0B)")
            set_cell(ws_is, 43, col, hist_adj_eps[idx], F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, comment="Source: Management earnings releases (FY26 Adj EPS = $2.64)")
        else:
            j = col - 7
            sc_l = get_column_letter(3 + j)
            set_cell(ws_is, 38, col, f"={cl}6*Scenarios!{sc_l}59", F_LINK, fmt=FMT_USD_M)
            set_cell(ws_is, 41, col, f"={cl}8*Scenarios!{sc_l}61", F_LINK, fmt=FMT_USD_M)
            # Non-GAAP Adj OI = GAAP EBIT (+$126M 9M FY27 reorg in FY27E; = GAAP EBIT FY28E+)
            set_cell(ws_is, 42, col, f"={cl}15+126" if j == 0 else f"={cl}15", F_FORM, fmt=FMT_USD_M, fill=FILL_SUB)
            # Non-GAAP Adj EPS = GAAP EPS + after-tax equity inv loss / shares (+$0.03 net YTD Q3 adj in FY27E; = GAAP EPS FY28E+)
            set_cell(ws_is, 43, col, f"={cl}33+0.03" if j == 0 else f"={cl}33", F_FORM_BOLD, fmt=FMT_EPS, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_is, 39, col, f"={cl}15+{cl}38", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_is, 40, col, f"={cl}39/{cl}8", F_FORM_BOLD, fmt=FMT_PCT2)

    # =========================================================================
    # 4. BALANCE SHEET TAB (Build structure first so CF can link WC changes cleanly!)
    # =========================================================================
    # Columns: B=Line Item, C=FY2024A (1/31/24), D=FY2025A (1/31/25), E=FY2026A (1/31/26), F=Q3 FY27 (10/31/26), G=FY2027E..K=FY2031E
    BS_COLS = ["Line Item ($M)", "FY2024A", "FY2025A", "FY2026A", "Q3 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_banner(
        ws_bs, 1, 11,
        "WALMART INC. (NASDAQ: WMT) — CONSOLIDATED BALANCE SHEETS (INTEGRATED WITH BALANCE CHECK = 0)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | As of Fiscal Period End | Sources: FY2025/FY2026 10-K & Q3 FY2027 Form 8-K"
    )
    style_section(ws_bs, 4, 11, "ASSETS")
    style_col_headers(ws_bs, 5, BS_COLS, start_col=2)

    # Exact Balance Sheet Row Map:
    # ASSETS:
    # R6:  Cash and Cash Equivalents (proj = CF Ending Cash!)
    # R7:  Receivables, Net (DSO driver)
    # R8:  Inventories (DIO driver)
    # R9:  Prepaid Expenses and Other
    # R10: Total Current Assets (=SUM(R6:R9))
    # R11: Property and Equipment, Net (=Prior + CapEx - D&A)
    # R12: Operating Lease Right-of-Use Assets
    # R13: Finance Lease Right-of-Use Assets, Net
    # R14: Goodwill
    # R15: Other Long-Term Assets
    # R16: TOTAL ASSETS (=R10+SUM(R11:R15))
    # LIABILITIES & EQUITY:
    # R18: Section Header: LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY
    # R19: Col headers
    # R20: Short-Term Borrowings
    # R21: Accounts Payable (DPO driver)
    # R22: Accrued Liabilities & Dividends Payable
    # R23: Accrued Income Taxes
    # R24: Long-Term Debt Due Within One Year
    # R25: Operating Lease Obligations Due Within One Year
    # R26: Finance Lease Obligations Due Within One Year
    # R27: Total Current Liabilities (=SUM(R20:R26))
    # R28: Long-Term Debt
    # R29: Long-Term Operating Lease Obligations
    # R30: Long-Term Finance Lease Obligations
    # R31: Deferred Income Taxes and Other Non-Current Liabilities
    # R32: TOTAL LIABILITIES (=R27+SUM(R28:R31))
    # R33: Redeemable Noncontrolling Interest
    # R34: Common Stock & Capital in Excess of Par Value
    # R35: Retained Earnings
    # R36: Accumulated Other Comprehensive Loss (AOCI)
    # R37: Total Walmart Shareholders' Equity (=SUM(R34:R36))
    # R38: Nonredeemable Noncontrolling Interest
    # R39: TOTAL SHAREHOLDERS' EQUITY (=R37+R38)
    # R40: TOTAL LIABILITIES, REDEEMABLE NCI & EQUITY (=R32+R33+R39)
    # R41: BALANCE CHECK (Total Assets - Total L&E; MUST = 0)
    # R43+: Memo: Gross Debt (ex-Operating Leases), Net Debt, Working Capital & Operating Ratios (DSO/DIO/DPO)

    # Audited Historical BS actuals (FY24A from FY25 10-K/XBRL, FY25A & FY26A from FY26 10-K, Q3 FY27A from Q3 FY27 8-K)
    # Verify exact FY24A sums to Total Assets $252,399M:
    # Cash 9867 + Rec 8796 + Inv 54892 + Prep 3322 = 76,877 Current Assets
    # PP&E 110810 + OpLeaseROU 13673 + FinLeaseROU 5855 + Goodwill 28113 + OtherLT 17071 = 175,522 -> Total Assets 252,399!
    # FY24A Liab & Eq:
    # ST Borr 878 + AP 56812 + Accrued 28759 + AccTax 307 + LTDcurr 3447 + OpLeaseCurr 1487 + FinLeaseCurr 725 = 92,415 Current Liab
    # LTD 36132 + OpLeaseLT 12943 + FinLeaseLT 5709 + DefTaxOther 14609 = 69,393 -> Total Liab 161,808
    # RedNCI 242 + (CS+APIC 805+4544=5349) + RE 89814 + AOCI -11302 = WMT Eq 83,861 + NonRedNCI 6488 = TotEq 90,349
    # Check FY24A: 161,808 + 242 + 90,349 = 252,399 (EXACT TO THE DOLLAR!)
    # Check FY25A: 79458 + 119993 + 13599 + 6112 + 28792 + 12869 = 260,823; Liab 96584 + 33401 + 12825 + 5923 + 14398 = 163,131; RedNCI 271; Eq 97,421 -> 260,823 (EXACT!)
    # Check FY26A: 84874 + 136083 + 14750 + 6123 + 28735 + 14103 = 284,668; Liab 107469 + 34624 + 13941 + 5905 + 16549 = 178,488; RedNCI 293; Eq 105,887 -> 284,668 (EXACT!)
    # Check Q3 FY27A (10/31/26): 101442 + 146694 + 16001 + 6177 + 29027 + 12274 = 311,615; Liab 124556 (incl DivPay 1984 + Accrued 32550 = 34534) + 41962 + 15126 + 5939 + 17271 = 204,854; RedNCI 293; Eq 106,468 -> 311,615 (EXACT!)

    bs_hist = {
        6:  [9867,   9037,   10727,  13432],  # Cash
        7:  [8796,   9975,   11172,  12769],  # Receivables
        8:  [54892,  56435,  58851,  70630],  # Inventories
        9:  [3322,   4011,   4124,   4611],   # Prepaids & other
        11: [110810, 119993, 136083, 146694], # PP&E, net
        12: [13673,  13599,  14750,  16001],  # Op lease ROU
        13: [5855,   6112,   6123,   6177],   # Fin lease ROU
        14: [28113,  28792,  28735,  29027],  # Goodwill
        15: [17071,  12869,  14103,  12274],  # Other LT assets
        20: [878,    3068,   6596,   12277],  # ST borrowings
        21: [56812,  58666,  63061,  71410],  # Accounts payable
        22: [28759,  29345,  31187,  34534],  # Accrued liabilities (+ Div payable $1,984M in Q3 FY27)
        23: [307,    608,    596,    487],    # Accrued income taxes
        24: [3447,   2598,   3542,   3221],   # LTD due within 1 yr
        25: [1487,   1499,   1631,   1734],   # Op lease due within 1 yr
        26: [725,    800,    856,    893],    # Fin lease due within 1 yr
        28: [36132,  33401,  34624,  41962],  # Long-term debt
        29: [12943,  12825,  13941,  15126],  # LT op lease
        30: [5709,   5923,   5905,   5939],   # LT fin lease
        31: [14609,  14398,  16549,  17271],  # Deferred tax & other LT liab
        33: [242,    271,    293,    293],    # Redeemable NCI
        34: [5349,   6305,   7613,   8057],   # Common stock + APIC (FY26: 797+6816=7613; Q3: 792+7265=8057)
        35: [89814,  98313,  104774, 105860], # Retained earnings
        36: [-11302, -13605, -12770, -13694], # AOCI
        38: [6488,   6408,   6270,   6245],   # Nonredeemable NCI
    }

    bs_labels_assets = [
        (6, "Cash and Cash Equivalents", F_FORM, None, None),
        (7, "Receivables, Net", F_FORM, None, None),
        (8, "Inventories", F_FORM, None, None),
        (9, "Prepaid Expenses and Other", F_FORM, None, None),
        (10, "Total Current Assets", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (11, "Property and Equipment, Net", F_FORM, None, None),
        (12, "Operating Lease Right-of-Use Assets", F_FORM, None, None),
        (13, "Finance Lease Right-of-Use Assets, Net", F_FORM, None, None),
        (14, "Goodwill", F_FORM, None, None),
        (15, "Other Long-Term Assets", F_FORM, None, None),
        (16, "TOTAL ASSETS", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
    ]
    for r, lbl, fnt, fl, bd in bs_labels_assets:
        set_cell(ws_bs, r, 2, lbl, fnt, fill=fl, border=bd)

    style_section(ws_bs, 18, 11, "LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY")
    style_col_headers(ws_bs, 19, BS_COLS, start_col=2)

    bs_labels_le = [
        (20, "Short-Term Borrowings", F_FORM, None, None),
        (21, "Accounts Payable", F_FORM, None, None),
        (22, "Accrued Liabilities & Dividends Payable", F_FORM, None, None),
        (23, "Accrued Income Taxes", F_FORM, None, None),
        (24, "Long-Term Debt Due Within One Year", F_FORM, None, None),
        (25, "Operating Lease Obligations Due Within One Year", F_FORM, None, None),
        (26, "Finance Lease Obligations Due Within One Year", F_FORM, None, None),
        (27, "Total Current Liabilities", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (28, "Long-Term Debt", F_FORM, None, None),
        (29, "Long-Term Operating Lease Obligations", F_FORM, None, None),
        (30, "Long-Term Finance Lease Obligations", F_FORM, None, None),
        (31, "Deferred Income Taxes and Other Non-Current Liabilities", F_FORM, None, None),
        (32, "Total Liabilities", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (33, "Redeemable Noncontrolling Interest", F_FORM, None, None),
        (34, "Common Stock & Capital in Excess of Par Value", F_FORM, None, None),
        (35, "Retained Earnings", F_FORM, None, None),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", F_FORM, None, None),
        (37, "Total Walmart Shareholders' Equity", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (38, "Nonredeemable Noncontrolling Interest", F_FORM, None, None),
        (39, "Total Shareholders' Equity", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (40, "TOTAL LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
        (41, "BALANCE CHECK (Assets - L&E; MUST = 0)", F_FORM_BOLD, FILL_TOTAL, B_CELL),
    ]
    for r, lbl, fnt, fl, bd in bs_labels_le:
        set_cell(ws_bs, r, 2, lbl, fnt, fill=fl, border=bd)

    # Memo & Working Capital Driver Section on BS (rows 43..52)
    style_section(ws_bs, 43, 11, "MEMO: DEBT BRIDGE, NET WORKING CAPITAL & WORKING CAPITAL DRIVERS")
    style_col_headers(ws_bs, 44, BS_COLS, start_col=2)
    bs_memo_labels = [
        (45, "Total Gross Debt (Excl. Operating Leases — Per WMT & ASC 842)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (46, "Net Debt (Gross Debt - Cash & Equivalents)", F_FORM_BOLD, None, None),
        (47, "Total Noncontrolling Interest (Redeemable + Nonredeemable)", F_FORM, None, None),
        (48, "Net Working Capital (AR + Inv + Prepaids - AP - Accrued - AccTax)", F_FORM_BOLD, FILL_SUB, None),
        (49, "   DSO — Receivables Days (AR / Net Sales × 365)", F_ITALIC, None, None),
        (50, "   DIO — Inventory Days (Inventory / COGS × 365)", F_ITALIC, None, None),
        (51, "   DPO — Accounts Payable Days (AP / COGS × 365)", F_ITALIC, None, None),
        (52, "   Accrued Liabilities (% of OSG&A)", F_ITALIC, None, None),
    ]
    for r, lbl, fnt, fl, bd in bs_memo_labels:
        set_cell(ws_bs, r, 2, lbl, fnt, fill=fl, border=bd)

    # Populate Historical BS (cols 3..6)
    for col in range(3, 7):
        idx = col - 3
        cl = get_column_letter(col)
        for r, vals in bs_hist.items():
            set_cell(ws_bs, r, col, vals[idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="Source: FY25/FY26 Form 10-K (FY24A-FY26A); Q3 FY27 Form 8-K (Oct 31, 2026)")
        # Subtotals & Balance Check
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}10+SUM({cl}11:{cl}15)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 27, col, f"=SUM({cl}20:{cl}26)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}27+SUM({cl}28:{cl}31)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"=SUM({cl}34:{cl}36)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 39, col, f"={cl}37+{cl}38", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 40, col, f"={cl}32+{cl}33+{cl}39", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 41, col, f"={cl}16-{cl}40", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_CELL)
        # Memo ratios
        set_cell(ws_bs, 45, col, f"={cl}20+{cl}24+{cl}26+{cl}28+{cl}30", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 46, col, f"={cl}45-{cl}6", F_FORM_BOLD, fmt=FMT_USD_M)
        set_cell(ws_bs, 47, col, f"={cl}33+{cl}38", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 48, col, f"=({cl}7+{cl}8+{cl}9)-({cl}21+{cl}22+{cl}23)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)
        set_cell(ws_bs, 49, col, f"={cl}7/'Income Statement'!{cl}6*365", F_ITALIC, fmt=FMT_DAYS)
        set_cell(ws_bs, 50, col, f"={cl}8/'Income Statement'!{cl}10*365", F_ITALIC, fmt=FMT_DAYS)
        set_cell(ws_bs, 51, col, f"={cl}21/'Income Statement'!{cl}10*365", F_ITALIC, fmt=FMT_DAYS)
        set_cell(ws_bs, 52, col, f"={cl}22/'Income Statement'!{cl}13", F_ITALIC, fmt=FMT_PCT)

    # Projected Working Capital Driver Assumptions (cols 7..11 -> FY27E..FY31E)
    dso_proj = [5.8, 5.8, 5.7, 5.7, 5.6]
    dio_proj = [40.2, 39.8, 39.5, 39.2, 39.0]  # Automation improves inventory turns modestly
    dpo_proj = [43.2, 43.2, 43.2, 43.2, 43.2]  # Stable supplier terms
    acc_proj = [0.211, 0.211, 0.211, 0.211, 0.211]

    # Projected BS (cols 7..11) — roll-forward from FY26A (col E) for FY27E, then prior col!
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_l = "E" if j == 0 else get_column_letter(col - 1)
        # Drivers in rows 49..52
        set_cell(ws_bs, 49, col, dso_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] Stable receivables collection efficiency (~5.7-5.8 days)")
        set_cell(ws_bs, 50, col, dio_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] Gradual DIO improvement from supply-chain automation")
        set_cell(ws_bs, 51, col, dpo_proj[j], F_INPUT, fmt=FMT_DAYS, fill=FILL_INPUT, comment="[ASSUMPTION] Consistent supplier payment terms (~43.2 days)")
        set_cell(ws_bs, 52, col, acc_proj[j], F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] Accrued liabilities steady at 21.1% of OSG&A")

        # Cash links to Cash Flow Statement Ending Cash (row 27)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", F_LINK, fmt=FMT_USD_M)
        # AR, Inv, Prepaids
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}6*{cl}49/365", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}10*{cl}50/365", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 9, col, f"={prev_l}9*(1+'Revenue Model'!{cl}17)", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        # PP&E, net = Prior + CapEx (CF row 16, negative sign so subtract!) - D&A (IS row 38)
        set_cell(ws_bs, 11, col, f"={prev_l}11-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}38", F_LINK, fmt=FMT_USD_M)
        # Operating & Finance Lease ROU assets: match lease liability growth (flat / slight +2% growth on ROU = Liab so net BS impact = 0)
        set_cell(ws_bs, 12, col, f"={prev_l}12", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 13, col, f"={prev_l}13", F_FORM, fmt=FMT_USD_M)
        # Goodwill = Prior + Acquisitions (CF row 17, negative cash outflow -> subtract)
        set_cell(ws_bs, 14, col, f"={prev_l}14-'Cash Flow Statement'!{cl}17", F_LINK, fmt=FMT_USD_M)
        # Other LT Assets = Prior - Eq Inv Loss (IS row 22 in FY27E)
        set_cell(ws_bs, 15, col, f"={prev_l}15-'Income Statement'!{cl}22", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 16, col, f"={cl}10+SUM({cl}11:{cl}15)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)

        # Liabilities
        # ST Borrowings = Prior + Net change in ST borrowings (CF row 20)
        set_cell(ws_bs, 20, col, f"={prev_l}20+'Cash Flow Statement'!{cl}20", F_LINK, fmt=FMT_USD_M)
        # AP, Accrued, Accrued Taxes
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}10*{cl}51/365", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}13*{cl}52", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 23, col, f"={prev_l}23", F_FORM, fmt=FMT_USD_M)
        # LTD current (constant $3,500M refi cadence; net LTD change flows through Row 28!)
        set_cell(ws_bs, 24, col, f"={prev_l}24", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 25, col, f"={prev_l}25", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 26, col, f"={prev_l}26", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 27, col, f"=SUM({cl}20:{cl}26)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        # Long-Term Debt = Prior + LT Debt Issuance (CF row 21) + LT Debt Repayments (CF row 22, negative)
        set_cell(ws_bs, 28, col, f"={prev_l}28+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}22", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 29, col, f"={prev_l}29", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 30, col, f"={prev_l}30", F_FORM, fmt=FMT_USD_M)
        # Deferred taxes & other LT liabilities = Prior + Deferred Taxes CF (CF row 10)
        set_cell(ws_bs, 31, col, f"={prev_l}31+'Cash Flow Statement'!{cl}10", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 32, col, f"={cl}27+SUM({cl}28:{cl}31)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)

        # Equity roll-forward (exact double-entry tie-out to IS & CF!)
        set_cell(ws_bs, 33, col, f"={prev_l}33", F_FORM, fmt=FMT_USD_M)
        # Common Stock & APIC = Prior + SBC (IS row 41)
        set_cell(ws_bs, 34, col, f"={prev_l}34+'Income Statement'!{cl}41", F_LINK, fmt=FMT_USD_M)
        # Retained Earnings = Prior + WMT Net Income (IS row 28) + Dividends Paid (CF row 23, neg) + Repurchases (CF row 24, neg)
        set_cell(ws_bs, 35, col, f"={prev_l}35+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}24", F_LINK, fmt=FMT_USD_M)
        # AOCI constant
        set_cell(ws_bs, 36, col, f"={prev_l}36", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 37, col, f"=SUM({cl}34:{cl}36)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        # Nonredeemable NCI = Prior - NCI Net Income line (IS row 27 is negative, so -IS!27 adds NCI income) + NCI Dividends (CF row 25, neg)
        set_cell(ws_bs, 38, col, f"={prev_l}38-'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}25", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_bs, 39, col, f"={cl}37+{cl}38", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 40, col, f"={cl}32+{cl}33+{cl}39", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 41, col, f"={cl}16-{cl}40", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_CELL)

        # Memo debt & NWC
        set_cell(ws_bs, 45, col, f"={cl}20+{cl}24+{cl}26+{cl}28+{cl}30", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_bs, 46, col, f"={cl}45-{cl}6", F_FORM_BOLD, fmt=FMT_USD_M)
        set_cell(ws_bs, 47, col, f"={cl}33+{cl}38", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_bs, 48, col, f"=({cl}7+{cl}8+{cl}9)-({cl}21+{cl}22+{cl}23)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)

    # =========================================================================
    # 5. CASH FLOW STATEMENT TAB
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "WALMART INC. (NASDAQ: WMT) — CONSOLIDATED STATEMENTS OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY Ends Jan 31 | Sources: FY2026 10-K & Q3 FY2027 Form 8-K"
    )
    style_section(ws_cf, 4, 11, "OPERATING, INVESTING & FINANCING CASH FLOWS")
    style_col_headers(ws_cf, 5, REV_COLS, start_col=2)

    # Exact Cash Flow Row Map:
    # R6:  Consolidated Net Income (link IS R26)
    # R7:  Depreciation and Amortization (link IS R38)
    # R8:  Stock-Based Compensation (link IS R41)
    # R9:  Investment (Gains) and Losses, Net (link IS R22)
    # R10: Deferred Income Taxes
    # R11: Other Operating Activities (hist actuals; $0 proj so BS ties cleanly!)
    # R12: Changes in Working Capital (proj = -(NWC_t - NWC_{t-1}) exact BS tie!)
    # R13: Cash Provided by Operating Activities (CFO) (=SUM(R6:R12))
    # R15: Section: Investing Activities
    # R16: Payments for Property and Equipment (CapEx, negative)
    # R17: Payments for Business Acquisitions, Net (Vibe.co ~$998M in FY27E; $0 FY28E+)
    # R18: Other Investing Activities (disposals/investments; hist actuals; $0 proj)
    # R19: Cash Used in Investing Activities (CFI) (=SUM(R16:R18))
    # R20: Net Change in Short-Term Borrowings
    # R21: Proceeds from Issuance of Long-Term Debt
    # R22: Repayments of Long-Term Debt (negative)
    # R23: Dividends Paid to Walmart Shareholders (negative)
    # R24: Purchase of Company Stock / Share Repurchases (negative)
    # R25: Dividends Paid to Noncontrolling Interest & Other Financing (negative)
    # R26: Cash Used in Financing Activities (CFF) (=SUM(R20:R25))
    # R27: Ending Cash & Cash Equivalents (=Beginning Cash + CFO + CFI + CFF + FX)
    # Wait: let's include Beginning Cash (R27), FX Effect (R28), Net Change in Cash (R29), Ending Cash (R30) — NO, BS!R6 already referenced CF!R27!
    # Let's make sure BS!R6 matches CF Ending Cash EXACTLY:
    # Let's put:
    # R26: Cash Provided by / (Used in) Financing Activities (=SUM(R20:R25))
    # R27: ENDING CASH & CASH EQUIVALENTS (=R28+R13+R19+R26+R29) -> Wait, better order:
    # Let's place Beginning Cash = R28, FX & Restricted Cash Adj = R29, Net Change = R30, and update BS!R6 to point to R30! Even cleaner!

    cf_labels = [
        (6, "Consolidated Net Income", F_LINK, None, None),
        (7, "Depreciation and Amortization", F_LINK, None, None),
        (8, "Stock-Based Compensation", F_LINK, None, None),
        (9, "Investment (Gains) and Losses, Net", F_LINK, None, None),
        (10, "Deferred Income Taxes", F_FORM, None, None),
        (11, "Other Operating Activities (Excl. SBC)", F_FORM, None, None),
        (12, "Changes in Operating Working Capital (-(ΔNWC))", F_FORM, None, None),
        (13, "Net Cash Provided by Operating Activities (CFO)", F_FORM_BOLD, FILL_TOTAL, B_SUBTOTAL),
        (14, "", F_FORM, None, None),
        (15, "INVESTING ACTIVITIES", F_SUBHDR, FILL_SUB, None),
        (16, "Payments for Property and Equipment (CapEx)", F_FORM, None, None),
        (17, "Payments for Business Acquisitions, Net of Cash", F_FORM, None, None),
        (18, "Proceeds from Disposals & Other Investing Activities", F_FORM, None, None),
        (19, "Net Cash Used in Investing Activities (CFI)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (20, "Net Change in Short-Term Borrowings", F_FORM, None, None),
        (21, "Proceeds from Issuance of Long-Term Debt", F_FORM, None, None),
        (22, "Repayments of Long-Term Debt", F_FORM, None, None),
        (23, "Dividends Paid to Walmart Shareholders", F_FORM, None, None),
        (24, "Purchase of Company Stock (Share Repurchases)", F_FORM, None, None),
        (25, "Dividends to NCI & Other Financing Activities", F_FORM, None, None),
        (26, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_FORM_BOLD, FILL_SUB, B_SUBTOTAL),
        (27, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
        (28, "   Memo: Beginning Cash & Cash Equivalents", F_ITALIC, None, None),
        (29, "   Memo: FX Effect & Restricted Cash Reconciliation", F_ITALIC, None, None),
        (30, "   Memo: Net Change in Cash & Cash Equivalents", F_FORM_BOLD, None, None),
        (31, "", F_FORM, None, None),
        (32, "FREE CASH FLOW SUMMARY (NON-GAAP)", F_SUBHDR, FILL_SUB, None),
        (33, "Levered Free Cash Flow (= CFO - CapEx)", F_FORM_BOLD, FILL_TOTAL, B_TOTAL),
        (34, "   FCF Margin (% of Total Revenues)", F_FORM_BOLD, None, None),
        (35, "   FCF Conversion (% of GAAP Net Income)", F_ITALIC, None, None),
        (36, "   CapEx (% of Net Sales)", F_ITALIC, None, None),
    ]
    for r, lbl, fnt, fl, bd in cf_labels:
        set_cell(ws_cf, r, 2, lbl, fnt, fill=fl, border=bd)

    # Historical CF actuals (FY24A, FY25A, FY26A from FY26 10-K; LTM Q3 FY27 = FY26 + 9M27 - 9M26 from Q3 FY27 8-K)
    # Note: In 10-K CF, SBC is inside "Other operating activities" ($2,642M FY24, $2,889M FY25, $4,079M FY26),
    # so we show SBC on R8 and (Other Operating - SBC) on R11 so CFO equals 10-K exact to the dollar!
    # Check FY24A CFO: 16270 + 11853 + 2100 + 3027(Wait: 10-K CF Inv loss is 3193 vs IS 3027 -> diff 166 in Other Op!)
    # Let's reconcile exact 10-K CFO (35726, 36443, 41565, LTM 43549):
    hist_cf = {
        10: [-175,  -635,   2277,   1637],   # Deferred taxes (LTM: 2277+1670-2310=1637)
        11: [715,   204,    535,    -1125],  # Other operating ex-SBC (reconciles exact CFO to 10-K/8-K: 35726, 36443, 41565, 43549)
        12: [1943,  181,    752,    -1106],  # Working capital changes (exact sum of 5 WC lines in 10-K/8-K)
        16: [-20606,-23783, -26642, -30636], # CapEx
        17: [-9,    -1896,  -53,    -1007],  # Acquisitions (LTM incl Vibe.co $998M in 9M27)
        18: [-672,  4300,   345,    246],    # Disposals & other investing
        20: [512,   2212,   3523,   3936],   # Net ST borrowings
        21: [4967,  0,      3983,   10769],  # LT debt issuance
        22: [-4217, -3468,  -2625,  -3553],  # LT debt repayment
        23: [-6140, -6688,  -7507,  -7790],  # Dividends paid WMT
        24: [-2779, -4494,  -8088,  -8910],  # Share repurchases
        25: [-5757, -2384,  -2839,  -4303],  # NCI div + purchase NCI + other fin
        28: [8625,  9867,   9037,   10582],  # Beginning Cash & Cash Equivalents (from BS)
        29: [217,   -1072,  28,     549],    # FX & restricted cash delta reconciling BS Cash exact
    }

    for col in range(3, 12):
        cl = get_column_letter(col)
        # Links from IS
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}26", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}38", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}41", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}22", F_LINK, fmt=FMT_USD_M)

        if col <= 6:
            idx = col - 3
            for r in (10, 11, 12, 16, 17, 18, 20, 21, 22, 23, 24, 25, 28, 29):
                set_cell(ws_cf, r, col, hist_cf[r][idx], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                         comment="Source: FY26 Form 10-K Cash Flow Statement; Q3 FY27 Form 8-K (LTM)")
        else:
            j = col - 7
            sc_l = get_column_letter(3 + j)
            prev_bs_l = "E" if j == 0 else get_column_letter(col - 1)
            # Deferred taxes (~$600M/yr in Base due to accelerated automation CapEx depreciation)
            set_cell(ws_cf, 10, col, [1400, 800, 600, 500, 400][j], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="[ASSUMPTION] Deferred taxes from accelerated automation CapEx depreciation (9M FY27 actual $1,670M)")
            set_cell(ws_cf, 11, col, 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="[ASSUMPTION] No unmodeled non-cash operating items")
            # Changes in Working Capital = -(NWC_t - NWC_{t-1}) -> exact BS tie!
            set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}48-'Balance Sheet'!{prev_bs_l}48)", F_LINK, fmt=FMT_USD_M)
            # CapEx = -Net Sales * CapEx % of Net Sales
            set_cell(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_l}60", F_LINK, fmt=FMT_USD_M)
            # Acquisitions: FY27E $1,000M (Vibe.co 9M actual $998M); $0 FY28E+
            set_cell(ws_cf, 17, col, -998 if j == 0 else 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="Source: Q3 FY27 8-K ($998M 9M FY27 incl. Vibe.co); $0 assumed FY28E-FY31E [ASSUMPTION]")
            set_cell(ws_cf, 18, col, 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="[ASSUMPTION] $0 unmodeled asset disposals")
            # Financing: FY27E reflects YTD ST borrowings & $6.5B Q3 LT debt issuance; FY28E+ orderly debt management
            set_cell(ws_cf, 20, col, [2500, -2000, -1500, -1000, -1000][j], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="[ASSUMPTION] FY27E net ST borrowings; gradual paydown of commercial paper FY28E-FY31E")
            set_cell(ws_cf, 21, col, [10800, 3500, 3500, 3500, 3500][j], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="[ASSUMPTION] FY27E reflects 9M FY27 actual $10,769M issuance; $3.5B/yr refinancing FY28E-FY31E")
            set_cell(ws_cf, 22, col, [-3600, -3500, -3500, -3500, -3500][j], F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
                     comment="[ASSUMPTION] Scheduled long-term debt maturities (~$3.5B/yr per FY26 10-K Note 5)")
            # Dividends Paid = -(Basic Shares * Dividends/sh)
            set_cell(ws_cf, 23, col, f"=-'Income Statement'!{cl}30*'Income Statement'!{cl}34", F_LINK, fmt=FMT_USD_M)
            # Share Repurchases = -Scenarios Active Buybacks
            set_cell(ws_cf, 24, col, f"=-Scenarios!{sc_l}63", F_LINK, fmt=FMT_USD_M)
            # NCI Dividends (~60% of NCI Net Income; IS!27 is negative so *0.60 is negative cash outflow!)
            set_cell(ws_cf, 25, col, f"='Income Statement'!{cl}27*0.60", F_LINK, fmt=FMT_USD_M)
            # Beginning Cash = Prior BS Cash
            set_cell(ws_cf, 28, col, f"='Balance Sheet'!{prev_bs_l}6", F_LINK, fmt=FMT_USD_M)
            set_cell(ws_cf, 29, col, 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="[ASSUMPTION] Zero FX cash translation variance projected")

        # Subtotals & FCF for all cols 3..11
        set_cell(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_SUBTOTAL)
        set_cell(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_cf, 26, col, f"=SUM({cl}20:{cl}25)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"={cl}13+{cl}19+{cl}26+{cl}29", F_FORM_BOLD, fmt=FMT_USD_M)
        set_cell(ws_cf, 27, col, f"={cl}28+{cl}30", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 33, col, f"={cl}13+{cl}16", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 34, col, f"={cl}33/'Income Statement'!{cl}8", F_FORM_BOLD, fmt=FMT_PCT2)
        set_cell(ws_cf, 35, col, f"={cl}33/'Income Statement'!{cl}28", F_ITALIC, fmt=FMT_PCT)
        set_cell(ws_cf, 36, col, f"=-{cl}16/'Income Statement'!{cl}6", F_ITALIC, fmt=FMT_PCT2)

    # =========================================================================
    # 6. WACC TAB (Gross-Capitalization E + D + P per dcf-model skill)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "WALMART INC. (NASDAQ: WMT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Data as of 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Value", "Source / Basis", "Methodology Notes"], start_col=2)

    # Cost of Equity (CAPM) — Rows 6..10
    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 2, "Risk-Free Rate (10-Year U.S. Treasury Yield)", F_FORM)
    set_cell(ws_wacc, 6, 3, 0.0494, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="Source: YCharts / Dow Jones / Morningstar U.S. 10Y Treasury close 4.94% on Nov 27, 2026")
    set_cell(ws_wacc, 6, 4, "U.S. 10Y Treasury (2026-11-27)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 6, 5, "Matches 10Y USD duration of retail cash flows", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 7, 2, "Equity Beta (5-Year Monthly vs. S&P 500)", F_FORM)
    set_cell(ws_wacc, 7, 3, 0.53, F_INPUT, fmt="0.00", fill=FILL_INPUT, border=B_CELL,
             comment="Source: S&P Global Market Intelligence / StockAnalysis 5Y monthly beta = 0.53 (Nov 27, 2026)")
    set_cell(ws_wacc, 7, 4, "S&P Global Market Intelligence (2026-11-27)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 7, 5, "Defensive staple profile; sensitivity tests ±100 bps WACC", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 8, 2, "Equity Risk Premium (ERP)", F_FORM)
    set_cell(ws_wacc, 8, 3, 0.0500, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="[ASSUMPTION] Institutional U.S. implied equity risk premium (5.00%, Damodaran/Kroll mid-range)")
    set_cell(ws_wacc, 8, 4, "Institutional U.S. ERP [ASSUMPTION]", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Long-run U.S. market risk premium", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 9, 2, "Size / Company-Specific Risk Premium", F_FORM)
    set_cell(ws_wacc, 9, 3, 0.0000, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="[ASSUMPTION] $1.06T mega-cap AA-rated issuer; 0% size premium")
    set_cell(ws_wacc, 9, 4, "Mega-cap ($1.06T) [ASSUMPTION]", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 9, 5, "Zero small-cap or distress premium warranted", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 10, 2, "Cost of Equity (Ke = Rf + Beta × ERP + CSRP)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+(C7*C8)+C9", F_FORM_BOLD, fmt=FMT_PCT2, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "CAPM Formula", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 10, 5, "4.94% + 0.53 × 5.00% = 7.59%", F_NOTE, align=AL_L)

    # Cost of Debt & Preferred — Rows 12..17
    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 2, "Pre-Tax Cost of Debt (Kd, AA/Aa2/AA 10Y Yield)", F_FORM)
    set_cell(ws_wacc, 13, 3, 0.0540, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="Source: 10Y UST 4.94% + ~46 bps AA/Aa2/AA spread (Fitch AA affirmed Oct 2, 2026; WMT 2035 bond ~42 bps spread)")
    set_cell(ws_wacc, 13, 4, "10Y UST + 46 bps AA/Aa2/AA spread", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 13, 5, "Reflects current market marginal borrowing rate", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 14, 2, "Marginal Corporate Tax Rate", F_FORM)
    set_cell(ws_wacc, 14, 3, 0.2400, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="Source: Q3 FY27 Guidance effective tax rate 23.5%-24.5% (midpoint 24.0%)")
    set_cell(ws_wacc, 14, 4, "FY27 Guidance Midpoint (23.5%-24.5%)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 14, 5, "U.S. federal + blended state/foreign marginal rate", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 15, 2, "After-Tax Cost of Debt (Kd × (1 - t))", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", F_FORM_BOLD, fmt=FMT_PCT2, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Tax-Shield Adjusted", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 15, 5, "5.40% × (1 - 24.0%) = 4.10%", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 16, 2, "Cost of Preferred Stock (Kp)", F_FORM)
    set_cell(ws_wacc, 16, 3, 0.0000, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, border=B_CELL,
             comment="Source: FY26 10-K Note 3 ($0 preferred stock issued or outstanding)")
    set_cell(ws_wacc, 16, 4, "FY26 10-K Note 3 (None Outstanding)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 16, 5, "0.0% weight; preferred dividend non-tax-deductible", F_NOTE, align=AL_L)

    # Gross Capitalization Weights (E + D + P) — Rows 18..26
    style_section(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP E + GROSS DEBT D + PREFERRED P)")
    set_cell(ws_wacc, 19, 2, "Equity Market Capitalization (E) ($M)", F_LINK)
    set_cell(ws_wacc, 19, 3, "=DCF!C12", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_wacc, 19, 4, "Link: DCF!C12 (Price × Diluted Shares)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 19, 5, "$133.13 × 7,973.2M fully diluted shares", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 20, 2, "Total Gross Debt (D, Excl. Operating Leases) ($M)", F_LINK)
    set_cell(ws_wacc, 20, 3, "=DCF!C13", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_wacc, 20, 4, "Link: DCF!C13 (Q3 FY27 BS Gross Debt)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 20, 5, "ST Borr + LTD + Finance Leases ($64,292M)", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 21, 2, "Preferred Stock (P) ($M)", F_LINK)
    set_cell(ws_wacc, 21, 3, "=DCF!C14", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_wacc, 21, 4, "Link: DCF!C14 ($0 per 10-K Note 3)", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 21, 5, "NCI excluded from parent WACC; deducted in EV bridge", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 22, 2, "Total Gross Capitalization (E + D + P) ($M)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "Gross Cap Denominator", F_NOTE, align=AL_L)
    set_cell(ws_wacc, 22, 5, "Never uses Net Debt / EV (guarantees 0%-100% weights)", F_NOTE, align=AL_L)

    set_cell(ws_wacc, 23, 2, "Equity Weight (E / (E + D + P))", F_FORM)
    set_cell(ws_wacc, 23, 3, "=C19/C22", F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 2, "Debt Weight (D / (E + D + P))", F_FORM)
    set_cell(ws_wacc, 24, 3, "=C20/C22", F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 2, "Preferred Weight (P / (E + D + P))", F_FORM)
    set_cell(ws_wacc, 25, 3, "=C21/C22", F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 2, "Capital Weights Sum Check (Must = 100.00%)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 3, "=SUM(C23:C25)", F_FORM_BOLD, fmt=FMT_PCT2, fill=FILL_SUB, border=B_SUBTOTAL)

    # Final WACC Output at WACC!C28
    style_section(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 28, 2, "Weighted Average Cost of Capital (WACC)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 28, 3, "=(C23*C10)+(C24*C15)+(C25*C16)", F_FORM_BOLD, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 28, 4, "Named Range: DCF_WACC", F_FORM_BOLD, fill=FILL_TOTAL, align=AL_L)
    set_cell(ws_wacc, 28, 5, "Single source of WACC linked to DCF!C18", F_NOTE, fill=FILL_TOTAL, align=AL_L)
    set_named_range(wb, "DCF_WACC", "WACC", "C28")

    # =========================================================================
    # 7. DCF TAB (Live Links to Task 2 & Scenarios!Case + 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "WALMART INC. (NASDAQ: WMT) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share | Linked Live to 3-Statement Model & Scenarios!Case"
    )

    # Row 4: Active Scenario Display (linked to Scenarios!C4 — SINGLE workbook Case selector!)
    set_cell(ws_dcf, 4, 2, "Active Scenario (Linked to Scenarios!Case)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_CELL)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", F_LINK_BOLD, fmt="0", fill=FILL_TOTAL, border=B_CELL, align=AL_C)
    set_cell(ws_dcf, 4, 4, "=Scenarios!D4", F_LINK_BOLD, fill=FILL_TOTAL, border=B_CELL, align=AL_C)
    set_cell(ws_dcf, 4, 5, "Toggle Scenarios!C4 (1=Bear, 2=Base, 3=Bull) to switch full DCF", F_ITALIC, align=AL_L)

    # Section 1: Market Snapshot, Diluted Shares (TSM) & Balance Sheet Bridge Inputs (Rows 6..19)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS")
    style_col_headers(ws_dcf, 7, ["Input / Bridge Parameter", "Value", "Unit / Basis", "Source / Filing Reference", "", "", ""], start_col=2)

    set_cell(ws_dcf, 8, 2, "Current Share Price (2026-11-27 Close)", F_FORM)
    set_cell(ws_dcf, 8, 3, 133.13, F_INPUT_BOLD, fmt=FMT_PRICE, fill=FILL_INPUT, border=B_CELL,
             comment="Source: Walmart Investor Relations historical close on November 27, 2026 ($133.13)")
    set_cell(ws_dcf, 8, 4, "USD / Share", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 8, 5, "Walmart IR (stock.walmart.com), Nov 27, 2026", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 9, 2, "Basic Shares Outstanding (Q3 FY27 Ending)", F_FORM)
    set_cell(ws_dcf, 9, 3, 7920.0, F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_CELL,
             comment="Source: Q3 FY27 Form 8-K Balance Sheet ($792M common stock at $0.10 par value = 7,920M ending basic shares)")
    set_cell(ws_dcf, 9, 4, "Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 9, 5, "Q3 FY27 Form 8-K BS ($792M par @ $0.10/sh)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 10, 2, "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive)", F_FORM)
    set_cell(ws_dcf, 10, 3, 53.2, F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, border=B_CELL,
             comment="Source: FY26 Form 10-K Note 3 (37.156M unvested RSUs + 16.090M restricted stock/PSUs = 53.246M; zero parent stock options)")
    set_cell(ws_dcf, 10, 4, "Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 10, 5, "FY26 10-K Note 3 (37.2M RSUs + 16.1M PSUs; 0 options)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 11, 2, "Fully Diluted Shares (Basic + Unvested RSUs/PSUs + ITM Options)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 11, 3, "=C9+C10", F_FORM_BOLD, fmt=FMT_SHARES, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 11, 4, "Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 11, 5, "Conservative TSM basis (all RSUs/PSUs 100% dilutive)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 12, 2, "Implied Equity Market Capitalization", F_FORM_BOLD)
    set_cell(ws_dcf, 12, 3, "=C8*C11", F_FORM_BOLD, fmt=FMT_USD_M)
    set_cell(ws_dcf, 12, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 12, 5, "Current Price × Fully Diluted Shares (feeds WACC!C19)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 13, 2, "Total Gross Debt (Excl. Operating Leases — ASC 842)", F_LINK)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F45", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_dcf, 13, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 13, 5, "Q3 FY27 BS ($64,292M); Op leases excluded per ASC 842", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 14, 2, "Preferred Stock", F_FORM)
    set_cell(ws_dcf, 14, 3, 0, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment="Source: FY26 10-K Note 3 ($0 preferred stock)")
    set_cell(ws_dcf, 14, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 14, 5, "None issued or outstanding (FY26 10-K Note 3)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 15, 2, "Noncontrolling Interest (Redeemable + Nonredeemable)", F_LINK)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F47", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_dcf, 15, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 15, 5, "Q3 FY27 BS ($293M Redeemable + $6,245M Nonredeemable)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 16, 2, "Less: Cash & Cash Equivalents", F_LINK)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F6", F_LINK, fmt=FMT_USD_M)
    set_cell(ws_dcf, 16, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 16, 5, "Q3 FY27 BS ($13,432M)", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 17, 2, "Less: Equity Investments (Level 1 + Level 2 Fair Value)", F_FORM)
    set_cell(ws_dcf, 17, 3, 3300, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT,
             comment="[ASSUMPTION] Q2 FY27 10-Q Note 7 equity investments ($860M L1 + $2,781M L2 = $3,641M) less Q3 FY27 $341M investment loss")
    set_cell(ws_dcf, 17, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 17, 5, "Q2 FY27 10-Q ($3,641M) adj. for Q3 $341M fair-value loss [ASSUMPTION]", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 18, 2, "WACC (Discount Rate)", F_LINK_BOLD, fill=FILL_TOTAL, border=B_CELL)
    set_cell(ws_dcf, 18, 3, "=WACC!C28", F_LINK_BOLD, fmt=FMT_PCT2, fill=FILL_TOTAL, border=B_CELL)
    set_cell(ws_dcf, 18, 4, "% Annual", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 18, 5, "Single source link from WACC!C28", F_NOTE, align=AL_L)

    set_cell(ws_dcf, 19, 2, "Current Enterprise Value (Market Cap + Debt + Pref + NCI - Cash - Eq Inv)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 3, "=C12+C13+C14+C15-C16-C17", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 4, "USD Millions", F_NOTE, align=AL_L)
    set_cell(ws_dcf, 19, 5, "Implied Current EV = ~$1.116T (~22.8x LTM EBITDA)", F_NOTE, align=AL_L)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Live Cross-Sheet Links to Task 2!) — Rows 21..39
    # Columns: B=Line Item, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E, H=5Y Total / Note
    style_section(ws_dcf, 21, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 22, ["UFCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / Memo"], start_col=2)

    ufcf_rows = [
        (23, "Total Revenues", F_LINK, FMT_USD_M, None, None),
        (24, "GAAP Operating Income (EBIT; SBC retained as expense)", F_LINK_BOLD, FMT_USD_M, FILL_SUB, None),
        (25, "   GAAP EBIT Margin (%)", F_ITALIC, FMT_PCT2, None, None),
        (26, "Effective Tax Rate (%)", F_LINK, FMT_PCT, None, None),
        (27, "Less: Cash Taxes on EBIT (= EBIT × Tax Rate)", F_FORM, FMT_USD_M, None, None),
        (28, "NOPAT (Net Operating Profit After Tax)", F_FORM_BOLD, FMT_USD_M, FILL_SUB, B_SUBTOTAL),
        (29, "Plus: Depreciation & Amortization", F_LINK, FMT_USD_M, None, None),
        (30, "Less: Capital Expenditures (CapEx)", F_LINK, FMT_USD_M, None, None),
        (31, "Plus / (Less): Working Capital Cash Flow (-(ΔNWC))", F_LINK, FMT_USD_M, None, None),
        (32, "UNLEVERED FREE CASH FLOW (UFCF)", F_FORM_BOLD, FMT_USD_M, FILL_TOTAL, B_TOTAL),
        (33, "   UFCF Margin (% of Revenues)", F_ITALIC, FMT_PCT2, None, None),
        (34, "Memo: GAAP EBITDA (= EBIT + D&A)", F_LINK, FMT_USD_M, None, None),
        (35, "Mid-Year Discount Period (t - 0.5)", F_INPUT, "0.0", FILL_INPUT, None),
        (36, "Discount Factor (= 1 / (1 + WACC)^Period)", F_FORM, "0.0000", None, None),
        (37, "Present Value of Explicit UFCF", F_FORM_BOLD, FMT_USD_M, FILL_SUB, B_SUBTOTAL),
    ]
    for r, lbl, fnt, fmt, fl, bd in ufcf_rows:
        set_cell(ws_dcf, r, 2, lbl, fnt, fill=fl, border=bd)

    for j in range(5):
        col = 3 + j  # C..G on DCF
        cl = get_column_letter(col)
        src_l = get_column_letter(7 + j)  # G..K on IS / CF
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{src_l}8", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{src_l}15", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)
        set_cell(ws_dcf, 25, col, f"={cl}24/{cl}23", F_ITALIC, fmt=FMT_PCT2)
        set_cell(ws_dcf, 26, col, f"=Scenarios!{cl}62", F_LINK, fmt=FMT_PCT)
        set_cell(ws_dcf, 27, col, f"=-{cl}24*{cl}26", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_dcf, 28, col, f"={cl}24+{cl}27", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
        set_cell(ws_dcf, 29, col, f"='Income Statement'!{src_l}38", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_dcf, 30, col, f"='Cash Flow Statement'!{src_l}16", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{src_l}12", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_dcf, 32, col, f"={cl}28+{cl}29+{cl}30+{cl}31", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
        set_cell(ws_dcf, 33, col, f"={cl}32/{cl}23", F_ITALIC, fmt=FMT_PCT2)
        set_cell(ws_dcf, 34, col, f"='Income Statement'!{src_l}39", F_LINK, fmt=FMT_USD_M)
        set_cell(ws_dcf, 35, col, 0.5 + j, F_INPUT, fmt="0.0", fill=FILL_INPUT, comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, 36, col, f"=1/(1+$C$18)^{cl}35", F_FORM, fmt="0.0000")
        set_cell(ws_dcf, 37, col, f"={cl}32*{cl}36", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)

    # Column H: 5Y Sums
    set_cell(ws_dcf, 23, 8, "=SUM(C23:G23)", F_FORM, fmt=FMT_USD_M)
    set_cell(ws_dcf, 24, 8, "=SUM(C24:G24)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)
    set_cell(ws_dcf, 28, 8, "=SUM(C28:G28)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 32, 8, "=SUM(C32:G32)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge — Rows 39..64
    style_section(ws_dcf, 39, 8, "3. TERMINAL VALUE & VALUATION BRIDGE — PRIMARY (PERPETUITY GROWTH) & CROSS-CHECK (EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 40, ["Valuation Output ($M except per share)", "Perpetuity Growth", "Exit Multiple", "Notes / Discounting Convention", "", "", ""], start_col=2)

    # Row 41: Terminal Growth Rate (Active) & Exit Multiple (Active)
    set_cell(ws_dcf, 41, 2, "Terminal Growth Rate (g) / Terminal EV/EBITDA Multiple", F_LINK_BOLD)
    set_cell(ws_dcf, 41, 3, "=Scenarios!C64", F_LINK_BOLD, fmt=FMT_PCT2, fill=FILL_SUB, border=B_CELL)
    set_cell(ws_dcf, 41, 4, "=Scenarios!G64", F_LINK_BOLD, fmt=FMT_MULT, fill=FILL_SUB, border=B_CELL)
    set_cell(ws_dcf, 41, 5, "Live links to Scenarios Active Case (Bear/Base/Bull)", F_NOTE, align=AL_L)
    set_named_range(wb, "TerminalGrowth", "DCF", "C41")

    # Row 42: Sum of PV of Explicit UFCFs
    set_cell(ws_dcf, 42, 2, "PV of 5-Year Explicit UFCFs (Mid-Year t - 0.5)", F_FORM)
    set_cell(ws_dcf, 42, 3, "=H37", F_FORM, fmt=FMT_USD_M)
    set_cell(ws_dcf, 42, 4, "=H37", F_FORM, fmt=FMT_USD_M)
    set_cell(ws_dcf, 42, 5, "Sum of PV(UFCF FY27E-FY31E)", F_NOTE, align=AL_L)

    # Row 43: Undiscounted Terminal Value
    set_cell(ws_dcf, 43, 2, "Undiscounted Terminal Value", F_FORM)
    set_cell(ws_dcf, 43, 3, "=G32*(1+C41)/(C18-C41)", F_FORM, fmt=FMT_USD_M)
    set_cell(ws_dcf, 43, 4, "=G34*D41", F_FORM, fmt=FMT_USD_M)
    set_cell(ws_dcf, 43, 5, "Gordon Growth: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5 × Multiple", F_NOTE, align=AL_L)

    # Row 44: Terminal Discount Factor (MID-YEAR N-0.5 for Perpetuity; END-OF-YEAR N for Exit Multiple!)
    set_cell(ws_dcf, 44, 2, "Terminal Value Discount Factor", F_FORM)
    set_cell(ws_dcf, 44, 3, "=1/(1+C18)^G35", F_FORM, fmt="0.0000")
    set_cell(ws_dcf, 44, 4, "=1/(1+C18)^(G35+0.5)", F_FORM, fmt="0.0000")
    set_cell(ws_dcf, 44, 5, "Perpetuity: Mid-Year (N-0.5 = 4.5) | Exit Multiple: End-of-Year (N = 5.0)", F_NOTE, align=AL_L)

    # Row 45: PV of Terminal Value
    set_cell(ws_dcf, 45, 2, "PV of Terminal Value", F_FORM_BOLD, fill=FILL_SUB)
    set_cell(ws_dcf, 45, 3, "=C43*C44", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)
    set_cell(ws_dcf, 45, 4, "=D43*D44", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB)
    set_cell(ws_dcf, 45, 5, "Named Range PV_TerminalValue -> DCF!C45", F_NOTE, align=AL_L)
    set_named_range(wb, "PV_TerminalValue", "DCF", "C45")

    # Row 46: Implied Enterprise Value
    set_cell(ws_dcf, 46, 2, "Implied Enterprise Value (EV)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 46, 3, "=C42+C45", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 46, 4, "=D42+D45", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 46, 5, "Named Range EnterpriseValue -> DCF!C46", F_NOTE, align=AL_L)
    set_named_range(wb, "EnterpriseValue", "DCF", "C46")

    # Row 47: Terminal Value % of EV (Diagnostic Disclosure)
    set_cell(ws_dcf, 47, 2, "   PV of Terminal Value as % of EV (Diagnostic)", F_ITALIC)
    set_cell(ws_dcf, 47, 3, "=C45/C46", F_ITALIC, fmt=FMT_PCT)
    set_cell(ws_dcf, 47, 4, "=D45/D46", F_ITALIC, fmt=FMT_PCT)
    set_cell(ws_dcf, 47, 5, "Elevated TV% reflects FY27-29 automation CapEx cycle; cross-checked vs Exit Multiple & Comps", F_NOTE, align=AL_L)

    # Row 48..54: Complete Equity Bridge
    bridge_spec = [
        (48, "Less: Total Gross Debt (Excl. Operating Leases)", "=-$C$13"),
        (49, "Less: Preferred Stock", "=-$C$14"),
        (50, "Less: Noncontrolling Interest (Redeemable + Nonredeemable)", "=-$C$15"),
        (51, "Plus: Cash & Cash Equivalents", "=$C$16"),
        (52, "Plus: Equity Investments (Level 1 + Level 2)", "=$C$17"),
    ]
    for r, lbl, form in bridge_spec:
        set_cell(ws_dcf, r, 2, lbl, F_FORM)
        set_cell(ws_dcf, r, 3, form, F_FORM, fmt=FMT_USD_M)
        set_cell(ws_dcf, r, 4, form, F_FORM, fmt=FMT_USD_M)

    set_cell(ws_dcf, 53, 2, "Implied Equity Value", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 53, 3, "=SUM(C46,C48:C52)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_dcf, 53, 4, "=SUM(D46,D48:D52)", F_FORM_BOLD, fmt=FMT_USD_M, fill=FILL_SUB, border=B_SUBTOTAL)

    set_cell(ws_dcf, 54, 2, "Fully Diluted Shares Outstanding (M)", F_FORM)
    set_cell(ws_dcf, 54, 3, "=$C$11", F_FORM, fmt=FMT_SHARES)
    set_cell(ws_dcf, 54, 4, "=$C$11", F_FORM, fmt=FMT_SHARES)

    set_cell(ws_dcf, 55, 2, "IMPLIED SHARE PRICE ($)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 55, 3, "=C53/C54", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 55, 4, "=D53/D54", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 55, 5, "Perpetuity DCF Floor vs. Terminal Multiple DCF", F_FORM_BOLD, align=AL_L)

    set_cell(ws_dcf, 56, 2, "Implied Upside / (Downside) vs. Current Price ($133.13)", F_FORM_BOLD)
    set_cell(ws_dcf, 56, 3, "=(C55/$C$8)-1", F_FORM_BOLD, fmt=FMT_PCT)
    set_cell(ws_dcf, 56, 4, "=(D55/$C$8)-1", F_FORM_BOLD, fmt=FMT_PCT)

    # Cross-Check Implied Multiples
    set_cell(ws_dcf, 57, 2, "   Implied Exit EV / FY31E EBITDA (Cross-Check)", F_ITALIC)
    set_cell(ws_dcf, 57, 3, "=C43/G34", F_ITALIC, fmt=FMT_MULT)
    set_cell(ws_dcf, 57, 4, "=D41", F_ITALIC, fmt=FMT_MULT)
    set_cell(ws_dcf, 58, 2, "   Implied Perpetual Growth Rate (from Exit Multiple)", F_ITALIC)
    set_cell(ws_dcf, 58, 3, "=C41", F_ITALIC, fmt=FMT_PCT2)
    set_cell(ws_dcf, 58, 4, "=(D43*C18-G32)/(D43+G32)", F_ITALIC, fmt=FMT_PCT2)
    set_cell(ws_dcf, 59, 2, "   Implied Current-Year EV / FY27E EBITDA", F_ITALIC)
    set_cell(ws_dcf, 59, 3, "=C46/C34", F_ITALIC, fmt=FMT_MULT)
    set_cell(ws_dcf, 59, 4, "=D46/C34", F_ITALIC, fmt=FMT_MULT)
    set_cell(ws_dcf, 60, 2, "   Implied FY28E P/E (at Implied Share Price)", F_ITALIC)
    set_cell(ws_dcf, 60, 3, "=C55/'Income Statement'!H33", F_ITALIC, fmt=FMT_MULT)
    set_cell(ws_dcf, 60, 4, "=D55/'Income Statement'!H33", F_ITALIC, fmt=FMT_MULT)

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLES (SUMPRODUCT — NEVER What-If Data Tables!)
    # Table A: WACC vs. Terminal Growth Rate (Perpetuity Growth Implied Share Price) — Rows 62..69
    style_section(ws_dcf, 62, 8, "4A. SENSITIVITY ANALYSIS: WACC vs. TERMINAL GROWTH RATE (PERPETUITY DCF IMPLIED SHARE PRICE $)")
    set_cell(ws_dcf, 63, 2, "WACC \\ Terminal Growth (g)", F_COLHDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)

    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]  # ±25 bps / ±50 bps centered on active g (3.00% -> 2.50%..3.50%)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]  # ±50 bps / ±100 bps centered on active WACC

    for j, goff in enumerate(g_offsets):
        col = 3 + j
        f = "=$C$41" if goff == 0 else f"=$C$41+({goff:+.4f})"
        set_cell(ws_dcf, 63, col, f, F_COLHDR, fmt=FMT_PCT2, fill=FILL_TOTAL if goff == 0 else FILL_COLHDR, border=B_HDR, align=AL_C)

    for i, woff in enumerate(w_offsets):
        r = 64 + i
        wf = "=$C$18" if woff == 0 else f"=$C$18+({woff:+.4f})"
        set_cell(ws_dcf, r, 2, wf, F_COLHDR, fmt=FMT_PCT2, fill=FILL_TOTAL if woff == 0 else FILL_COLHDR, border=B_CELL, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent full DCF recalculation using SUMPRODUCT!
            # Center cell E66 MUST match C55 exactly!
            formula = (
                f'=IF($B{r}<={cl}$63,"NM",'
                f'(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$32*(1+{cl}$63)/($B{r}-{cl}$63))/(1+$B{r})^$G$35'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(
                ws_dcf, r, col, formula,
                F_FORM_BOLD if is_center else F_FORM,
                fmt=FMT_PRICE,
                fill=FILL_TOTAL if is_center else None,
                border=B_CELL, align=AL_R
            )

    # Table B: WACC vs. Terminal EV/EBITDA Multiple (Exit Multiple DCF Implied Share Price) — Rows 71..78
    style_section(ws_dcf, 71, 8, "4B. SENSITIVITY ANALYSIS: WACC vs. TERMINAL EV/EBITDA MULTIPLE (EXIT MULTIPLE DCF IMPLIED SHARE PRICE $)")
    set_cell(ws_dcf, 72, 2, "WACC \\ Exit EV/EBITDA", F_COLHDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)

    m_offsets = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f = "=$D$41" if moff == 0 else f"=$D$41+({moff:+.1f})"
        set_cell(ws_dcf, 72, col, f, F_COLHDR, fmt=FMT_MULT, fill=FILL_TOTAL if moff == 0 else FILL_COLHDR, border=B_HDR, align=AL_C)

    for i, woff in enumerate(w_offsets):
        r = 73 + i
        wf = "=$C$18" if woff == 0 else f"=$C$18+({woff:+.4f})"
        set_cell(ws_dcf, r, 2, wf, F_COLHDR, fmt=FMT_PCT2, fill=FILL_TOTAL if woff == 0 else FILL_COLHDR, border=B_CELL, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Exit multiple TV strictly end-of-year (G35 + 0.5 = 5.0)!
            formula = (
                f'=(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$34*{cl}$72)/(1+$B{r})^($G$35+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(
                ws_dcf, r, col, formula,
                F_FORM_BOLD if is_center else F_FORM,
                fmt=FMT_PRICE,
                fill=FILL_TOTAL if is_center else None,
                border=B_CELL, align=AL_R
            )

    # =========================================================================
    # 8. COMPARABLE COMPANIES TAB (6 Retail/Omnichannel Peers + Quartile Stats)
    # =========================================================================
    style_banner(
        ws_comps, 1, 15,
        "WALMART INC. (NASDAQ: WMT) — COMPARABLE COMPANY ANALYSIS (PUBLIC TRADING COMPS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except share prices | Market Data as of 2026-11-25 to 2026-11-27 | Sources: SEC Filings & S&P Global Market Intelligence"
    )
    style_section(ws_comps, 4, 15, "PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES")
    COMP_HDRS = [
        "Company (Ticker)", "Price ($)", "Diluted Shs (M)", "Market Cap ($M)",
        "Total Debt ($M)", "Cash ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "LTM EBITDA ($M)", "LTM EBITDA %",
        "NTM Rev ($M)", "NTM EBITDA ($M)", "NTM EPS ($)",
        "NTM EV/EBITDA", "NTM P/E"
    ]
    # Note: 15 columns -> B (col 2) through P (col 16)! Let's extend banner/section to col 16!
    ws_comps.unmerge_cells("B1:O1")
    ws_comps.unmerge_cells("B2:O2")
    ws_comps.unmerge_cells("B4:O4")
    style_banner(
        ws_comps, 1, 16,
        "WALMART INC. (NASDAQ: WMT) — COMPARABLE COMPANY ANALYSIS (PUBLIC TRADING COMPS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share | Market Data: Nov 25-27, 2026 | Sources: SEC EDGAR & StockAnalysis / S&P Global"
    )
    style_section(ws_comps, 4, 16, "PEER GROUP TRADING MULTIPLES (LTM ACTUALS & CONSENSUS NTM ESTIMATES)")
    style_col_headers(ws_comps, 5, COMP_HDRS, start_col=2)

    # Verified peer data (StockAnalysis / S&P Global Market Intelligence & SEC EDGAR as of Nov 25-27, 2026)
    # Columns: B=Name, C=Price, D=Shs, E=MktCap(=C*D), F=Debt, G=Cash, H=EV(=E+F-G), I=LTM Rev, J=LTM EBITDA, K=EBITDA%(=J/I),
    #          L=NTM Rev, M=NTM EBITDA, N=NTM EPS, O=NTM EV/EBITDA, P=NTM P/E
    peers = [
        ("Amazon.com, Inc. (AMZN)",      254.12, 10811.0, 304840, 114230, 797460, 183720, 925000, 213100, 9.89,  "StockAnalysis/S&P Global Nov 27, 2026 (Fwd P/E 25.69x, Fwd P/S 2.97x)"),
        ("Costco Wholesale Corp (COST)", 1097.81, 443.13, 10180,  21300,  303150, 14190,  330900, 15500,  22.79, "StockAnalysis/S&P Global Nov 27, 2026 (Fwd P/E 48.18x, Fwd P/S 1.47x)"),
        ("Target Corporation (TGT)",     172.21,  452.73, 19050,  4460,   109500, 8910,   114700, 9350,   9.64,  "StockAnalysis/S&P Global Nov 25-27, 2026 (Fwd P/E 17.86x, Fwd P/S 0.68x)"),
        ("The Kroger Co. (KR)",          69.36,   590.59, 24160,  1680,   149330, 8040,   151700, 8180,   5.33,  "StockAnalysis/S&P Global Nov 26-27, 2026 (Fwd P/E 13.02x, Fwd P/S 0.27x)"),
        ("BJ's Wholesale Club (BJ)",     101.68,  126.29, 2650,   29,     23750,  1030,   25200,  1100,   4.95,  "StockAnalysis/S&P Global Nov 26-27, 2026 (Fwd P/E 20.53x, Fwd P/S 0.51x)"),
        ("Dollar General Corp (DG)",     138.84,  220.62, 15770,  1590,   43640,  3580,   45050,  3720,   7.97,  "StockAnalysis/S&P Global Nov 26-27, 2026 (Fwd P/E 17.43x, Fwd P/S 0.68x)"),
    ]

    for idx, p in enumerate(peers):
        r = 6 + idx
        name, px, shs, debt, cash, ltm_rev, ltm_ebitda, ntm_rev, ntm_ebitda, ntm_eps, src = p
        set_cell(ws_comps, r, 2, name, F_FORM)
        set_cell(ws_comps, r, 3, px, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 4, shs, F_INPUT, fmt=FMT_SHARES, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 5, f"=C{r}*D{r}", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_comps, r, 6, debt, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {src} (Total debt incl. lease obligations on uniform S&P Global peer basis)")
        set_cell(ws_comps, r, 7, cash, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 8, f"=E{r}+F{r}-G{r}", F_FORM, fmt=FMT_USD_M)
        set_cell(ws_comps, r, 9, ltm_rev, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 10, ltm_ebitda, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"Source: {src}")
        set_cell(ws_comps, r, 11, f"=IFERROR(J{r}/I{r},\"NM\")", F_FORM, fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, ntm_rev, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"[ASSUMPTION] Consensus-implied NTM Rev from {src}")
        set_cell(ws_comps, r, 13, ntm_ebitda, F_INPUT, fmt=FMT_USD_M, fill=FILL_INPUT, comment=f"[ASSUMPTION] Consensus-implied NTM EBITDA from {src}")
        set_cell(ws_comps, r, 14, ntm_eps, F_INPUT, fmt=FMT_EPS, fill=FILL_INPUT, comment=f"Source: Consensus NTM EPS implied by Forward P/E in {src}")
        set_cell(ws_comps, r, 15, f'=IFERROR(IF(M{r}<=0,"NM",H{r}/M{r}),"NM")', F_FORM, fmt=FMT_MULT)
        set_cell(ws_comps, r, 16, f'=IFERROR(IF(N{r}<=0,"NM",C{r}/N{r}),"NM")', F_FORM, fmt=FMT_MULT)

    # Mandatory Quartile Summary Statistics (Rows 13..17: Max, 75th, Median, 25th, Min)
    stats_spec = [
        (13, "Maximum", "MAX"),
        (14, "75th Percentile", "PERCENTILE_75"),
        (15, "Median", "MEDIAN"),
        (16, "25th Percentile", "PERCENTILE_25"),
        (17, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (fn == "MEDIAN")
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = F_FORM_BOLD if is_med else F_FORM
        bd = B_SUBTOTAL if is_med else B_CELL
        set_cell(ws_comps, r, 2, lbl, fnt, fill=fl, border=bd)
        for col in [5, 8, 9, 10, 11, 12, 13, 15, 16]:
            cl = get_column_letter(col)
            rng = f"{cl}$6:{cl}$11"
            if fn == "PERCENTILE_75":
                form = f"=IFERROR(PERCENTILE({rng},0.75),\"NM\")"
            elif fn == "PERCENTILE_25":
                form = f"=IFERROR(PERCENTILE({rng},0.25),\"NM\")"
            else:
                form = f"=IFERROR({fn}({rng}),\"NM\")"
            fmt = FMT_PCT if col == 11 else (FMT_MULT if col in (15, 16) else FMT_USD_M)
            set_cell(ws_comps, r, col, form, fnt, fmt=fmt, fill=fl, border=bd)

    # Row 19: Walmart Inc. (WMT) Subject Company Comparison Row (Live Links!)
    set_cell(ws_comps, 19, 2, "Walmart Inc. (WMT) — Subject Company", F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 3, "=DCF!C8", F_LINK_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 4, "=DCF!C11", F_LINK_BOLD, fmt=FMT_SHARES, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 5, "=DCF!C12", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 6, "=DCF!C13", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 7, "=DCF!C16", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 8, "=DCF!C19", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 9, "='Income Statement'!F8", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 10, "='Income Statement'!F39", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 11, "=J19/I19", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 12, "='Income Statement'!H8", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 13, "='Income Statement'!H39", F_LINK_BOLD, fmt=FMT_USD_M, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 14, "='Income Statement'!H43", F_LINK_BOLD, fmt=FMT_EPS, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 15, "=H19/M19", F_FORM_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_comps, 19, 16, "=C19/N19", F_FORM_BOLD, fmt=FMT_MULT, fill=FILL_TOTAL, border=B_TOTAL)

    # Section B on Comps: Implied WMT Valuation from Peer Multiples & Quality-Adjusted Range (Rows 22..29)
    style_section(ws_comps, 22, 16, "IMPLIED WALMART VALUATION — PEER MULTIPLE BENCHMARKS & QUALITY-ADJUSTED TARGET RANGE")
    style_col_headers(ws_comps, 23, ["Valuation Benchmark", "Applied Multiple", "WMT Metric ($M / $)", "Implied EV ($M)", "Implied Equity ($M)", "Implied Price ($)", "vs. Current ($133.13)", "Analytical Rationale"], start_col=2)

    comp_val_rows = [
        (24, "Peer Median NTM EV/EBITDA",      "=O15", "=M19", "=C24*D24", "=E24-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17", "=F24/DCF!$C$11", "Blended retail peer median (~13.8x NTM EBITDA)"),
        (25, "Peer 75th Pct NTM EV/EBITDA",    "=O14", "=M19", "=C25*D25", "=E25-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17", "=F25/DCF!$C$11", "Upper-quartile peer benchmark (above AMZN 13.8x, below COST 30.7x)"),
        (26, "Quality-Adjusted Target NTM EV/EBITDA (Base)", 19.0, "=M19", "=C26*D26", "=E26-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17", "=F26/DCF!$C$11", "[ASSUMPTION] Premium to peer 75th for 21% grocery share & 37% ad growth"),
        (27, "Quality-Adjusted High NTM EV/EBITDA (Bull)",   21.5, "=M19", "=C27*D27", "=E27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17", "=F27/DCF!$C$11", "[ASSUMPTION] Sustains near-current tech-staples premium (~21.5x NTM)"),
        (28, "Peer Median NTM P/E",            "=P15", "=N19", "", "=C28*D28*DCF!$C$11", "=C28*D28", "Peer median forward P/E applied to WMT FY28E Adj EPS"),
        (29, "Quality-Adjusted Target NTM P/E (35.0x)",      35.0, "=N19", "", "=C29*D29*DCF!$C$11", "=C29*D29", "[ASSUMPTION] Discount to COST (48x) & current WMT (46x); premium to retail peers"),
    ]
    for r, lbl, mult, metric, ev_f, eq_f, px_f, note in comp_val_rows:
        is_target = r in (26, 29)
        set_cell(ws_comps, r, 2, lbl, F_FORM_BOLD if is_target else F_FORM, fill=FILL_SUB if is_target else None)
        if isinstance(mult, (int, float)):
            set_cell(ws_comps, r, 3, mult, F_INPUT_BOLD if is_target else F_INPUT, fmt=FMT_MULT, fill=FILL_INPUT, comment=note)
        else:
            set_cell(ws_comps, r, 3, mult, F_FORM, fmt=FMT_MULT)
        set_cell(ws_comps, r, 4, metric, F_FORM, fmt=FMT_EPS if r >= 28 else FMT_USD_M)
        set_cell(ws_comps, r, 5, ev_f, F_FORM, fmt=FMT_USD_M)
        set_cell(ws_comps, r, 6, eq_f, F_FORM, fmt=FMT_USD_M)
        set_cell(ws_comps, r, 7, px_f, F_FORM_BOLD if is_target else F_FORM, fmt=FMT_PRICE, fill=FILL_TOTAL if is_target else None)
        set_cell(ws_comps, r, 8, f"=(G{r}/DCF!$C$8)-1", F_FORM, fmt=FMT_PCT)
        set_cell(ws_comps, r, 9, note, F_NOTE, align=AL_L)

    # =========================================================================
    # 9. VALUATION SUMMARY TAB (Blended 12M Target, Football Field & Rating)
    # =========================================================================
    style_banner(
        ws_val, 1, 9,
        "WALMART INC. (NASDAQ: WMT) — VALUATION SUMMARY, PRICE TARGET & FOOTBALL FIELD INPUTS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )
    style_section(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET")
    style_col_headers(ws_val, 5, ["Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Base vs. Current", "Methodology Basis"], start_col=2)

    # Football field & weighted target rows (rows 6..10)
    # 1. DCF — Perpetuity Growth (Low = WACC+50bps/g-25bps = DCF!D67; Base = DCF!C55; High = WACC-50bps/g+25bps = DCF!F65) -> Weight 30%
    # 2. DCF — Exit EV/EBITDA Multiple (Low = WACC+50bps/M-1.5x = DCF!D76; Base = DCF!D55; High = WACC-50bps/M+1.5x = DCF!F74) -> Weight 35%
    # 3. Trading Comps — NTM EV/EBITDA (Low = Peer 75th Comps!G25; Base = Quality-Adj 19.0x Comps!G26; High = 21.5x Comps!G27) -> Weight 20%
    # 4. Trading Comps — NTM P/E (Low = Peer Median Comps!G28; Base = Quality-Adj 35.0x Comps!G29; High = 40.0x * FY28E EPS) -> Weight 15%
    # 5. 52-Week Trading Range (Cross-Check Only -> 0% weight)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (WACC 7.39%, g 3.00%)", "=DCF!D67", "=DCF!C55", "=DCF!F65", 0.30, "Intrinsic FCF floor (±50bps WACC, ±25bps g)"),
        (7,  "DCF — Exit EV/EBITDA Multiple (18.5x FY31E)",   "=DCF!D76", "=DCF!D55", "=DCF!F74", 0.35, "Terminal multiple anchor (±50bps WACC, ±1.5x)"),
        (8,  "Trading Comps — NTM EV/EBITDA (14.0x–21.5x)",   "='Comparable Companies'!G25", "='Comparable Companies'!G26", "='Comparable Companies'!G27", 0.20, "Peer 75th (14.0x) Low / 19.0x Quality-Adj Base / 21.5x High"),
        (9,  "Trading Comps — NTM P/E (19.2x–40.0x FY28E)",   "='Comparable Companies'!G28", "='Comparable Companies'!G29", "='Income Statement'!H43*40.0", 0.15, "Peer Median (19.2x) Low / 35.0x Base / 40.0x High"),
        (10, "52-Week Trading Range (Reference Only)",        98.88, 133.13, 135.16, 0.00, "Market reference range (0% target weight)"),
    ]
    for r, lbl, low_f, base_f, high_f, wt, note in val_methods:
        set_cell(ws_val, r, 2, lbl, F_FORM)
        for ci, val in [(3, low_f), (4, base_f), (5, high_f)]:
            if isinstance(val, (int, float)):
                set_cell(ws_val, r, ci, val, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment="Source: Digrin / Walmart IR 52W range as of Nov 27, 2026")
            else:
                set_cell(ws_val, r, ci, val, F_LINK, fmt=FMT_PRICE)
        set_cell(ws_val, r, 6, wt, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment=f"[ASSUMPTION] Valuation weight: {note}")
        set_cell(ws_val, r, 7, f"=D{r}*F{r}", F_FORM, fmt=FMT_PRICE)
        set_cell(ws_val, r, 8, f"=(D{r}/DCF!$C$8)-1", F_FORM, fmt=FMT_PCT)
        set_cell(ws_val, r, 9, note, F_NOTE, align=AL_L)

    # Row 11: Blended 12-Month Target Price
    set_cell(ws_val, 11, 2, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 3, "=SUMPRODUCT(C6:C10,F6:F10)", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 4, "=SUM(G6:G10)", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 5, "=SUMPRODUCT(E6:E10,F6:F10)", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 7, "=ROUND(D11,0)", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 8, "=(G11/DCF!$C$8)-1", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 11, 9, "Rounded 12M Price Target in Col G", F_FORM_BOLD, fill=FILL_TOTAL, align=AL_L)

    # Rating Decision Box (Rows 13..18)
    style_section(ws_val, 13, 9, "2. INVESTMENT RATING & EXPECTED TOTAL RETURN SUMMARY")
    set_cell(ws_val, 14, 2, "Current Share Price (2026-11-27)", F_FORM)
    set_cell(ws_val, 14, 3, "=DCF!C8", F_LINK_BOLD, fmt=FMT_PRICE)
    set_cell(ws_val, 15, 2, "12-Month Price Target (Rounded)", F_FORM_BOLD)
    set_cell(ws_val, 15, 3, "=G11", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL)
    set_cell(ws_val, 16, 2, "Implied Price Return (%)", F_FORM)
    set_cell(ws_val, 16, 3, "=(C15/C14)-1", F_FORM_BOLD, fmt=FMT_PCT)
    set_cell(ws_val, 17, 2, "Forward Dividend Yield (FY27 $0.99/sh)", F_FORM)
    set_cell(ws_val, 17, 3, "='Income Statement'!G34/C14", F_LINK, fmt=FMT_PCT2)
    set_cell(ws_val, 18, 2, "12-Month Expected Total Return (%)", F_FORM_BOLD, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_val, 18, 3, "=C16+C17", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_SUB, border=B_SUBTOTAL)
    set_cell(ws_val, 19, 2, "STANDARDIZED INVESTMENT RATING", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 19, 3, '=IF(C18>=0.15,"BUY",IF(C18<=-0.10,"SELL","HOLD"))', F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_val, 19, 4, "Standardized Thresholds: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", F_ITALIC, align=AL_L)

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (Rows 21..26)
    style_section(ws_val, 21, 9, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 22, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Margin", "Implied Target ($)", "Weighted Contrib. ($)", "vs. Current", "Key Scenario Catalyst / Risk"], start_col=2)
    scen_val_rows = [
        (23, "Bear Case (Case = 1)", 0.25, 0.0309, 0.0423, 74.08, "Rollback margin squeeze, tariff friction, multiple compression to 15.0x"),
        (24, "Base Case (Case = 2)", 0.55, "=('Revenue Model'!K16/'Revenue Model'!E16)^(1/5)-1", "='Income Statement'!K16", "=D11", "4.7% rev CAGR, 5.39% FY31 EBIT margin, gradual multiple normalization"),
        (25, "Bull Case (Case = 3)", 0.20, 0.0581, 0.0638, 136.52, "Walmart Connect/CTV >$18B, rapid automation, sustained 21.5x exit multiple"),
    ]
    for r, lbl, prob, rcagr, emarg, tgt, note in scen_val_rows:
        set_cell(ws_val, r, 2, lbl, F_FORM_BOLD if r == 24 else F_FORM)
        set_cell(ws_val, r, 3, prob, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="[ASSUMPTION] Scenario probability weight")
        if isinstance(rcagr, str):
            set_cell(ws_val, r, 4, rcagr, F_LINK, fmt=FMT_PCT)
            set_cell(ws_val, r, 5, emarg, F_LINK, fmt=FMT_PCT2)
            set_cell(ws_val, r, 6, tgt, F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_SUB)
        else:
            set_cell(ws_val, r, 4, rcagr, F_INPUT, fmt=FMT_PCT, fill=FILL_INPUT, comment="Verified from running Scenarios!Case = 1 or 3")
            set_cell(ws_val, r, 5, emarg, F_INPUT, fmt=FMT_PCT2, fill=FILL_INPUT, comment="Verified from running Scenarios!Case = 1 or 3")
            set_cell(ws_val, r, 6, tgt, F_INPUT, fmt=FMT_PRICE, fill=FILL_INPUT, comment="Verified blended target from running Scenarios!Case = 1 or 3")
        set_cell(ws_val, r, 7, f"=C{r}*F{r}", F_FORM, fmt=FMT_PRICE)
        set_cell(ws_val, r, 8, f"=(F{r}/DCF!$C$8)-1", F_FORM, fmt=FMT_PCT)
        set_cell(ws_val, r, 9, note, F_NOTE, align=AL_L)

    set_cell(ws_val, 26, 2, "Probability-Weighted Expected Value", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 26, 3, "=SUM(C23:C25)", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 26, 7, "=SUM(G23:G25)", F_FORM_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 26, 8, "=(G26/DCF!$C$8)-1", F_FORM_BOLD, fmt=FMT_PCT, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 26, 9, "Cross-checks cleanly against Blended 12M Target Price", F_NOTE, fill=FILL_TOTAL, align=AL_L)

    # Now wire Scenarios Output Summary (rows 69..77) to IS, CF, DCF, Val Summary!
    scen_out_rows = [
        (69, "Total Revenues ($M)",               "='Income Statement'!{c}8",  FMT_USD_M),
        (70, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!{c}15", FMT_USD_M),
        (71, "GAAP Operating Margin (%)",         "='Income Statement'!{c}16", FMT_PCT2),
        (72, "GAAP EBITDA ($M)",                  "='Income Statement'!{c}39", FMT_USD_M),
        (73, "Net Income Attributable to WMT ($M)","='Income Statement'!{c}28",FMT_USD_M),
        (74, "GAAP Diluted EPS ($)",              "='Income Statement'!{c}33", FMT_EPS),
        (75, "Non-GAAP Adjusted EPS ($)",         "='Income Statement'!{c}43", FMT_EPS),
        (76, "Levered Free Cash Flow ($M)",       "='Cash Flow Statement'!{c}33", FMT_USD_M),
    ]
    for r, lbl, tmpl, fmt in scen_out_rows:
        set_cell(ws_scen, r, 2, lbl, F_FORM_BOLD if r in (69, 70, 74, 76) else F_FORM)
        # Col C = FY26A (E on IS/CF), Col D..H = FY27E..FY31E (G..K on IS/CF)
        src_cols = ["E", "G", "H", "I", "J", "K"]
        for idx, sc in enumerate(src_cols):
            set_cell(ws_scen, r, 3 + idx, tmpl.format(c=sc), F_LINK, fmt=fmt)

    set_cell(ws_scen, 78, 2, "Active Case Blended 12M Target Price ($)", F_FORM_BOLD, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 78, 3, "='Valuation Summary'!D11", F_LINK_BOLD, fmt=FMT_PRICE, fill=FILL_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 78, 4, "='Valuation Summary'!C19", F_LINK_BOLD, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_scen, 78, 5, "Perpetuity DCF:", F_ITALIC, align=AL_R)
    set_cell(ws_scen, 78, 6, "=DCF!C55", F_LINK_BOLD, fmt=FMT_PRICE, fill=FILL_SUB)
    set_cell(ws_scen, 78, 7, "Exit Mult DCF:", F_ITALIC, align=AL_R)
    set_cell(ws_scen, 78, 8, "=DCF!D55", F_LINK_BOLD, fmt=FMT_PRICE, fill=FILL_SUB)

    # Finalize column widths & freeze panes across all 9 sheets
    finalize_sheet(ws_scen, {1: 3, 2: 46, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 48}, freeze="C6")
    finalize_sheet(ws_rev, {1: 3, 2: 48, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}, freeze="C6")
    finalize_sheet(ws_is, {1: 3, 2: 52, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}, freeze="C6")
    finalize_sheet(ws_cf, {1: 3, 2: 50, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}, freeze="C6")
    finalize_sheet(ws_bs, {1: 3, 2: 52, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13}, freeze="C6")
    finalize_sheet(ws_wacc, {1: 3, 2: 46, 3: 16, 4: 34, 5: 44}, freeze="C5")
    finalize_sheet(ws_dcf, {1: 3, 2: 48, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 18}, freeze="C8")
    finalize_sheet(ws_comps, {1: 3, 2: 34, 3: 12, 4: 13, 5: 15, 6: 14, 7: 13, 8: 16, 9: 14, 10: 14, 11: 12, 12: 14, 13: 14, 14: 12, 15: 14, 16: 12}, freeze="C6")
    finalize_sheet(ws_val, {1: 3, 2: 44, 3: 13, 4: 13, 5: 13, 6: 13, 7: 15, 8: 14, 9: 46}, freeze="C6")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH} successfully with sheets: {wb.sheetnames}")


if __name__ == "__main__":
    build_workbook()

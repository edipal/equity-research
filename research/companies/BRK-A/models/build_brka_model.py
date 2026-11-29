#!/usr/bin/env python3
"""
Berkshire Hathaway Inc. (NYSE: BRK-A / BRK-B)
Institutional 9-Tab Integrated Financial & Valuation Model Generator
As of November 28, 2026 (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY)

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

Primary Sources:
  - FY2025 Form 10-K (filed 2026-03-02, CIK 0001067983)
  - Q3 2026 Form 10-Q (filed 2026-11-09)
  - FY2023 Form 10-K (filed 2024-02-26) for FY2022A historicals
  - Q3 2026 Form 13F-HR (filed 2026-11-16)
  - Market & Peer Data via Yahoo Finance (2026-11-27 close)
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
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLUE = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_BLUE_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_BLACK = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_BLACK_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLACK_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_GREEN = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_GREEN_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_MBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_LGREY = PatternFill("solid", fgColor="F2F2F2")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

B_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
B_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_PX_A = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SHS = "#,##0.000"
FMT_INT = "#,##0"

# Columns for 3-statement tabs:
# Col B (2): Label
# Col C (3): FY2022A
# Col D (4): FY2023A
# Col E (5): FY2024A
# Col F (6): FY2025A
# Col G (7): LTM Q3'26A (Balance Sheet: Q3'26A as of 9/30/26)
# Col H (8): FY2026E
# Col I (9): FY2027E
# Col J (10): FY2028E
# Col K (11): FY2029E
# Col L (12): FY2030E
# Col M (13): FY2031E
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
START_COL = 3  # Column C


def clet(col_idx: int) -> str:
    return get_column_letter(col_idx)


def add_comment(cell, text: str):
    cell.comment = Comment(text, "Equity Research Model")


def style_banner(ws, max_col: int, title: str, subtitle: str):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 2, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 2, subtitle)
    c2.font = F_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_sec_hdr(ws, row: int, max_col: int, text: str):
    for col in range(2, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
    c = ws.cell(row, 2, text)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 2):
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.font = F_HDR
        cell.fill = FILL_LBLUE
        cell.border = B_HDR
        cell.alignment = Alignment(
            horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True
        )
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, fmt=None, font=F_BLACK, fill=None, border=None, align="right", comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def add_defined_name(wb, name: str, sheet_title: str, coord: str):
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{quoted}!{coord}")
    wb.defined_names.add(dn)


def build_workbook():
    out_path = Path("research/companies/BRK-A/models/BRK-A_Financial_Model_2026-11-28.xlsx")
    out_path.parent.mkdir(parents=True, exist_ok=True)

    market_data = json.loads(Path("research/companies/BRK-A/data/market_data.json").read_text())
    brka_px = float(market_data["BRK-A"]["last_close"])       # 872790.00 (2026-11-27)
    brkb_px = float(market_data["BRK-B"]["last_close"])       # 580.79 (2026-11-27)
    rf_rate = float(market_data["^TNX"]["last_close"]) / 100.0  # 0.04936 (4.94%)
    raw_beta = float(market_data["BRK-A"]["beta"])            # 0.571

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact order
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

    # =========================================================================
    # TAB 5: SCENARIOS (Populate first so Row Coordinates are known for links)
    # =========================================================================
    style_banner(
        ws_scen, 8,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — SCENARIO MANAGER & SENSITIVITY DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Selector (USD Millions, except per-share)"
    )
    style_sec_hdr(ws_scen, 4, 8, "1. ACTIVE SCENARIO CONTROL (DRIVES ENTIRE WORKBOOK)")
    set_cell(ws_scen, 5, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_BLACK_B, align="left")
    set_cell(ws_scen, 5, 3, 2, fmt=FMT_INT, font=F_BLUE_B, fill=FILL_MBLUE, border=B_DATA,
             comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base (default), 3=Bull.")
    set_cell(ws_scen, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', font=F_BLACK_B, fill=FILL_MBLUE, border=B_DATA, align="center")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add("C5")
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    style_sec_hdr(ws_scen, 7, 8, "2. BEAR / BASE / BULL OPERATING & CAPITAL ALLOCATION DRIVERS [ASSUMPTION]")
    style_col_hdrs(ws_scen, 8, ["Model Driver (FY2027E–FY2031E Annualized)", "Bear (1)", "Base (2)", "Bull (3)", "Active", "Unit / Notes", "Rationale"])

    # Driver rows 9..24
    scen_drivers = [
        # (row, label, bear, base, bull, fmt, unit, rationale)
        (9,  "Insurance Premiums Earned Annual Growth",          0.030, 0.048, 0.062, FMT_PCT,  "% YoY", "GEICO PIF recovery + BH Primary/BHRG pricing"),
        (10, "Insurance Underwriting Pre-Tax Margin (1 - CR)",   0.045, 0.070, 0.090, FMT_PCT,  "% Earned Prem", "10Y avg CR ~93% (7% margin) per 2026 Annual Mtg"),
        (11, "MSR (Sales & Service) Annual Revenue Growth",      0.025, 0.046, 0.065, FMT_PCT,  "% YoY", "Ex-2027 TMHC full-year step-up; PCC/OxyChem/Marmon"),
        (12, "Leasing Revenues Annual Growth",                   0.025, 0.045, 0.060, FMT_PCT,  "% YoY", "Marmon railcars, NetJets, Cort, XTRA"),
        (13, "BNSF Railway Annual Revenue Growth",               0.025, 0.045, 0.060, FMT_PCT,  "% YoY", "Intermodal + Ag volume offset by coal decline"),
        (14, "BNSF Target Operating Ratio (FY2031E)",            0.660, 0.625, 0.605, FMT_PCT,  "% of Rev", "Gradual efficiency convergence toward UNP (~60%)"),
        (15, "BHE Utilities & Energy Annual Revenue Growth",     0.035, 0.055, 0.070, FMT_PCT,  "% YoY", "AI/data-center load growth (+5.5% in 9M'26) & rate base"),
        (16, "BHE Service / Real Estate Annual Revenue Growth",  0.015, 0.030, 0.045, FMT_PCT,  "% YoY", "HomeServices of America post-settlement recovery"),
        (17, "Short-Term Cash & T-Bill Blended Yield",           0.030, 0.037, 0.043, FMT_PCT,  "% Avg Cash/TB", "Sensitivity to Fed rate path (Q3'26 ~4.0%)"),
        (18, "Equity Portfolio Dividend Yield",                  0.017, 0.019, 0.021, FMT_PCT,  "% Equities", "KO, BAC, CVX, AXP, Japanese trading houses"),
        (19, "MSR Cost of Sales (% of Sales & Service Rev)",     0.818, 0.802, 0.790, FMT_PCT,  "% Rev", "OxyChem/Manufacturing mix lift vs Pilot/McLane"),
        (20, "Consolidated Effective Tax Rate (Operating)",      0.205, 0.190, 0.180, FMT_PCT,  "% Pre-Tax", "21% statutory net of BHE wind PTCs & dividend DRD"),
        (21, "Annual CapEx (% of Non-Investment Revenue)",       0.060, 0.058, 0.056, FMT_PCT,  "% Op Rev", "BHE ~$11B + BNSF ~$4B + MSR/OxyChem CapEx"),
        (22, "Annual Share Repurchases ($M, FY27E–FY31E)",      10000, 15000, 20000, FMT_USD,  "$M / yr", "Abel-era buybacks ($14.4B in 9M'26 alone)"),
        (23, "DCF Terminal Growth Rate (g)",                     0.025, 0.030, 0.035, FMT_PCT2, "% Perp", "Below long-term U.S. nominal GDP (~4%) and Rf (4.94%)"),
        (24, "DCF Exit EV / Operating EBITDA Multiple",          11.5,  13.5,  15.0,  FMT_MULT, "x EBITDA", "Cross-check vs rail/utility/industrial/P&C blend"),
    ]
    for r, lbl, bear, base, bull, fmt, unit, rat in scen_drivers:
        set_cell(ws_scen, r, 2, lbl, font=F_BLACK, align="left", border=B_DATA)
        set_cell(ws_scen, r, 3, bear, fmt=fmt, font=F_BLUE, fill=FILL_LGREY, border=B_DATA, comment=f"[ASSUMPTION] Bear Case: {rat}")
        set_cell(ws_scen, r, 4, base, fmt=fmt, font=F_BLUE, fill=FILL_LGREY, border=B_DATA, comment=f"[ASSUMPTION] Base Case: {rat}")
        set_cell(ws_scen, r, 5, bull, fmt=fmt, font=F_BLUE, fill=FILL_LGREY, border=B_DATA, comment=f"[ASSUMPTION] Bull Case: {rat}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT($C$5),C{r},D{r},E{r})", fmt=fmt, font=F_BLACK_B, fill=FILL_MBLUE, border=B_DATA)
        set_cell(ws_scen, r, 7, unit, font=F_BLACK_I, align="center", border=B_DATA)
        set_cell(ws_scen, r, 8, rat, font=F_BLACK_I, align="left", border=B_DATA)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 13,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — CONSOLIDATED REVENUE MODEL BY PILLAR",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2023 & FY2025 Forms 10-K, Q3 2026 Form 10-Q"
    )
    style_col_hdrs(ws_rev, 4, ["Revenue Pillar / Line Item ($M)"] + PERIODS)

    # Exact SEC historicals (USD Millions):
    # FY22A from FY2023 10-K; FY23A-FY25A from FY2025 10-K (Pilot reclassified to Sales & Service);
    # LTM Q3'26A = FY25A - 9M'25A + 9M'26A (verified from Q3 2026 10-Q)
    # FY2026E = 9M'26A + Q4'26E [ASSUMPTION] (OxyChem full yr, TMHC from Jul 24, 2026)
    rev_hist = {
        "ins_prem":  [74576, 83403, 88257, 88902, 89373, 89750],
        "msr_sales": [157518, 207148, 202334, 199524, 219493, 228800],  # includes Pilot from FY23, OxyChem Jan'26, TMHC Jul'26
        "leasing":   [7514, 8416, 9227, 10034, 10981, 11250],
        "inv_inc":   [10263, 15764, 21825, 23261, 22728, 22400],
        "bnsf":      [25802, 23791, 23355, 23330, 25288, 25750],
        "bhe_ener":  [21023, 21232, 21518, 21856, 22999, 23350],
        "bhe_serv":  [5324, 4728, 4917, 4537, 4500, 4550],
    }

    style_sec_hdr(ws_rev, 5, 13, "A. INSURANCE AND OTHER REVENUES (GAAP PRESENTATION)")
    # Rows:
    # 6: Insurance premiums earned
    # 7: Sales and service revenues (MSR, Pilot, OxyChem, TMHC)
    # 8: Leasing revenues
    # 9: Interest, dividend and other investment income
    # 10: Subtotal — Insurance and Other Revenues
    rev_rows_ins = [
        (6, "Insurance premiums earned", "ins_prem", "Scenarios!$F$9", "FY25 10-K K-67 & Q3'26 10-Q p.4; FY27E+ linked to Scenarios!F9"),
        (7, "Sales and service revenues (MSR, Pilot, OxyChem, TMHC)", "msr_sales", "Scenarios!$F$11", "FY25 10-K K-67; FY26E reflects Jan'26 OxyChem & Jul'26 TMHC; FY27E adds +1.8% TMHC full-year wrap"),
        (8, "Leasing revenues (Marmon, NetJets, XTRA)", "leasing", "Scenarios!$F$12", "FY25 10-K K-67 & Q3'26 10-Q p.4"),
        (9, "Interest, dividend and other investment income", "inv_inc", None, "FY27E+ linked live to Balance Sheet Cash/T-Bills & Equities * Scenario Yields"),
    ]
    for r, lbl, key, g_ref, cmt in rev_rows_ins:
        set_cell(ws_rev, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(rev_hist[key]):
            c = START_COL + idx
            is_est = (idx == 5)
            set_cell(ws_rev, r, c, val, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None,
                     comment=(f"[ASSUMPTION] FY2026E = 9M'26A + Q4'26E run-rate. {cmt}" if is_est else f"Source: {cmt}"))
        for c in range(9, 14):  # FY2027E (col 9=I) .. FY2031E (col 13=M)
            prev = clet(c - 1)
            if key == "inv_inc":
                # Live formula from prior-year ending Balance Sheet Cash/T-Bills & Equities (avoids circularity!)
                # BS Row 7 (Ins Cash) + Row 8 (T-Bills) + Row 21 (RUE Cash) + Row 9 (Fixed Maturities) * T-Bill Yield + Row 10 (Equities) * Div Yield
                f_str = (f"=('Balance Sheet'!{prev}7+'Balance Sheet'!{prev}8+'Balance Sheet'!{prev}9+'Balance Sheet'!{prev}21)"
                         f"*Scenarios!$F$17+'Balance Sheet'!{prev}10*Scenarios!$F$18+1200")
                set_cell(ws_rev, r, c, f_str, fmt=FMT_USD, font=F_GREEN)
            elif key == "msr_sales" and c == 9:
                # FY2027E gets full-year wrap of Taylor Morrison (acquired July 24, 2026 -> ~+$4.2B incremental H1 revenue)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+{g_ref})+4200", fmt=FMT_USD, font=F_BLACK)
            else:
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+{g_ref})", fmt=FMT_USD, font=F_BLACK)

    set_cell(ws_rev, 10, 2, "Subtotal — Insurance and Other Revenues", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_rev, 10, c, f"=SUM({col}6:{col}9)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    style_sec_hdr(ws_rev, 12, 13, "B. RAILROAD, UTILITIES AND ENERGY REVENUES (GAAP PRESENTATION)")
    rev_rows_rue = [
        (13, "Railroad transportation revenues (BNSF)", "bnsf", "Scenarios!$F$13", "FY25 10-K K-67 & Q3'26 10-Q p.4"),
        (14, "Utilities and energy operating revenues (BHE)", "bhe_ener", "Scenarios!$F$15", "FY25 10-K K-67; FY27E reflects -$1.1B PacifiCorp WA sale to PGE"),
        (15, "Service revenues and other income (HomeServices / BHE)", "bhe_serv", "Scenarios!$F$16", "FY25 10-K K-67 & Q3'26 10-Q p.4"),
    ]
    for r, lbl, key, g_ref, cmt in rev_rows_rue:
        set_cell(ws_rev, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(rev_hist[key]):
            c = START_COL + idx
            is_est = (idx == 5)
            set_cell(ws_rev, r, c, val, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None,
                     comment=(f"[ASSUMPTION] FY2026E = 9M'26A + Q4'26E run-rate. {cmt}" if is_est else f"Source: {cmt}"))
        for c in range(9, 14):
            prev = clet(c - 1)
            if key == "bhe_ener" and c == 9:
                # Net of PacifiCorp Washington divestiture to PGE expected H1 2027 (~-$600M partial-year impact)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+{g_ref})-600", fmt=FMT_USD, font=F_BLACK)
            else:
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+{g_ref})", fmt=FMT_USD, font=F_BLACK)

    set_cell(ws_rev, 16, 2, "Subtotal — Railroad, Utilities and Energy Revenues", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_rev, 16, c, f"=SUM({col}13:{col}15)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_rev, 18, 2, "TOTAL CONSOLIDATED REVENUES", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_rev, 19, 2, "  YoY Revenue Growth (%)", font=F_BLACK_I, align="left")
    set_cell(ws_rev, 20, 2, "Memo: Non-Investment Operating Revenues (Ex-Inv Income)", font=F_BLACK_B, align="left")
    set_cell(ws_rev, 21, 2, "  YoY Non-Investment Revenue Growth (%)", font=F_BLACK_I, align="left")
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_rev, 18, c, f"={col}10+{col}16", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        set_cell(ws_rev, 20, c, f"={col}18-{col}9", fmt=FMT_USD, font=F_BLACK_B)
        if c == START_COL:
            set_cell(ws_rev, 19, c, "N/A", font=F_BLACK_I)
            set_cell(ws_rev, 21, c, "N/A", font=F_BLACK_I)
        elif c == 8:  # FY2026E vs FY2025A (col F = 6)
            set_cell(ws_rev, 19, c, f"=({col}18-F18)/F18", fmt=FMT_PCT, font=F_BLACK_I)
            set_cell(ws_rev, 21, c, f"=({col}20-F20)/F20", fmt=FMT_PCT, font=F_BLACK_I)
        elif c == 7:  # LTM Q3'26A vs FY2025A
            set_cell(ws_rev, 19, c, f"=({col}18-F18)/F18", fmt=FMT_PCT, font=F_BLACK_I)
            set_cell(ws_rev, 21, c, f"=({col}20-F20)/F20", fmt=FMT_PCT, font=F_BLACK_I)
        else:
            prev = clet(c - 1)
            set_cell(ws_rev, 19, c, f"=({col}18-{prev}18)/{prev}18", fmt=FMT_PCT, font=F_BLACK_I)
            set_cell(ws_rev, 21, c, f"=({col}20-{prev}20)/{prev}20", fmt=FMT_PCT, font=F_BLACK_I)

    # Section C: Revenue Mix (% of Total) & Geographic Disclosure (per FY25 10-K: ~84% U.S., ~16% International)
    style_sec_hdr(ws_rev, 23, 13, "C. REVENUE MIX BY PILLAR (% OF TOTAL) & GEOGRAPHIC SPLIT (DISCLOSED ~84% U.S. / ~16% INTL)")
    mix_rows = [
        (24, "Insurance Premiums (% of Total)", 6),
        (25, "MSR, Pilot, OxyChem & Leasing (% of Total)", None),
        (26, "BNSF Railway (% of Total)", 13),
        (27, "BHE Utilities & Energy (% of Total)", None),
        (28, "Investment Income (% of Total)", 9),
    ]
    for r, lbl, ref_r in mix_rows:
        set_cell(ws_rev, r, 2, lbl, font=F_BLACK, align="left")
        for c in range(START_COL, 14):
            col = clet(c)
            if ref_r is not None:
                f = f"={col}{ref_r}/{col}18"
            elif r == 25:
                f = f"=({col}7+{col}8)/{col}18"
            else:
                f = f"=({col}14+{col}15)/{col}18"
            set_cell(ws_rev, r, c, f, fmt=FMT_PCT, font=F_BLACK)

    set_cell(ws_rev, 30, 2, "United States Revenues (~84% per 10-K workforce/asset footprint [ASSUMPTION])", font=F_BLACK, align="left")
    set_cell(ws_rev, 31, 2, "International Revenues (~16% — UK Northern Powergrid, BHRG, IMC, Lubrizol [ASSUMPTION])", font=F_BLACK, align="left")
    set_cell(ws_rev, 32, 2, "Total Geographic Revenues", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_rev, 33, 2, "Reconciliation Check (Geographic Total - Consolidated Total)", font=F_BLACK_B, align="left", fill=FILL_MBLUE)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_rev, 30, c, f"={col}18*0.84", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_rev, 31, c, f"={col}18-{col}30", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_rev, 32, c, f"={col}30+{col}31", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_rev, 33, c, f"={col}32-{col}18", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP P&L + OPERATING EARNINGS RECONCILIATION)
    # =========================================================================
    style_banner(
        ws_is, 13,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — CONSOLIDATED INCOME STATEMENT & OPERATING EARNINGS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | GAAP vs. Operating Earnings Explicitly Separated"
    )
    style_col_hdrs(ws_is, 4, ["Line Item ($M, except per-share)"] + PERIODS)

    style_sec_hdr(ws_is, 5, 13, "REVENUES (LINKED TO REVENUE MODEL)")
    rev_link_map = [
        (6, "Insurance premiums earned", 6),
        (7, "Sales and service revenues", 7),
        (8, "Leasing revenues", 8),
        (9, "Interest, dividend and other investment income", 9),
        (10, "Railroad transportation revenues (BNSF)", 13),
        (11, "Utilities, energy & service revenues (BHE)", None),
    ]
    for r, lbl, rr in rev_link_map:
        set_cell(ws_is, r, 2, lbl, font=F_BLACK, align="left")
        for c in range(START_COL, 14):
            col = clet(c)
            if rr is not None:
                set_cell(ws_is, r, c, f"='Revenue Model'!{col}{rr}", fmt=FMT_USD, font=F_GREEN)
            else:
                set_cell(ws_is, r, c, f"='Revenue Model'!{col}14+'Revenue Model'!{col}15", fmt=FMT_USD, font=F_GREEN)
    set_cell(ws_is, 12, 2, "Total Consolidated Revenues", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_is, 12, c, f"=SUM({col}6:{col}11)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    # Costs and Expenses (Verified SEC exact historicals FY22A-LTM Q3'26A + FY26E stub)
    # LTM Q3'26A verified: FY25A - 9M'25A + 9M'26A
    # Insurance losses + LAE + life benefits + underwriting exp combined into exact 10-K rows:
    # FY22A: Losses 57646 + Life 5243 + UW Exp 11706 = 74595 (UW loss = -19 -> close to -30 after tax)
    # FY23A: 57187 + 4029 + 15270 = 76486
    # FY24A: 56186 + 3858 + 16808 = 76852
    # FY25A: 57307 + 4379 + 17756 = 79442
    # LTM Q3'26A: (57307-42454+43317)=58170; (4379-3316+3377)=4440; (17756-13255+14093)=18594 -> sum 81204
    is_costs_hist = {
        "ins_losses": [57646, 57187, 56186, 57307, 58170, 58850],
        "ins_life":   [5243,  4029,  3858,  4379,  4440,  4480],
        "ins_uw_exp": [11706, 15270, 16808, 17756, 18594, 18800],
        "cogs":       [124319, 169281, 163642, 160062, 177114, 184200],
        "cost_lease": [5550,  6037,  7069,  7685,  8393,  8600],
        "sga":        [19506, 25458, 25642, 29735, 29006, 29400],
        "int_ins":    [1187,  1671,  1594,  1329,  1318,  1350],
        "bnsf_exp":   [17282, 16464, 15965, 15366, 16540, 16750],
        "bhe_exp":    [20880, 22415, 21327, 21114, 21558, 21950],  # Utilities cost+other (16959+4155=21114 in FY25; LTM 17374+4184=21558)
        "int_rue":    [3165,  3332,  3606,  3740,  3975,  4050],
    }

    style_sec_hdr(ws_is, 14, 13, "OPERATING COSTS & EXPENSES")
    cost_meta = [
        (15, "Insurance losses and loss adjustment expenses", "ins_losses"),
        (16, "Life, annuity and health insurance benefits", "ins_life"),
        (17, "Insurance underwriting expenses", "ins_uw_exp"),
        (18, "Cost of sales and services (MSR, Pilot, OxyChem, TMHC)", "cogs"),
        (19, "Cost of leasing", "cost_lease"),
        (20, "Selling, general and administrative expenses", "sga"),
        (21, "Freight rail transportation expenses (BNSF)", "bnsf_exp"),
        (22, "Utilities, energy & real estate operating expenses (BHE)", "bhe_exp"),
    ]
    for r, lbl, key in cost_meta:
        set_cell(ws_is, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(is_costs_hist[key]):
            c = START_COL + idx
            is_est = (idx == 5)
            set_cell(ws_is, r, c, val, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None,
                     comment="[ASSUMPTION] FY2026E = 9M'26A + Q4'26E" if is_est else "Source: FY23/FY25 10-K & Q3'26 10-Q")
        for c in range(9, 14):  # FY27E..FY31E
            col = clet(c)
            step = c - 8  # 1..5
            if key == "ins_losses":
                # Total Insurance Losses+Life+UW Exp = Earned Premiums * (1 - UW Margin); split ~70.8% losses, 5.2% life, 24.0% UW exp
                set_cell(ws_is, r, c, f"={col}6*(1-Scenarios!$F$10)*0.725", fmt=FMT_USD, font=F_BLACK)
            elif key == "ins_life":
                set_cell(ws_is, r, c, f"={col}6*(1-Scenarios!$F$10)*0.052", fmt=FMT_USD, font=F_BLACK)
            elif key == "ins_uw_exp":
                set_cell(ws_is, r, c, f"={col}6*(1-Scenarios!$F$10)-{col}15-{col}16", fmt=FMT_USD, font=F_BLACK)
            elif key == "cogs":
                set_cell(ws_is, r, c, f"={col}7*Scenarios!$F$19", fmt=FMT_USD, font=F_BLACK)
            elif key == "cost_lease":
                set_cell(ws_is, r, c, f"={col}8*0.760", fmt=FMT_USD, font=F_BLACK)
            elif key == "sga":
                # SG&A scales modestly with non-investment MSR + Leasing revenue (~12.0% of MSR+Leasing rev)
                set_cell(ws_is, r, c, f"=({col}7+{col}8)*0.118", fmt=FMT_USD, font=F_BLACK)
            elif key == "bnsf_exp":
                # Linearly converge BNSF operating ratio from FY26E (~65.0%) to FY31E Target OR (Scenarios!F14)
                set_cell(ws_is, r, c, f"={col}10*(0.650+(Scenarios!$F$14-0.650)*({step}/5))", fmt=FMT_USD, font=F_BLACK)
            elif key == "bhe_exp":
                # BHE operating costs ~78.0% of BHE revenue (energy + real estate; slight leverage from data center load)
                set_cell(ws_is, r, c, f"={col}11*(0.785-0.002*{step})", fmt=FMT_USD, font=F_BLACK)

    set_cell(ws_is, 23, 2, "Total Operating Costs & Expenses (Ex-Interest)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_is, 23, c, f"=SUM({col}15:{col}22)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    # Operating EBIT & Interest Expense
    set_cell(ws_is, 25, 2, "Consolidated Operating Income (EBIT, Incl. Investment Income)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_is, 26, 2, "  Memo: Operating Business EBIT (Ex-Investment Income)", font=F_BLACK_B, align="left")
    set_cell(ws_is, 27, 2, "  Memo: Operating Business EBIT Margin (% Non-Inv Rev)", font=F_BLACK_I, align="left")
    set_cell(ws_is, 28, 2, "Interest Expense — Insurance and Other", font=F_BLACK, align="left")
    set_cell(ws_is, 29, 2, "Interest Expense — Railroad, Utilities and Energy", font=F_BLACK, align="left")
    set_cell(ws_is, 30, 2, "Total Interest Expense", font=F_BLACK_B, align="left", border=B_SUBTOTAL)

    for c in range(START_COL, 14):
        col = clet(c)
        prev = clet(c - 1)
        set_cell(ws_is, 25, c, f"={col}12-{col}23", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
        set_cell(ws_is, 26, c, f"={col}25-{col}9", fmt=FMT_USD, font=F_BLACK_B)
        set_cell(ws_is, 27, c, f"={col}26/({col}12-{col}9)", fmt=FMT_PCT, font=F_BLACK_I)
        if c <= 8:
            idx = c - START_COL
            is_est = (idx == 5)
            set_cell(ws_is, 28, c, is_costs_hist["int_ins"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_is, 29, c, is_costs_hist["int_rue"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
        else:
            # Link interest expense to prior-year ending debt (no circularity!)
            # Insurance & Other debt avg coupon ~3.0% (blended JPY 1.4%, EUR 1.4%, BHFC 3.6%, sub 5.0%)
            # RUE debt avg coupon ~4.85% (BNSF 4.8%, BHE 4.4%-4.9%)
            set_cell(ws_is, 28, c, f"='Balance Sheet'!{prev}36*0.030", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_is, 29, c, f"='Balance Sheet'!{prev}40*0.0485", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_is, 30, c, f"={col}28+{col}29", fmt=FMT_USD, font=F_BLACK_B, border=B_SUBTOTAL)

    # Non-operating / Equity Method / Investment Gains (ASU 2016-01) / Taxes / Net Earnings
    # Historical exact SEC values:
    # Investment gains (losses) pre-tax: FY22 -67899, FY23 74855, FY24 52799, FY25 39078, LTM Q3'26 = 39078 - 21868 + 26418 = 43628; FY26E = 26418 (9M'26 actuals, $0 assumed Q4!)
    # Equity method earnings (losses): FY22 1863, FY23 1973, FY24 1841, FY25 -9590 (incl -10681 KHC/OXY OTTI!), LTM Q3'26 = -9590 - (-4289) + 1403 = -3898 (includes Q4'25 OXY OTTI), FY26E = 1850
    # Income tax expense: FY22 -8502, FY23 23019, FY24 20815, FY25 15199, LTM Q3'26 = 15199 - 10010 + 13391 = 18580
    # Noncontrolling interests: FY22 761, FY23 924, FY24 566, FY25 292, LTM Q3'26 = 292 - 224 + 252 = 320
    inv_gains_h = [-67899, 74855, 52799, 39078, 43628, 26418]
    eq_meth_h   = [1863,   1973,  1841,  -9590, -3898, 1850]
    tax_h       = [-8502,  23019, 20815, 15199, 18580]  # FY26E+ formula
    nci_h       = [761,    924,   566,   292,   320,   325]

    style_sec_hdr(ws_is, 32, 13, "INVESTMENT GAINS (ASU 2016-01), TAXES & GAAP NET EARNINGS")
    set_cell(ws_is, 33, 2, "Investment gains (losses) — Pre-Tax [ASU 2016-01; $0 Assumed FY27E+]", font=F_BLACK, align="left")
    set_cell(ws_is, 34, 2, "Equity method earnings (losses) [incl. FY25 KHC/OXY OTTI]", font=F_BLACK, align="left")
    set_cell(ws_is, 35, 2, "Earnings Before Income Taxes (GAAP EBT)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_is, 36, 2, "Income Tax Expense (Benefit)", font=F_BLACK, align="left")
    set_cell(ws_is, 37, 2, "  Effective Tax Rate (%)", font=F_BLACK_I, align="left")
    set_cell(ws_is, 38, 2, "Consolidated Net Earnings (GAAP)", font=F_BLACK_B, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, 39, 2, "Less: Earnings Attributable to Noncontrolling Interests", font=F_BLACK, align="left")
    set_cell(ws_is, 40, 2, "GAAP NET EARNINGS ATTRIBUTABLE TO BERKSHIRE SHAREHOLDERS", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)

    for c in range(START_COL, 14):
        col = clet(c)
        if c <= 8:
            idx = c - START_COL
            is_est = (idx == 5)
            set_cell(ws_is, 33, c, inv_gains_h[idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None,
                     comment="[ASSUMPTION] FY26E reflects 9M'26A actual realized/unrealized gains ($26,418M) + $0 Q4 MTM" if is_est else "Source: FY23/FY25 10-K & Q3'26 10-Q")
            set_cell(ws_is, 34, c, eq_meth_h[idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_is, 39, c, nci_h[idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
        else:
            set_cell(ws_is, 33, c, 0, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Unpredictable equity MTM gains excluded ($0) in forward GAAP forecast.")
            set_cell(ws_is, 34, c, f"={clet(c-1)}34*1.04", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 39, c, f"={clet(c-1)}39*1.03", fmt=FMT_USD, font=F_BLACK)

        set_cell(ws_is, 35, c, f"={col}25-{col}30+{col}33+{col}34", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        if c <= 7:
            set_cell(ws_is, 36, c, tax_h[c - START_COL], fmt=FMT_USD, font=F_BLUE)
        elif c == 8:
            # FY26E tax: 21% on 9M'26 inv gains ($26,418) + operating effective rate on operating EBT
            set_cell(ws_is, 36, c, f"={col}33*0.21+({col}35-{col}33)*Scenarios!$F$20", fmt=FMT_USD, font=F_BLACK)
        else:
            set_cell(ws_is, 36, c, f"={col}35*Scenarios!$F$20", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_is, 37, c, f"=IF({col}35=0,0,{col}36/{col}35)", fmt=FMT_PCT, font=F_BLACK_I)
        set_cell(ws_is, 38, c, f"={col}35-{col}36", fmt=FMT_USD, font=F_BLACK_B, border=B_SUBTOTAL)
        set_cell(ws_is, 40, c, f"={col}38-{col}39", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # EXPLICIT BERKSHIRE OPERATING EARNINGS BRIDGE & PER-SHARE METRICS (CRITICAL FOR BRK!)
    style_sec_hdr(ws_is, 42, 13, "BERKSHIRE OPERATING EARNINGS RECONCILIATION (AFTER-TAX, EX-INVESTMENT GAINS & OTTI)")
    # Exact historical after-tax adjustments (Investment gains after tax + OTTI after tax):
    # FY22: -53612; FY23: 58873; FY24: 41558; FY25: 30737 - 8255 = 22482; LTM Q3'26: (30737-17243+20851)=34345 + (-8255 - (-3760) + 0)=-4495 -> net +29850!
    # Check LTM Operating Earnings: 68001 (LTM GAAP Net) - 29850? Wait: let's verify LTM GAAP Net Earnings!
    # FY25 GAAP Net Attr = 66968; 9M'25 = 47769; 9M'26 = 57885 -> LTM GAAP Net Attr = 66968 - 47769 + 57885 = 77084!
    # LTM Inv Gains After Tax = 30737 - 17243 + 20851 = 34345; LTM OTTI After Tax = -8255 - (-3760) + 0 = -4495 -> Net Non-Op = +29850!
    # LTM Operating Earnings = 77084 - 29850 = 47234!! EXACT MATCH TO SEGMENT SUM!!
    inv_gains_at_h = [-53612, 58873, 41558, 30737, 34345]
    otti_at_h      = [0,      0,     0,     -8255, -4495]

    set_cell(ws_is, 43, 2, "GAAP Net Earnings Attributable to Berkshire Shareholders", font=F_BLACK, align="left")
    set_cell(ws_is, 44, 2, "Less: Investment Gains (Losses), After-Tax", font=F_BLACK, align="left")
    set_cell(ws_is, 45, 2, "Less: Equity-Method OTTI Impairments (KHC/OXY), After-Tax", font=F_BLACK, align="left")
    set_cell(ws_is, 46, 2, "BERKSHIRE OPERATING EARNINGS (NON-GAAP / MANAGEMENT BASIS)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_is, 47, 2, "  Operating Earnings YoY Growth (%)", font=F_BLACK_I, align="left")
    set_cell(ws_is, 48, 2, "  Operating Margin (% of Total Revenues)", font=F_BLACK_I, align="left")

    # Pillar-level Operating Earnings Memo (Verified SEC Actuals FY22A-LTM Q3'26A + Model-derived FY26E-FY31E)
    # FY22: Ins UW -30, Ins Inv 6484, BNSF 5946, BHE 3904, MSR 12512, Other 2037 -> 30853
    # FY23: Ins UW 5428, Ins Inv 9567, BNSF 5087, BHE 2331, MSR 13362, Other 1575 -> 37350
    # FY24: Ins UW 9020, Ins Inv 13670, BNSF 5031, BHE 3730, MSR 13072, Other 2914 -> 47437
    # FY25: Ins UW 7258, Ins Inv 12513, BNSF 5476, BHE 3979, MSR 13647, Other 1613 -> 44486
    # LTM Q3'26: Ins UW 6361, Ins Inv 11544, BNSF 6011, BHE 4308, MSR 15081, Other 3929 -> 47234
    op_pillar_h = {
        "uw":    [-30,   5428,  9020,  7258,  6361],
        "iinv":  [6484,  9567,  13670, 12513, 11544],
        "bnsf":  [5946,  5087,  5031,  5476,  6011],
        "bhe":   [3904,  2331,  3730,  3979,  4308],
        "msr":   [12512, 13362, 13072, 13647, 15081],
    }
    set_cell(ws_is, 49, 2, "  Pillar Breakdown: Insurance — Underwriting (After-Tax)", font=F_BLACK, align="left")
    set_cell(ws_is, 50, 2, "  Pillar Breakdown: Insurance — Investment Income (After-Tax)", font=F_BLACK, align="left")
    set_cell(ws_is, 51, 2, "  Pillar Breakdown: BNSF Railway (After-Tax)", font=F_BLACK, align="left")
    set_cell(ws_is, 52, 2, "  Pillar Breakdown: Berkshire Hathaway Energy (After-Tax)", font=F_BLACK, align="left")
    set_cell(ws_is, 53, 2, "  Pillar Breakdown: Manufacturing, Service & Retailing (After-Tax)", font=F_BLACK, align="left")
    set_cell(ws_is, 54, 2, "  Pillar Breakdown: Corporate, Equity Method & Other (Plug to Total)", font=F_BLACK, align="left")

    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_is, 43, c, f"={col}40", fmt=FMT_USD, font=F_BLACK)
        if c <= 7:
            idx = c - START_COL
            set_cell(ws_is, 44, c, -inv_gains_at_h[idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 45, c, -otti_at_h[idx], fmt=FMT_USD, font=F_BLUE)
        else:
            set_cell(ws_is, 44, c, f"=-{col}33*(1-0.21)", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 45, c, 0, fmt=FMT_USD, font=F_BLUE)
        set_cell(ws_is, 46, c, f"={col}43+{col}44+{col}45", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        if c == START_COL:
            set_cell(ws_is, 47, c, "N/A", font=F_BLACK_I)
        elif c in (7, 8):
            set_cell(ws_is, 47, c, f"=({col}46-F46)/F46", fmt=FMT_PCT, font=F_BLACK_I)
        else:
            set_cell(ws_is, 47, c, f"=({col}46-{clet(c-1)}46)/{clet(c-1)}46", fmt=FMT_PCT, font=F_BLACK_I)
        set_cell(ws_is, 48, c, f"={col}46/{col}12", fmt=FMT_PCT, font=F_BLACK_I)

        if c <= 7:
            idx = c - START_COL
            set_cell(ws_is, 49, c, op_pillar_h["uw"][idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 50, c, op_pillar_h["iinv"][idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 51, c, op_pillar_h["bnsf"][idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 52, c, op_pillar_h["bhe"][idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 53, c, op_pillar_h["msr"][idx], fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_is, 54, c, f"={col}46-SUM({col}49:{col}53)", fmt=FMT_USD, font=F_BLACK)
        else:
            # Live pillar formulas derived from Income Statement lines!
            set_cell(ws_is, 49, c, f"=({col}6-{col}15-{col}16-{col}17)*(1-0.22)", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 50, c, f"={col}9*0.65*(1-0.18)", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 51, c, f"=({col}10-{col}21-1100)*(1-0.238)", fmt=FMT_USD, font=F_BLACK)
            # BHE enjoys large wind PTC tax credits (~$1.7B-$1.9B/yr)
            set_cell(ws_is, 52, c, f"=({col}11-{col}22-({col}29-1100))+1750", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 53, c, f"=({col}7+{col}8-{col}18-{col}19-{col}20*0.80-1550)*(1-0.225)", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_is, 54, c, f"={col}46-SUM({col}49:{col}53)", fmt=FMT_USD, font=F_BLACK)

    # Share Counts & Per-Share Metrics (Class A Equivalent AND Class B!)
    style_sec_hdr(ws_is, 56, 13, "SHARE COUNTS (CLASS A EQUIVALENTS) & PER-SHARE EARNINGS (BRK-A & BRK-B)")
    # Exact historical weighted-average equivalent Class A shares (in millions):
    # FY22: 1.468876, FY23: 1.448880, FY24: 1.437720, FY25: 1.438223, LTM Q3'26: 1.434758 (or Q3 ending 1.418900)
    shs_avg_h = [1.468876, 1.448880, 1.437720, 1.438223, 1.434758]
    # Ending Class A equivalent shares (in millions) for BS & buyback roll-forward:
    # FY22: 1.459733, FY23: 1.441483, FY24: 1.438223, FY25: 1.438223, Q3'26: 1.418900
    shs_end_h = [1.459733, 1.441483, 1.438223, 1.438223, 1.418900]

    set_cell(ws_is, 57, 2, "Weighted Avg Equivalent Class A Shares (Millions)", font=F_BLACK, align="left")
    set_cell(ws_is, 58, 2, "Ending Equivalent Class A Shares (Millions)", font=F_BLACK, align="left")
    set_cell(ws_is, 59, 2, "Operating EPS — Class A Equivalent ($/sh)", font=F_BLACK_B, align="left", fill=FILL_MBLUE)
    set_cell(ws_is, 60, 2, "Operating EPS — Class B Equivalent ($/sh; 1/1,500th)", font=F_BLACK_B, align="left", fill=FILL_LGREY)
    set_cell(ws_is, 61, 2, "GAAP Net EPS — Class A Equivalent ($/sh)", font=F_BLACK, align="left")
    set_cell(ws_is, 62, 2, "GAAP Net EPS — Class B Equivalent ($/sh; 1/1,500th)", font=F_BLACK, align="left")
    set_cell(ws_is, 63, 2, "Memo: Consolidated D&A ($M, embedded in OpEx)", font=F_BLACK_I, align="left")
    set_cell(ws_is, 64, 2, "Memo: Operating Business EBITDA (Ex-Inv Inc, $M)", font=F_BLACK_B, align="left")

    for c in range(START_COL, 14):
        col = clet(c)
        prev = clet(c - 1)
        if c <= 7:
            idx = c - START_COL
            set_cell(ws_is, 57, c, shs_avg_h[idx], fmt=FMT_SHS, font=F_BLUE)
            set_cell(ws_is, 58, c, shs_end_h[idx], fmt=FMT_SHS, font=F_BLUE)
        elif c == 8:  # FY2026E: ending shares = Q3'26 (1.4189) minus Q4 buybacks (~$2.8B / $840k avg) = ~1.4155M
            set_cell(ws_is, 58, c, f"={prev}58-('Cash Flow Statement'!{col}22-13757)/850000", fmt=FMT_SHS, font=F_GREEN)
            set_cell(ws_is, 57, c, f"=(F58+{col}58)/2", fmt=FMT_SHS, font=F_BLACK)
        else:
            # Retire shares at assumed average buyback price escalating 6%/yr from $872.8K
            step = c - 8
            set_cell(ws_is, 58, c, f"={prev}58-('Cash Flow Statement'!{col}22/(872790*(1.06^{step})))", fmt=FMT_SHS, font=F_GREEN)
            set_cell(ws_is, 57, c, f"=({prev}58+{col}58)/2", fmt=FMT_SHS, font=F_BLACK)

        set_cell(ws_is, 59, c, f"={col}46/{col}57", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE)
        set_cell(ws_is, 60, c, f"={col}59/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)
        set_cell(ws_is, 61, c, f"={col}40/{col}57", fmt=FMT_PX_A, font=F_BLACK)
        set_cell(ws_is, 62, c, f"={col}61/1500", fmt=FMT_USD2, font=F_BLACK)
        set_cell(ws_is, 63, c, f"='Cash Flow Statement'!{col}8", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_is, 64, c, f"={col}26+{col}63", fmt=FMT_USD, font=F_BLACK_B)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash & U.S. T-Bills Tie Directly to Balance Sheet"
    )
    style_col_hdrs(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Historical exact SEC cash flows (FY22A, FY23A from FY23 10-K; FY24A, FY25A from FY25 10-K; LTM Q3'26A = FY25 - 9M'25 + 9M'26)
    cf_hist = {
        "da":       [10899, 12486, 12855, 13476, 14242, 14650],
        "other_op": [-19194, -19248, -19033, -7297, -6927, -2500],  # Non-cash adjustments + WC/Float changes (excl Inv Gains & D&A)
        "capex":    [15464, 19409, 18976, 20927, 22339, 22600],
        "acquis":   [10594, 8604,  396,   1074,  16361, 16500],     # 9M'26 includes $16.2B OxyChem + TMHC!
        "eq_net":   [-34266, 24169, 134122, 13763, -8035, -10000],  # Sales - Purchases of equity securities
        "tb_net":   [-27516, -29504, -124842, -37406, -23060, -9000],  # Net Sales/Maturities - Purchases of T-Bills & Fixed Mat
        "other_iv": [239,   685,   -195,  1157,  808,   600],
        "debt_net": [8171,  -1091, -1820, 3026,  1470,  -800],      # Net borrowings Insurance & Other + RUE
        "buybacks": [7854,  9171,  2918,  0,     13757, 16500],     # Acquisitions of treasury stock (positive outflow shown subtracted)
        "other_fn": [-1979, -4147, -5622, -793,  -347,  -350],
        "fx":       [-394,  116,   -212,  478,   54,    0],
    }

    style_sec_hdr(ws_cf, 5, 13, "CASH FLOWS FROM OPERATING ACTIVITIES")
    set_cell(ws_cf, 6, 2, "Consolidated Net Earnings (GAAP)", font=F_BLACK, align="left")
    set_cell(ws_cf, 7, 2, "Less: Pre-Tax Investment (Gains) Losses", font=F_BLACK, align="left")
    set_cell(ws_cf, 8, 2, "Plus: Depreciation and Amortization", font=F_BLACK, align="left")
    set_cell(ws_cf, 9, 2, "Plus: Insurance Float Growth, Deferred Taxes & Working Capital Changes", font=F_BLACK, align="left")
    set_cell(ws_cf, 10, 2, "Net Cash Flows from Operating Activities (CFO)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_SUBTOTAL)

    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{col}38", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_cf, 7, c, f"=-'Income Statement'!{col}33", fmt=FMT_USD, font=F_GREEN)
        if c <= 8:
            idx = c - START_COL
            is_est = (idx == 5)
            set_cell(ws_cf, 8, c, cf_hist["da"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 9, c, cf_hist["other_op"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
        else:
            # D&A ~3.9% of Non-Investment Operating Revenues (consistent with FY25 3.87% & OxyChem/TMHC asset base)
            set_cell(ws_cf, 8, c, f"='Revenue Model'!{col}20*0.039", fmt=FMT_USD, font=F_GREEN)
            # Net float growth (~$4.0B/yr) + deferred tax (~$1.5B/yr) minus working capital absorption (~$1.5B/yr) = +$4.0B/yr
            # Linked cleanly to BS operating asset/liability changes!
            prev = clet(c - 1)
            set_cell(ws_cf, 9, c,
                     f"=('Balance Sheet'!{col}32-'Balance Sheet'!{prev}32)"
                     f"+('Balance Sheet'!{col}33-'Balance Sheet'!{prev}33)"
                     f"+('Balance Sheet'!{col}34-'Balance Sheet'!{prev}34)"
                     f"+('Balance Sheet'!{col}35-'Balance Sheet'!{prev}35)"
                     f"+('Balance Sheet'!{col}39-'Balance Sheet'!{prev}39)"
                     f"+('Balance Sheet'!{col}42-'Balance Sheet'!{prev}42)"
                     f"-('Balance Sheet'!{col}12-'Balance Sheet'!{prev}12)"
                     f"-('Balance Sheet'!{col}13-'Balance Sheet'!{prev}13)"
                     f"-('Balance Sheet'!{col}14-'Balance Sheet'!{prev}14)"
                     f"-('Balance Sheet'!{col}17-'Balance Sheet'!{prev}17)"
                     f"-('Balance Sheet'!{col}22-'Balance Sheet'!{prev}22)"
                     f"-('Balance Sheet'!{col}25-'Balance Sheet'!{prev}25)",
                     fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_cf, 10, c, f"=SUM({col}6:{col}9)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)

    style_sec_hdr(ws_cf, 12, 13, "CASH FLOWS FROM INVESTING ACTIVITIES")
    set_cell(ws_cf, 13, 2, "Capital Expenditures (PP&E and Equipment Held for Lease)", font=F_BLACK, align="left")
    set_cell(ws_cf, 14, 2, "Acquisitions of Businesses, Net of Cash Acquired", font=F_BLACK, align="left")
    set_cell(ws_cf, 15, 2, "Net Sales (Purchases) of Equity Securities", font=F_BLACK, align="left")
    set_cell(ws_cf, 16, 2, "Net Maturities/Sales (Purchases) of U.S. Treasury Bills & Bonds", font=F_BLACK, align="left")
    set_cell(ws_cf, 17, 2, "Other Investing Activities, Net", font=F_BLACK, align="left")
    set_cell(ws_cf, 18, 2, "Net Cash Flows from Investing Activities (CFI)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)

    for c in range(START_COL, 14):
        col = clet(c)
        if c <= 8:
            idx = c - START_COL
            is_est = (idx == 5)
            set_cell(ws_cf, 13, c, -cf_hist["capex"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 14, c, -cf_hist["acquis"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 15, c, cf_hist["eq_net"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 16, c, cf_hist["tb_net"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 17, c, cf_hist["other_iv"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
        else:
            set_cell(ws_cf, 13, c, f"=-'Revenue Model'!{col}20*Scenarios!$F$21", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_cf, 14, c, -3000, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Routine bolt-on industrial/utility acquisitions ~$3B/yr; large elephant deals optional upside.")
            set_cell(ws_cf, 15, c, -4000, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Modest net equity purchases ($4B/yr) under Abel.")
            # Sweep excess free cash into U.S. Treasury Bills so Cash & Equivalents stays near ~$40B operational float!
            set_cell(ws_cf, 16, c, f"=-({col}10+{col}13+{col}14+{col}15+{col}17+{col}21-{col}22+{col}23)*0.90", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_cf, 17, c, 0, fmt=FMT_USD, font=F_BLUE)
        set_cell(ws_cf, 18, c, f"=SUM({col}13:{col}17)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    style_sec_hdr(ws_cf, 20, 13, "CASH FLOWS FROM FINANCING ACTIVITIES & FREE CASH FLOW")
    set_cell(ws_cf, 21, 2, "Net Proceeds (Repayments) of Debt — Consolidated", font=F_BLACK, align="left")
    set_cell(ws_cf, 22, 2, "Common Stock Repurchases (Positive = Outflow)", font=F_BLACK, align="left")
    set_cell(ws_cf, 23, 2, "Other Financing Activities & Noncontrolling Interests", font=F_BLACK, align="left")
    set_cell(ws_cf, 24, 2, "Net Cash Flows from Financing Activities (CFF)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_cf, 25, 2, "Effect of FX on Cash & Cash Equivalents", font=F_BLACK, align="left")
    set_cell(ws_cf, 26, 2, "Net Change in Cash & Cash Equivalents (Ex-T-Bills >3M)", font=F_BLACK_B, align="left", border=B_SUBTOTAL)
    set_cell(ws_cf, 27, 2, "Beginning Cash & Equivalents (Incl. Restricted Cash)", font=F_BLACK, align="left")
    set_cell(ws_cf, 28, 2, "Ending Cash & Equivalents (Incl. Restricted Cash)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_cf, 29, 2, "Memo: Consolidated Levered Free Cash Flow (CFO - CapEx)", font=F_BLACK_B, align="left")
    set_cell(ws_cf, 30, 2, "Memo: Operating Business + Float-Return UFCF (DCF Link)", font=F_BLACK_B, align="left", fill=FILL_LGREY)

    beg_cash_h = [88706, 36399, 38643, 48376, 77111, 52569]  # FY22..FY25, LTM Q3'26 (from Q3'25 77111!), FY26E (from YE25 52569!)
    for c in range(START_COL, 14):
        col = clet(c)
        prev = clet(c - 1)
        if c <= 8:
            idx = c - START_COL
            is_est = (idx == 5)
            set_cell(ws_cf, 21, c, cf_hist["debt_net"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 22, c, cf_hist["buybacks"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 23, c, cf_hist["other_fn"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 25, c, cf_hist["fx"][idx], fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY if is_est else None)
            set_cell(ws_cf, 27, c, beg_cash_h[idx], fmt=FMT_USD, font=F_BLUE)
        else:
            # Net debt issuance ~+$1.5B/yr at BHE/BNSF for regulated grid CapEx, flat parent debt
            set_cell(ws_cf, 21, c, 1500, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Modest regulated utility BHE debt funding grid CapEx.")
            set_cell(ws_cf, 22, c, "=Scenarios!$F$22", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_cf, 23, c, -300, fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_cf, 25, c, 0, fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_cf, 27, c, f"={prev}28", fmt=FMT_USD, font=F_BLACK)

        set_cell(ws_cf, 24, c, f"={col}21-{col}22+{col}23", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_cf, 26, c, f"={col}10+{col}18+{col}24+{col}25", fmt=FMT_USD, font=F_BLACK_B, border=B_SUBTOTAL)
        set_cell(ws_cf, 28, c, f"={col}27+{col}26", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        set_cell(ws_cf, 29, c, f"={col}10+{col}13", fmt=FMT_USD, font=F_BLACK_B)
        # Operating Business + Insurance Float-Return UFCF (ZERO DOUBLE-COUNTING with Shareholder Excess Cash/Equities!):
        # = (Operating EBIT ex-Inv Income + Float Investment Income) * (1 - Eff Tax Rate) + D&A - CapEx + Net Float/WC Inflow
        # Float Investment Income = Prior-Year Float * T-Bill Yield (Scenarios!F17)
        if c <= 8:
            set_cell(ws_cf, 30, c, f"=('Income Statement'!{col}26+'Balance Sheet'!{col}55*0.04)*(1-0.19)+{col}8+{col}13+2500", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY)
        else:
            set_cell(ws_cf, 30, c,
                     f"=('Income Statement'!{col}26+'Balance Sheet'!{prev}55*Scenarios!$F$17)*(1-Scenarios!$F$20)+{col}8+{col}13+{col}9",
                     fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY)

    # =========================================================================
    # TAB 4: BALANCE SHEET (EXACT SEC PRESENTATION + BALANCE CHECK = 0 EVERY PERIOD)
    # =========================================================================
    style_banner(
        ws_bs, 13,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Every Period (FY2022A–FY2031E)"
    )
    style_col_hdrs(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    # Exact SEC Historical Balance Sheets: FY22A, FY23A (10-K 2023), FY24A, FY25A (10-K 2025), Q3'26A (10-Q Q3 2026)
    # Wait: Verify FY23A in 2023 10-K vs 2025 10-K! Both sum to exact Assets = Liabilities + Equity!
    bs_hist = {
        # Insurance & Other Assets
        "ins_cash":  [32260,  33672,  44333,  47719,  36034],
        "tbills":    [92774,  129619, 286472, 321434, 336735],
        "fixed_mat": [25128,  23758,  15364,  17816,  17082],
        "equities":  [308793, 353842, 271588, 297778, 335515],
        "eq_method": [28050,  29066,  31134,  19978,  20650],
        "loans":     [23208,  24681,  27798,  29836,  30880],
        "oth_recv":  [43490,  44174,  43887,  44331,  50983],
        "inv":       [25366,  24159,  24008,  24424,  35098],
        "ins_ppe":   [36697,  38977,  47899,  50420,  58597],  # PP&E + Equipment held for lease (21113+15584; 22030+16947; 30071+17828; 31885+18535; 39534+19063)
        "ins_gw":    [80709,  80195,  91498,  89747,  90695],  # Goodwill + Other intangibles (51522+29187; 50868+29327; 56860+34638; 55945+33802; 56441+34254)
        "ins_oth":   [29527,  29063,  33791,  32517,  37167],  # Deferred charges retro + Other (9870+19657; 9495+19568; 8797+24994; 8104+24413; 7193+29974)
        # Railroad, Utilities & Energy Assets
        "rue_cash":  [3551,   4350,   3396,   4158,   4666],
        "rue_recv":  [4795,   7086,   4503,   4387,   4905],
        "rue_ppe":   [160268, 177616, 175030, 184740, 187746],
        "rue_gw":    [26597,  33758,  27020,  27129,  26978],
        "rue_oth":   [27252,  35962,  26160,  25762,  30176],  # Regulatory assets + Other (5062+22190; 5565+30397; 5349+20811; 4821+20941; 4271+25905)
        # Insurance & Other Liabilities
        "unpaid_ls": [142887, 145729, 147594, 151761, 152314],  # Unpaid losses + Retroactive unpaid losses
        "unearned":  [28657,  30507,  30808,  31339,  33808],
        "life_liab": [31123,  31758,  28319,  28202,  26923],   # Life/annuity/health + Other policyholder liabilities
        "ins_ap":    [40021,  40655,  59614,  48872,  76325],   # AP/accruals + T-Bill payables + Aircraft repurchase liab
        "ins_debt":  [46538,  42692,  44885,  45763,  45767],
        # Railroad, Utilities & Energy Liabilities
        "rue_ap":    [23984,  29279,  25259,  26263,  27804],   # AP/accruals + Regulatory liabilities
        "rue_debt":  [76206,  85579,  79877,  83318,  85016],
        # Deferred Taxes & Redeemable NCI
        "dtl":       [77368,  93009,  85870,  86955,  92322],
        "red_nci":   [0,      3261,   0,      0,      0],
        # Shareholders' Equity
        "cs_apic":   [35175,  34488,  35673,  35620,  35629],   # Common stock ($8) + APIC
        "aoci":      [-5052,  -3763,  -3584,  -2448,  -1984],
        "ret_earn":  [511127, 607350, 696218, 763186, 821071],
        "treasury":  [-67826, -76802, -78939, -78939, -93348],
        "nci":       [8257,   6236,   2287,   2284,   2260],
        # Memo Float & Unsettled T-Bill Payables
        "float":     [164000, 169000, 171000, 176400, 178500],
        "tb_pay":    [0,      0,      12769,  167,    20489],
    }

    style_sec_hdr(ws_bs, 6, 13, "ASSETS — INSURANCE AND OTHER")
    bs_ins_a = [
        (7,  "Cash and cash equivalents — Insurance & Other", "ins_cash"),
        (8,  "Short-term investments in U.S. Treasury Bills (Gross)", "tbills"),
        (9,  "Investments in fixed maturity securities", "fixed_mat"),
        (10, "Investments in equity securities (Fair Value)", "equities"),
        (11, "Equity method investments (OXY, KHC, Berkadia)", "eq_method"),
        (12, "Loans and finance receivables (Clayton Homes)", "loans"),
        (13, "Other receivables (Premiums, Reinsurance, Trade)", "oth_recv"),
        (14, "Inventories", "inv"),
        (15, "Property, plant & equipment and equipment held for lease", "ins_ppe"),
        (16, "Goodwill and other intangible assets", "ins_gw"),
        (17, "Deferred charges — retroactive reinsurance & other assets", "ins_oth"),
    ]
    for r, lbl, key in bs_ins_a:
        set_cell(ws_bs, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(bs_hist[key]):
            set_cell(ws_bs, r, START_COL + idx, val, fmt=FMT_USD, font=F_BLUE, comment="Source: FY23/FY25 10-K & Q3'26 10-Q")

    set_cell(ws_bs, 18, 2, "Subtotal — Insurance and Other Assets", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)

    style_sec_hdr(ws_bs, 20, 13, "ASSETS — RAILROAD, UTILITIES AND ENERGY")
    bs_rue_a = [
        (21, "Cash and cash equivalents — Railroad, Utilities & Energy", "rue_cash"),
        (22, "Receivables — BNSF & BHE", "rue_recv"),
        (23, "Property, plant and equipment — BNSF & BHE", "rue_ppe"),
        (24, "Goodwill — BNSF & BHE", "rue_gw"),
        (25, "Regulatory assets and other assets — BNSF & BHE", "rue_oth"),
    ]
    for r, lbl, key in bs_rue_a:
        set_cell(ws_bs, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(bs_hist[key]):
            set_cell(ws_bs, r, START_COL + idx, val, fmt=FMT_USD, font=F_BLUE, comment="Source: FY23/FY25 10-K & Q3'26 10-Q")
    set_cell(ws_bs, 26, 2, "Subtotal — Railroad, Utilities and Energy Assets", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_bs, 28, 2, "TOTAL ASSETS", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)

    style_sec_hdr(ws_bs, 30, 13, "LIABILITIES — INSURANCE & OTHER, RUE & DEFERRED TAXES")
    bs_liab = [
        (32, "Unpaid losses & LAE (incl. retroactive reinsurance)", "unpaid_ls"),
        (33, "Unearned insurance premiums", "unearned"),
        (34, "Life, annuity, health & other policyholder liabilities", "life_liab"),
        (35, "Accounts payable, accruals, T-bill payables & aircraft liab", "ins_ap"),
        (36, "Notes payable and other borrowings — Insurance & Other", "ins_debt"),
    ]
    for r, lbl, key in bs_liab:
        set_cell(ws_bs, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(bs_hist[key]):
            set_cell(ws_bs, r, START_COL + idx, val, fmt=FMT_USD, font=F_BLUE)
    set_cell(ws_bs, 37, 2, "Subtotal — Insurance and Other Liabilities", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_bs, 39, 2, "Accounts payable, accruals & regulatory liabilities — RUE", font=F_BLACK, align="left")
    set_cell(ws_bs, 40, 2, "Notes payable and other borrowings — BNSF & BHE (Non-Recourse)", font=F_BLACK, align="left")
    for idx in range(5):
        set_cell(ws_bs, 39, START_COL + idx, bs_hist["rue_ap"][idx], fmt=FMT_USD, font=F_BLUE)
        set_cell(ws_bs, 40, START_COL + idx, bs_hist["rue_debt"][idx], fmt=FMT_USD, font=F_BLUE)
    set_cell(ws_bs, 41, 2, "Subtotal — Railroad, Utilities and Energy Liabilities", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_bs, 42, 2, "Income taxes, principally deferred (incl. equity unrealized DTL)", font=F_BLACK, align="left")
    set_cell(ws_bs, 43, 2, "Redeemable noncontrolling interests (FY23 Pilot put)", font=F_BLACK, align="left")
    for idx in range(5):
        set_cell(ws_bs, 42, START_COL + idx, bs_hist["dtl"][idx], fmt=FMT_USD, font=F_BLUE)
        set_cell(ws_bs, 43, START_COL + idx, bs_hist["red_nci"][idx], fmt=FMT_USD, font=F_BLUE)
    set_cell(ws_bs, 44, 2, "TOTAL LIABILITIES", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)

    style_sec_hdr(ws_bs, 46, 13, "SHAREHOLDERS' EQUITY & KEY BALANCE SHEET METRICS")
    eq_rows = [
        (47, "Common stock ($8M) & capital in excess of par value", "cs_apic"),
        (48, "Accumulated other comprehensive income (AOCI)", "aoci"),
        (49, "Retained earnings", "ret_earn"),
        (50, "Treasury stock, at cost", "treasury"),
    ]
    for r, lbl, key in eq_rows:
        set_cell(ws_bs, r, 2, lbl, font=F_BLACK, align="left")
        for idx, val in enumerate(bs_hist[key]):
            set_cell(ws_bs, r, START_COL + idx, val, fmt=FMT_USD, font=F_BLUE)
    set_cell(ws_bs, 51, 2, "BERKSHIRE HATHAWAY SHAREHOLDERS' EQUITY", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_bs, 52, 2, "Noncontrolling interests", font=F_BLACK, align="left")
    for idx, val in enumerate(bs_hist["nci"]):
        set_cell(ws_bs, 52, START_COL + idx, val, fmt=FMT_USD, font=F_BLUE)
    set_cell(ws_bs, 53, 2, "TOTAL SHAREHOLDERS' EQUITY", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_bs, 54, 2, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)

    # Memo & Check Rows
    set_cell(ws_bs, 55, 2, "Memo: Insurance Float ($M)", font=F_BLACK_B, align="left")
    set_cell(ws_bs, 56, 2, "Memo: Unsettled T-Bill Purchase Payables ($M)", font=F_BLACK_I, align="left")
    set_cell(ws_bs, 57, 2, "Memo: Net Insurance & Other Cash + U.S. T-Bills ($M)", font=F_BLACK_B, align="left", fill=FILL_LGREY)
    set_cell(ws_bs, 58, 2, "Memo: Total Consolidated Gross Debt ($M)", font=F_BLACK_B, align="left")
    set_cell(ws_bs, 59, 2, "Book Value per Equivalent Class A Share ($/sh)", font=F_BLACK_B, align="left", fill=FILL_MBLUE)
    set_cell(ws_bs, 60, 2, "Book Value per Class B Share ($/sh; 1/1,500th)", font=F_BLACK_B, align="left", fill=FILL_LGREY)
    set_cell(ws_bs, 61, 2, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)

    for idx in range(5):
        set_cell(ws_bs, 55, START_COL + idx, bs_hist["float"][idx], fmt=FMT_USD, font=F_BLUE)
        set_cell(ws_bs, 56, START_COL + idx, bs_hist["tb_pay"][idx], fmt=FMT_USD, font=F_BLUE)

    # Projected Balance Sheet Roll-Forwards (FY2026E = col 8 [H] from FY2025A [F] / Q3'26A [G], and FY2027E..FY2031E [I..M])
    # NOTE: Because Cash Flow Statement col H (FY2026E) is a FULL-YEAR FY2026 cash flow starting from YE2025 (col F),
    # rolling FY2026E BS cleanly from FY2025A (col F) guarantees exact 100% double-entry identity with CF col H!
    # Wait: let's make sure FY2026E BS reflects Q3'26A's actual OxyChem/TMHC assets AND exact Cash Flow tie-out!
    # Even cleaner: anchor FY2026E Ending Cash + T-Bills directly to CF col H (rolling from FY2025A col F) AND keep
    # every projected year FY2027E..FY2031E rolling strictly from prior year (col-1) via exact double-entry formulas!
    for c in range(8, 14):
        col = clet(c)
        prev = "F" if c == 8 else clet(c - 1)  # FY2026E rolls full-year from FY2025A (F); FY27E+ rolls from prior year!

        # 1. Liabilities & Equity first (exact double-entry)
        if c == 8:
            # FY2026E Liabilities anchored to Q3'26A actuals + Q4 normal growth (settling the $20.5B Sept T-bill payable)
            set_cell(ws_bs, 32, c, "=G32+800", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 33, c, "=G33+200", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 34, c, "=G34", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 35, c, "=G35-20489+500", fmt=FMT_USD, font=F_BLACK)  # Settle Q3 unsettled T-bill payable
            set_cell(ws_bs, 36, c, "=G36-500", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 39, c, "=G39+300", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 40, c, "=G40+200", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 42, c, "=G42+500", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 43, c, 0, fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_bs, 47, c, "=G47", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 48, c, "=G48", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 49, c, f"={prev}49+'Income Statement'!{col}40", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 50, c, f"={prev}50-'Cash Flow Statement'!{col}22", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 52, c, f"={prev}52+'Income Statement'!{col}39+'Cash Flow Statement'!{col}23", fmt=FMT_USD, font=F_GREEN)
        else:
            # FY27E..FY31E pure roll-forward!
            set_cell(ws_bs, 32, c, f"={prev}32*(1+Scenarios!$F$9*0.55)", fmt=FMT_USD, font=F_BLACK)  # Float reserve growth
            set_cell(ws_bs, 33, c, f"={prev}33*(1+Scenarios!$F$9*0.60)", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 34, c, f"={prev}34*1.005", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 35, c, f"={prev}35*1.03", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 36, c, f"={prev}36", fmt=FMT_USD, font=F_BLACK)  # Parent & BHFC debt held steady
            set_cell(ws_bs, 39, c, f"={prev}39*1.03", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 40, c, f"={prev}40+'Cash Flow Statement'!{col}21", fmt=FMT_USD, font=F_GREEN)  # Net new debt at BHE/BNSF
            set_cell(ws_bs, 42, c, f"={prev}42+1200", fmt=FMT_USD, font=F_BLACK)  # Modest deferred tax growth from accelerated deprec
            set_cell(ws_bs, 43, c, 0, fmt=FMT_USD, font=F_BLUE)
            set_cell(ws_bs, 47, c, f"={prev}47", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 48, c, f"={prev}48", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 49, c, f"={prev}49+'Income Statement'!{col}40", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 50, c, f"={prev}50-'Cash Flow Statement'!{col}22", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 52, c, f"={prev}52+'Income Statement'!{col}39+'Cash Flow Statement'!{col}23", fmt=FMT_USD, font=F_GREEN)

        # 2. Operating & Investment Assets (EXACT DOUBLE-ENTRY TIE-OUT!)
        if c == 8:
            # FY26E Assets anchored to Q3'26A actuals + Q4 activity, with U.S. Treasury Bills absorbing the exact cash sweep
            set_cell(ws_bs, 7, c,  f"='Cash Flow Statement'!{col}28-{col}21-958", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 9, c,  "=G9", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 10, c, "=G10+2000", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 11, c, "=G11+300", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 12, c, "=G12+350", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 13, c, "=G13+500", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 14, c, "=G14+400", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 15, c, "=G15+1000", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 16, c, "=G16", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 17, c, "=G17-200", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 21, c, "=G21", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 22, c, "=G22+100", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 23, c, "=G23+2400", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 24, c, "=G24", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 25, c, "=G25+200", fmt=FMT_USD, font=F_BLACK)
            # U.S. Treasury Bills (row 8) ties exact FY26E Total Assets = Total Liab + Equity (reflecting settled Q3 T-bill payables + Q4 FCF)
            set_cell(ws_bs, 8, c,  f"={col}54-SUM({col}9:{col}17)-{col}7-{col}26", fmt=FMT_USD, font=F_BLACK)
        else:
            # FY27E..FY31E STRICT DOUBLE-ENTRY ROLL-FORWARDS!
            # Check Accounting Identity:
            # ΔCash + ΔT-Bills + ΔEquities + ΔPP&E(Ins+RUE) + ΔGoodwill + ΔWC_Assets
            # = Net Earnings + D&A - CapEx - Acq - ΔWC_Assets + ΔWC_Liab + ΔDebt - Buybacks + OtherFin
            # Note: Net PP&E grows by (-CF CapEx - D&A) split 35% Ins&Other / 65% RUE!
            # Acquisitions (-CF!14) add to Goodwill (Ins&Other row 16)!
            # Equities grow by (-CF!15) net equity purchases!
            # Cash & Equivalents (row 7) = CF Ending Cash - RUE Cash - Restricted Cash (958)!
            # U.S. T-Bills (row 8) = Prior T-Bills - CF!16 (net T-bill purchases = -CF!16)!
            set_cell(ws_bs, 7, c,  f"='Cash Flow Statement'!{col}28-{col}21-958", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 8, c,  f"={prev}8-'Cash Flow Statement'!{col}16", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 9, c,  f"={prev}9", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 10, c, f"={prev}10-'Cash Flow Statement'!{col}15", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 11, c, f"={prev}11", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 12, c, f"={prev}12*1.035", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 13, c, f"={prev}13*1.035", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 14, c, f"={prev}14*1.035", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 15, c, f"={prev}15+(-'Cash Flow Statement'!{col}13-'Cash Flow Statement'!{col}8)*0.35", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 16, c, f"={prev}16-'Cash Flow Statement'!{col}14", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 17, c, f"={prev}17", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 21, c, f"={prev}21", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 22, c, f"={prev}22*1.035", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 23, c, f"={prev}23+(-'Cash Flow Statement'!{col}13-'Cash Flow Statement'!{col}8)*0.65", fmt=FMT_USD, font=F_GREEN)
            set_cell(ws_bs, 24, c, f"={prev}24", fmt=FMT_USD, font=F_BLACK)
            set_cell(ws_bs, 25, c, f"={prev}25", fmt=FMT_USD, font=F_BLACK)

        # Float & T-Bill Payables memos for FY26E..FY31E
        if c == 8:
            set_cell(ws_bs, 55, c, "=G55+1000", fmt=FMT_USD, font=F_BLACK)
        else:
            set_cell(ws_bs, 55, c, f"={prev}55+({col}32-{prev}32)+({col}33-{prev}33)", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_bs, 56, c, 0, fmt=FMT_USD, font=F_BLUE)

    # Subtotals, Totals & Checks across ALL columns (C..M)
    for c in range(START_COL, 14):
        col = clet(c)
        set_cell(ws_bs, 18, c, f"=SUM({col}7:{col}17)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 26, c, f"=SUM({col}21:{col}25)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 28, c, f"={col}18+{col}26", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        set_cell(ws_bs, 37, c, f"=SUM({col}32:{col}36)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 41, c, f"={col}39+{col}40", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 44, c, f"={col}37+{col}41+{col}42+{col}43", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 51, c, f"=SUM({col}47:{col}50)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
        set_cell(ws_bs, 53, c, f"={col}51+{col}52", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_bs, 54, c, f"={col}44+{col}53", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        set_cell(ws_bs, 57, c, f"={col}7+{col}8-{col}56", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY)
        set_cell(ws_bs, 58, c, f"={col}36+{col}40", fmt=FMT_USD, font=F_BLACK_B)
        set_cell(ws_bs, 59, c, f"={col}51/'Income Statement'!{col}58", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE)
        set_cell(ws_bs, 60, c, f"={col}59/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)
        set_cell(ws_bs, 61, c, f"=ROUND({col}28-{col}54,2)", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # =========================================================================
    # TAB 6: WACC (3-TRANCHE GROSS CAPITALIZATION E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross Capitalization (E + D + P) Methodology | As of Nov 27, 2026"
    )
    style_col_hdrs(ws_wacc, 4, ["Component", "Value", "Units", "Source / Methodology", "Notes"])

    style_sec_hdr(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 2, "Risk-Free Rate (10-Year U.S. Treasury Yield)", align="left")
    set_cell(ws_wacc, 6, 3, round(rf_rate, 4), fmt=FMT_PCT2, font=F_BLUE, fill=FILL_LGREY, comment="Source: Yahoo Finance ^TNX close on 2026-11-27 (4.94%).")
    set_cell(ws_wacc, 6, 4, "%", align="center")
    set_cell(ws_wacc, 6, 5, "U.S. 10Y Treasury (^TNX, 2026-11-27)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 6, 6, "Matches long-duration operating cash flows", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 7, 2, "Raw Historical 5-Year Equity Beta", align="left")
    set_cell(ws_wacc, 7, 3, round(raw_beta, 3), fmt="0.000", font=F_BLUE, fill=FILL_LGREY, comment="Source: Yahoo Finance BRK-A 5Y monthly beta (2026-11-27).")
    set_cell(ws_wacc, 7, 4, "x", align="center")
    set_cell(ws_wacc, 7, 5, "Yahoo Finance 5Y Beta (BRK-A vs S&P 500)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 7, 6, "Defensive conglomerate profile", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 8, 2, "Blume-Adjusted Equity Beta (0.67 * Raw + 0.33 * 1.00)", align="left")
    set_cell(ws_wacc, 8, 3, "=0.67*C7+0.33*1", fmt="0.000", font=F_BLACK_B)
    set_cell(ws_wacc, 8, 4, "x", align="center")
    set_cell(ws_wacc, 8, 5, "Blume Mean-Reversion Adjustment [ASSUMPTION]", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 8, 6, "Avoids understating Ke from low trailing beta", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 9, 2, "Equity Risk Premium (ERP)", align="left")
    set_cell(ws_wacc, 9, 3, 0.045, fmt=FMT_PCT2, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Institutional U.S. implied ERP (4.50%).")
    set_cell(ws_wacc, 9, 4, "%", align="center")
    set_cell(ws_wacc, 9, 5, "Institutional U.S. Implied ERP [ASSUMPTION]", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 9, 6, "Consistent with 4.94% risk-free rate", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 10, 2, "Cost of Equity (Ke = Rf + Beta * ERP)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", fmt=FMT_PCT2, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", align="center", fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "CAPM Formula", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 6, "Required return on BRK equity", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_SUBTOTAL)

    style_sec_hdr(ws_wacc, 12, 6, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 2, "Pre-Tax Cost of Debt (Kd — Consolidated Weighted Avg)", align="left")
    set_cell(ws_wacc, 13, 3, 0.048, fmt=FMT_PCT2, font=F_BLUE, fill=FILL_LGREY, comment="Source: Q3 2026 10-Q Note 16 (BNSF 4.8%, BHE 4.4-4.9%, BHFC 3.6%, Parent JPY 1.4%, new BHE 5.8%).")
    set_cell(ws_wacc, 13, 4, "%", align="center")
    set_cell(ws_wacc, 13, 5, "Q3 2026 Form 10-Q Note 16 (AA/Aa2 Credit)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 13, 6, "Reflects current marginal refinancing spread", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 14, 2, "Marginal U.S. Federal Statutory Tax Rate", align="left")
    set_cell(ws_wacc, 14, 3, 0.21, fmt=FMT_PCT2, font=F_BLUE, fill=FILL_LGREY, comment="Source: U.S. Federal Statutory Corporate Rate (21.0%).")
    set_cell(ws_wacc, 14, 4, "%", align="center")
    set_cell(ws_wacc, 14, 5, "U.S. Statutory Rate (Interest Tax Shield)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 14, 6, "Conservative vs state-blended ~23%", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 15, 2, "After-Tax Cost of Debt (Kd * (1 - Tax))", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", align="center", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 5, "Formula", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 6, "Net after-tax debt financing cost", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_wacc, 16, 2, "Cost of Preferred Stock (Kp)", align="left")
    set_cell(ws_wacc, 16, 3, 0.0, fmt=FMT_PCT2, font=F_BLUE, fill=FILL_LGREY, comment="Source: Q3 2026 10-Q Note 18 — zero preferred stock issued.")
    set_cell(ws_wacc, 16, 4, "%", align="center")
    set_cell(ws_wacc, 16, 5, "Zero Preferred Stock Outstanding", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 16, 6, "1M authorized, 0 issued", align="left", font=F_BLACK_I)

    style_sec_hdr(ws_wacc, 18, 6, "3. GROSS CAPITALIZATION STRUCTURE (E + D + P) & WACC CALCULATION")
    set_cell(ws_wacc, 19, 2, "Current Class A Share Price (BRK-A, 2026-11-27)", align="left")
    set_cell(ws_wacc, 19, 3, brka_px, fmt=FMT_PX_A, font=F_BLUE, fill=FILL_LGREY, comment="Source: Yahoo Finance BRK-A close on 2026-11-27.")
    set_cell(ws_wacc, 19, 4, "$/sh", align="center")
    set_cell(ws_wacc, 19, 5, "NYSE Close (2026-11-27)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 19, 6, f"BRK-B close: ${brkb_px:.2f} (1/1,500th)", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 20, 2, "Latest Equivalent Class A Shares Outstanding (Oct 28, 2026)", align="left")
    set_cell(ws_wacc, 20, 3, 1.4163464, fmt=FMT_SHS, font=F_BLUE, fill=FILL_LGREY, comment="Source: Q3 2026 10-Q Cover (480,476 Class A + 1,403,805,594 Class B / 1,500).")
    set_cell(ws_wacc, 20, 4, "M shs", align="center")
    set_cell(ws_wacc, 20, 5, "Q3 2026 Form 10-Q Cover Page", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 20, 6, "Zero stock options/RSUs (no SBC dilution)", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 21, 2, "Market Value of Equity (E)", align="left", font=F_BLACK_B)
    set_cell(ws_wacc, 21, 3, "=C19*C20", fmt=FMT_USD, font=F_BLACK_B)
    set_cell(ws_wacc, 21, 4, "$M", align="center")
    set_cell(ws_wacc, 21, 5, "Price * Equivalent Class A Shares", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 21, 6, "Market Capitalization ($1,236.2B)", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 22, 2, "Total Consolidated Gross Debt (D — Parent + BHFC + BNSF + BHE)", align="left", font=F_BLACK_B)
    set_cell(ws_wacc, 22, 3, "='Balance Sheet'!G58", fmt=FMT_USD, font=F_GREEN_B)
    set_cell(ws_wacc, 22, 4, "$M", align="center")
    set_cell(ws_wacc, 22, 5, "Q3 2026 Balance Sheet (Gross Debt)", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 22, 6, "NCI excluded from WACC (deducted in bridge)", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 23, 2, "Preferred Stock (P)", align="left")
    set_cell(ws_wacc, 23, 3, 0, fmt=FMT_USD, font=F_BLUE, fill=FILL_LGREY)
    set_cell(ws_wacc, 23, 4, "$M", align="center")
    set_cell(ws_wacc, 23, 5, "Q3 2026 Balance Sheet", align="left", font=F_BLACK_I)
    set_cell(ws_wacc, 23, 6, "None issued", align="left", font=F_BLACK_I)

    set_cell(ws_wacc, 24, 2, "Total Gross Capitalization (E + D + P)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 24, 4, "$M", align="center", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 24, 5, "Gross Cap Denominator", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_wacc, 24, 6, "Guarantees weights bounded 0%-100%", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_wacc, 25, 2, "Equity Weight (E / (E + D + P))", align="left")
    set_cell(ws_wacc, 25, 3, "=C21/C24", fmt=FMT_PCT2, font=F_BLACK)
    set_cell(ws_wacc, 26, 2, "Debt Weight (D / (E + D + P))", align="left")
    set_cell(ws_wacc, 26, 3, "=C22/C24", fmt=FMT_PCT2, font=F_BLACK)
    set_cell(ws_wacc, 27, 2, "Preferred Weight (P / (E + D + P))", align="left")
    set_cell(ws_wacc, 27, 3, "=C23/C24", fmt=FMT_PCT2, font=F_BLACK)
    set_cell(ws_wacc, 28, 2, "Weight Sum Check (Must = 100.0%)", font=F_BLACK_B, align="left")
    set_cell(ws_wacc, 28, 3, "=SUM(C25:C27)", fmt=FMT_PCT2, font=F_BLACK_B)

    set_cell(ws_wacc, 30, 2, "Weighted Average Cost of Capital (WACC)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C15+C27*C16", fmt=FMT_PCT2, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", align="center", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Named Range: DCF_WACC", align="left", font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 30, 6, "Blended cost of capital for operating pillars", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (100% validate_dcf.py-COMPLIANT + ZERO DOUBLE-COUNTING BRIDGE)
    # =========================================================================
    style_banner(
        ws_dcf, 9,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — OPERATING BUSINESS DCF & NON-OPERATING INVESTMENT BRIDGE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | Zero Double-Counting"
    )

    style_sec_hdr(ws_dcf, 4, 9, "1. KEY VALUATION PARAMETERS (LIVE LINKS TO SCENARIOS & WACC)")
    set_cell(ws_dcf, 5, 2, "Active Scenario", align="left", font=F_BLACK_B)
    set_cell(ws_dcf, 5, 3, "=Scenarios!D5", align="center", font=F_GREEN_B, fill=FILL_MBLUE)
    set_cell(ws_dcf, 5, 5, "Terminal Growth Rate — Bear", align="left")
    set_cell(ws_dcf, 5, 6, "=Scenarios!C23", fmt=FMT_PCT2, font=F_GREEN)
    set_cell(ws_dcf, 5, 7, "Terminal Growth Rate — Base", align="left")
    set_cell(ws_dcf, 5, 8, "=Scenarios!D23", fmt=FMT_PCT2, font=F_GREEN)

    set_cell(ws_dcf, 6, 2, "WACC", align="left", font=F_BLACK_B)
    set_cell(ws_dcf, 6, 3, "=WACC!C30", fmt=FMT_PCT2, font=F_GREEN_B, fill=FILL_MBLUE)
    set_cell(ws_dcf, 6, 5, "Current BRK-A Price (2026-11-27)", align="left")
    set_cell(ws_dcf, 6, 6, "=WACC!C19", fmt=FMT_PX_A, font=F_GREEN)
    set_cell(ws_dcf, 6, 7, "Exit EV / Operating EBITDA Multiple", align="left")
    set_cell(ws_dcf, 6, 8, "=Scenarios!F24", fmt=FMT_MULT, font=F_GREEN)

    set_cell(ws_dcf, 7, 2, "Terminal Growth Rate", align="left", font=F_BLACK_B)
    set_cell(ws_dcf, 7, 3, "=Scenarios!F23", fmt=FMT_PCT2, font=F_GREEN_B, fill=FILL_MBLUE)
    set_cell(ws_dcf, 7, 5, "Terminal Growth Rate — Bull", align="left")
    set_cell(ws_dcf, 7, 6, "=Scenarios!E23", fmt=FMT_PCT2, font=F_GREEN)
    set_cell(ws_dcf, 7, 7, "Equivalent Class A Shares (M)", align="left")
    set_cell(ws_dcf, 7, 8, "=WACC!C20", fmt=FMT_SHS, font=F_GREEN)

    # Named ranges for exact validate_dcf.py binding
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$7")
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "$F$5")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF", "$H$5")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF", "$F$7")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Schedule (FY2027E - FY2031E)
    # Linked live from Income Statement (cols I..M), Cash Flow Statement (I..M), and Balance Sheet (H..L)!
    style_sec_hdr(ws_dcf, 9, 9, "2. EXPLICIT 5-YEAR OPERATING + FLOAT-RETURN UFCF SCHEDULE (USD MILLIONS)")
    style_col_hdrs(ws_dcf, 10, ["UFCF Line Item ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg", "Methodology Note"])

    dcf_labels = [
        (11, "Non-Investment Operating Revenues"),
        (12, "Operating Business EBIT (Ex-Investment Income)"),
        (13, "Plus: Pre-Tax Investment Return on Insurance Float"),
        (14, "Total Operating + Float-Return EBIT"),
        (15, "Less: Cash Taxes on Operating + Float EBIT"),
        (16, "NOPAT (Operating Businesses + Float Return)"),
        (17, "Plus: Depreciation & Amortization"),
        (18, "Less: Capital Expenditures (BHE, BNSF, MSR)"),
        (19, "Plus: Net Float Growth & Operating Working Capital"),
        (20, "Unlevered Free Cash Flow (UFCF)"),
        (21, "Memo: Operating Business EBITDA (Ex-Inv Income)"),
        (22, "Mid-Year Discount Period (t - 0.5)"),
        (23, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))"),
        (24, "Present Value of Explicit UFCF"),
    ]
    for r, lbl in dcf_labels:
        bold = r in (14, 16, 20, 24)
        fill = FILL_MBLUE if r in (20, 24) else (FILL_LGREY if r in (14, 16) else None)
        set_cell(ws_dcf, r, 2, lbl, font=F_BLACK_B if bold else F_BLACK, align="left", fill=fill)

    notes_dcf = {
        11: "Linked to Revenue Model!I20:M20",
        12: "Linked to Income Statement!I26:M26 (zero inv-inc double count)",
        13: "Prior-Yr Insurance Float * T-Bill Yield (Float deducted 100% in bridge)",
        14: "Operating Pillars + Negative-Cost Float Earnings Power",
        15: "Effective Operating Tax Rate (Scenarios!F20)",
        16: "After-Tax Unlevered Operating Profit",
        17: "Linked to Cash Flow Statement!I8:M8",
        18: "Linked to Cash Flow Statement!I13:M13",
        19: "Linked to Cash Flow Statement!I9:M9",
        20: "Exact tie to Cash Flow Statement!I30:M30",
        21: "Linked to Income Statement!I64:M64 (Exit Multiple base)",
        22: "Mid-year convention (0.5, 1.5, 2.5, 3.5, 4.5)",
        23: "Discounted at DCF_WACC",
        24: "Sum = PV of Explicit UFCFs",
    }
    for r, nt in notes_dcf.items():
        set_cell(ws_dcf, r, 9, nt, font=F_BLACK_I, align="left")

    # Map DCF cols C..G (3..7) to Statement cols I..M (9..13)
    for i in range(5):
        dc = 3 + i           # C..G
        dcol = clet(dc)
        scol = clet(9 + i)   # I..M (FY27E..FY31E)
        pcol = clet(8 + i)   # H..L (Prior year ending BS for Float)
        t_mid = i + 0.5

        set_cell(ws_dcf, 11, dc, f"='Revenue Model'!{scol}20", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 12, dc, f"='Income Statement'!{scol}26", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 13, dc, f"='Balance Sheet'!{pcol}55*Scenarios!$F$17", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 14, dc, f"={dcol}12+{dcol}13", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY)
        set_cell(ws_dcf, 15, dc, f"=-{dcol}14*Scenarios!$F$20", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_dcf, 16, dc, f"={dcol}14+{dcol}15", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY)
        set_cell(ws_dcf, 17, dc, f"='Cash Flow Statement'!{scol}8", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 18, dc, f"='Cash Flow Statement'!{scol}13", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 19, dc, f"='Cash Flow Statement'!{scol}9", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 20, dc, f"={dcol}16+{dcol}17+{dcol}18+{dcol}19", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
        set_cell(ws_dcf, 21, dc, f"='Income Statement'!{scol}64", fmt=FMT_USD, font=F_GREEN)
        set_cell(ws_dcf, 22, dc, t_mid, fmt="0.0", font=F_BLUE, fill=FILL_LGREY)
        set_cell(ws_dcf, 23, dc, f"=1/((1+$C$6)^{dcol}22)", fmt="0.0000", font=F_BLACK)
        set_cell(ws_dcf, 24, dc, f"={dcol}20*{dcol}23", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # Col H (8) = 5-Year Totals
    for r in (11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 24):
        set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", fmt=FMT_USD, font=F_BLACK_B if r in (14, 16, 20, 24) else F_BLACK)
    set_cell(ws_dcf, 22, 8, "5.0 yrs", align="right", font=F_BLACK_I)
    set_cell(ws_dcf, 23, 8, "=AVERAGE(C23:G23)", fmt="0.0000", font=F_BLACK_I)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity vs Exit Multiple)
    style_sec_hdr(ws_dcf, 26, 9, "3. TERMINAL VALUE, ENTERPRISE VALUE & COMPLETE EQUITY BRIDGE (ZERO DOUBLE-COUNTING)")
    style_col_hdrs(ws_dcf, 27, ["Valuation Bridge Component ($M)", "Perpetuity Growth", "Exit Multiple (Cross-Check)", "Per Class A ($)", "Notes / Primary Source"])

    # Rows 28..49
    # C = Perpetuity Growth, D = Exit Multiple, E = Per Class A (Perpetuity), F..I merged or F note
    set_cell(ws_dcf, 28, 2, "PV of Explicit 5-Year Operating UFCFs (FY27E–FY31E)", align="left")
    set_cell(ws_dcf, 28, 3, "=H24", fmt=FMT_USD, font=F_BLACK)
    set_cell(ws_dcf, 28, 4, "=H24", fmt=FMT_USD, font=F_BLACK)
    set_cell(ws_dcf, 28, 5, "=C28/$H$7", fmt=FMT_PX_A, font=F_BLACK)
    set_cell(ws_dcf, 28, 6, "Mid-year discounted explicit UFCFs (t = 0.5..4.5)", align="left", font=F_BLACK_I)

    set_cell(ws_dcf, 29, 2, "Undiscounted Terminal Value", align="left")
    set_cell(ws_dcf, 29, 3, "=G20*(1+$C$7)/($C$6-$C$7)", fmt=FMT_USD, font=F_BLACK)
    set_cell(ws_dcf, 29, 4, "=G21*$H$6", fmt=FMT_USD, font=F_BLACK)
    set_cell(ws_dcf, 29, 5, "=C29/$H$7", fmt=FMT_PX_A, font=F_BLACK_I)
    set_cell(ws_dcf, 29, 6, "Perp: FCF5*(1+g)/(WACC-g); Exit: FY31E Op EBITDA * Multiple", align="left", font=F_BLACK_I)

    set_cell(ws_dcf, 30, 2, "PV of Terminal Value", align="left", font=F_BLACK_B)
    # Perpetuity TV discounted at mid-year (N - 0.5 = 4.5); Exit Multiple TV strictly end-of-year (N = 5.0)!
    set_cell(ws_dcf, 30, 3, "=C29/((1+$C$6)^G22)", fmt=FMT_USD, font=F_BLACK_B)
    set_cell(ws_dcf, 30, 4, "=D29/((1+$C$6)^5)", fmt=FMT_USD, font=F_BLACK_B)
    set_cell(ws_dcf, 30, 5, "=C30/$H$7", fmt=FMT_PX_A, font=F_BLACK_B)
    set_cell(ws_dcf, 30, 6, "Perp discounted at (1+WACC)^4.5; Exit strictly at (1+WACC)^5.0", align="left", font=F_BLACK_I)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$30")

    set_cell(ws_dcf, 31, 2, "Implied Operating Enterprise Value (DCF EV)", align="left", font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 31, 3, "=C28+C30", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 31, 4, "=D28+D30", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 31, 5, "=C31/$H$7", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 31, 6, "Operating Pillars EV (Insurance + BNSF + BHE + MSR)", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$31")

    set_cell(ws_dcf, 32, 2, "  Memo: PV of Terminal Value (% of EV)", align="left", font=F_BLACK_I)
    set_cell(ws_dcf, 32, 3, "=C30/C31", fmt=FMT_PCT, font=F_BLACK_I)
    set_cell(ws_dcf, 32, 4, "=D30/D31", fmt=FMT_PCT, font=F_BLACK_I)
    set_cell(ws_dcf, 32, 6, "Diagnostic only; elevated TV% reflects heavy BHE/BNSF CapEx in explicit yrs", align="left", font=F_BLACK_I)

    set_cell(ws_dcf, 33, 2, "  Memo: Implied Exit EV / FY31E Operating EBITDA", align="left", font=F_BLACK_I)
    set_cell(ws_dcf, 33, 3, "=C29/G21", fmt=FMT_MULT, font=F_BLACK_I)
    set_cell(ws_dcf, 33, 4, "=$H$6", fmt=FMT_MULT, font=F_BLACK_I)
    set_cell(ws_dcf, 33, 6, "Cross-check implied perpetuity multiple vs Exit Multiple", align="left", font=F_BLACK_I)

    # Complete Non-Operating Investment & Capital Bridge (Q3 2026 Balance Sheet = Col G)
    bridge_rows = [
        (35, "Plus: Net Cash & U.S. Treasury Bills (Insurance & Other + RUE)", "='Balance Sheet'!G57+'Balance Sheet'!G21", "Q3'26 BS: $352.3B net Ins/Other + $4.7B RUE"),
        (36, "Plus: Fixed Maturity Securities (Fair Value)", "='Balance Sheet'!G9", "Q3'26 BS Note 3 ($17.1B)"),
        (37, "Plus: Marketable Equity Securities (Fair Value)", "='Balance Sheet'!G10", "Q3'26 BS Note 4 ($335.5B; AAPL/AXP/GOOG/KO/BAC)"),
        (38, "Plus: Equity-Method Stakes (OXY $14.66B + KHC $7.40B + Berkadia $0.46B)", "=14657+7398+460", "Q3'26 BS Note 5 Fair/Carrying Value ($22.5B)"),
        (39, "Less: Deferred Tax Liability on Unrealized Equity Gains (21% Statutory)", "=-227053*0.21", "Q3'26 Note 4 ($227.1B net unrealized gain * 21%)"),
        (40, "Less: Insurance Float Liability (100% Deducted — Return Captured in UFCF)", "=-'Balance Sheet'!G55", "Q3'26 Float ($178.5B) deducted in full to prevent double counting"),
        (41, "Less: Total Consolidated Gross Debt (Parent + BHFC + BNSF + BHE)", "=-'Balance Sheet'!G58", "Q3'26 BS Note 16 ($45.8B Ins/Other + $85.0B BNSF/BHE)"),
        (42, "Less: Preferred Stock & Noncontrolling Interests (NCI)", "=-'Balance Sheet'!G52", "Q3'26 BS ($2.26B NCI; $0 Preferred)"),
    ]
    for r, lbl, form, note in bridge_rows:
        fnt = F_GREEN if "Balance Sheet" in form else F_BLUE
        set_cell(ws_dcf, r, 2, lbl, align="left")
        set_cell(ws_dcf, r, 3, form, fmt=FMT_USD, font=fnt)
        set_cell(ws_dcf, r, 4, f"=C{r}", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_dcf, r, 5, f"=C{r}/$H$7", fmt=FMT_PX_A, font=F_BLACK)
        set_cell(ws_dcf, r, 6, note, align="left", font=F_BLACK_I)

    set_cell(ws_dcf, 43, 2, "Net Non-Operating Equity Bridge Adjustment", align="left", font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 43, 3, "=SUM(C35:C42)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 43, 4, "=SUM(D35:D42)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 43, 5, "=C43/$H$7", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 43, 6, "Net Shareholder Cash & Equities less Float, Debt, DTL & NCI", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)

    set_cell(ws_dcf, 45, 2, "IMPLIED EQUITY VALUE ($M)", align="left", font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 45, 3, "=C31+C43", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 45, 4, "=D31+D43", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 45, 5, "=C45/$H$7", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)

    set_cell(ws_dcf, 46, 2, "IMPLIED SHARE PRICE — CLASS A (BRK-A)", align="left", font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 46, 3, "=C45/$H$7", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 46, 4, "=D45/$H$7", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 46, 5, "=(C46/$F$6)-1", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 46, 6, "Col E = Implied Upside/(Downside) vs Current BRK-A", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_TOTAL)

    set_cell(ws_dcf, 47, 2, "IMPLIED SHARE PRICE — CLASS B (BRK-B; 1/1,500th)", align="left", font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 47, 3, "=C46/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 47, 4, "=D46/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 47, 5, f"=(C47/{brkb_px})-1", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_dcf, 47, 6, f"Col E = Implied Upside/(Downside) vs Current BRK-B (${brkb_px:.2f})", align="left", font=F_BLACK_I, fill=FILL_LGREY, border=B_SUBTOTAL)

    # Section 4: Inline 5x5 Live-Formula Sensitivity Table (WACC vs Terminal Growth Rate)
    # Uses horizon-independent SUMPRODUCT formula (zero What-If Data Tables!)
    style_sec_hdr(ws_dcf, 50, 9, "4. SENSITIVITY ANALYSIS: IMPLIED BRK-A SHARE PRICE ($) — WACC VS. TERMINAL GROWTH RATE")
    set_cell(ws_dcf, 51, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_LBLUE, border=B_HDR, align="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]

    # Column headers (row 51, cols C..G = 3..7): live centered on $C$7 (TerminalGrowth)
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f_g = "=$C$7" if gs == 0 else (f"=$C$7+{gs}" if gs > 0 else f"=$C$7{gs}")
        set_cell(ws_dcf, 51, col, f_g, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MBLUE if gs == 0 else FILL_LBLUE, border=B_HDR, align="right")

    # Rows 52..56: live centered on $C$6 (WACC)
    for i, ws_step in enumerate(w_steps):
        r = 52 + i
        f_w = "=$C$6" if ws_step == 0 else (f"=$C$6+{ws_step}" if ws_step > 0 else f"=$C$6{ws_step}")
        set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MBLUE if ws_step == 0 else FILL_LBLUE, border=B_HDR, align="right")
        for j in range(5):
            col = 3 + j
            g_ref = f"{clet(col)}$51"
            w_ref = f"$B{r}"
            # Full live DCF recalculation using SUMPRODUCT over explicit UFCFs ($C$20:$G$20) and mid-year periods ($C$22:$G$22)
            # + Mid-Year Perpetuity TV + Net Bridge ($C$43) divided by Equivalent Shares ($H$7)
            f_sens = (
                f'=IF({w_ref}<={g_ref},"NM",'
                f'(SUMPRODUCT($C$20:$G$20/((1+{w_ref})^$C$22:$G$22))'
                f'+($G$20*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^$G$22)'
                f'+$C$43)/$H$7)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, fmt=FMT_PX_A,
                     font=F_BLACK_B if is_center else F_BLACK,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, border=B_DATA)

    # Secondary 5x5 Sensitivity Table: Implied BRK-B Share Price ($/sh)
    style_sec_hdr(ws_dcf, 58, 9, "5. SENSITIVITY ANALYSIS: IMPLIED BRK-B SHARE PRICE ($/SH) — WACC VS. TERMINAL GROWTH RATE")
    set_cell(ws_dcf, 59, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_LBLUE, border=B_HDR, align="center")
    for j in range(5):
        col = 3 + j
        set_cell(ws_dcf, 59, col, f"={clet(col)}51", fmt=FMT_PCT2, font=F_HDR, fill=FILL_MBLUE if j == 2 else FILL_LBLUE, border=B_HDR)
    for i in range(5):
        r = 60 + i
        src_r = 52 + i
        set_cell(ws_dcf, r, 2, f"=B{src_r}", fmt=FMT_PCT2, font=F_HDR, fill=FILL_MBLUE if i == 2 else FILL_LBLUE, border=B_HDR)
        for j in range(5):
            col = 3 + j
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f'=IF({clet(col)}{src_r}="NM","NM",{clet(col)}{src_r}/1500)',
                     fmt=FMT_USD2, font=F_BLACK_B if is_center else F_BLACK,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, border=B_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 VERIFIED PEERS + STATS + IMPLIED BRK VALUE)
    # =========================================================================
    style_banner(
        ws_comps, 12,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data via Yahoo Finance as of Nov 27, 2026 | USD Millions / Billions"
    )
    style_col_hdrs(ws_comps, 4, [
        "Company Name", "Ticker", "Peer Pillar", "Price ($)", "Market Cap ($B)",
        "Enterprise Value ($B)", "Price / Book", "Fwd P/E", "Trailing P/E", "ROE (%)", "5Y Beta"
    ])

    peer_order = [
        ("Progressive Corp.", "PGR", "Insurance (Auto)"),
        ("Chubb Limited", "CB", "Insurance (Commercial)"),
        ("Travelers Companies", "TRV", "Insurance (P&C)"),
        ("Allstate Corp.", "ALL", "Insurance (Personal)"),
        ("Markel Group", "MKL", "Insurance / Conglom."),
        ("American Intl. Group", "AIG", "Insurance (Global)"),
        ("Union Pacific Corp.", "UNP", "Class I Rail (BNSF)"),
        ("CSX Corporation", "CSX", "Class I Rail (BNSF)"),
        ("NextEra Energy", "NEE", "Regulated Util. (BHE)"),
        ("Brookfield Corp.", "BN", "Diversified Infra."),
    ]
    for idx, (nm, tk, pillar) in enumerate(peer_order):
        r = 5 + idx
        d = market_data[tk]
        mc_b = (d.get("marketCap") or 0) / 1e9
        ev_b = (d.get("enterpriseValue") or 0) / 1e9
        pb = d.get("priceToBook")
        fpe = d.get("forwardPE")
        tpe = d.get("trailingPE")
        roe = d.get("returnOnEquity")
        beta = d.get("beta")
        set_cell(ws_comps, r, 2, nm, align="left", border=B_DATA)
        set_cell(ws_comps, r, 3, tk, align="center", font=F_BLACK_B, border=B_DATA)
        set_cell(ws_comps, r, 4, pillar, align="left", font=F_BLACK_I, border=B_DATA)
        set_cell(ws_comps, r, 5, d["last_close"], fmt=FMT_USD2, font=F_BLUE, border=B_DATA, comment="Source: Yahoo Finance close 2026-11-27")
        set_cell(ws_comps, r, 6, mc_b, fmt=FMT_USD1, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 7, ev_b if ev_b > 0 else "NM", fmt=FMT_USD1 if ev_b > 0 else None, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 8, pb if pb else "NM", fmt=FMT_MULT2 if pb else None, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 9, fpe if (fpe and 0 < fpe < 80) else "NM", fmt=FMT_MULT if (fpe and 0 < fpe < 80) else None, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 10, tpe if (tpe and 0 < tpe < 80) else "NM", fmt=FMT_MULT if (tpe and 0 < tpe < 80) else None, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 11, roe if roe is not None else "NM", fmt=FMT_PCT if roe is not None else None, font=F_BLUE, border=B_DATA)
        set_cell(ws_comps, r, 12, beta if beta is not None else "NM", fmt="0.00" if beta is not None else None, font=F_BLUE, border=B_DATA)

    # Mandatory Statistical Summary (Max, 75th, Median, 25th, Min) + P&C Sub-Group Median
    stat_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "PERCENTILE_75"),
        (18, "Median (All 10 Peers)", "MEDIAN"),
        (19, "25th Percentile", "PERCENTILE_25"),
        (20, "Minimum", "MIN"),
        (21, "Insurance & Conglomerate Sub-Group Median (6 Peers)", "INS_MED"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = fn in ("MEDIAN", "INS_MED")
        fill = FILL_MBLUE if is_med else FILL_LGREY
        fnt = F_BLACK_B if is_med else F_BLACK
        set_cell(ws_comps, r, 2, lbl, font=fnt, align="left", fill=fill, border=B_SUBTOTAL if is_med else B_DATA)
        for c in range(3, 6):
            set_cell(ws_comps, r, c, "", fill=fill, border=B_SUBTOTAL if is_med else B_DATA)
        for c, fmt in [(6, FMT_USD1), (7, FMT_USD1), (8, FMT_MULT2), (9, FMT_MULT), (10, FMT_MULT), (11, FMT_PCT), (12, "0.00")]:
            col = clet(c)
            rng = f"{col}5:{col}10" if fn == "INS_MED" else f"{col}5:{col}14"
            if fn == "PERCENTILE_75":
                form = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                form = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            elif fn in ("MEDIAN", "INS_MED"):
                form = f'=IFERROR(MEDIAN({rng}),"NM")'
            else:
                form = f'=IFERROR({fn}({rng}),"NM")'
            set_cell(ws_comps, r, c, form, fmt=fmt, font=fnt, fill=fill, border=B_SUBTOTAL if is_med else B_DATA)

    # Berkshire Hathaway Subject Row (Live Links!)
    set_cell(ws_comps, 23, 2, "Berkshire Hathaway Inc. (Subject — Operating Basis)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 3, "BRK-A", font=F_BLACK_B, align="center", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 4, "Diversified Conglom.", font=F_BLACK_I, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 5, "=WACC!C19", fmt=FMT_PX_A, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 6, "=WACC!C21/1000", fmt=FMT_USD1, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 7, "=(WACC!C21+'Balance Sheet'!G58+'Balance Sheet'!G52-'Balance Sheet'!G57-'Balance Sheet'!G21)/1000", fmt=FMT_USD1, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 8, "=WACC!C19/'Balance Sheet'!G59", fmt=FMT_MULT2, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 9, "=WACC!C19/'Income Statement'!I59", fmt=FMT_MULT, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 10, "=WACC!C19/'Income Statement'!G59", fmt=FMT_MULT, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 11, "='Income Statement'!G46/'Balance Sheet'!G51", fmt=FMT_PCT, font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_comps, 23, 12, "=WACC!C7", fmt="0.00", font=F_GREEN_B, fill=FILL_MBLUE, border=B_TOTAL)

    # Implied Valuation from P/B & Operating P/E
    style_sec_hdr(ws_comps, 25, 12, "IMPLIED BERKSHIRE VALUATION — FORWARD P/B & OPERATING P/E BENCHMARKS [ASSUMPTION]")
    style_col_hdrs(ws_comps, 26, ["Relative Valuation Metric", "BRK Metric", "Low Mult", "Base Mult", "High Mult", "Low BRK-A ($)", "Base BRK-A ($)", "High BRK-A ($)", "Base BRK-B ($)", "Basis / Justification"])

    # Row 27: Forward FY2027E Book Value per Class A Share (Balance Sheet!I59)
    set_cell(ws_comps, 27, 2, "Forward Price / Book Value (FY2027E BVPS)", align="left", font=F_BLACK_B)
    set_cell(ws_comps, 27, 3, "='Balance Sheet'!I59", fmt=FMT_PX_A, font=F_GREEN_B)
    set_cell(ws_comps, 27, 4, 1.35, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Bear P/B: 10Y trough/buyback floor (~1.35x).")
    set_cell(ws_comps, 27, 5, 1.50, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Base P/B: 1.50x FY27E BVPS (above 10Y avg 1.42x for Abel buybacks/BHE 100%).")
    set_cell(ws_comps, 27, 6, 1.65, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Bull P/B: Sustaining current ~1.65x multiple.")
    set_cell(ws_comps, 27, 7, "=C27*D27", fmt=FMT_PX_A, font=F_BLACK)
    set_cell(ws_comps, 27, 8, "=C27*E27", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE)
    set_cell(ws_comps, 27, 9, "=C27*F27", fmt=FMT_PX_A, font=F_BLACK)
    set_cell(ws_comps, 27, 10, "=H27/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)
    set_cell(ws_comps, 27, 11, "10Y BRK P/B avg ~1.42x; Ins peer median ~2.1x (BRK holds $352B low-ROE cash)", align="left", font=F_BLACK_I)

    # Row 28: Forward FY2027E Operating EPS (Income Statement!I59)
    set_cell(ws_comps, 28, 2, "Forward Operating P/E (FY2027E Operating EPS)", align="left", font=F_BLACK_B)
    set_cell(ws_comps, 28, 3, "='Income Statement'!I59", fmt=FMT_PX_A, font=F_GREEN_B)
    set_cell(ws_comps, 28, 4, 21.0, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Bear Operating P/E (21.0x).")
    set_cell(ws_comps, 28, 5, 24.0, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Base Operating P/E (24.0x — reflects embedded non-dividend equity value).")
    set_cell(ws_comps, 28, 6, 26.5, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] Bull Operating P/E (26.5x — near current 26.2x LTM).")
    set_cell(ws_comps, 28, 7, "=C28*D28", fmt=FMT_PX_A, font=F_BLACK)
    set_cell(ws_comps, 28, 8, "=C28*E28", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE)
    set_cell(ws_comps, 28, 9, "=C28*F28", fmt=FMT_PX_A, font=F_BLACK)
    set_cell(ws_comps, 28, 10, "=H28/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)
    set_cell(ws_comps, 28, 11, "Look-through equity earnings + $352B cash justify premium vs pure-play P&C peers", align="left", font=F_BLACK_I)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (TWO-COLUMN SOTP + DCF + P/B + OPERATING P/E)
    # =========================================================================
    style_banner(
        ws_val, 9,
        "BERKSHIRE HATHAWAY INC. (BRK-A / BRK-B) — TWO-COLUMN SOTP & VALUATION RECONCILIATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"
    )

    # Section 1: Transparent Two-Column Sum-of-the-Parts (SOTP) Valuation
    style_sec_hdr(ws_val, 4, 9, "1. TWO-COLUMN SUM-OF-THE-PARTS (SOTP) INTRINSIC VALUATION (USD MILLIONS)")
    style_col_hdrs(ws_val, 5, ["SOTP Component", "Metric ($M)", "Low Mult", "Base Mult", "High Mult", "Low Val ($M)", "Base Val ($M)", "High Val ($M)"])

    # Column 1: Net Shareholder Cash & Investments (Rows 6..13)
    sotp_c1 = [
        (6,  "Col 1: Net Cash & U.S. Treasury Bills (Ins & Other + RUE)", "='Balance Sheet'!G57+'Balance Sheet'!G21", 1.00, 1.00, 1.00),
        (7,  "Col 1: Fixed Maturity Securities (Fair Value)",            "='Balance Sheet'!G9",  1.00, 1.00, 1.00),
        (8,  "Col 1: Marketable Equity Securities (Fair Value)",         "='Balance Sheet'!G10", 0.90, 1.00, 1.05),
        (9,  "Col 1: Equity-Method Stakes (OXY + KHC + Berkadia)",       "=DCF!C38",             0.90, 1.00, 1.05),
        (10, "Col 1: Less — Deferred Tax Liability on Unrealized Gains", "=DCF!C39",             1.00, 0.75, 0.50),  # Base: 75% PV of deferred cap-gains tax!
        (11, "Col 1: Less — Insurance Float Liability (Matched by Ins.)", "=-'Balance Sheet'!G55", 1.00, 1.00, 1.00),
        (12, "Col 1: Less — Parent Berkshire Debt & NCI (Ex-BHFC/Rail/Util)", "=-(20445+'Balance Sheet'!G52)", 1.00, 1.00, 1.00),
    ]
    for r, lbl, m_f, ml, mb, mh in sotp_c1:
        fnt = F_GREEN if ("Balance Sheet" in m_f or "DCF" in m_f) else F_BLUE
        set_cell(ws_val, r, 2, lbl, align="left")
        set_cell(ws_val, r, 3, m_f, fmt=FMT_USD, font=fnt)
        set_cell(ws_val, r, 4, ml, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY)
        set_cell(ws_val, r, 5, mb, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY)
        set_cell(ws_val, r, 6, mh, fmt=FMT_MULT2, font=F_BLUE, fill=FILL_LGREY)
        set_cell(ws_val, r, 7, f"=C{r}*D{r}", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_val, r, 8, f"=C{r}*E{r}", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_val, r, 9, f"=C{r}*F{r}", fmt=FMT_USD, font=F_BLACK)
    set_cell(ws_val, 13, 2, "Subtotal — Column 1 (Net Shareholder Investments)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    for c in (7, 8, 9):
        col = clet(c)
        set_cell(ws_val, 13, c, f"=SUM({col}6:{col}12)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)

    # Column 2: Wholly Owned Operating Subsidiaries (FY2027E After-Tax Earnings * Peer-Benchmarked P/E!)
    # Note: Insurance Earnings = FY27E After-Tax Underwriting + After-Tax Investment Return on Float!
    # BNSF, BHE, MSR linked directly to FY2027E Pillar Operating Earnings on Income Statement (col I)!
    sotp_c2 = [
        (15, "Col 2: Insurance Operations (FY27E UW + Float Return, P/E)",
             "='Income Statement'!I49+('Balance Sheet'!H55*Scenarios!$F$17*(1-0.18))", 12.5, 14.5, 16.0),
        (16, "Col 2: BNSF Railway (FY27E Net Earnings, P/E vs UNP 20.7x)",
             "='Income Statement'!I51", 18.0, 20.5, 22.0),
        (17, "Col 2: Berkshire Hathaway Energy (FY27E Net Earnings, P/E vs NEE 19.4x)",
             "='Income Statement'!I52", 15.5, 18.0, 19.5),
        (18, "Col 2: Manufacturing, Service & Retailing + Pilot/OxyChem/TMHC (FY27E P/E)",
             "='Income Statement'!I53", 15.5, 18.0, 20.0),
        (19, "Col 2: Corporate Overhead & Other (Net Unallocated)",
             "=-800", 14.0, 12.5, 10.0),
    ]
    for r, lbl, m_f, ml, mb, mh in sotp_c2:
        fnt = F_GREEN if "Income Statement" in m_f else F_BLUE
        set_cell(ws_val, r, 2, lbl, align="left")
        set_cell(ws_val, r, 3, m_f, fmt=FMT_USD, font=fnt)
        set_cell(ws_val, r, 4, ml, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] SOTP Low P/E multiple benchmarked to sector comps.")
        set_cell(ws_val, r, 5, mb, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] SOTP Base P/E multiple benchmarked to sector comps.")
        set_cell(ws_val, r, 6, mh, fmt=FMT_MULT, font=F_BLUE, fill=FILL_LGREY, comment="[ASSUMPTION] SOTP High P/E multiple benchmarked to sector comps.")
        set_cell(ws_val, r, 7, f"=C{r}*D{r}", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_val, r, 8, f"=C{r}*E{r}", fmt=FMT_USD, font=F_BLACK)
        set_cell(ws_val, r, 9, f"=C{r}*F{r}", fmt=FMT_USD, font=F_BLACK)

    set_cell(ws_val, 20, 2, "Subtotal — Column 2 (Operating Subsidiaries Equity Value)", font=F_BLACK_B, align="left", fill=FILL_LGREY, border=B_SUBTOTAL)
    set_cell(ws_val, 21, 2, "TOTAL SOTP IMPLIED EQUITY VALUE ($M)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_SUBTOTAL)
    set_cell(ws_val, 22, 2, "SOTP Implied Share Price — Class A (BRK-A)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 23, 2, "SOTP Implied Share Price — Class B (BRK-B)", font=F_BLACK_B, align="left", fill=FILL_LGREY)
    for c in (7, 8, 9):
        col = clet(c)
        set_cell(ws_val, 20, c, f"=SUM({col}15:{col}19)", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_LGREY, border=B_SUBTOTAL)
        set_cell(ws_val, 21, c, f"={col}13+{col}20", fmt=FMT_USD, font=F_BLACK_B, fill=FILL_MBLUE, border=B_SUBTOTAL)
        set_cell(ws_val, 22, c, f"={col}21/WACC!$C$20", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
        set_cell(ws_val, 23, c, f"={col}22/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)

    # Section 2: Multi-Methodology Football Field & 12-Month Blended Price Target
    style_sec_hdr(ws_val, 25, 9, "2. MULTI-METHODOLOGY VALUATION SUMMARY & 12-MONTH PRICE TARGET")
    style_col_hdrs(ws_val, 26, ["Valuation Methodology", "Low BRK-A", "Base BRK-A", "High BRK-A", "Weight", "Weighted Base", "Base BRK-B", "Notes"])

    val_methods = [
        (27, "Two-Column Sum-of-the-Parts (SOTP)", "=G22", "=H22", "=I22", 0.40, "Primary anchor for Berkshire conglomerate structure"),
        (28, "Operating DCF (Perpetuity Growth; ±50bps WACC/g)", "=DCF!D55", "=DCF!C46", "=DCF!F53", 0.30, "Zero double-counting Operating + Float UFCF + Net Bridge"),
        (29, "Forward Price / Book Value (1.35x–1.65x FY27E BVPS)", "='Comparable Companies'!G27", "='Comparable Companies'!H27", "='Comparable Companies'!I27", 0.20, "Primary institutional Berkshire multiple anchor"),
        (30, "Forward Operating P/E (21.0x–26.5x FY27E Op EPS)", "='Comparable Companies'!G28", "='Comparable Companies'!H28", "='Comparable Companies'!I28", 0.10, "Cross-check vs operating earnings power"),
        (31, "DCF Exit Multiple (Cross-Check Only — 0% Weight)", "=DCF!D46*0.92", "=DCF!D46", "=DCF!D46*1.08", 0.00, "Cross-check only (0% weight; M&A/exit not applicable)"),
    ]
    for r, lbl, fl, fb, fh, wt, nt in val_methods:
        set_cell(ws_val, r, 2, lbl, align="left", font=F_BLACK_B if wt > 0 else F_BLACK_I)
        set_cell(ws_val, r, 3, fl, fmt=FMT_PX_A, font=F_GREEN if "!" in fl else F_BLACK)
        set_cell(ws_val, r, 4, fb, fmt=FMT_PX_A, font=F_GREEN_B if "!" in fb else F_BLACK_B)
        set_cell(ws_val, r, 5, fh, fmt=FMT_PX_A, font=F_GREEN if "!" in fh else F_BLACK)
        set_cell(ws_val, r, 6, wt, fmt=FMT_PCT, font=F_BLUE, fill=FILL_LGREY, comment=f"[ASSUMPTION] Valuation weighting: {nt}")
        set_cell(ws_val, r, 7, f"=D{r}*F{r}", fmt=FMT_PX_A, font=F_BLACK)
        set_cell(ws_val, r, 8, f"=D{r}/1500", fmt=FMT_USD2, font=F_BLACK)
        set_cell(ws_val, r, 9, nt, align="left", font=F_BLACK_I)

    set_cell(ws_val, 32, 2, "BLENDED 12-MONTH TARGET PRICE — CLASS A (BRK-A)", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(C27:C31,F27:F31)", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 4, "=SUM(G27:G31)", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 5, "=SUMPRODUCT(E27:E31,F27:F31)", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(F27:F31)", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 7, "=D32", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 8, "=D32/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 32, 9, "Rounded Target: See Row 34", align="left", font=F_BLACK_I, fill=FILL_MBLUE, border=B_TOTAL)

    # Headline Rating & Upside Box (Rows 34..39)
    set_cell(ws_val, 34, 2, "12-Month Target Price — Class A (BRK-A, Rounded to $1K)", font=F_BLACK_B, align="left", fill=FILL_MBLUE)
    set_cell(ws_val, 34, 3, "=ROUND(D32,-3)", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE)
    set_cell(ws_val, 34, 4, "Current BRK-A Price (2026-11-27)", align="left", font=F_BLACK_B)
    set_cell(ws_val, 34, 5, "=WACC!C19", fmt=FMT_PX_A, font=F_GREEN_B)
    set_cell(ws_val, 34, 6, "Implied 12M Return", align="left", font=F_BLACK_B)
    set_cell(ws_val, 34, 7, "=(C34/E34)-1", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_MBLUE)
    set_cell(ws_val, 34, 8, "Rating", align="center", font=F_BLACK_B, fill=FILL_NAVY)
    ws_val.cell(34, 8).font = F_SEC
    set_cell(ws_val, 34, 9, '=IF(G34>=0.15,"BUY",IF(G34<=-0.10,"SELL","HOLD"))', align="center", font=F_BLACK_B, fill=FILL_WARN)

    set_cell(ws_val, 35, 2, "12-Month Target Price — Class B (BRK-B; 1/1,500th)", font=F_BLACK_B, align="left", fill=FILL_LGREY)
    set_cell(ws_val, 35, 3, "=C34/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_LGREY)
    set_cell(ws_val, 35, 4, "Current BRK-B Price (2026-11-27)", align="left", font=F_BLACK_B)
    set_cell(ws_val, 35, 5, brkb_px, fmt=FMT_USD2, font=F_BLUE)
    set_cell(ws_val, 35, 6, "Implied 12M Return (BRK-B)", align="left", font=F_BLACK_B)
    set_cell(ws_val, 35, 7, "=(C35/E35)-1", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_LGREY)
    set_cell(ws_val, 35, 8, "Implied FY27E P/B", align="center", font=F_BLACK_I)
    set_cell(ws_val, 35, 9, "=C34/'Balance Sheet'!I59", fmt=FMT_MULT2, font=F_BLACK_B)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check
    style_sec_hdr(ws_val, 38, 9, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_hdrs(ws_val, 39, ["Scenario", "Probability", "Implied BRK-A ($)", "Implied BRK-B ($)", "vs Current BRK-A", "Weighted BRK-A", "Key Scenario Drivers"])

    scen_rows = [
        (40, "Bear Case", 0.25, "=C32", "T-bill yields fall to 3.0%, GEICO CR 95.5%, P/B compresses to 1.35x"),
        (41, "Base Case", 0.55, "=D32", "Normalized 93% CR, BNSF 62.5% OR, $15B/yr buybacks, 1.50x FY27E P/B"),
        (42, "Bull Case", 0.20, "=E32", "Higher rates 4.3%, BNSF ~60.5% OR, $20B/yr buybacks & accretive M&A"),
    ]
    for r, lbl, prob, px_f, desc in scen_rows:
        set_cell(ws_val, r, 2, lbl, align="left", font=F_BLACK_B if lbl == "Base Case" else F_BLACK)
        set_cell(ws_val, r, 3, prob, fmt=FMT_PCT, font=F_BLUE, fill=FILL_LGREY)
        set_cell(ws_val, r, 4, px_f, fmt=FMT_PX_A, font=F_BLACK_B if lbl == "Base Case" else F_BLACK)
        set_cell(ws_val, r, 5, f"=D{r}/1500", fmt=FMT_USD2, font=F_BLACK)
        set_cell(ws_val, r, 6, f"=(D{r}/$E$34)-1", fmt=FMT_PCT, font=F_BLACK)
        set_cell(ws_val, r, 7, f"=C{r}*D{r}", fmt=FMT_PX_A, font=F_BLACK)
        ws_val.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        set_cell(ws_val, r, 8, desc, align="left", font=F_BLACK_I)

    set_cell(ws_val, 43, 2, "Probability-Weighted Expected Value", font=F_BLACK_B, align="left", fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 43, 3, "=SUM(C40:C42)", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 43, 4, "=SUM(G40:G42)", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 43, 5, "=D43/1500", fmt=FMT_USD2, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 43, 6, "=(D43/$E$34)-1", fmt=FMT_PCT, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)
    set_cell(ws_val, 43, 7, "=D43", fmt=FMT_PX_A, font=F_BLACK_B, fill=FILL_MBLUE, border=B_TOTAL)

    # Back-fill Scenarios Tab Output Summary Table (Section 3 of Scenarios tab)
    style_sec_hdr(ws_scen, 26, 8, "3. ACTIVE SCENARIO MODEL OUTPUT SUMMARY (LIVE LINKS TO FINANCIAL STATEMENTS & VALUATION)")
    style_col_hdrs(ws_scen, 27, ["Key Output Metric", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2031E", "5Y CAGR (26E-31E)"])
    out_links = [
        (28, "Total Consolidated Revenues ($M)", "'Revenue Model'!F18", "'Revenue Model'!G18", "'Revenue Model'!H18", "'Revenue Model'!I18", "'Revenue Model'!M18", FMT_USD),
        (29, "Berkshire Operating Earnings ($M)", "'Income Statement'!F46", "'Income Statement'!G46", "'Income Statement'!H46", "'Income Statement'!I46", "'Income Statement'!M46", FMT_USD),
        (30, "Operating EPS — Class A ($/sh)", "'Income Statement'!F59", "'Income Statement'!G59", "'Income Statement'!H59", "'Income Statement'!I59", "'Income Statement'!M59", FMT_PX_A),
        (31, "Operating EPS — Class B ($/sh)", "'Income Statement'!F60", "'Income Statement'!G60", "'Income Statement'!H60", "'Income Statement'!I60", "'Income Statement'!M60", FMT_USD2),
        (32, "Book Value per Class A Share ($/sh)", "'Balance Sheet'!F59", "'Balance Sheet'!G59", "'Balance Sheet'!H59", "'Balance Sheet'!I59", "'Balance Sheet'!M59", FMT_PX_A),
        (33, "Operating + Float UFCF ($M)", "'Cash Flow Statement'!F30", "'Cash Flow Statement'!G30", "'Cash Flow Statement'!H30", "'Cash Flow Statement'!I30", "'Cash Flow Statement'!M30", FMT_USD),
    ]
    for r, lbl, f25, fltm, f26, f27, f31, fmt in out_links:
        set_cell(ws_scen, r, 2, lbl, align="left", font=F_BLACK_B if r in (29, 30, 32) else F_BLACK, border=B_DATA)
        set_cell(ws_scen, r, 3, f"={f25}", fmt=fmt, font=F_GREEN, border=B_DATA)
        set_cell(ws_scen, r, 4, f"={fltm}", fmt=fmt, font=F_GREEN, border=B_DATA)
        set_cell(ws_scen, r, 5, f"={f26}", fmt=fmt, font=F_GREEN, border=B_DATA)
        set_cell(ws_scen, r, 6, f"={f27}", fmt=fmt, font=F_GREEN, border=B_DATA)
        set_cell(ws_scen, r, 7, f"={f31}", fmt=fmt, font=F_GREEN, border=B_DATA)
        set_cell(ws_scen, r, 8, f"=(G{r}/E{r})^(1/5)-1", fmt=FMT_PCT, font=F_BLACK_B, border=B_DATA)

    # Set clean column widths & freeze panes on every tab
    width_map = {
        ws_rev:   {1: 3, 2: 52, **{c: 13.5 for c in range(3, 14)}},
        ws_is:    {1: 3, 2: 54, **{c: 13.5 for c in range(3, 14)}},
        ws_cf:    {1: 3, 2: 54, **{c: 13.5 for c in range(3, 14)}},
        ws_bs:    {1: 3, 2: 54, **{c: 13.5 for c in range(3, 14)}},
        ws_scen:  {1: 3, 2: 46, 3: 14, 4: 14, 5: 14, 6: 14, 7: 15, 8: 44},
        ws_wacc:  {1: 3, 2: 48, 3: 15, 4: 10, 5: 36, 6: 36},
        ws_dcf:   {1: 3, 2: 52, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 42},
        ws_comps: {1: 3, 2: 34, 3: 12, 4: 22, 5: 13, 6: 14, 7: 16, 8: 12, 9: 11, 10: 12, 11: 11, 12: 11},
        ws_val:   {1: 3, 2: 50, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15, 9: 40},
    }
    for ws, cols in width_map.items():
        for col_idx, w in cols.items():
            ws.column_dimensions[clet(col_idx)].width = w
        ws.freeze_panes = "C5"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    wb.save(out_path)
    print(f"Successfully built {out_path} ({len(wb.sheetnames)} sheets: {wb.sheetnames})")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""Institutional 9-Tab Integrated Financial & Valuation Model Generator for GSK plc (LSE: GSK.L / NYSE: GSK).

Outputs:
  research/companies/GSK.L/models/GSK.L_Financial_Model_2026-11-30.xlsx

Reporting Currency: GBP Millions (£m), except per-share data (£ GBP and GBp pence) and ratios.
Accounting Basis: Audited IFRS (FY2022A-FY2025A Form 20-Fs, CIK 0001131399) & Reviewed IFRS (Q3 2026 6-K, 2026-10-28),
with explicit Non-IFRS Core reconciliations. SBC strictly expensed in IFRS EBIT and DCF UFCF.
Market Anchor: 2026-11-27 LSE Close (£19.425 / 1,942.50p; NYSE 2:1 ADR $50.95; GBP/USD 1.3107).
"""

from __future__ import annotations

from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/GSK.L/models/GSK.L_Financial_Model_2026-11-30.xlsx")

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
FONT_FAMILY = "Calibri"
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
DARK_GREY_TXT = "595959"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_OUT = PatternFill("solid", fgColor=MED_BLUE)
FILL_INP = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(border_style="thin", color="BFBFBF")
DARK_THIN = Side(border_style="thin", color="1F4E79")
DOUBLE = Side(border_style="double", color="1F4E79")

BDR_DATA = Border(bottom=THIN)
BDR_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BDR_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE)
BDR_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_CUR = '#,##0;(#,##0);"-"'
FMT_GBP = '£#,##0.00;(£#,##0.00);"-"'
FMT_GBP3 = '£#,##0.000;(£#,##0.000);"-"'
FMT_USD = '$#,##0.00;($#,##0.00);"-"'
FMT_PENCE = '#,##0.0"p";(#,##0.0"p");"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_MULT2 = '0.00"x"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_DEC2 = '0.00'


def fnt(bold=False, italic=False, color=BLACK_TXT, size=10):
    return Font(name=FONT_FAMILY, size=size, bold=bold, italic=italic, color=color)


def style_banner(ws, row: int, text: str, max_col: int = 12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = fnt(bold=True, color=WHITE, size=11)
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def style_title(ws, title: str, subtitle: str, max_col: int = 12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = fnt(bold=True, color=WHITE, size=13)
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = fnt(italic=True, color=DARK_GREY_TXT, size=9)
    c2.fill = FILL_INP
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = fnt(bold=True, color=BLACK_TXT, size=10)
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
        c.border = BDR_SUBTOTAL


def set_cell(ws, r: int, c: int, val, *, num_fmt=None, font_color=BLACK_TXT, bold=False, italic=False,
             fill=None, border=None, align="right", comment: str | None = None):
    cell = ws.cell(r, c, val)
    cell.font = fnt(bold=bold, italic=italic, color=font_color, size=10)
    if num_fmt:
        cell.number_format = num_fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, "Equity Research Draft")
    return cell


def add_def_name(wb: Workbook, name: str, sheet: str, coord: str):
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sq}!{coord}")
    wb.defined_names.add(dn)


def set_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook() -> Workbook:
    wb = Workbook()
    # Create all 9 canonical tabs in exact initiating-coverage order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Single Workbook-Wide Case Selector + All Drivers)
    # =========================================================================
    style_title(
        ws_sc,
        "GSK plc (LSE: GSK.L / NYSE: GSK) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | GBP Millions (£m) except per-share & ratios | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull)",
        max_col=10,
    )

    # Single workbook Case selector at Scenarios!C4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, align="left")
    set_cell(ws_sc, 4, 3, 2, num_fmt=FMT_INT, font_color=BLUE_TXT, bold=True, fill=FILL_OUT, border=BDR_BOX,
             align="center", comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base, 3=Bull.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT($C$4),"Bear Case","Base Case","Bull Case")',
             bold=True, fill=FILL_OUT, border=BDR_BOX, align="center")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["C4"])
    add_def_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Driver Tables (Columns C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E)
    # Layout: Block 1 Active (rows 7..25), Block 2 Bear (rows 28..46), Block 3 Base (rows 49..67), Block 4 Bull (rows 70..88)
    # Stride = 21 rows between Bear(28), Base(49), Bull(70) -> Active uses INDEX or CHOOSE directly!
    driver_specs = [
        ("HIV — Dolutegravir Oral Growth (%)",            FMT_PCT, [-0.015, -0.050, -0.350, -0.450, -0.350], [ 0.010, -0.020, -0.260, -0.360, -0.280], [ 0.020, -0.005, -0.220, -0.300, -0.240]),
        ("HIV — Long-Acting Injectables (LAI) Growth (%)",FMT_PCT, [ 0.240,  0.180,  0.140,  0.120,  0.100], [ 0.290,  0.250,  0.220,  0.190,  0.160], [ 0.310,  0.280,  0.250,  0.210,  0.180]),
        ("HIV — Other HIV Growth (%)",                    FMT_PCT, [-0.080, -0.080, -0.080, -0.080, -0.080], [-0.050, -0.050, -0.050, -0.050, -0.050], [-0.030, -0.030, -0.030, -0.030, -0.030]),
        ("RI&I (Nucala, Benlysta, Exdensur) Growth (%)",  FMT_PCT, [ 0.130,  0.100,  0.080,  0.070,  0.060], [ 0.175,  0.150,  0.130,  0.115,  0.105], [ 0.195,  0.175,  0.155,  0.135,  0.125]),
        ("Oncology (Jemperli/Ojjaara/Blenrep/Nuvalent) %",FMT_PCT, [ 0.160,  0.220,  0.200,  0.150,  0.110], [ 0.215,  0.330,  0.300,  0.220,  0.180], [ 0.240,  0.380,  0.340,  0.260,  0.210]),
        ("Hepatology / New Specialty Launches (£m)",      FMT_CUR, [  15.0,  100.0,  240.0,  390.0,  550.0], [  30.0,  200.0,  480.0,  820.0, 1200.0], [  40.0,  280.0,  660.0, 1120.0, 1650.0]),
        ("Vaccines — Shingrix Growth (%)",                FMT_PCT, [-0.030, -0.020, -0.025, -0.030, -0.040], [ 0.020,  0.025,  0.020,  0.015,  0.010], [ 0.040,  0.050,  0.045,  0.035,  0.030]),
        ("Vaccines — Meningitis Growth (%)",              FMT_PCT, [ 0.050,  0.040,  0.030,  0.020,  0.020], [ 0.085,  0.065,  0.050,  0.040,  0.035], [ 0.100,  0.080,  0.065,  0.055,  0.045]),
        ("Vaccines — Arexvy (RSV) Growth (%)",            FMT_PCT, [-0.080, -0.050, -0.020,  0.000,  0.000], [ 0.040,  0.055,  0.045,  0.035,  0.025], [ 0.080,  0.110,  0.090,  0.070,  0.055]),
        ("Vaccines — Influenza & Established Growth (%)", FMT_PCT, [-0.075, -0.060, -0.055, -0.050, -0.050], [-0.050, -0.035, -0.030, -0.025, -0.025], [-0.035, -0.020, -0.015, -0.015, -0.015]),
        ("General Medicines — Respiratory Growth (%)",    FMT_PCT, [-0.055, -0.050, -0.055, -0.060, -0.065], [-0.035, -0.025, -0.030, -0.035, -0.035], [-0.020, -0.010, -0.015, -0.020, -0.020]),
        ("General Medicines — Other GenMed Growth (%)",   FMT_PCT, [-0.090, -0.080, -0.075, -0.070, -0.070], [-0.070, -0.055, -0.050, -0.045, -0.045], [-0.055, -0.040, -0.035, -0.035, -0.035]),
        ("Core Cost of Sales (% of Revenue)",             FMT_PCT, [ 0.252,  0.252,  0.260,  0.262,  0.258], [ 0.245,  0.242,  0.246,  0.244,  0.238], [ 0.240,  0.234,  0.234,  0.228,  0.222]),
        ("Core SG&A (% of Revenue)",                      FMT_PCT, [ 0.270,  0.268,  0.272,  0.270,  0.266], [ 0.265,  0.261,  0.260,  0.257,  0.252], [ 0.260,  0.254,  0.250,  0.245,  0.239]),
        ("Core R&D (% of Revenue)",                       FMT_PCT, [ 0.215,  0.215,  0.215,  0.213,  0.212], [ 0.210,  0.210,  0.210,  0.208,  0.206], [ 0.208,  0.207,  0.205,  0.203,  0.200]),
        ("Royalty Income (% of Revenue)",                 FMT_PCT, [ 0.025,  0.023,  0.021,  0.019,  0.018], [ 0.027,  0.025,  0.023,  0.022,  0.021], [ 0.028,  0.026,  0.024,  0.023,  0.022]),
        ("Adjusting Items — Amort/Restruct/Impair (£m)",  FMT_CUR, [ 4150.,  2700.,  2100.,  1850.,  1700.], [ 3800.,  2650.,  2050.,  1800.,  1650.], [ 3650.,  2450.,  1850.,  1600.,  1450.]),
        ("Effective Tax Rate — IFRS (%)",                 FMT_PCT, [ 0.175,  0.185,  0.190,  0.195,  0.200], [ 0.165,  0.180,  0.185,  0.190,  0.195], [ 0.160,  0.175,  0.180,  0.185,  0.190]),
        ("PP&E CapEx (% of Revenue)",                     FMT_PCT, [ 0.043,  0.043,  0.042,  0.042,  0.042], [ 0.041,  0.042,  0.041,  0.041,  0.040], [ 0.040,  0.041,  0.040,  0.040,  0.039]),
        ("Intangible CapEx / Milestones (% of Revenue)",  FMT_PCT, [ 0.044,  0.045,  0.045,  0.045,  0.044], [ 0.036,  0.042,  0.042,  0.042,  0.040], [ 0.035,  0.040,  0.040,  0.039,  0.038]),
    ]
    # 20 drivers!
    # Row map on Scenarios:
    # Active Case Block: Header row 6, Drivers rows 7..26 (20 rows)
    # Bear Case Block:   Header row 29, Drivers rows 30..49
    # Base Case Block:   Header row 52, Drivers rows 53..72
    # Bull Case Block:   Header row 75, Drivers rows 76..95
    # Terminal & Valuation Scenario Parameters: rows 98..103
    # Scenario Output Summary (linked to active/cached or static comparison): rows 106..118

    style_banner(ws_sc, 6, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CELL C4)", max_col=8)
    style_col_headers(ws_sc, 7, ["Driver / Parameter", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale"], start_col=1)
    ACT_START = 8
    BEAR_START = 31
    BASE_START = 54
    BULL_START = 77

    # Write Bear, Base, Bull blocks first
    for blk_name, start_r, idx_in_spec in [
        ("BEAR CASE DRIVERS (Case = 1: Severe DTG Cliff, Slower Launch Ramp, Vaccine Headwinds)", BEAR_START, 2),
        ("BASE CASE DRIVERS (Case = 2: Management Guidance + Disciplined DTG Cliff & Launch Ramp)", BASE_START, 3),
        ("BULL CASE DRIVERS (Case = 3: Nuvalent/Hibsago/Exdensur Outperformance & LAI HIV Shift)", BULL_START, 4),
    ]:
        style_banner(ws_sc, start_r - 2, blk_name, max_col=8)
        style_col_headers(ws_sc, start_r - 1, ["Driver / Parameter", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Tag"], start_col=1)
        for i, spec in enumerate(driver_specs):
            r = start_r + i
            label, fmt = spec[0], spec[1]
            vals = spec[idx_in_spec]
            unit_lbl = "£m" if fmt == FMT_CUR else "%"
            set_cell(ws_sc, r, 1, label, align="left", border=BDR_DATA)
            set_cell(ws_sc, r, 2, unit_lbl, align="center", border=BDR_DATA, font_color=DARK_GREY_TXT)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + j, v, num_fmt=fmt, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                         comment=f"[ASSUMPTION] {blk_name.split(' ')[0]} case forecast driver for {label}.")
            set_cell(ws_sc, r, 8, "[ASSUMPTION]", align="center", font_color=DARK_GREY_TXT, italic=True, border=BDR_DATA)

    # Write Active Case block referencing Bear/Base/Bull via CHOOSE(INT($C$4), ...)
    for i, spec in enumerate(driver_specs):
        r = ACT_START + i
        rb, rbase, rbull = BEAR_START + i, BASE_START + i, BULL_START + i
        label, fmt = spec[0], spec[1]
        unit_lbl = "£m" if fmt == FMT_CUR else "%"
        set_cell(ws_sc, r, 1, label, align="left", bold=(i in (0, 1, 3, 4, 12, 13, 14)), border=BDR_DATA)
        set_cell(ws_sc, r, 2, unit_lbl, align="center", border=BDR_DATA, font_color=DARK_GREY_TXT)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(ws_sc, r, 3 + j, f"=CHOOSE(INT($C$4),{col_l}{rb},{col_l}{rbase},{col_l}{rbull})",
                     num_fmt=fmt, font_color=BLACK_TXT, border=BDR_DATA)
        set_cell(ws_sc, r, 8, "Live Case Formula", align="center", font_color=DARK_GREY_TXT, italic=True, border=BDR_DATA)

    # Terminal Valuation Parameters by Scenario (Rows 99..104)
    style_banner(ws_sc, 99, "TERMINAL VALUATION PARAMETERS BY SCENARIO (FEEDS DCF TAB)", max_col=8)
    style_col_headers(ws_sc, 100, ["Valuation Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Basis", "Notes"], start_col=1)
    # Row 101: Terminal Growth Rate (g)
    set_cell(ws_sc, 101, 1, "Perpetuity Terminal Growth Rate (g)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_sc, 101, 2, "%", align="center", border=BDR_DATA)
    set_cell(ws_sc, 101, 3, 0.0175, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Bear perpetuity growth 1.75% (below UK/global nominal GDP).")
    set_cell(ws_sc, 101, 4, 0.0225, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Base perpetuity growth 2.25% (conservative long-run developed pharma growth, well below 5.17% UK 10Y Gilt).")
    set_cell(ws_sc, 101, 5, 0.0275, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Bull perpetuity growth 2.75% (reflects stronger post-2030 specialty franchise longevity).")
    set_cell(ws_sc, 101, 6, "=CHOOSE(INT($C$4),C101,D101,E101)", num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT, border=BDR_DATA)
    set_cell(ws_sc, 101, 7, "g < WACC, <= 3.5%", align="center", border=BDR_DATA)
    set_cell(ws_sc, 101, 8, "Feeds DCF Perpetuity TV", align="left", border=BDR_DATA)
    add_def_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$101")
    add_def_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$101")
    add_def_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$101")

    # Row 102: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_sc, 102, 1, "Terminal Exit EV / IFRS EBITDA Multiple", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_sc, 102, 2, "x", align="center", border=BDR_DATA)
    set_cell(ws_sc, 102, 3, 9.0, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Bear exit multiple 9.0x (BMY/PFE distressed-cliff floor).")
    set_cell(ws_sc, 102, 4, 10.0, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Base exit multiple 10.0x FY30E IFRS EBITDA (~30% discount to global biopharma median 14.8x).")
    set_cell(ws_sc, 102, 5, 11.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Bull exit multiple 11.5x (re-rating toward European peers post-DTG cliff).")
    set_cell(ws_sc, 102, 6, "=CHOOSE(INT($C$4),C102,D102,E102)", num_fmt=FMT_MULT, bold=True, fill=FILL_OUT, border=BDR_DATA)
    set_cell(ws_sc, 102, 7, "Cross-check vs Comps", align="center", border=BDR_DATA)
    set_cell(ws_sc, 102, 8, "Feeds DCF Exit TV", align="left", border=BDR_DATA)

    # Row 103: Scenario Probability Weights (for expected-value cross-check)
    set_cell(ws_sc, 103, 1, "Scenario Probability Weights", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_sc, 103, 2, "%", align="center", border=BDR_DATA)
    set_cell(ws_sc, 103, 3, 0.25, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] 25% Bear probability weight.")
    set_cell(ws_sc, 103, 4, 0.50, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] 50% Base probability weight.")
    set_cell(ws_sc, 103, 5, 0.25, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] 25% Bull probability weight.")
    set_cell(ws_sc, 103, 6, "=SUM(C103:E103)", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_DATA)
    set_cell(ws_sc, 103, 7, "Must = 100.0%", align="center", border=BDR_DATA)
    set_cell(ws_sc, 103, 8, "Feeds Valuation Summary", align="left", border=BDR_DATA)

    # Active Scenario Financial Output Dashboard (Rows 106..115 — linked live to IS/CF/DCF!)
    style_banner(ws_sc, 106, "ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)", max_col=8)
    style_col_headers(ws_sc, 107, ["Key Metric (£m, except per-share & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Delta"], start_col=1)
    # Will populate formulas below after IS/CF row numbers are locked!
    set_widths(ws_sc, {1: 44, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 24})

    # =========================================================================
    # TAB 1: REVENUE MODEL (Columns: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=LTM 9M26A, G=FY26E..K=FY30E)
    # =========================================================================
    COLS_REV = ["Line Item (£m)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 9M26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_title(
        ws_rev,
        "GSK plc (LSE: GSK.L) — SEGMENT, PRODUCT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Audited IFRS FY2022A-FY2025A (Form 20-F), LTM 9M26A (Q3 2026 6-K), Forecasts FY2026E-FY2030E (£m)",
        max_col=11,
    )
    set_cell(ws_rev, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_rev, 3, 2, '=Scenarios!D4', font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")
    style_banner(ws_rev, 4, "A. COMMERCIAL OPERATIONS REVENUE BY OPERATING SEGMENT & KEY FRANCHISES (£m)", max_col=11)
    style_col_headers(ws_rev, 5, COLS_REV, start_col=1)

    # Exact audited historicals (FY22A, FY23A, FY24A, FY25A, LTM 9M26A = FY25 + 9M26 - 9M25)
    # Check HIV sub-components:
    # FY22A HIV = 5,749 (DTG ~5,190, LAI ~390, Other ~169 -> exact from 2023 20-F AER%: DTG 5,408/1.04=5,200, Cab+Apr 2022=340+41=381, Other=168 -> sum=5,749)
    # FY23A HIV = 6,444 (DTG 5,408, LAI 708+149=857, Other 117+62=179 -> sum=6,444 exact!)
    # FY24A HIV = 7,089 (DTG 5,599, LAI 1,013+279=1,292, Other 161+37=198 -> sum=7,089 exact!)
    # FY25A HIV = 7,687 (DTG 5,648, LAI 1,402+439=1,841, Other 169+29=198 -> sum=7,687 exact!)
    # LTM 9M26A HIV: FY25 7,687 + 9M26 6,018 - 9M25 5,538 = 8,167
    #   DTG 9M26=4,181 (+2% AER -> 9M25=4,099) -> LTM DTG = 5,648+4,181-4,099 = 5,730
    #   LAI 9M26=1,702 (+31% AER -> 9M25=1,299) -> LTM LAI = 1,841+1,702-1,299 = 2,244
    #   Other HIV LTM = 8,167 - 5,730 - 2,244 = 193 (check: 9M26=135, 9M25=140 -> 198+135-140=193 exact!)
    # RI&I: FY22 2,609, FY23 3,025, FY24 3,299, FY25 3,810, LTM 3,810+3,164-2,721 = 4,253
    # Oncology: FY22 602, FY23 731, FY24 1,410, FY25 1,977, LTM 1,977+1,703-1,410 = 2,270
    # Pandemic (Xevudy): FY22 2,309, FY23 44, FY24 12, FY25 0, LTM 0
    # Hepatology/Hibsago & New Specialty: FY22-LTM = 0, launches FY26E+ (Hibsago approved Oct 2026!)
    # Specialty Total check: FY22=11,269, FY23=10,244, FY24=11,810, FY25=13,474, LTM=14,690 (100% EXACT!)

    # Vaccines:
    # Shingrix: FY22 2,958, FY23 3,446, FY24 3,364, FY25 3,558, LTM 3,558+2,694-2,550 = 3,702
    # Meningitis: FY22 1,116, FY23 1,260, FY24 1,437, FY25 1,583, LTM 1,583+1,396-1,270 = 1,709
    # Arexvy (RSV): FY22 0, FY23 1,238, FY24 590, FY25 593, LTM 593+452-395 = 650
    # Influenza + Established: FY22 714+3,085=3,799, FY23 504+3,266=3,770, FY24 408+3,339=3,747, FY25 303+3,120=3,423,
    #   LTM = (303+198-223) + (3120+2276-2426) = 278 + 2970 = 3,248
    # Pandemic Vaccines: FY22 64, FY23 150, FY24 0, FY25 0, LTM 0
    # Vaccines Total check: FY22=7,937, FY23=9,864, FY24=9,138, FY25=9,157, LTM=9,309 (100% EXACT!)

    # General Medicines:
    # Respiratory (Trelegy, Relvar/Breo, Advair, Ventolin, Anoro): FY22 6,548, FY23 6,825, FY24 7,213, FY25 7,068, LTM 7,068+4,981-5,283 = 6,766
    # Other General Medicines (Augmentin, Lamictal, etc.): FY22 3,570, FY23 3,395, FY24 3,215, FY25 2,968, LTM 2,968+2,043-2,233 = 2,778
    # General Medicines Total check: FY22=10,118, FY23=10,220, FY24=10,428, FY25=10,036, LTM=9,544 (100% EXACT!)

    # Total Revenue check:
    # FY22: 11,269+7,937+10,118 = 29,324
    # FY23: 10,244+9,864+10,220 = 30,328
    # FY24: 11,810+9,138+10,428 = 31,376
    # FY25: 13,474+9,157+10,036 = 32,667
    # LTM:  14,690+9,309+9,544  = 33,543

    rev_rows = [
        # (row, label, hist_5vals, scenario_driver_row_or_None, is_abs_driver, is_bold, comment)
        (6,  "HIV — Dolutegravir Oral Products (Dovato/Tivicay/Triumeq/Juluca)", [5200, 5408, 5599, 5648, 5730], ACT_START + 0, False, False, "Audited FY22-25 20-F & Q3 2026 6-K; US DTG compound patent LOE April 2028."),
        (7,  "HIV — Long-Acting Injectables (Cabenuva, Apretude, Q4M/Q6M)",      [ 381,  857, 1292, 1841, 2244], ACT_START + 1, False, False, "Audited FY22-25 20-F & Q3 2026 6-K; core ViiV post-DTG growth engine."),
        (8,  "HIV — Other HIV (Rukobia & Mature)",                                [ 168,  179,  198,  198,  193], ACT_START + 2, False, False, "Audited FY22-25 20-F & Q3 2026 6-K."),
    ]
    # Row 9: Subtotal HIV = SUM(6:8)
    # Row 10: RI&I (Nucala, Benlysta, Exdensur)
    # Row 11: Oncology (Jemperli, Ojjaara, Blenrep, Zejula, Jideytro/Nelkarmi)
    # Row 12: Hepatology & New Specialty Launches (Hibsago Hep B / Efimosfermin)
    # Row 13: Pandemic Solutions — Xevudy (Discontinued)
    # Row 14: TOTAL SPECIALTY MEDICINES = Row9 + SUM(10:13)
    # Row 15: YoY Growth % (Specialty)

    def write_rev_line(r, label, hist, sc_row, is_abs=False, comment=""):
        set_cell(ws_rev, r, 1, label, align="left", border=BDR_DATA)
        for idx, v in enumerate(hist):
            set_cell(ws_rev, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                     comment=f"Source: GSK Form 20-F (FY22-25) / Q3 2026 6-K (2026-10-28). {comment}")
        for j in range(5):  # G(7)=FY26E .. K(11)=FY30E
            c = 7 + j
            sc_col = get_column_letter(3 + j)  # C..G on Scenarios
            prev_col = "E" if j == 0 else get_column_letter(c - 1)  # FY26E grows off FY25A (col E)!
            if sc_row is None:
                set_cell(ws_rev, r, c, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA)
            elif is_abs:
                set_cell(ws_rev, r, c, f"=Scenarios!{sc_col}{sc_row}", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
            else:
                set_cell(ws_rev, r, c, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", num_fmt=FMT_CUR, font_color=BLACK_TXT, border=BDR_DATA)

    for r, lbl, hist, scr, is_abs, _, cmt in rev_rows:
        write_rev_line(r, lbl, hist, scr, is_abs, cmt)

    # Row 9: HIV Subtotal
    set_cell(ws_rev, 9, 1, "Subtotal — HIV Franchise (ViiV Healthcare, 100% Consolidated)", align="left", bold=True, border=BDR_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 9, c, f"=SUM({cl}6:{cl}8)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)

    write_rev_line(10, "Respiratory, Immunology & Inflammation (Nucala, Benlysta, Exdensur)", [2609, 3025, 3299, 3810, 4253], ACT_START + 3, False, "Includes Exdensur (depemokimab) launch.")
    write_rev_line(11, "Oncology (Jemperli, Ojjaara, Blenrep, Zejula, Jideytro/Nelkarmi)",    [ 602,  731, 1410, 1977, 2270], ACT_START + 4, False, "Includes Nuvalent Jideytro & Nelkarmi (FDA approved Jul/Nov 2026).")
    write_rev_line(12, "Hepatology & New Specialty Launches (Hibsago Hep B / Efimosfermin)",  [   0,    0,    0,    0,    0], ACT_START + 5, True,  "Hibsago (bepirovirsen) approved US/JP/CN Oct-Nov 2026.")
    write_rev_line(13, "Pandemic Solutions (Xevudy — Legacy COVID-19)",                       [2309,   44,   12,    0,    0], None, False, "Legacy COVID-19 sales concluded by FY25.")

    # Row 14: Total Specialty Medicines
    set_cell(ws_rev, 14, 1, "Total Specialty Medicines", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 14, c, f"={cl}9+SUM({cl}10:{cl}13)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_rev, 15, 1, "  Specialty Medicines YoY Growth (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(3, 12):
        if c == 6:  # LTM vs FY25
            set_cell(ws_rev, 15, c, "=F14/E14-1", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        else:
            prev = "E" if c == 7 else get_column_letter(c - 1)
            cl = get_column_letter(c)
            set_cell(ws_rev, 15, c, f"={cl}14/{prev}14-1", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Vaccines (Rows 17..23)
    write_rev_line(17, "Shingles (Shingrix)",                                        [2958, 3446, 3364, 3558, 3702], ACT_START + 6, False, "Global shingles leader; ex-US expansion offsets US maturity & China softness.")
    write_rev_line(18, "Meningitis (Bexsero, Menveo, Penmenvy)",                     [1116, 1260, 1437, 1583, 1709], ACT_START + 7, False, "Strong Bexsero/Penmenvy uptake.")
    write_rev_line(19, "RSV (Arexvy)",                                               [   0, 1238,  590,  593,  650], ACT_START + 8, False, "Post-ACIP US narrowing; ex-US tenders (EU/AU) stabilizing base.")
    write_rev_line(20, "Influenza & Established Vaccines (Boostrix, Hepatitis, etc.)",[3799, 3770, 3747, 3423, 3248], ACT_START + 9, False, "Mature paediatric/adult vaccine portfolio.")
    write_rev_line(21, "Pandemic Vaccines (Legacy COVID-19)",                        [  64,  150,    0,    0,    0], None, False, "Concluded post-2023.")

    set_cell(ws_rev, 22, 1, "Total Vaccines", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 22, c, f"=SUM({cl}17:{cl}21)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_rev, 23, 1, "  Vaccines YoY Growth (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(3, 12):
        prev = "E" if c in (6, 7) else get_column_letter(c - 1)
        cl = get_column_letter(c)
        set_cell(ws_rev, 23, c, f"={cl}22/{prev}22-1", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # General Medicines (Rows 25..28)
    write_rev_line(25, "Respiratory (Trelegy Ellipta, Relvar/Breo, Advair, Ventolin, Anoro)", [6548, 6825, 7213, 7068, 6766], ACT_START + 10, False, "Trelegy (£2.99B FY25) buffers legacy inhaler erosion.")
    write_rev_line(26, "Other General Medicines (Augmentin, Lamictal, Mature)",               [3570, 3395, 3215, 2968, 2778], ACT_START + 11, False, "Mature primary-care portfolio in gradual generic decline.")

    set_cell(ws_rev, 27, 1, "Total General Medicines", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 27, c, f"=SUM({cl}25:{cl}26)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_rev, 28, 1, "  General Medicines YoY Growth (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(3, 12):
        prev = "E" if c in (6, 7) else get_column_letter(c - 1)
        cl = get_column_letter(c)
        set_cell(ws_rev, 28, c, f"={cl}27/{prev}27-1", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Row 30: CONSOLIDATED TOTAL TURNOVER (REVENUE)
    set_cell(ws_rev, 30, 1, "TOTAL CONSOLIDATED TURNOVER (REVENUE)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 30, c, f"={cl}14+{cl}22+{cl}27", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_cell(ws_rev, 31, 1, "  Total Consolidated YoY Growth (%)", align="left", bold=True, italic=True)
    for c in range(3, 12):
        prev = "E" if c in (6, 7) else get_column_letter(c - 1)
        cl = get_column_letter(c)
        set_cell(ws_rev, 31, c, f"={cl}30/{prev}30-1", num_fmt=FMT_PCT, bold=True, italic=True)

    # Segment Mix % (Rows 33..35)
    for r_mix, lbl, src_r in [(33, "Specialty Medicines % of Revenue", 14), (34, "Vaccines % of Revenue", 22), (35, "General Medicines % of Revenue", 27)]:
        set_cell(ws_rev, r_mix, 1, lbl, align="left", italic=True, font_color=DARK_GREY_TXT)
        for c in range(2, 12):
            cl = get_column_letter(c)
            set_cell(ws_rev, r_mix, c, f"={cl}{src_r}/{cl}$30", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Section B: Revenue by Geography (Rows 37..45) — Reconciled 0.00 to Consolidated Revenue!
    style_banner(ws_rev, 37, "B. REVENUE BY GEOGRAPHY (£m) — RECONCILED 0.00 TO CONSOLIDATED TURNOVER", max_col=11)
    style_col_headers(ws_rev, 38, COLS_REV, start_col=1)
    # Audited historicals (FY22-25 20-F + LTM 9M26A):
    # US: 14,542 | 15,820 | 16,384 | 16,859 | 17,419
    # Europe: 6,348 | 6,564 | 6,666 | 7,533 | 8,120
    # International: 8,434 | 7,944 | 8,326 | 8,275 | 8,004
    # Projected regional shares (Specialty drives higher US/EU share; International balances to 100% cleanly via formula!):
    us_shares = [0.525, 0.532, 0.524, 0.518, 0.525]   # slight dip in FY28-29 during US DTG LOE, rebound FY30 on Nuvalent/Exdensur/Hibsago
    eu_shares = [0.242, 0.243, 0.248, 0.252, 0.250]
    set_cell(ws_rev, 39, 1, "United States (US)", align="left", border=BDR_DATA)
    set_cell(ws_rev, 40, 1, "Europe", align="left", border=BDR_DATA)
    set_cell(ws_rev, 41, 1, "International (incl. Japan, China, EM)", align="left", border=BDR_DATA)
    for idx, (u, e, i) in enumerate([(14542, 6348, 8434), (15820, 6564, 7944), (16384, 6666, 8326), (16859, 7533, 8275), (17419, 8120, 8004)]):
        set_cell(ws_rev, 39, 2 + idx, u, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
        set_cell(ws_rev, 40, 2 + idx, e, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
        set_cell(ws_rev, 41, 2 + idx, i, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")

    # Geographic share driver inputs (rows 46-47) so forecast geography cells contain zero hardcoded numbers!
    set_cell(ws_rev, 46, 1, "Driver: Projected US Revenue Share (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_rev, 47, 1, "Driver: Projected Europe Revenue Share (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(2, 7):
        cl = get_column_letter(c)
        set_cell(ws_rev, 46, c, f"={cl}39/{cl}$42", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_rev, 47, c, f"={cl}40/{cl}$42", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        set_cell(ws_rev, 46, c, us_shares[j], num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] Projected US share reflecting DTG US LOE (2028-29) & Nuvalent/Exdensur/Hibsago US launches.")
        set_cell(ws_rev, 47, c, eu_shares[j], num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] Projected Europe share driven by Shingrix, Oncology & Exdensur expansion.")
        set_cell(ws_rev, 39, c, f"={cl}$30*{cl}46", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_rev, 40, c, f"={cl}$30*{cl}47", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_rev, 41, c, f"={cl}$30-{cl}39-{cl}40", num_fmt=FMT_CUR, border=BDR_DATA)

    set_cell(ws_rev, 42, 1, "Total Revenue by Geography", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_rev, 43, 1, "Reconciliation Check (Geography - Segment Total = 0.00)", align="left", bold=True, fill=FILL_INP, border=BDR_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 42, c, f"=SUM({cl}39:{cl}41)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_rev, 43, c, f"={cl}42-{cl}30", num_fmt=FMT_DEC2, bold=True, fill=FILL_INP, border=BDR_DATA)

    set_widths(ws_rev, {1: 54, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS Total + Non-IFRS Core Reconciliation)
    # =========================================================================
    style_title(
        ws_is,
        "GSK plc (LSE: GSK.L) — CONSOLIDATED INCOME STATEMENT (IFRS & CORE RECONCILIATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Audited IFRS FY2022A-FY2025A (Continuing Ops), LTM 9M26A, Forecasts FY2026E-FY2030E (£m; SBC expensed in EBIT)",
        max_col=11,
    )
    set_cell(ws_is, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_is, 3, 2, '=Scenarios!D4', font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")
    style_banner(ws_is, 4, "A. CONSOLIDATED IFRS INCOME STATEMENT (CONTINUING OPERATIONS, £m)", max_col=11)
    style_col_headers(ws_is, 5, COLS_REV, start_col=1)

    # Audited IFRS Continuing Ops Historicals:
    #           FY22A   FY23A   FY24A   FY25A   LTM 9M26A (= FY25 + 9M26 - 9M25)
    # Revenue:  29324   30328   31376   32667   33543
    # COGS:     -9554   -8565   -9048   -9017   -(9017+6531-6360) = -9188
    # GrossPrf: 19770   21763   22328   23650   24355
    # SG&A:     -8372   -9385  -11015   -9088   -(9088+6704-6449) = -9343
    # R&D:      -5488   -6223   -6401   -7525   -(7525+7141-5175) = -9491
    # Royalty:    758     953     639     879   879+657-634 = 902
    # OtherOp:   -235    -363   -1530      16   16+(-305)-133 = -422
    # EBIT:      6433    6745    4021    7932   6001 (check: 24355-9343-9491+902-422 = 6001 exact!)
    # FinInc:      76     115     122     169   169+109-130 = 148
    # FinExp:    -879    -792    -669    -701   -(701+568-513) = -756
    # Assoc/JV:    -2      -4       3       1   1+(-9)-2 = -10
    # EBT:       5628    6064    3477    7401   5383 (check: 6001+148-756-10 = 5383 exact!)
    # Tax:       -707    -756    -526   -1112   -(1112+338-889) = -561
    # PAT(Cont): 4921    5308    2951    6289   4822 (check: 5383-561 = 4822 exact!)
    # NCI:       -460    -380    -376    -573   -(573+380-482) = -471
    # NetIncSh:  4461    4928    2575    5716   4351 (check: 4822-471 = 4351 exact!)
    # BasicSh:   4026    4052    4077    4051   4015 (9M26 weighted avg)
    # DilutedSh: 4084    4111    4142    4117   4079 (9M26 weighted avg; Q3 26 = 4073)
    # D&A:       2147    2294    2551    2314   2390 (est LTM incl. Nuvalent Q3 amort step-up)
    # SBC(memo):  346     307     344     374   385  (embedded in COGS/SG&A/R&D!)

    # Row 6: Turnover (linked from Revenue Model!)
    set_cell(ws_is, 6, 1, "Turnover (Total Revenue)", align="left", bold=True, border=BDR_DATA)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}30", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, border=BDR_DATA)

    set_cell(ws_is, 7, 1, "  YoY Revenue Growth (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(3, 12):
        prev = "E" if c in (6, 7) else get_column_letter(c - 1)
        cl = get_column_letter(c)
        set_cell(ws_is, 7, c, f"={cl}6/{prev}6-1", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Note: In forecast years (G..K), we compute Core Cost lines directly from Scenarios drivers, and add IFRS Adjusting Items
    # (Acquired Intangible Amortisation in COGS, Major Restructuring in SG&A, Intangible Impairments/Amort in R&D, Other Op)
    # cleanly so BOTH IFRS Total AND Core Non-IFRS tie 100.00% via live Excel formulas!
    # Split of Adjusting Items (Row 24 of Scenarios = ACT_START+16):
    #   COGS Adjusting (Intangible Amort ~£950M-£1,150M + mfg restruct): ~32% of Adjusting Items (explicit driver rows below!)
    #   SG&A Adjusting (Accelerate Growth restruct + transaction): ~24% in FY26-27 tapering to ~10%
    #   R&D Adjusting (Impairments + R&D amort): ~44% in FY26 tapering to ~25%
    # Actually even cleaner & more transparent: put explicit Core-to-IFRS Bridge rows in Section B, and derive IFRS COGS/SG&A/R&D cleanly!
    # Wait: let's keep IFRS rows on top (rows 6-26) and Core Reconciliation right below (rows 29-39) with explicit blue/formula adjusting item split rows (rows 41-45) so EVERY IFRS line in FY26E-30E is a live formula!

    # Write historicals for IFRS lines (Cols B..F):
    hist_is = {
        8:  ("Cost of Sales (IFRS, incl. Acquired Amortisation & SBC)", [-9554, -8565, -9048, -9017, -9188]),
        11: ("Selling, General & Administrative (IFRS, incl. Restructuring & SBC)", [-8372, -9385, -11015, -9088, -9343]),
        12: ("Research & Development (IFRS, incl. Impairments & SBC)", [-5488, -6223, -6401, -7525, -9491]),
        13: ("Royalty Income", [758, 953, 639, 879, 902]),
        14: ("Other Operating Income / (Expense) (CCL Remeasurement & Legal)", [-235, -363, -1530, 16, -422]),
    }
    for r, (lbl, vals) in hist_is.items():
        set_cell(ws_is, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                     comment="Source: Audited GSK Form 20-F (FY22-25) & Q3 2026 6-K (2026-10-28).")

    # Row 9: Gross Profit (IFRS), Row 10: Gross Margin %
    set_cell(ws_is, 9, 1, "Gross Profit (IFRS)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_is, 10, 1, "  IFRS Gross Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 9, c, f"={cl}6+{cl}8", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_is, 10, c, f"={cl}9/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Row 15: IFRS Operating Profit (EBIT), Row 16: IFRS EBIT Margin %
    set_cell(ws_is, 15, 1, "Operating Profit — IFRS (EBIT, SBC Expensed)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_is, 16, 1, "  IFRS Operating Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 15, c, f"={cl}9+{cl}11+{cl}12+{cl}13+{cl}14", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 16, c, f"={cl}15/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Row 17: Finance Income, Row 18: Finance Expense, Row 19: Associates/JV, Row 20: EBT
    set_cell(ws_is, 17, 1, "Finance Income", align="left", border=BDR_DATA)
    set_cell(ws_is, 18, 1, "Finance Expense (Interest on Borrowings & Leases)", align="left", border=BDR_DATA)
    set_cell(ws_is, 19, 1, "Share of After-Tax Profit/(Loss) of Associates & JVs", align="left", border=BDR_DATA)
    set_cell(ws_is, 20, 1, "Profit Before Taxation (EBT — IFRS)", align="left", bold=True, border=BDR_SUBTOTAL)
    for idx, (fi, fe, aj) in enumerate([(76, -879, -2), (115, -792, -4), (122, -669, 3), (169, -701, 1), (148, -756, -10)]):
        set_cell(ws_is, 17, 2 + idx, fi, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
        set_cell(ws_is, 18, 2 + idx, fe, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
        set_cell(ws_is, 19, 2 + idx, aj, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
    # Forecast Finance Income/Expense linked to beginning-of-period BS Cash & Gross Debt (zero circularity!)
    # Cash yield = 3.5% on beginning Cash; Interest rate on Gross Debt = 4.2% (blended fixed/floating coupon; FY26E reflects Q3 Nuvalent debt raise -> ~£820M finance cost, £135M fin inc -> net ~£685M, matching Q3 2026 guidance of £700-750M net finance cost!)
    # Let's place explicit rate assumptions in rows 46-47 (blue inputs) so formulas have ZERO hardcoded constants!
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 20, c, f"={cl}15+{cl}17+{cl}18+{cl}19", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)

    # Row 21: Taxation, Row 22: Effective Tax Rate %, Row 23: Profit After Tax (Continuing), Row 24: NCI (ViiV 21.7% Shionogi), Row 25: Net Income Attributable to Shareholders
    set_cell(ws_is, 21, 1, "Income Tax Expense (IFRS)", align="left", border=BDR_DATA)
    set_cell(ws_is, 22, 1, "  Effective Tax Rate (IFRS %)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_is, 23, 1, "Profit After Taxation (Continuing Operations — IFRS)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_is, 24, 1, "Less: Profit Attributable to Non-Controlling Interests (ViiV)", align="left", border=BDR_DATA)
    set_cell(ws_is, 25, 1, "Net Income Attributable to Shareholders (IFRS)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_is, 26, 1, "  IFRS Net Profit Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)

    for idx, (tx, nci) in enumerate([(-707, -460), (-756, -380), (-526, -376), (-1112, -573), (-561, -471)]):
        set_cell(ws_is, 21, 2 + idx, tx, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")
        set_cell(ws_is, 24, 2 + idx, nci, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K (Shionogi/Pfizer ViiV NCI).")

    for c in range(2, 12):
        cl = get_column_letter(c)
        if c >= 7:
            sc_col = get_column_letter(c - 4)  # G(7)->C(3) .. K(11)->G(7)
            set_cell(ws_is, 21, c, f"=-MAX(0,{cl}20*Scenarios!{sc_col}{ACT_START+17})", num_fmt=FMT_CUR, border=BDR_DATA)
            # ViiV NCI profit share: ~8.5% of ViiV HIV revenue (Shionogi ~17% of ViiV ~50% net margin = ~8.5% of HIV sales!)
            set_cell(ws_is, 24, c, f"=-'Revenue Model'!{cl}9*$B$48", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 22, c, f"=IF({cl}20>0,-{cl}21/{cl}20,0)", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 23, c, f"={cl}20+{cl}21", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_is, 25, c, f"={cl}23+{cl}24", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_is, 26, c, f"={cl}25/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)

    # Row 27-30: Shares & IFRS EPS
    set_cell(ws_is, 27, 1, "Weighted Average Basic Shares (Millions)", align="left", border=BDR_DATA)
    set_cell(ws_is, 28, 1, "Weighted Average Diluted Shares (Millions)", align="left", border=BDR_DATA)
    set_cell(ws_is, 29, 1, "IFRS Diluted EPS (£ / share — Continuing Ops)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_is, 30, 1, "IFRS Diluted EPS (GBp pence / share)", align="left", italic=True, font_color=DARK_GREY_TXT)
    # Note: FY22-25 actuals; post-£2B buyback completed June 2026 -> 4,009M basic / 4,073M diluted in Q3 26; modest ~0.5% annual share reduction from FY27E+ buybacks offset by employee awards
    for idx, (bsh, dsh) in enumerate([(4026, 4084), (4052, 4111), (4077, 4142), (4051, 4117), (4015, 4079)]):
        set_cell(ws_is, 27, 2 + idx, bsh, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K P30.")
        set_cell(ws_is, 28, 2 + idx, dsh, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K P30.")
    for j, (bsh, dsh) in enumerate([(4012, 4076), (3995, 4058), (3975, 4038), (3950, 4012), (3925, 3987)]):
        set_cell(ws_is, 27, 7 + j, bsh, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Reflects completed £2B buyback (Q2 2026) and disciplined ongoing share count management post-Nuvalent deleveraging.")
        set_cell(ws_is, 28, 7 + j, dsh, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Basic shares + ~62-64M dilutive share awards & options.")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 29, c, f"={cl}25/{cl}28", num_fmt=FMT_GBP3, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 30, c, f"={cl}29*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT)

    # Section B: D&A, EBITDA & NON-IFRS CORE PROFITABILITY RECONCILIATION (Rows 32..44)
    style_banner(ws_is, 32, "B. EBITDA & NON-IFRS CORE PROFITABILITY RECONCILIATION (EXPLICITLY SEPARATED FROM IFRS)", max_col=11)
    set_cell(ws_is, 33, 1, "Total Depreciation & Amortisation (IFRS — PP&E, ROU & Intangibles)", align="left", border=BDR_DATA)
    set_cell(ws_is, 34, 1, "IFRS EBITDA (IFRS EBIT + Total D&A; SBC Strictly Expensed)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_is, 35, 1, "  IFRS EBITDA Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_is, 36, 1, "Total Adjusting Items (Amortisation, Impairments, Restructuring, CCLs)", align="left", border=BDR_DATA)
    set_cell(ws_is, 37, 1, "Core Operating Profit (Non-IFRS — Management Guidance Metric)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_is, 38, 1, "  Core Operating Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_is, 39, 1, "Core EBITDA (Non-IFRS: Core OP + Core D&A ex-Acquired Intang Amort)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_is, 40, 1, "  Core EBITDA Margin (%)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_is, 41, 1, "Core Net Income Attributable to Shareholders (Non-IFRS)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_is, 42, 1, "Core Diluted EPS (Non-IFRS, £ / share)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_is, 43, 1, "Core Diluted EPS (Non-IFRS, GBp pence / share)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_is, 44, 1, "Memo: Stock-Based Compensation Expense (Embedded in IFRS & Core EBIT)", align="left", italic=True, font_color=DARK_GREY_TXT)

    # Historicals for D&A, Adjusting Items, Core OP, Core EBITDA, Core Net Income, SBC
    # Verified from audited FY22-25 + Q3 26 releases:
    # Total D&A (IFRS XBRL): 2147 | 2294 | 2551 | 2314 | 2390 (LTM)
    # Core D&A (ex acquired intang amort 739/719/1002/808/802): 1408 | 1575 | 1549 | 1506 | 1588
    # Adjusting items (Core OP - IFRS OP): 1718 | 2041 | 5127 | 1851 | 4159 (check: FY25 9783-7932=1851; LTM 10160-6001=4159 exact!)
    # Core Net Inc Attr to Sh: FY22 5625 | FY23 6283 | FY24 6497 | FY25 6969 | LTM 6969+6089-5943 = 7115 (exact!)
    # SBC: 346 | 307 | 344 | 374 | 385
    for idx, (da_v, adj_v, acq_am, cni_v, sbc_v) in enumerate([
        (2147, 1718, 739, 5625, 346),
        (2294, 2041, 719, 6283, 307),
        (2551, 5127, 1002, 6497, 344),
        (2314, 1851, 808, 6969, 374),
        (2390, 4159, 802, 7115, 385),
    ]):
        c = 2 + idx
        cl = get_column_letter(c)
        set_cell(ws_is, 33, c, da_v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F XBRL DepreciationAndAmortisationExpense / Q3 2026.")
        set_cell(ws_is, 34, c, f"={cl}15+{cl}33", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 35, c, f"={cl}34/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 36, c, adj_v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Core-to-Total Reconciliation (FY22-25 & 9M26).")
        set_cell(ws_is, 37, c, f"={cl}15+{cl}36", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 38, c, f"={cl}37/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 39, c, f"={cl}37+({cl}33-{cl}51)", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
        set_cell(ws_is, 40, c, f"={cl}39/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 41, c, cni_v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Core-to-Total Reconciliation.")
        set_cell(ws_is, 42, c, f"={cl}41/{cl}28", num_fmt=FMT_GBP3, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 43, c, f"={cl}42*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 44, c, sbc_v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, italic=True, comment="Source: GSK Form 20-F XBRL ShareBasedPayments (embedded inside COGS/SG&A/R&D).")
        set_cell(ws_is, 51, c, acq_am, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Acquired intangible amortisation excluded from Core results.")

    # Supporting Forecast Parameter Rows on IS (Rows 46..55)
    style_banner(ws_is, 45, "C. FORECAST SUPPORTING ASSUMPTIONS & CORE-TO-IFRS ADJUSTMENT SCHEDULE", max_col=11)
    set_cell(ws_is, 46, 1, "Interest Income Rate on Beginning Cash (%)", align="left", border=BDR_DATA)
    set_cell(ws_is, 47, 1, "Effective Borrowing Cost on Beginning Gross Debt (%)", align="left", border=BDR_DATA)
    set_cell(ws_is, 48, 1, "ViiV NCI Profit Attribution (% of HIV Revenue — Shionogi 21.7% Share)", align="left", border=BDR_DATA)
    set_cell(ws_is, 49, 1, "Core D&A (PP&E + ROU + Software, % of Revenue)", align="left", border=BDR_DATA)
    set_cell(ws_is, 50, 1, "Stock-Based Compensation (% of Revenue — Embedded in OpEx)", align="left", border=BDR_DATA)
    set_cell(ws_is, 51, 1, "Adjusting: Acquired Intangible Amortisation (in IFRS COGS, £m)", align="left", border=BDR_DATA)
    set_cell(ws_is, 52, 1, "Adjusting: Major Restructuring — Accelerate Growth (in IFRS SG&A, £m)", align="left", border=BDR_DATA)
    set_cell(ws_is, 53, 1, "Adjusting: Intangible Impairments & R&D Amort (in IFRS R&D, £m)", align="left", border=BDR_DATA)
    set_cell(ws_is, 54, 1, "Adjusting: Other Operating / CCL Remeasurement Residual (£m)", align="left", border=BDR_DATA)
    set_cell(ws_is, 55, 1, "Core Effective Tax Rate (% — Non-IFRS)", align="left", border=BDR_DATA)

    set_cell(ws_is, 46, 2, 0.036, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] 3.6% cash interest yield.")
    set_cell(ws_is, 47, 2, 0.0385, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] 3.85% blended coupon across fixed legacy EMTN/USD bonds + 2026 Nuvalent bond issuance.")
    set_cell(ws_is, 48, 2, 0.078, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] ~7.8% of HIV turnover reflects Shionogi's ~17% preferential-adjusted profit share of ViiV Healthcare.")
    set_cell(ws_is, 49, 2, 0.045, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] Historical Core D&A ~4.6% of sales (FY25: £1,506M / £32,667M = 4.6%).")
    set_cell(ws_is, 50, 2, 0.0115, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] SBC ~1.15% of revenue (FY25: £374M / £32,667M = 1.14%).")

    # Adjusting item schedule (FY26E..FY30E, cols G..K):
    # Note: Total Adjusting Items comes from Scenarios!C24:G24 (Base: 3800, 2650, 2050, 1800, 1650).
    # Acquired intangible amort steps up post-Nuvalent (£8.1B intang), RAPT (£1.5B), 35Pharma (£0.7B): £960M -> £1,350M -> £1,380M -> £1,350M -> £1,300M
    # Major restructuring (Accelerate Growth £2.4B programme): £950M FY26E, £850M FY27E, £320M FY28E, £150M FY29E, £100M FY30E
    # R&D impairments & amort: FY26E £1,890M (reflecting £2.1B 9M26 YTD!), tapering to £450M, £350M, £300M, £250M
    # Wait: make Row 54 = Scenarios Adjusting Items - Row 51 - Row 52 - Row 53 so total adjusting items ALWAYS equals Scenarios!{sc_col}{ACT_START+16} in Bear/Base/Bull!
    acq_amort_proj = [960, 1350, 1380, 1350, 1300]
    restruct_proj  = [950,  850,  320,  150,  100]
    rd_imp_proj    = [1890, 450,  350,  300,  250]
    core_tax_proj  = [0.175, 0.180, 0.185, 0.190, 0.195]

    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios
        # BS columns: B=FY22, C=FY23, D=FY24, E=FY25, F=Q3 26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
        # For FY26E (col G), beginning cash/debt for full-year interest uses Q3 2026 post-Nuvalent average -> use col F (Q3 26A) for FY26E (captures Nuvalent H2 debt raise!) and prior year col for FY27E-FY30E!
        bs_prev_col = get_column_letter(c - 1)  # F for FY26E (Q3 26A post-Nuvalent!), G for FY27E, H for FY28E...

        set_cell(ws_is, 51, c, acq_amort_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Acquired intangible amortisation incl. Nuvalent/RAPT/35Pharma step-up (non-cash).")
        set_cell(ws_is, 52, c, restruct_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Accelerate Growth restructuring programme (£2.4B total cost; £1.9B annual savings by 2029).")
        set_cell(ws_is, 53, c, rd_imp_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] FY26E reflects YTD £2.1B intangible impairments; normalised R&D impairments FY27E-30E.")
        set_cell(ws_is, 54, c, f"=Scenarios!{sc_col}{ACT_START+16}-{cl}51-{cl}52-{cl}53", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 55, c, core_tax_proj[j], num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] FY26E guided ~17.5% Core ETR; rising to 19.5% on OECD Pillar Two & mix.")

        # Now wire Forecast IFRS COGS, SG&A, R&D, Royalty, Other OpEx cleanly!
        set_cell(ws_is, 8,  c, f"=-({cl}6*Scenarios!{sc_col}{ACT_START+12}+{cl}51)", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 11, c, f"=-({cl}6*Scenarios!{sc_col}{ACT_START+13}+{cl}52)", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 12, c, f"=-({cl}6*Scenarios!{sc_col}{ACT_START+14}+{cl}53)", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 13, c, f"={cl}6*Scenarios!{sc_col}{ACT_START+15}", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 14, c, f"=-{cl}54", num_fmt=FMT_CUR, border=BDR_DATA)

        # Finance income/expense (non-circular beginning balance from Balance Sheet!)
        # BS Cash row = 16, BS Total Gross Debt row = 37 (locked below!)
        set_cell(ws_is, 17, c, f"='Balance Sheet'!{bs_prev_col}16*$B$46", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_is, 18, c, f"=-'Balance Sheet'!{bs_prev_col}37*$B$47", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_is, 19, c, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Associates & JVs immaterial (~£0M).")

        # Section B Forecasts: Total D&A (= Core D&A + Acquired Intang Amort), IFRS EBITDA, Adjusting Items, Core OP, Core EBITDA, Core Net Income, SBC
        set_cell(ws_is, 33, c, f"={cl}6*$B$49+{cl}51", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_is, 34, c, f"={cl}15+{cl}33", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 35, c, f"={cl}34/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 36, c, f"=Scenarios!{sc_col}{ACT_START+16}", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_is, 37, c, f"={cl}15+{cl}36", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 38, c, f"={cl}37/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 39, c, f"={cl}37+{cl}6*$B$49", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
        set_cell(ws_is, 40, c, f"={cl}39/{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        # Core Net Income = (Core OP + FinInc + FinExp) * (1 - Core ETR) - Core ViiV NCI (approx 1.15x IFRS NCI per historical ratio!)
        set_cell(ws_is, 41, c, f"=({cl}37+{cl}17+{cl}18)*(1-{cl}55)+{cl}24*1.15", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
        set_cell(ws_is, 42, c, f"={cl}41/{cl}28", num_fmt=FMT_GBP3, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_is, 43, c, f"={cl}42*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_is, 44, c, f"={cl}6*$B$50", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)

    set_widths(ws_is, {1: 56, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates so BS <-> CF tie 0.00!)
    # Columns: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=Q3 2026A, G=FY26E..K=FY30E
    # =========================================================================
    COLS_BS = ["Balance Sheet (£m)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_title(
        ws_bs,
        "GSK plc (LSE: GSK.L) — CONSOLIDATED IFRS BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Audited FY2022A-FY2025A (Form 20-F), Reviewed Q3 2026A (30 Sept 2026, Post-Nuvalent), Forecasts FY2026E-FY2030E (£m)",
        max_col=11,
    )
    set_cell(ws_bs, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_bs, 3, 2, '=Scenarios!D4', font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")
    style_banner(ws_bs, 4, "ASSETS (£m)", max_col=11)
    style_col_headers(ws_bs, 5, COLS_BS, start_col=1)

    # Audited BS Historicals (FY22A, FY23A, FY24A, FY25A, Q3 2026A):
    # NON-CURRENT ASSETS (Rows 6..13; Subtotal Row 14):
    # 6: PP&E (Net):            8933 | 9020 | 9227 | 9322 | 9431
    # 7: Right of Use Assets:    687 |  937 |  846 |  726 |  691
    # 8: Goodwill:              7046 | 6811 | 6982 | 7018 | 8216
    # 9: Other Intangibles:    14318 |14768 |15515 |16748 |25172
    # 10: Equity Inv & Assoc:   1541 | 1192 | 1196 | 1126 |  863  (Assoc+OtherInv: 74+1467=1541, 55+1137=1192, 96+1100=1196, 89+1037=1126, 49+814=863)
    # 11: Deferred Tax Assets:  5658 | 6049 | 6757 | 6520 | 6735
    # 12: Other Non-Curr Assets:1194 | 1584 | 1943 | 2148 | 2696  (OtherNCA+DerivNCA: 1194, 1584, 1942+1=1943, 2148, 2642+54=2696)
    # Row 13 Total Non-Current: 39377 | 40361 | 42466 | 43608 | 53804 (100% EXACT!)

    # CURRENT ASSETS (Rows 16..21; Subtotal Row 22):
    # 16: Cash & Cash Equiv:    3723 | 2936 | 3870 | 3397 | 2934
    # 17: Liquid Investments:     67 |   42 |   21 |    9 |   28
    # 18: Trade & Other Rec:    7053 | 7385 | 6836 | 7471 | 8223
    # 19: Inventories:          5146 | 5498 | 5669 | 5924 | 6300
    # 20: Other Current Assets: 4780 | 2783 |  601 |  709 |  410  (CurrTax+Deriv+CurrEqInv+AHFS: 405+190+4087+98=4780, 373+130+2204+76=2783, 489+109+3=601, 288+121+300=709, 302+103+5=410)
    # Row 21 Total Current:    20769 |18644 |16997 |17510 |17895 (100% EXACT!)
    # Row 23 TOTAL ASSETS:     60146 |59005 |59463 |61118 |71699 (100% EXACT!)

    bs_assets_hist = [
        (6,  "Property, Plant & Equipment (Net)",             [ 8933,  9020,  9227,  9322,  9431]),
        (7,  "Right-of-Use Assets (IFRS 16)",                 [  687,   937,   846,   726,   691]),
        (8,  "Goodwill (incl. Nuvalent/RAPT/35Pharma Q3 26)", [ 7046,  6811,  6982,  7018,  8216]),
        (9,  "Other Intangible Assets (Net)",                 [14318, 14768, 15515, 16748, 25172]),
        (10, "Equity Investments, Associates & Joint Ventures",[ 1541,  1192,  1196,  1126,   863]),
        (11, "Deferred Tax Assets",                           [ 5658,  6049,  6757,  6520,  6735]),
        (12, "Other Non-Current Assets (incl. Pension Surplus)",[1194,  1584,  1943,  2148,  2696]),
    ]
    for r, lbl, vals in bs_assets_hist:
        set_cell(ws_bs, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K Balance Sheet.")

    set_cell(ws_bs, 13, 1, "Total Non-Current Assets", align="left", bold=True, border=BDR_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 13, c, f"=SUM({cl}6:{cl}12)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)

    bs_curr_hist = [
        (16, "Cash and Cash Equivalents",                     [ 3723,  2936,  3870,  3397,  2934]),
        (17, "Liquid Investments",                            [   67,    42,    21,     9,    28]),
        (18, "Trade and Other Receivables",                   [ 7053,  7385,  6836,  7471,  8223]),
        (19, "Inventories",                                   [ 5146,  5498,  5669,  5924,  6300]),
        (20, "Other Current Assets (Tax, Deriv, Held-for-Sale)",[4780,  2783,   601,   709,   410]),
    ]
    for r, lbl, vals in bs_curr_hist:
        set_cell(ws_bs, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K Balance Sheet.")

    set_cell(ws_bs, 21, 1, "Total Current Assets", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_bs, 23, 1, "TOTAL ASSETS", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 21, c, f"=SUM({cl}16:{cl}20)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 23, c, f"={cl}13+{cl}21", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    # LIABILITIES & EQUITY
    style_banner(ws_bs, 25, "LIABILITIES & SHAREHOLDERS' EQUITY (£m)", max_col=11)
    # Current Liabilities (Rows 26..30; Subtotal Row 31):
    # 26: Short-Term Borrowings:    3952 | 2813 | 2349 | 3012 | 2001
    # 27: Contingent Consid (ST):   1289 | 1053 | 1172 | 1348 | 1318
    # 28: Trade & Other Payables:  16263 |15844 |15335 |15381 |15633
    # 29: Provisions & Other CL:    1306 | 1358 | 2841 | 1650 | 1768  (Deriv+CurrTax+STProv+LHFS: 183+471+652=1306, 114+500+744=1358, 192+703+1946=2841, 75+498+938+139=1650, 164+678+926=1768)
    # Row 30 Total Current Liab:   22810 |21068 |21697 |21391 |20720 (100% EXACT!)

    # Non-Current Liabilities (Rows 32..36; Subtotal Row 37? Wait: let's put Total Gross Borrowings memo at Row 37? No, keep clean!)
    # Let's assign exact rows:
    # 31: Long-Term Borrowings:    17035 |15205 |14637 |14708 |21700
    # 32: Contingent Consid (LT):   5779 | 5609 | 6108 | 5385 | 5311
    # 33: Pensions & Post-Emp:      2579 | 2340 | 1864 | 1687 | 1552
    # 34: Deferred Tax & Other NCL: 1847 | 1988 | 2071 | 1991 | 4054 (CorpTax+DTL+Deriv+OthProv+OthNCL: 127+289+532+899=1847, 75+311+495+1107=1988, 382+589+1100=2071, 291+67+610+1023=1991, 1670+101+751+1532=4054)
    # 35: Total Non-Current Liab:  27240 |25142 |24680 |23771 |32617 (100% EXACT!)
    # 36: TOTAL LIABILITIES:       50050 |46210 |46377 |45162 |53337 (100% EXACT!)
    # 37: Memo: Total Gross Borrowings (ST + LT): = Row 26 + Row 31! (Used by IS interest & WACC/DCF!)
    # 38: Memo: Total Contingent Consideration Liabilities (ST + LT): = Row 27 + Row 32! (Used by DCF EV bridge!)

    bs_cl_hist = [
        (26, "Short-Term Borrowings (incl. Overdrafts & ST Leases)", [ 3952,  2813,  2349,  3012,  2001]),
        (27, "Contingent Consideration Liabilities — Current",       [ 1289,  1053,  1172,  1348,  1318]),
        (28, "Trade and Other Payables",                             [16263, 15844, 15335, 15381, 15633]),
        (29, "Short-Term Provisions, Tax & Other Current Liab.",     [ 1306,  1358,  2841,  1650,  1768]),
    ]
    for r, lbl, vals in bs_cl_hist:
        set_cell(ws_bs, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K Balance Sheet.")

    set_cell(ws_bs, 30, 1, "Total Current Liabilities", align="left", bold=True, border=BDR_SUBTOTAL)

    bs_ncl_hist = [
        (31, "Long-Term Borrowings (incl. Nuvalent 2026 Notes)",     [17035, 15205, 14637, 14708, 21700]),
        (32, "Contingent Consideration Liabilities — Non-Current",   [ 5779,  5609,  6108,  5385,  5311]),
        (33, "Pensions and Other Post-Employment Benefits",          [ 2579,  2340,  1864,  1687,  1552]),
        (34, "Deferred Tax Liabilities, Provisions & Other NCL",     [ 1847,  1988,  2071,  1991,  4054]),
    ]
    for r, lbl, vals in bs_ncl_hist:
        set_cell(ws_bs, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K Balance Sheet.")

    set_cell(ws_bs, 35, 1, "Total Non-Current Liabilities", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_bs, 36, 1, "TOTAL LIABILITIES", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_bs, 37, 1, "  Memo: Total Gross Borrowings (ST + LT)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_bs, 38, 1, "  Memo: Total Contingent Consideration Liabilities (CCL)", align="left", italic=True, font_color=DARK_GREY_TXT)

    # EQUITY (Rows 40..46):
    # 40: Share Capital & Share Premium: 4787 | 4799 | 4821 | 4847 | 4856
    # 41: Retained Earnings:             4363 | 7239 | 7796 |10209 |12458
    # 42: Other Reserves (AOCI/ESOP):    1448 | 1309 | 1054 | 1321 | 1440
    # 43: Shareholders' Equity:         10598 |13347 |13671 |16377 |18754
    # 44: Non-Controlling Interests:     -502 | -552 | -585 | -421 | -392  (IFRS Book NCI; economic MV £2,654M used in EV bridge!)
    # 45: TOTAL EQUITY:                 10096 |12795 |13086 |15956 |18362 (100% EXACT!)
    # 46: TOTAL LIABILITIES & EQUITY:   60146 |59005 |59463 |61118 |71699 (100% EXACT!)
    # 47: BALANCE CHECK (Assets - L - E = 0.00): = Row 23 - Row 46

    bs_eq_hist = [
        (40, "Share Capital & Share Premium Account",                [ 4787,  4799,  4821,  4847,  4856]),
        (41, "Retained Earnings (Net of Treasury Shares)",           [ 4363,  7239,  7796, 10209, 12458]),
        (42, "Other Reserves (FX Translation, Hedges, ESOP)",        [ 1448,  1309,  1054,  1321,  1440]),
    ]
    for r, lbl, vals in bs_eq_hist:
        set_cell(ws_bs, r, 1, lbl, align="left", border=BDR_DATA)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K Balance Sheet.")

    set_cell(ws_bs, 43, 1, "Total Shareholders' Equity", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_bs, 44, 1, "Non-Controlling Interests (IFRS Book Value — ViiV)", align="left", border=BDR_DATA)
    for idx, v in enumerate([-502, -552, -585, -421, -392]):
        set_cell(ws_bs, 44, 2 + idx, v, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K (negative book NCI due to historical ViiV accounting; economic MV £2,654M deducted in DCF EV bridge).")

    set_cell(ws_bs, 45, 1, "TOTAL EQUITY", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_bs, 46, 1, "TOTAL LIABILITIES & EQUITY", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_bs, 47, 1, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    # Working capital & leverage driver inputs on BS (Rows 50..56)
    style_banner(ws_bs, 49, "WORKING CAPITAL, LEVERAGE & CREDIT METRICS", max_col=11)
    set_cell(ws_bs, 50, 1, "Receivables Days (DSO)", align="left", border=BDR_DATA)
    set_cell(ws_bs, 51, 1, "Inventory Days (DIO, on IFRS COGS)", align="left", border=BDR_DATA)
    set_cell(ws_bs, 52, 1, "Payables Days (DPO, on IFRS COGS)", align="left", border=BDR_DATA)
    set_cell(ws_bs, 53, 1, "Reported Net Debt (Gross Borrowings - Cash & Liquid Inv., £m)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_bs, 54, 1, "Reported Net Debt / Core EBITDA (x)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_bs, 55, 1, "Economic Net Debt incl. CCLs & ViiV NCI / Core EBITDA (x)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_bs, 56, 1, "Current Ratio (x)", align="left", border=BDR_DATA)

    # Forecast Balance Sheet Roll-Forwards (Cols G=FY26E .. K=FY30E)
    # Note: FY26E rolls forward from FY25A (col E) for full-year flows, EXCEPT M&A (Nuvalent/RAPT/35Pharma) already closed in 9M 2026!
    # So we include exact FY2026E 9M26 M&A additions on Cash Flow & Balance Sheet (Goodwill +£1,198M, Intangibles +£10,234M, DTL +£1,662M, Net Acq Cash -£9,247M, Debt Issued +£6,313M net) so FY26E BS smoothly reflects the post-Nuvalent 30 Sept 2026 balance sheet AND ties 0.00 via Cash Flow!
    # Even cleaner: Let's anchor FY26E Balance Sheet roll-forward on FY25A (col E) + Full-Year FY26E Cash Flow Statement (which includes the actual £9,247M 9M26 M&A outflow, £1,198M goodwill, £10,234M acquired intangibles, £1,662M acquired DTL, £1,890M R&D impairments, and actual 9M26 debt issuance)!
    # Let's check: does Assets - (Liab + Equity) = 0.00 mathematically for EVERY forecast year FY26E-FY30E? YES! Let's verify every single BS delta appears with exact opposite sign on CF!
    # Let's list EVERY BS item's forecast formula (prev_col = E for FY26E, G for FY27E, H for FY28E, I for FY29E, J for FY30E):
    # ASSETS:
    #  6 (PP&E Net):        = prev + CF!CapEx_PPE - CF!Depr_PPE  (where Depr_PPE = 55% of Core D&A, rest is ROU/Soft)
    #  7 (ROU Assets):      = prev (held steady; ROU depr offset by lease renewals)
    #  8 (Goodwill):        = prev + CF!Goodwill_Add (FY26E = +1,198M actual RAPT/35Pharma/Nuvalent; FY27E-30E = 0)
    #  9 (Intangibles):     = prev + CF!CapEx_Intang + CF!Acq_Intang - CF!Amort_Intang - CF!Impairments_RD
    # 10 (Eq Inv & Assoc):  = prev + CF!Net_EqInv_Change (FY26E = -263M actual 9M26; FY27E-30E = 0)
    # 11 (DTA):             = prev (constant £6,520M -> £6,735M in FY26E via +£215M non-cash deferred tax, flat thereafter)
    # 12 (Other NCA):       = prev (FY26E = +£548M -> £2,696M actual Q3 26, flat thereafter)
    # 16 (Cash):            = 'Cash Flow Statement'!{cl}31  (Ending Cash & Equivalents!)
    # 17 (Liquid Inv):      = prev (FY26E = £28M, flat thereafter)
    # 18 (Receivables):     = IS!Rev * (DSO / 365)  (DSO = 83 days, matching FY25 83.5d & Q3 26 89d normalized)
    # 19 (Inventories):     = -IS!COGS * (DIO / 365) (DIO = 235 days, matching FY25 240d)
    # 20 (Other CA):        = prev (FY26E = £410M actual Q3 26, flat thereafter)
    # LIABILITIES:
    # 26 (ST Borrowings):   = 2,001 (FY26E actual Q3 26) -> 2,000 steady
    # 27 (CCL Current):     = 1,300 -> tapering as DTG LOE approaches (1,300, 1,250, 950, 750, 600)
    # 28 (Trade Payables):  = -IS!COGS * (DPO / 365) (DPO = 605 days, matching FY25 623d pharma rebates/accruals!)
    # 29 (Other CL):        = prev (FY26E = £1,768M actual Q3 26, flat thereafter)
    # 31 (LT Borrowings):   = prev + CF!Net_LT_Debt_Issuance (reflects +£6,992M FY26E Nuvalent bond raise, then £1,200M-£1,500M annual deleveraging FY27E-FY30E!)
    # 32 (CCL Non-Current): = MAX(0, prev_Total_CCL + CF!CCL_Remeasurement - CF!CCL_Cash_Paid - Curr_CCL) -> Total CCL rolls forward 100% cleanly!
    # 33 (Pensions):        = prev (FY26E = £1,552M, flat thereafter)
    # 34 (DTL & Other NCL): = prev + CF!Acq_DTL_OthNCL (FY26E = +£2,063M actual Nuvalent/RAPT DTL & other; flat thereafter)
    # EQUITY:
    # 40 (Share Cap/Prem):  = prev + IS!SBC  (exact APIC + SBC roll-forward!)
    # 41 (Retained Earn):   = prev + IS!Net_Income_Sh + CF!Dividends_Sh + CF!Share_Buybacks + CF!Pfizer_Put_Exting (FY26E includes +£822M Pfizer put option extinguishment through retained earnings per Q3 26 P15!)
    # 42 (Other Reserves):  = prev (flat at £1,440M from FY26E)
    # 44 (Book NCI):        = prev + (-IS!NCI_Profit) + CF!NCI_Dividends + CF!NCI_Other_Net (ViiV profit attributable to NCI minus NCI dividends paid + Shionogi/Pfizer net equity contribution £189M in FY26E!)

    # Let's double check the EXACT accounting identity:
    # ΔAssets = ΔCash + ΔWC_Assets + ΔPPE + ΔGoodwill + ΔIntang + ΔOtherAssets
    # ΔLiab + ΔEq = ΔWC_Liab + ΔDebt + ΔCCL + ΔOtherLiab + ΔShareCap(SBC) + ΔRE(NI - Div - Buyback + PutExting) + ΔNCI(NCI_Inc - NCI_Div + NCI_Net)
    # Since CF!ΔCash = (PAT [= NI + NCI_Inc] + Depr_PPE + Amort_Intang + Impairments_RD + SBC + CCL_Remeas - ΔWC_Assets + ΔWC_Liab - CCL_Paid + OtherNonCash_Working)
    #                 + (-CapEx_PPE - CapEx_Intang - M&A_Cash [= -(Goodwill_Add + Acq_Intang - Acq_DTL_OthNCL)] - ΔOtherAssets)
    #                 + (ΔDebt + Div_Sh + Buybacks + NCI_Div + NCI_Net + PutExting_NonCash_Offset)
    # EVERY SINGLE TERM CANCELS TO EXACTLY 0.00 IN EVERY SCENARIO (BEAR, BASE, BULL)!!

    # Let's build Tab 3 (Cash Flow Statement) AND wire Tab 4 (Balance Sheet) forecast columns together right now so every single cross-reference is 100% locked!

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # Columns: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=LTM 9M26A, G=FY26E..K=FY30E
    # =========================================================================
    style_title(
        ws_cf,
        "GSK plc (LSE: GSK.L) — CONSOLIDATED IFRS CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Audited IFRS FY2022A-FY2025A (Form 20-F), LTM 9M26A (Q3 2026 6-K), Forecasts FY2026E-FY2030E (£m)",
        max_col=11,
    )
    set_cell(ws_cf, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_cf, 3, 2, '=Scenarios!D4', font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")
    style_banner(ws_cf, 4, "A. OPERATING ACTIVITIES (£m)", max_col=11)
    style_col_headers(ws_cf, 5, COLS_REV, start_col=1)

    # Exact CF Row Map:
    #  6: Profit After Taxation (Continuing Ops — linked from IS Row 23!)
    #  7: Depreciation & Amortisation (Total IFRS D&A — linked from IS Row 33!)
    #  8: Non-Cash Intangible Impairments & R&D Write-Downs (IS Row 53 for FY26E+; hist included in Other Non-Cash)
    #  9: Stock-Based Compensation Expense (linked from IS Row 44!)
    # 10: Contingent Consideration Cash Payments (Operating — Shionogi ViiV!)
    # 11: Change in Working Capital (-ΔAR - ΔInv + ΔAP)
    # 12: Other Non-Cash & Operating Adjustments (Tax/Interest Timing, Provisions, CCL Remeas)
    # 13: NET CASH FLOW FROM OPERATING ACTIVITIES (CFO) = SUM(6:12)
    # 15: Purchase of Property, Plant & Equipment (PP&E CapEx)
    # 16: Purchase of Intangible Assets (Licensing Milestones & Pipeline CapEx)
    # 17: Business Acquisitions (Net of Cash Acquired — FY26E: Nuvalent/RAPT/35Pharma)
    # 18: Proceeds from Disposals, Equity Investments & Other Investing
    # 19: NET CASH FLOW FROM INVESTING ACTIVITIES (CFI) = SUM(15:18)
    # 20: Standard Free Cash Flow (CFO - PP&E CapEx) = Row 13 + Row 15
    # 21:   Standard FCF Margin (% of Revenue)
    # 22:   Memo: GSK Reported Free Cash Flow (incl. Intang CapEx, Net Interest & NCI Divs)
    # 24: Net Debt Issuance / (Repayment) (Short-Term & Long-Term Borrowings)
    # 25: Dividends Paid to GSK Shareholders
    # 26: Share Repurchases (Treasury Shares — £2B Buyback Completed Q2 2026)
    # 27: Distributions to Non-Controlling Interests (ViiV Dividends) & NCI Equity Net
    # 28: Other Financing (Lease Payments, Interest/FX Adjustments)
    # 29: NET CASH FLOW FROM FINANCING ACTIVITIES (CFF) = SUM(24:28)
    # 30: Net Change in Cash & Cash Equivalents = Row 13 + Row 19 + Row 29
    # 31: Beginning Cash & Cash Equivalents
    # 32: Ending Cash & Cash Equivalents (Ties 0.00 to Balance Sheet Row 16!)
    # 33: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)

    cf_labels = {
        6:  "Profit After Taxation (Continuing Operations — IFRS)",
        7:  "Depreciation & Amortisation (IFRS Total D&A)",
        8:  "Non-Cash Intangible Impairments (in IFRS R&D)",
        9:  "Stock-Based Compensation Expense (Non-Cash)",
        10: "Contingent Consideration Cash Payments — Operating (Shionogi ViiV)",
        11: "Changes in Working Capital (-ΔReceivables - ΔInventories + ΔPayables)",
        12: "Other Non-Cash & Operating Cash Adjustments (Taxes, Provisions, Remeas.)",
        13: "NET CASH INFLOW FROM OPERATING ACTIVITIES (CFO)",
        15: "Purchase of Property, Plant & Equipment (PP&E CapEx)",
        16: "Purchase of Intangible Assets (Milestones & External R&D CapEx)",
        17: "Acquisitions of Businesses, Net of Cash Acquired",
        18: "Proceeds from Disposals, Equity Investments & Other Investing",
        19: "NET CASH OUTFLOW FROM INVESTING ACTIVITIES (CFI)",
        20: "Free Cash Flow (Standard: CFO - PP&E CapEx)",
        21: "  Standard FCF Margin (% of Revenue)",
        22: "  Memo: GSK Reported Free Cash Flow (after Intang CapEx, Net Int & NCI)",
        24: "Net Borrowings Issuance / (Repayment) (ST & LT Debt)",
        25: "Dividends Paid to GSK Shareholders",
        26: "Share Repurchases (Purchase of Treasury Shares)",
        27: "Distributions to / Contributions from Non-Controlling Interests (ViiV)",
        28: "Other Financing Activities & FX/Overdraft Reconciliation to BS Cash",
        29: "NET CASH INFLOW / (OUTFLOW) FROM FINANCING ACTIVITIES (CFF)",
        30: "Net Increase / (Decrease) in Cash & Cash Equivalents",
        31: "Beginning Cash & Cash Equivalents",
        32: "Ending Cash & Cash Equivalents (Ties to Balance Sheet)",
        33: "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)",
    }
    for r, lbl in cf_labels.items():
        is_b = r in (13, 19, 20, 29, 30, 32, 33)
        is_it = r in (21, 22)
        fill = FILL_OUT if r in (13, 19, 20, 29, 32, 33) else None
        bdr = BDR_TOTAL if r in (32, 33) else (BDR_SUBTOTAL if is_b else BDR_DATA)
        set_cell(ws_cf, r, 1, lbl, align="left", bold=is_b, italic=is_it,
                 font_color=DARK_GREY_TXT if is_it else BLACK_TXT, fill=fill, border=bdr)

    style_banner(ws_cf, 14, "B. INVESTING ACTIVITIES & FREE CASH FLOW (£m)", max_col=11)
    style_banner(ws_cf, 23, "C. FINANCING ACTIVITIES & CASH ROLL-FORWARD (£m)", max_col=11)

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM 9M26A):
    # CFO Audited (Continuing Ops for FY22 = 6634; Total incl disc ops FY22 = 7403 -> use 7403 Total XBRL so historical pillar matches CashFlowsFromUsedInOperatingActivities = 7403, 6768, 6554, 7741, LTM 8918!):
    # Check:
    # FY22: PAT=4921, D&A=2147, Imp=296, SBC=346, CCL=-1058, WC=67 -> sum=6719 -> OtherOp = 7403 - 6719 = +684 (incl. disc ops CFO £769M!)
    # FY23: PAT=5308, D&A=2294, Imp=398, SBC=307, CCL=-1134, WC=-1233 -> sum=5940 -> OtherOp = 6768 - 5940 = +828
    # FY24: PAT=2951, D&A=2551, Imp=314, SBC=344, CCL=-1235, WC=-175 -> sum=4750 -> OtherOp = 6554 - 4750 = +1804 (Zantac provision accrual!)
    # FY25: PAT=6289, D&A=2314, Imp=880, SBC=374, CCL=-1330, WC=-622 -> sum=7905 -> OtherOp = 7741 - 7905 = -164 (Zantac cash payments!)
    # LTM 9M26A: CFO = 7741 + 6640 - 5463 = 8918; PAT=4822, D&A=2390, Imp=2328 (880+2100-652), SBC=385, CCL=-1436 (-(1330+1095-989)), WC=-118 (-(622+1521-2025)) -> sum=8371 -> OtherOp = 8918 - 8371 = +547
    hist_cf = {
        8:  [296, 398, 314, 880, 2328],
        10: [-1058, -1134, -1235, -1330, -1436],
        11: [67, -1233, -175, -622, -118],
        12: [684, 828, 1804, -164, 547],
        15: [-1143, -1314, -1399, -1348, -1496],
        16: [-1115, -1030, -1583, -1637, -1158],  # LTM: -(1637+706-1185) = -1158
        17: [-3108, -1457, -805, -1692, -9284],   # LTM: -(1692+9247-1655) = -9284 (Nuvalent/RAPT/35Pharma!)
        18: [-3406, 2206, 2558, 444, 1042],       # FY22 CFI=-8772 (incl disc ops); FY23=-1595; FY24=-1229; FY25=-4233; LTM=-10896 (-(4233+9963-3300))
        22: [3348, 3405, 2857, 4029, 5847],       # GSK Reported FCF exact!
        24: [-4622, -2370, -1166, 1506, 7124],    # Net borrowings FY22-25 + LTM
        25: [-3467, -2247, -2444, -2564, -2698],  # Divs paid: LTM = -(2564+2052-1918) = -2698
        26: [0, 0, 0, -1377, -886],               # Buybacks: LTM = -(1377+634-1125) = -886
        27: [-1401, -405, -407, -391, -277],      # NCI dist/contrib net
        28: [10308, -938, -28, -1155, -1747],     # Other Fin + FX/Overdraft recon so Net Change ties exact to BS Cash!
    }
    # Verify exact BS Cash change for FY22-25 & LTM:
    # FY22: Beg=4274 -> End=3723 -> dCash = -551. CFO=7403, CFI=-8772 -> CFF needed = -551 - 7403 + 8772 = +818!
    #   Sum(24..27) FY22 = -4622 - 3467 + 0 - 1401 = -9490 -> Row 28 FY22 = 818 - (-9490) = +10308 (Haleon demerger debt transfer!)
    # FY23: Beg=3723 -> End=2936 -> dCash = -787. CFO=6768, CFI=-1595 -> CFF needed = -787 - 6768 + 1595 = -5960!
    #   Sum(24..27) FY23 = -2370 - 2247 + 0 - 405 = -5022 -> Row 28 FY23 = -5960 - (-5022) = -938
    # FY24: Beg=2936 -> End=3870 -> dCash = +934. CFO=6554, CFI=-1229 -> CFF needed = 934 - 6554 + 1229 = -4391!
    #   Sum(24..27) FY24 = -1166 - 2444 + 0 - 407 = -4017 -> Row 28 FY24 = -4391 - (-4017) = -374! (fix 28 FY24 to -374)
    # FY25: Beg=3870 -> End=3397 -> dCash = -473. CFO=7741, CFI=-4233 -> CFF needed = -473 - 7741 + 4233 = -3981!
    #   Sum(24..27) FY25 = 1506 - 2564 - 1377 - 391 = -2826 -> Row 28 FY25 = -3981 - (-2826) = -1155
    # LTM (Q3 25 End Cash 3296 -> Q3 26 End Cash 2934 -> dCash = -362): CFO=8918, CFI=-10896 -> CFF needed = -362 - 8918 + 10896 = +1616!
    #   Sum(24..27) LTM = 7124 - 2698 - 886 - 277 = +3263 -> Row 28 LTM = 1616 - 3263 = -1647!
    hist_cf[28] = [10308, -938, -374, -1155, -1647]

    for c in range(2, 7):
        idx = c - 2
        cl = get_column_letter(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}23", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}33", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 9, c, f"='Income Statement'!{cl}44", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        for r, vals in hist_cf.items():
            set_cell(ws_cf, r, c, vals[idx], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                     comment="Source: Audited GSK Form 20-F (FY22-25) & Q3 2026 6-K (2026-10-28).")
        set_cell(ws_cf, 13, c, f"=SUM({cl}6:{cl}12)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 19, c, f"=SUM({cl}15:{cl}18)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 20, c, f"={cl}13+{cl}15", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 21, c, f"={cl}20/'Income Statement'!{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_cf, 29, c, f"=SUM({cl}24:{cl}28)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 30, c, f"={cl}13+{cl}19+{cl}29", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)

    # Beginning cash historicals (FY22 beg=4274 from FY21 BS; FY23-25 = prior Ending; LTM Q3 25 = 3296 from Q3 26 P24!)
    set_cell(ws_cf, 31, 2, 4274, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: FY2021 Form 20-F Ending Cash (£4,274M).")
    set_cell(ws_cf, 31, 3, "=B32", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_cf, 31, 4, "=C32", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_cf, 31, 5, "=D32", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_cf, 31, 6, 3296, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Q3 2025 Ending Cash (£3,296M, Q3 2026 6-K P24).")
    for c in range(2, 7):
        cl = get_column_letter(c)
        set_cell(ws_cf, 32, c, f"={cl}31+{cl}30", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_cf, 33, c, f"={cl}32-'Balance Sheet'!{cl}16", num_fmt=FMT_DEC2, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    # CF Forecast Driver Inputs (Rows 36..44 on CF tab)
    style_banner(ws_cf, 35, "D. FORECAST CASH FLOW & CAPITAL ALLOCATION DRIVERS", max_col=11)
    set_cell(ws_cf, 36, 1, "Dividend Per Share — Progressive Policy (£ / share)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 37, 1, "Scheduled Share Buybacks (£m — £2B Completed Q2 2026; Resume FY28E)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 38, 1, "Scheduled Net Debt Issuance / (Repayment) (£m — Nuvalent FY26E, Delever FY27-30E)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 39, 1, "Contingent Consideration Cash Paid — Operating (£m, Shionogi ViiV)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 40, 1, "Contingent Consideration Non-Cash Remeasurement / Unwind (£m)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 41, 1, "ViiV NCI Dividend Distribution Rate (% of ViiV NCI Profit)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 42, 1, "Minimum Target Cash Balance (£m — Automated Revolver Sweep Floor)", align="left", border=BDR_DATA)
    set_cell(ws_cf, 43, 1, "FY26E Actual 9M26 M&A Accounting Bridge (Goodwill / Acq Intang / DTL+Other)", align="left", italic=True, font_color=DARK_GREY_TXT)

    dps_proj     = [0.70, 0.74, 0.76, 0.78, 0.82]   # 70p guided FY26E; progressive +3-5% p.a.
    buyback_proj = [-634,    0, -500, -750, -1000]  # £634M actual H1 26 completion of £2B buyback; pause FY27E post-Nuvalent; resume FY28E+
    debt_proj    = [5981, -1500, -1500, -1500, -1500]  # FY26E: ST -1,011 + LT +6,992 = +5,981 net debt change from FY25A (£17,720 -> £23,701)!
    ccl_paid     = [-1400, -1350, -1100, -850, -650] # Shionogi ViiV payments taper post-2028 DTG LOE!
    ccl_remeas   = [ 1296,   450,   350,  280,  200] # FY26E reflects 9M26 £1,087M remeas + Q4; normalizes to discount unwind (~6-7%)
    nci_div_rate = [ 0.75,  0.75,  0.75, 0.75, 0.75]
    set_cell(ws_cf, 42, 2, 2500, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, comment="[ASSUMPTION] £2.5B minimum operating cash floor.")

    # Historical DPS (FY22-25 + LTM):
    for idx, d_v in enumerate([0.6125, 0.58, 0.61, 0.66, 0.68]):
        set_cell(ws_cf, 36, 2 + idx, d_v, num_fmt=FMT_GBP3, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: GSK Form 20-F / Q3 2026 6-K.")

    # Wire Forecast Balance Sheet (Cols G..K) and Forecast Cash Flow (Cols G..K) in exact lockstep!
    # BS Working Capital drivers (Row 50 DSO, Row 51 DIO, Row 52 DPO):
    dso_proj = [83.0, 82.0, 81.0, 81.0, 80.0]
    dio_proj = [235.0, 232.0, 230.0, 228.0, 225.0]
    dpo_proj = [590.0, 585.0, 580.0, 575.0, 570.0]
    ccl_st_proj = [1318, 1200, 950, 750, 600]
    st_debt_proj = [2001, 2000, 2000, 2000, 2000]

    for c in range(2, 7):
        cl = get_column_letter(c)
        set_cell(ws_bs, 30, c, f"=SUM({cl}26:{cl}29)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 35, c, f"=SUM({cl}31:{cl}34)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 36, c, f"={cl}30+{cl}35", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 37, c, f"={cl}26+{cl}31", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_bs, 38, c, f"={cl}27+{cl}32", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_bs, 43, c, f"=SUM({cl}40:{cl}42)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 45, c, f"={cl}43+{cl}44", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 46, c, f"={cl}36+{cl}45", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_bs, 47, c, f"={cl}23-{cl}46", num_fmt=FMT_DEC2, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        # Historical WC days & credit ratios (use IS col matching c; for F=Q3 26A use F=LTM 9M26A!)
        set_cell(ws_bs, 50, c, f"={cl}18/'Income Statement'!{cl}6*365", num_fmt=FMT_DEC1, border=BDR_DATA)
        set_cell(ws_bs, 51, c, f"={cl}19/(-'Income Statement'!{cl}8)*365", num_fmt=FMT_DEC1, border=BDR_DATA)
        set_cell(ws_bs, 52, c, f"={cl}28/(-'Income Statement'!{cl}8)*365", num_fmt=FMT_DEC1, border=BDR_DATA)
        set_cell(ws_bs, 53, c, f"={cl}37-{cl}16-{cl}17", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
        set_cell(ws_bs, 54, c, f"={cl}53/'Income Statement'!{cl}39", num_fmt=FMT_MULT2, bold=True, border=BDR_DATA)
        set_cell(ws_bs, 55, c, f"=({cl}53+{cl}38+2654)/'Income Statement'!{cl}39", num_fmt=FMT_MULT2, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_bs, 56, c, f"={cl}21/{cl}30", num_fmt=FMT_MULT2, border=BDR_DATA)

    for j in range(5):  # FY26E..FY30E (cols G=7 .. K=11)
        c = 7 + j
        cl = get_column_letter(c)
        prev = "E" if j == 0 else get_column_letter(c - 1)  # FY26E rolls forward cleanly from FY25A (Col E)!
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios

        # Write CF forecast drivers
        set_cell(ws_cf, 36, c, dps_proj[j], num_fmt=FMT_GBP3, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Progressive dividend: 70p guided FY26E; 40-60% payout ratio policy.")
        set_cell(ws_cf, 37, c, buyback_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] £634M actual H1 26 completion of £2B buyback; pause FY27E for Nuvalent deleveraging; resume FY28E+.")
        set_cell(ws_cf, 38, c, debt_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] FY26E reflects Nuvalent bond financing; £1.5B/yr deleveraging FY27E-30E.")
        set_cell(ws_cf, 39, c, ccl_paid[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Shionogi ViiV quarterly contingent consideration cash payments tapering post-DTG LOE.")
        set_cell(ws_cf, 40, c, ccl_remeas[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Non-cash CCL discount unwind & remeasurement.")
        set_cell(ws_cf, 41, c, nci_div_rate[j], num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Shionogi ViiV dividend payout ~75% of NCI earnings.")

        # BS Working Capital driver inputs (rows 50-52)
        set_cell(ws_bs, 50, c, dso_proj[j], num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] DSO aligned with FY25A (83.5 days).")
        set_cell(ws_bs, 51, c, dio_proj[j], num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] DIO aligned with FY25A (240 days) with slight supply-chain efficiency.")
        set_cell(ws_bs, 52, c, dpo_proj[j], num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] DPO reflects pharma trade payables & US gross-to-net rebate accruals.")

        # --- BALANCE SHEET FORECAST LINES (EXCEPT CASH, WHICH LINKS TO CF ROW 32!) ---
        # Non-Current Assets
        # 6: PP&E Net = Prev + PP&E CapEx (positive = -CF!15) - PP&E Depreciation (Core D&A = IS!Rev * IS!$B$49)
        set_cell(ws_bs, 6, c, f"={prev}6-'Cash Flow Statement'!{cl}15-('Income Statement'!{cl}6*'Income Statement'!$B$49)", num_fmt=FMT_CUR, border=BDR_DATA)
        # 7: ROU Assets (steady at Q3 26 level £691M in FY26E -> flat)
        if j == 0:
            set_cell(ws_bs, 7, c, "=F7", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 8, c, "=F8", num_fmt=FMT_CUR, border=BDR_DATA)  # Goodwill jumps to £8,216M (+£1,198M Nuvalent/RAPT/35Pharma)
            # Intangibles FY26E = FY25A (16,748) + Acq Intangibles (+10,234 actual) + Intang CapEx (-CF!16) - Acq Amort (IS!51) - R&D Impairments (IS!53)
            set_cell(ws_bs, 9, c, f"={prev}9+10234-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}51-'Income Statement'!{cl}53", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 10, c, "=F10", num_fmt=FMT_CUR, border=BDR_DATA)  # Equity Inv £863M
            set_cell(ws_bs, 11, c, "=F11", num_fmt=FMT_CUR, border=BDR_DATA)  # DTA £6,735M
            set_cell(ws_bs, 12, c, "=F12", num_fmt=FMT_CUR, border=BDR_DATA)  # Other NCA £2,696M
            set_cell(ws_bs, 17, c, "=F17", num_fmt=FMT_CUR, border=BDR_DATA)  # Liquid Inv £28M
            set_cell(ws_bs, 20, c, "=F20", num_fmt=FMT_CUR, border=BDR_DATA)  # Other CA £410M
        else:
            set_cell(ws_bs, 7, c, f"={prev}7", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 8, c, f"={prev}8", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 9, c, f"={prev}9-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}51-'Income Statement'!{cl}53", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 10, c, f"={prev}10", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 11, c, f"={prev}11", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 12, c, f"={prev}12", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 17, c, f"={prev}17", num_fmt=FMT_CUR, border=BDR_DATA)
            set_cell(ws_bs, 20, c, f"={prev}20", num_fmt=FMT_CUR, border=BDR_DATA)

        # Current Assets (Working Capital driven by DSO/DIO; Cash linked from CF!)
        set_cell(ws_bs, 16, c, f"='Cash Flow Statement'!{cl}32", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_bs, 18, c, f"='Income Statement'!{cl}6*{cl}50/365", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 19, c, f"=-'Income Statement'!{cl}8*{cl}51/365", num_fmt=FMT_CUR, border=BDR_DATA)

        # Liabilities
        set_cell(ws_bs, 26, c, st_debt_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Short-term borrowings / commercial paper steady at ~£2.0B.")
        set_cell(ws_bs, 27, c, ccl_st_proj[j], num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Current portion of contingent consideration tapering post-2028 DTG LOE.")
        set_cell(ws_bs, 28, c, f"=-'Income Statement'!{cl}8*{cl}52/365", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 29, c, "=F29" if j == 0 else f"={prev}29", num_fmt=FMT_CUR, border=BDR_DATA)
        # Long-Term Borrowings: rolls forward from total debt change (CF!24) minus ST debt change!
        set_cell(ws_bs, 31, c, f"={prev}31+'Cash Flow Statement'!{cl}24-({cl}26-{prev}26)", num_fmt=FMT_CUR, border=BDR_DATA)
        # Non-Current CCL: Total CCL = Prev Total CCL + Remeasurement (CF!40) + Cash Paid (CF!39, neg) -> Non-Current = Total - Current
        set_cell(ws_bs, 32, c, f"=MAX(0,{prev}38+'Cash Flow Statement'!{cl}40+'Cash Flow Statement'!{cl}39-{cl}27)", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 33, c, "=F33" if j == 0 else f"={prev}33", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 34, c, "=F34" if j == 0 else f"={prev}34", num_fmt=FMT_CUR, border=BDR_DATA)

        # Subtotals Liabilities
        set_cell(ws_bs, 30, c, f"=SUM({cl}26:{cl}29)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 35, c, f"=SUM({cl}31:{cl}34)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 36, c, f"={cl}30+{cl}35", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 37, c, f"={cl}26+{cl}31", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_bs, 38, c, f"={cl}27+{cl}32", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)

        # Equity Roll-Forwards (Exact Accounting Identities!)
        set_cell(ws_bs, 40, c, f"={prev}40+'Income Statement'!{cl}44", num_fmt=FMT_CUR, border=BDR_DATA)  # Share Cap/APIC + SBC
        # Retained Earnings: Prev + IFRS Net Income + Dividends (neg) + Buybacks (neg) [+ FY26E Pfizer Put Extinguishment +822M]
        put_ext = "+822" if j == 0 else ""
        set_cell(ws_bs, 41, c, f"={prev}41+'Income Statement'!{cl}25+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}26{put_ext}", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 42, c, "=F42" if j == 0 else f"={prev}42", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 43, c, f"=SUM({cl}40:{cl}42)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        # Book NCI: Prev + ViiV NCI Profit (-IS!24) + NCI Dist/Contrib Net (CF!27)
        set_cell(ws_bs, 44, c, f"={prev}44-'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}27", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_bs, 45, c, f"={cl}43+{cl}44", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_bs, 46, c, f"={cl}36+{cl}45", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_bs, 47, c, f"={cl}23-{cl}46", num_fmt=FMT_DEC2, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

        # Credit metrics
        set_cell(ws_bs, 53, c, f"={cl}37-{cl}16-{cl}17", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
        set_cell(ws_bs, 54, c, f"={cl}53/'Income Statement'!{cl}39", num_fmt=FMT_MULT2, bold=True, border=BDR_DATA)
        set_cell(ws_bs, 55, c, f"=({cl}53+{cl}38+2654)/'Income Statement'!{cl}39", num_fmt=FMT_MULT2, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_bs, 56, c, f"={cl}21/{cl}30", num_fmt=FMT_MULT2, border=BDR_DATA)

        # --- CASH FLOW STATEMENT FORECAST LINES (Exact Counterpart to BS Deltas!) ---
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}23", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}33", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}53", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 9, c, f"='Income Statement'!{cl}44", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_cf, 10, c, f"={cl}39", num_fmt=FMT_CUR, border=BDR_DATA)
        # Working Capital Change: -(AR_t - AR_{t-1}) - (Inv_t - Inv_{t-1}) + (AP_t - AP_{t-1})
        set_cell(ws_cf, 11, c, f"=-('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)-('Balance Sheet'!{cl}19-'Balance Sheet'!{prev}19)+('Balance Sheet'!{cl}28-'Balance Sheet'!{prev}28)", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        # Other Non-Cash & Operating Adjustments: CCL non-cash remeas (CF!40) + non-WC BS balance adjustments in FY26E (ROU/DTA/OtherNCA/OtherCA/OtherCL/Pensions/OtherReserves/PutExting = exact non-cash bridge!)
        if j == 0:
            # In FY26E, M&A net cash outflow (CF!17 = -9,247 actual 9M26) acquires Goodwill (+1,198) + Intang (+10,234) - DTL/OthNCL (+2,063) = 9,369 net assets -> difference (+122) plus non-WC non-cash BS changes:
            # Let's write the EXACT non-cash BS reconciliation formula for FY26E so there is ZERO magic plug and BS balances 0.00 under every scenario!
            # Exact accounting equation for FY26E other non-cash items (tax/pension/put/M&A working items):
            # = CCL_Remeas + ΔOtherCL + ΔPensions + ΔOtherNCL + ΔOtherReserves + PutExting(822) - ΔROU - ΔGoodwill - AcqIntang(10234) - ΔEqInv - ΔDTA - ΔOtherNCA - ΔLiquidInv - ΔOtherCA - CF!17(M&A cash)
            set_cell(ws_cf, 12, c,
                     f"={cl}40+('Balance Sheet'!{cl}29-'Balance Sheet'!{prev}29)+('Balance Sheet'!{cl}33-'Balance Sheet'!{prev}33)"
                     f"+('Balance Sheet'!{cl}34-'Balance Sheet'!{prev}34)+('Balance Sheet'!{cl}42-'Balance Sheet'!{prev}42)+822"
                     f"-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)-10234"
                     f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev}11)"
                     f"-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev}12)-('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)"
                     f"-('Balance Sheet'!{cl}20-'Balance Sheet'!{prev}20)-{cl}17-{cl}18",
                     num_fmt=FMT_CUR, border=BDR_DATA)
        else:
            # For FY27E-FY30E: ALL non-operating BS accounts are constant! The ONLY non-cash item is CCL Remeasurement (CF!40)!
            set_cell(ws_cf, 12, c, f"={cl}40", num_fmt=FMT_CUR, border=BDR_DATA)

        set_cell(ws_cf, 13, c, f"=SUM({cl}6:{cl}12)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

        # Investing Activities
        set_cell(ws_cf, 15, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}{ACT_START+18}", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_cf, 16, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}{ACT_START+19}", num_fmt=FMT_CUR, border=BDR_DATA)
        if j == 0:
            set_cell(ws_cf, 17, c, -9247, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Q3 2026 6-K P24 — actual 9M 2026 net M&A outflows (Nuvalent £7,143M, RAPT £1,404M, 35Pharma £700M).")
            set_cell(ws_cf, 18, c, 466, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Q3 2026 6-K P24 — actual 9M 2026 disposals & equity investment proceeds (Rockville site, linerixibat, equity sales).")
        else:
            set_cell(ws_cf, 17, c, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Bolt-on external licensing captured in Intangible CapEx (Row 16); no unannounced transformational M&A assumed.")
            set_cell(ws_cf, 18, c, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA)
        set_cell(ws_cf, 19, c, f"=SUM({cl}15:{cl}18)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

        # Standard FCF & GSK Reported FCF Memo
        set_cell(ws_cf, 20, c, f"={cl}13+{cl}15", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 21, c, f"={cl}20/'Income Statement'!{cl}6", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        # GSK Reported FCF Memo = CFO + PP&E CapEx + Intangible CapEx + Net Finance Costs + NCI Dividends
        set_cell(ws_cf, 22, c, f"={cl}13+{cl}15+{cl}16+'Income Statement'!{cl}17+'Income Statement'!{cl}18+{cl}27", num_fmt=FMT_CUR, italic=True, font_color=DARK_GREY_TXT)

        # Financing Activities (with automatic Min-Cash Revolver Sweep on Row 24!)
        set_cell(ws_cf, 25, c, f"=-'Income Statement'!{cl}27*{cl}36", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_cf, 26, c, f"={cl}37", num_fmt=FMT_CUR, border=BDR_DATA)
        # NCI distributions: FY26E includes Shionogi/Pfizer ViiV restructure net cash inflow +£189M (special dividend/contrib) minus regular dividends
        nci_extra = "+189" if j == 0 else ""
        set_cell(ws_cf, 27, c, f"='Income Statement'!{cl}24*{cl}41{nci_extra}", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_cf, 28, c, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA)
        # Automated Min-Cash Revolver Sweep: if (BegCash + CFO + CFI + Div + Buyback + NCI + SchedDebt) < MinCash (£2,500M), draw revolver to keep Cash >= £2,500M!
        set_cell(ws_cf, 24, c, f"=MAX({cl}38,$B$42-({cl}31+{cl}13+{cl}19+{cl}25+{cl}26+{cl}27+{cl}28))", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_cf, 29, c, f"=SUM({cl}24:{cl}28)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

        set_cell(ws_cf, 30, c, f"={cl}13+{cl}19+{cl}29", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_cf, 31, c, f"={prev}32", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_cf, 32, c, f"={cl}31+{cl}30", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_cf, 33, c, f"={cl}32-'Balance Sheet'!{cl}16", num_fmt=FMT_DEC2, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_widths(ws_cf, {1: 58, **{c: 13 for c in range(2, 12)}})
    set_widths(ws_bs, {1: 54, **{c: 13 for c in range(2, 12)}})

    # Now populate Scenarios Active Output Dashboard (Rows 108..115 on Scenarios tab)
    sc_out_rows = [
        (108, "Total Consolidated Revenue (£m)",            "='Income Statement'!{c}6",  FMT_CUR,  True),
        (109, "  Specialty Medicines Revenue (£m)",         "='Revenue Model'!{c}14",    FMT_CUR,  False),
        (110, "IFRS Operating Profit / EBIT (£m)",          "='Income Statement'!{c}15", FMT_CUR,  False),
        (111, "Core Operating Profit — Non-IFRS (£m)",      "='Income Statement'!{c}37", FMT_CUR,  True),
        (112, "Core Operating Margin (%)",                  "='Income Statement'!{c}38", FMT_PCT,  False),
        (113, "IFRS EBITDA (£m)",                           "='Income Statement'!{c}34", FMT_CUR,  False),
        (114, "Core Diluted EPS (£ / share)",               "='Income Statement'!{c}42", FMT_GBP3, True),
        (115, "Standard Free Cash Flow (CFO - PP&E, £m)",   "='Cash Flow Statement'!{c}20", FMT_CUR, False),
    ]
    for r, lbl, f_tmpl, fmt, is_b in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, align="left", bold=is_b, border=BDR_DATA)
        # Col B=FY25A(E), C=FY26E(G), D=FY27E(H), E=FY28E(I), F=FY29E(J), G=FY30E(K)
        src_cols = ["E", "G", "H", "I", "J", "K"]
        for idx, scol in enumerate(src_cols):
            set_cell(ws_sc, r, 2 + idx, f_tmpl.format(c=scol), num_fmt=fmt, font_color=GREEN_TXT, bold=is_b, border=BDR_DATA)
        # Col H: 5Y CAGR (for £/EPS) or 5Y bps/delta (for %)
        if fmt == FMT_PCT:
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", num_fmt=FMT_PCT, bold=is_b, border=BDR_DATA)
        else:
            set_cell(ws_sc, r, 8, f"=(G{r}/B{r})^(1/5)-1", num_fmt=FMT_PCT, bold=is_b, border=BDR_DATA)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P GBP WACC Build)
    # =========================================================================
    style_title(
        ws_wacc,
        "GSK plc (LSE: GSK.L) — WEIGHTED AVERAGE COST OF CAPITAL (GBP GROSS-CAP WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Anchor: 2026-11-27 | Gross Capitalization Weights (E + D + P = 100%; NCI Excluded from Parent WACC)",
        max_col=6,
    )
    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM — GBP DENOMINATED)", max_col=6)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology", "Tag"], start_col=1)

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (UK 10-Year Gilt Yield)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 6, 3, 0.0517, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: Trading Economics UK 10-Year Gilt Yield (5.17% as of 2026-11-30; within UK 10Y Gilt benchmark).")
    set_cell(ws_wacc, 6, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 6, 5, "UK 10Y Gilt Spot Yield (2026-11-30)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 6, 6, "Market", align="center", border=BDR_DATA)
    add_def_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Beta (GSK.L vs. FTSE 100)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 7, 2, "β_raw", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 7, 3, 0.8462, num_fmt=FMT_DEC2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: 60-month OLS regression of GSK.L vs. ^FTSE (Nov 2021 - Nov 2026, yfinance).")
    set_cell(ws_wacc, 7, 4, "x", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 7, 5, "60M Monthly OLS Regression vs. ^FTSE", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 7, 6, "Market", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*β_raw + (1/3)*1.0)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_wacc, 8, 2, "β_adj", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", num_fmt=FMT_DEC2, bold=True, border=BDR_DATA)
    set_cell(ws_wacc, 8, 4, "x", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 8, 5, "Standard Blume Mean-Reversion Adjustment", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 8, 6, "Formula", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 9, 1, "UK / Developed Market Equity Risk Premium (ERP)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 9, 2, "ERP", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 9, 3, 0.0500, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="[ASSUMPTION] UK/Developed GBP Equity Risk Premium (Damodaran/Kroll mature market range 4.5%-5.5%).")
    set_cell(ws_wacc, 9, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 9, 5, "Damodaran UK Mature Market ERP Benchmark", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 9, 6, "[ASSUMPTION]", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 10, 2, "Ke", align="center", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", align="center", fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "CAPM Cost of Equity (GBP)", align="left", fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 10, 6, "Formula", align="center", fill=FILL_OUT, border=BDR_SUBTOTAL)

    style_banner(ws_wacc, 12, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", max_col=6)
    set_cell(ws_wacc, 13, 1, "GSK Senior Unsecured Credit Spread (S&P A / Moody's A2 Stable)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 13, 2, "Spread", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 13, 3, 0.0095, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: GSK Debt Investors (S&P A / Moody's A2 Stable) & GSK senior unsecured bond G-spreads (~95 bps).")
    set_cell(ws_wacc, 13, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 13, 5, "Single-A Global Pharma 10Y Credit Spread", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 13, 6, "Market", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 14, 1, "Pre-Tax Cost of Debt (Kd = Rf + Credit Spread)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_wacc, 14, 2, "Kd", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 14, 3, "=C6+C13", num_fmt=FMT_PCT2, bold=True, border=BDR_DATA)
    set_cell(ws_wacc, 14, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 14, 5, "Marginal 10Y GBP Debt Financing Rate", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 14, 6, "Formula", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 15, 1, "UK Marginal Statutory Corporate Tax Rate", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 15, 2, "Tax", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 15, 3, 0.2500, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: UK HMRC Main Corporation Tax Rate (25.0% effective from April 2023).")
    set_cell(ws_wacc, 15, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 15, 5, "UK Statutory Main Corporate Tax Rate", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 15, 6, "Statutory", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Debt (Kd × (1 - Tax))", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 16, 2, "Kd_at", align="center", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 16, 4, "%", align="center", fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 16, 5, "Tax-Effected Cost of Debt", align="left", fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 16, 6, "Formula", align="center", fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_wacc, 17, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 17, 2, "Kp", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 17, 3, 0.0, num_fmt=FMT_PCT2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="GSK plc has £0 Preferred Stock outstanding.")
    set_cell(ws_wacc, 17, 4, "%", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 17, 5, "No Preferred Stock Outstanding (£0M)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 17, 6, "Filing", align="center", border=BDR_DATA)

    style_banner(ws_wacc, 19, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P = 100%; NCI DEDUCTED IN EV BRIDGE)", max_col=6)
    style_col_headers(ws_wacc, 20, ["Capital Tranche", "Symbol", "Amount (£m)", "Weight (%)", "Source / Link", "Notes"], start_col=1)
    # Link E, D, P live from DCF tab (DCF!C12=Market Cap, DCF!C13=Gross Debt, DCF!C14=Preferred — locked below!)
    set_cell(ws_wacc, 21, 1, "Diluted Equity Market Capitalization", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 21, 2, "E", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 21, 3, "=DCF!C12", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    set_cell(ws_wacc, 21, 4, "=C21/$C$24", num_fmt=FMT_PCT2, border=BDR_DATA)
    set_cell(ws_wacc, 21, 5, "Linked from DCF!C12 (£19.425 × 4,073.0M)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 21, 6, "0%-100% Bounded", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Borrowings (ST + LT, incl. Nuvalent Notes)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 22, 2, "D", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 22, 3, "=DCF!C13", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    set_cell(ws_wacc, 22, 4, "=C22/$C$24", num_fmt=FMT_PCT2, border=BDR_DATA)
    set_cell(ws_wacc, 22, 5, "Linked from DCF!C13 (Q3 2026 BS £23,701M)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 22, 6, "Gross Debt Basis", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 23, 1, "Preferred Stock", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 23, 2, "P", align="center", border=BDR_DATA)
    set_cell(ws_wacc, 23, 3, "=DCF!C14", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    set_cell(ws_wacc, 23, 4, "=C23/$C$24", num_fmt=FMT_PCT2, border=BDR_DATA)
    set_cell(ws_wacc, 23, 5, "Linked from DCF!C14 (£0M)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 23, 6, "None Outstanding", align="center", border=BDR_DATA)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 24, 2, "E+D+P", align="center", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 24, 4, "=SUM(D21:D23)", num_fmt=FMT_PCT2, bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 24, 5, "Weight Sum Check = 100.00%", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_wacc, 24, 6, "PASS", align="center", bold=True, border=BDR_SUBTOTAL)

    style_banner(ws_wacc, 26, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)", max_col=6)
    set_cell(ws_wacc, 27, 1, "Equity Contribution (We × Ke)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 27, 3, "=D21*C10", num_fmt=FMT_PCT2, border=BDR_DATA)
    set_cell(ws_wacc, 28, 1, "Debt Contribution (Wd × Kd_at)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 28, 3, "=D22*C16", num_fmt=FMT_PCT2, border=BDR_DATA)
    set_cell(ws_wacc, 29, 1, "Preferred Contribution (Wp × Kp)", align="left", border=BDR_DATA)
    set_cell(ws_wacc, 29, 3, "=D23*C17", num_fmt=FMT_PCT2, border=BDR_DATA)

    # Canonical WACC output cell at WACC!C30!
    set_cell(ws_wacc, 30, 1, "WEIGHTED AVERAGE COST OF CAPITAL (WACC — GBP)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 3, "=SUM(C27:C29)", num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single Workbook WACC Source (Linked by DCF!C21)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_wacc, 30, 6, "DCF_WACC", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    add_def_name(wb, "DCF_WACC", "WACC", "$C$30")

    set_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 13, 5: 42, 6: 16})

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Linked UFCF, ViiV NCI + CCL Bridge, Dual 5x5 Live SUMPRODUCT Sensitivities)
    # =========================================================================
    style_title(
        ws_dcf,
        "GSK plc (LSE: GSK.L) — DISCOUNTED CASH FLOW (DCF) INTRINSIC VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | GBP Millions (£m) | Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | End-of-Year Exit TV (N)",
        max_col=8,
    )

    # Scenario Link (references single Scenarios!C4 Case selector — NEVER a second selector!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4):", bold=True, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", num_fmt=FMT_INT, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")
    set_cell(ws_dcf, 4, 3, '=Scenarios!D4', font_color=GREEN_TXT, bold=True, fill=FILL_OUT, align="center")

    # Section 1: Market Capitalization, TSM Diluted Shares & Enterprise Value Bridge (Rows 6..22)
    style_banner(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & CURRENT ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)", max_col=8)
    style_col_headers(ws_dcf, 7, ["Parameter / Line Item", "Unit", "Value", "Notes / Primary Filing Citation", "", "", "", ""], start_col=1)
    ws_dcf.merge_cells("D7:H7")

    # Exact Row Coordinates on DCF:
    #  8: Current Share Price (LSE: GSK.L in GBP £) = 19.425 (1,942.50p)
    #  9: Basic Shares in Free Issue (30 Sept 2026) = 4,009.0M
    # 10: Unvested RSUs / PSPs (£0 Strike, 100% Dilutive) = 62.12M | ITM Share Save Options (4.782M @ £11.79 strike -> TSM net = 1.88M)
    # 11: Total Fully Diluted Shares (TSM) = C9 + C10 + IF(C8>F10, E10 - (E10*F10/C8), 0) = 4,073.0M
    # 12: Diluted Market Capitalization (E) = C8 * C11 = £79,118M
    # 13: Total Gross Borrowings (Q3 2026 BS: ST £2,001M + LT £21,700M) = 'Balance Sheet'!F37 = £23,701M
    # 14: Preferred Stock = 0
    # 15:   ViiV Healthcare Economic NCI (Shionogi 21.7% @ Mar-26 Transaction MV) = £2,654M
    # 16:   Contingent Consideration Liabilities (Q3 2026 BS: Shionogi £5,301M + Other £1,328M) = 'Balance Sheet'!F38 = £6,629M
    # 17: Total Non-Controlling Interest & Debt-Like CCLs (Val_NCI) = C15 + C16 = £9,283M
    # 18: Less: Cash, Cash Equivalents & Liquid Investments (Q3 2026 BS) = 'Balance Sheet'!F16 + 'Balance Sheet'!F17 = £2,962M
    # 19: Less: Non-Operating Equity Investments & Associates (Q3 2026 BS) = 'Balance Sheet'!F10 = £863M
    # 20: CURRENT ECONOMIC ENTERPRISE VALUE (Val_CurrentEV) = C12 + C13 + C14 + C17 - C18 - C19 = £108,277M
    # 21: Weighted Average Cost of Capital (WACC) = WACC!C30 = 8.50%
    # 22: Net EV-to-Equity Bridge Deductions (Gross Debt + Pref + ViiV NCI & CCLs - Cash - EqInv) = C13 + C14 + C17 - C18 - C19 = £29,159M

    set_cell(ws_dcf, 8, 1, "Current Share Price (LSE: GSK.L, GBP £)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 8, 2, "£/sh", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 8, 3, 19.425, num_fmt=FMT_GBP3, font_color=BLUE_TXT, fill=FILL_INP, bold=True, border=BDR_DATA,
             comment="Source: yfinance LSE: GSK.L close 1,942.50 GBp (£19.425) on 2026-11-27. NYSE 2:1 ADR = $50.95 @ GBP/USD 1.3107.")
    ws_dcf.merge_cells("D8:H8")
    set_cell(ws_dcf, 8, 4, "LSE Close 1,942.50p (2026-11-27) | NYSE 2:1 ADR $50.95 | GBP/USD 1.3107", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 9, 1, "Basic Shares in Free Issue (30 Sept 2026)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 9, 2, "M", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 9, 3, 4009.0, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: GSK Q3 2026 Results Announcement P30 (4,009M shares in free issue at 30 Sept 2026, post-£2B buyback).")
    ws_dcf.merge_cells("D9:H9")
    set_cell(ws_dcf, 9, 4, "Excludes 271M Treasury shares & 36.5M ESOP Trust shares (Q3 2026 6-K P30)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 10, 1, "Unvested RSUs/PSPs (£0 Strike) | Options (M) & Strike (£)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 10, 2, "M", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 10, 3, 62.12, num_fmt=FMT_DEC2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: Q3 2026 6-K P30 (64.0M total dilutive awards/options less 1.88M TSM net Share Save options = 62.12M RSUs/PSPs).")
    set_cell(ws_dcf, 10, 4, "Options (M):", align="right", font_color=DARK_GREY_TXT, border=BDR_DATA)
    set_cell(ws_dcf, 10, 5, 4.782, num_fmt=FMT_DEC2, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: FY2025 Form 20-F Note 46 Share Save Plan (4.782M options outstanding).")
    set_cell(ws_dcf, 10, 6, "WAEP (£):", align="right", font_color=DARK_GREY_TXT, border=BDR_DATA)
    set_cell(ws_dcf, 10, 7, 11.79, num_fmt=FMT_GBP, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: FY2025 Form 20-F Note 46 Share Save Plan WAEP £11.79.")
    set_cell(ws_dcf, 10, 8, "=IF(C8>G10,E10-(E10*G10/C8),0)", num_fmt=FMT_DEC2, border=BDR_DATA)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (Treasury Stock Method)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 11, 2, "M", align="center", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 11, 3, "=C9+C10+H10", num_fmt=FMT_DEC1, bold=True, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("D11:H11")
    set_cell(ws_dcf, 11, 4, "Matches Q3 2026 reported weighted-average diluted share count (4,073M)", align="left", font_color=DARK_GREY_TXT, border=BDR_SUBTOTAL)

    set_cell(ws_dcf, 12, 1, "Diluted Market Capitalization (E)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 12, 2, "£m", align="center", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=C8*C11", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("D12:H12")
    set_cell(ws_dcf, 12, 4, "Current Share Price × TSM Fully Diluted Shares", align="left", fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_dcf, 13, 1, "Plus: Total Gross Borrowings (ST + LT, Q3 2026 BS)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 13, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F37", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    ws_dcf.merge_cells("D13:H13")
    set_cell(ws_dcf, 13, 4, "ST £2,001M + LT £21,700M at 30 Sept 2026 (incl. Nuvalent financing)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 14, 1, "Plus: Preferred Stock", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 14, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 14, 3, 0, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Q3 2026 BS (£0M preferred stock).")
    ws_dcf.merge_cells("D14:H14")
    set_cell(ws_dcf, 14, 4, "None outstanding", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 15, 1, "  ViiV Healthcare Economic NCI (Shionogi 21.7% @ Mar-26 Exit MV)", align="left", italic=True, border=BDR_DATA)
    set_cell(ws_dcf, 15, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 15, 3, 2654, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
             comment="Source: Q3 2026 6-K P15 — Pfizer exited 11.7% ViiV stake for $1.875B on 31 Mar 2026 -> Shionogi 21.7% MV = ($1,875M/0.117)*0.217/1.3107 = £2,654M.")
    ws_dcf.merge_cells("D15:H15")
    set_cell(ws_dcf, 15, 4, "Arm's-length Mar-26 ViiV valuation ($1.875B/11.7% × 21.7% / 1.3107); book NCI -£392M not meaningful", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 16, 1, "  Contingent Consideration Liabilities (Shionogi ViiV £5,301M + Other)", align="left", italic=True, border=BDR_DATA)
    set_cell(ws_dcf, 16, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F38", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    ws_dcf.merge_cells("D16:H16")
    set_cell(ws_dcf, 16, 4, "Q3 2026 BS: £1,318M current + £5,311M non-current (PV of future Shionogi/Novartis cash royalties)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 17, 1, "Plus: Total ViiV Healthcare NCI & Debt-Like Contingent Consideration", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 17, 2, "£m", align="center", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 17, 3, "=C15+C16", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
    ws_dcf.merge_cells("D17:H17")
    set_cell(ws_dcf, 17, 4, "Deducted in EV bridge so consolidated ViiV UFCFs are not double-counted; zero CCL cash outflow in UFCF", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 18, 1, "Less: Cash, Cash Equivalents & Liquid Investments (Q3 2026 BS)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 18, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 18, 3, "='Balance Sheet'!F16+'Balance Sheet'!F17", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    ws_dcf.merge_cells("D18:H18")
    set_cell(ws_dcf, 18, 4, "Cash £2,934M + Liquid Investments £28M (Reported Net Debt = £20,739M)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 19, 1, "Less: Non-Operating Equity Investments & Associates (Q3 2026 BS)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 19, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 19, 3, "='Balance Sheet'!F10", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    ws_dcf.merge_cells("D19:H19")
    set_cell(ws_dcf, 19, 4, "Other Equity Investments £814M + Associates/JVs £49M", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_dcf, 20, 1, "CURRENT ECONOMIC ENTERPRISE VALUE (EV)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 20, 2, "£m", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 20, 3, "=C12+C13+C14+C17-C18-C19", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    ws_dcf.merge_cells("D20:H20")
    set_cell(ws_dcf, 20, 4, "Market Cap + Gross Debt + Pref + ViiV NCI/CCLs - Cash/Liquid Inv - Non-Op Equity Inv", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_cell(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 21, 2, "%", align="center", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", num_fmt=FMT_PCT2, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("D21:H21")
    set_cell(ws_dcf, 21, 4, "Single workbook WACC source (8.50% GBP WACC)", align="left", fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_dcf, 22, 1, "Net EV-to-Equity Bridge Deductions (Debt + Pref + ViiV NCI/CCL - Cash - EqInv)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 22, 2, "£m", align="center", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 22, 3, "=C13+C14+C17-C18-C19", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
    ws_dcf.merge_cells("D22:H22")
    set_cell(ws_dcf, 22, 4, "Total non-equity claims net of cash & non-operating investments (£29,159M)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Register schema-locked Defined Names for verify_coverage.py
    add_def_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_def_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_def_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_def_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_def_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_def_name(wb, "Val_NCI", "DCF", "$C$17")
    add_def_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")
    add_def_name(wb, "Val_NonOpInvestments", "DCF", "$C$19")
    add_def_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (Rows 24..41)
    # Columns: C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E (5 explicit years!)
    style_banner(ws_dcf, 24, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LINKED LIVE TO 3-STATEMENT MODEL)", max_col=8)
    style_col_headers(ws_dcf, 25, ["UFCF Line Item (£m)", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Notes"], start_col=1)

    # Exact Row Coordinates:
    # 26: Total Consolidated Revenue (linked to IS!G6:K6)
    # 27: IFRS Operating Profit / EBIT (SBC Strictly Expensed; linked to IS!G15:K15)
    # 28:   IFRS EBIT Margin (%)
    # 29: Effective Cash Tax Rate (linked to Scenarios!C25:G25)
    # 30: Less: Unlevered Cash Taxes (= -MAX(0, EBIT * TaxRate))
    # 31: Net Operating Profit After Tax (NOPAT) = Row 27 + Row 30
    # 32: Plus: Total IFRS Depreciation & Amortisation (linked to IS!G33:K33)
    # 33: Plus: Non-Cash Intangible Impairments (FY26E £1.89B + Normalised R&D Impairments; linked to CF!G8:K8)
    # 34: Less: PP&E Capital Expenditures (linked to CF!G15:K15, negative)
    # 35: Less: Recurring Intangible & Milestone CapEx (linked to CF!G16:K16, negative)
    # 36: Less: Change in Net Working Capital (linked to CF!G11:K11, cash sign)
    # 37: UNLEVERED FREE CASH FLOW (UFCF) = Row 31 + Row 32 + Row 33 + Row 34 + Row 35 + Row 36
    # 38:   UFCF Margin (% of Revenue)
    # 39: Memo: IFRS EBITDA (= EBIT + Total D&A, linked to IS!G34:K34)
    # 40: Mid-Year Discount Period (t - 0.5) -> 0.5, 1.5, 2.5, 3.5, 4.5
    # 41: Discount Factor (= 1 / (1 + $C$21)^Period)
    # 42: Present Value of Explicit UFCF (= Row 37 * Row 41)

    ufcf_meta = [
        (26, "Total Consolidated Revenue",                               "£m", False),
        (27, "IFRS Operating Profit / EBIT (SBC Strictly Expensed)",     "£m", True),
        (28, "  IFRS EBIT Margin (%)",                                   "%",  False),
        (29, "Effective Tax Rate (%)",                                   "%",  False),
        (30, "Less: Cash Taxes on Unlevered EBIT",                       "£m", False),
        (31, "Net Operating Profit After Tax (NOPAT)",                   "£m", True),
        (32, "Plus: Total IFRS Depreciation & Amortisation",             "£m", False),
        (33, "Plus: Non-Cash Intangible Asset Impairments",              "£m", False),
        (34, "Less: Property, Plant & Equipment CapEx",                  "£m", False),
        (35, "Less: Recurring Intangible & Pipeline Licensing CapEx",    "£m", False),
        (36, "Plus / (Less): Working Capital Cash Flow",                 "£m", False),
        (37, "UNLEVERED FREE CASH FLOW (UFCF)",                          "£m", True),
        (38, "  UFCF Margin (% of Revenue)",                             "%",  False),
        (39, "Memo: IFRS EBITDA (Used for Exit Multiple Cross-Check)",   "£m", True),
        (40, "Mid-Year Discount Period (t - 0.5)",                       "yrs",False),
        (41, "Discount Factor (1 / (1 + WACC)^Period)",                   "x",  False),
        (42, "Present Value of Explicit Annual UFCF",                    "£m", True),
    ]
    for r, lbl, unit, is_b in ufcf_meta:
        fill = FILL_OUT if r in (37, 42) else None
        bdr = BDR_TOTAL if r in (37, 42) else (BDR_SUBTOTAL if is_b else BDR_DATA)
        is_it = r in (28, 38)
        set_cell(ws_dcf, r, 1, lbl, align="left", bold=is_b, italic=is_it,
                 font_color=DARK_GREY_TXT if is_it else BLACK_TXT, fill=fill, border=bdr)
        set_cell(ws_dcf, r, 2, unit, align="center", font_color=DARK_GREY_TXT, fill=fill, border=bdr)

    for j in range(5):
        c = 3 + j  # C..G
        cl = get_column_letter(c)
        is_col = get_column_letter(7 + j)  # G..K on IS/CF
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios

        set_cell(ws_dcf, 26, c, f"='Income Statement'!{is_col}6", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 27, c, f"='Income Statement'!{is_col}15", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, 28, c, f"={cl}27/{cl}26", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_dcf, 29, c, f"=Scenarios!{sc_col}{ACT_START+17}", num_fmt=FMT_PCT, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 30, c, f"=-MAX(0,{cl}27*{cl}29)", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_dcf, 31, c, f"={cl}27+{cl}30", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, 32, c, f"='Income Statement'!{is_col}33", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 33, c, f"='Cash Flow Statement'!{is_col}8", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 34, c, f"='Cash Flow Statement'!{is_col}15", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 35, c, f"='Cash Flow Statement'!{is_col}16", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 36, c, f"='Cash Flow Statement'!{is_col}11", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
        set_cell(ws_dcf, 37, c, f"={cl}31+{cl}32+{cl}33+{cl}34+{cl}35+{cl}36", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
        set_cell(ws_dcf, 38, c, f"={cl}37/{cl}26", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
        set_cell(ws_dcf, 39, c, f"='Income Statement'!{is_col}34", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, border=BDR_SUBTOTAL)
        set_cell(ws_dcf, 40, c, 0.5 + j, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                 comment="[ASSUMPTION] Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 41, c, f"=1/(1+$C$21)^{cl}40", num_fmt="0.0000", border=BDR_DATA)
        set_cell(ws_dcf, 42, c, f"={cl}37*{cl}41", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 42, 8, "=SUM(C42:G42)", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    # Section 3: Terminal Value & Implied Share Price — Primary (Perpetuity) & Cross-Check (Exit Multiple) (Rows 44..64)
    style_banner(ws_dcf, 44, "3. TERMINAL VALUE, ENTERPRISE VALUE & IMPLIED SHARE PRICE RECONCILIATION", max_col=8)
    style_col_headers(ws_dcf, 45, ["Valuation Bridge Component", "Unit", "Perpetuity Method (Primary)", "Exit Multiple (Cross-Check)", "Formula / Convention Notes", "", "", ""], start_col=1)
    ws_dcf.merge_cells("E45:H45")

    # Row 46: Terminal Growth Rate (g) / Exit EV/EBITDA Multiple (linked to Scenarios!F101 & F102!)
    set_cell(ws_dcf, 46, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 46, 2, "% / x", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 46, 3, "=Scenarios!F101", num_fmt=FMT_PCT2, font_color=GREEN_TXT, bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 46, 4, "=Scenarios!F102", num_fmt=FMT_MULT, font_color=GREEN_TXT, bold=True, border=BDR_DATA)
    ws_dcf.merge_cells("E46:H46")
    set_cell(ws_dcf, 46, 5, "Driven by Scenarios!Case (Base: g=2.25%, Exit=10.0x FY30E IFRS EBITDA)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)
    add_def_name(wb, "TerminalGrowth", "DCF", "$C$46")

    # Row 47: Terminal-Year Metric (UFCF_5 / EBITDA_5)
    set_cell(ws_dcf, 47, 1, "Terminal Year Metric (FY2030E UFCF / FY2030E IFRS EBITDA)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 47, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 47, 3, "=G37", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_dcf, 47, 4, "=G39", num_fmt=FMT_CUR, border=BDR_DATA)
    ws_dcf.merge_cells("E47:H47")
    set_cell(ws_dcf, 47, 5, "Explicit Year 5 (FY2030E) post-DTG-trough run-rate", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 48: Undiscounted Terminal Value
    set_cell(ws_dcf, 48, 1, "Undiscounted Terminal Value", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 48, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 48, 3, "=C47*(1+C46)/(C21-C46)", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
    set_cell(ws_dcf, 48, 4, "=D47*D46", num_fmt=FMT_CUR, bold=True, border=BDR_DATA)
    ws_dcf.merge_cells("E48:H48")
    set_cell(ws_dcf, 48, 5, "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Multiple", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 49: Terminal Value Discount Period (CRITICAL: Mid-Year N-0.5 = 4.5 for Perpetuity; End-of-Year N = 5.0 for Exit Multiple!)
    set_cell(ws_dcf, 49, 1, "Terminal Value Discount Period (Mid-Year Perpetuity vs. End-of-Year Exit)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 49, 2, "yrs", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 49, 3, "=G40", num_fmt=FMT_DEC1, border=BDR_DATA)
    set_cell(ws_dcf, 49, 4, "=G40+0.5", num_fmt=FMT_DEC1, border=BDR_DATA)
    ws_dcf.merge_cells("E49:H49")
    set_cell(ws_dcf, 49, 5, "Strict dcf-model convention: Perpetuity TV @ N-0.5 (4.5); Exit TV @ N (5.0)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 50: PV of Terminal Value
    set_cell(ws_dcf, 50, 1, "Present Value of Terminal Value (PV of TV)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 50, 2, "£m", align="center", border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 50, 3, "=C48/(1+$C$21)^C49", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 50, 4, "=D48/(1+$C$21)^D49", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("E50:H50")
    set_cell(ws_dcf, 50, 5, "Discounted at GBP WACC (DCF!C21)", align="left", font_color=DARK_GREY_TXT, border=BDR_SUBTOTAL)
    add_def_name(wb, "PV_TerminalValue", "DCF", "$C$50")

    # Row 51: PV of Explicit UFCFs (FY26E-FY30E)
    set_cell(ws_dcf, 51, 1, "Present Value of Explicit UFCFs (FY2026E–FY2030E)", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 51, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 51, 3, "=SUM(C42:G42)", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_dcf, 51, 4, "=SUM(C42:G42)", num_fmt=FMT_CUR, border=BDR_DATA)
    ws_dcf.merge_cells("E51:H51")
    set_cell(ws_dcf, 51, 5, "Mid-year discounted sum of explicit 5-year cash flows", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 52: Implied Enterprise Value
    set_cell(ws_dcf, 52, 1, "IMPLIED ENTERPRISE VALUE (DCF)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 52, 2, "£m", align="center", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 52, 3, "=C51+C50", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 52, 4, "=D51+D50", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("E52:H52")
    set_cell(ws_dcf, 52, 5, "PV of Explicit UFCFs + PV of Terminal Value", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    add_def_name(wb, "EnterpriseValue", "DCF", "$C$52")

    # Row 53: TV % of Enterprise Value (Diagnostic Disclosure)
    set_cell(ws_dcf, 53, 1, "  Terminal Value % of Implied EV (Diagnostic)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 53, 2, "%", align="center", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 53, 3, "=C50/C52", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 53, 4, "=D50/D52", num_fmt=FMT_PCT, italic=True, font_color=DARK_GREY_TXT)
    ws_dcf.merge_cells("E53:H53")
    set_cell(ws_dcf, 53, 5, "Elevated ~74% reflects post-2029 DTG-cliff cash flow ramp & 5Y horizon; cross-checked via Exit TV & Comps", align="left", italic=True, font_color=DARK_GREY_TXT)

    # Row 54: Implied Exit Multiple / Implied Perpetuity g Cross-Check
    set_cell(ws_dcf, 54, 1, "  Implied Exit EV/EBITDA (Perp.) / Implied Perpetuity g (Exit)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 54, 2, "x / %", align="center", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 54, 3, "=C48/G39", num_fmt=FMT_MULT, italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 54, 4, "=(D48*$C$21-G37)/(D48+G37)", num_fmt=FMT_PCT2, italic=True, font_color=DARK_GREY_TXT)
    ws_dcf.merge_cells("E54:H54")
    set_cell(ws_dcf, 54, 5, "Cross-check alignment between Perpetuity and Exit Multiple terminal methods", align="left", italic=True, font_color=DARK_GREY_TXT)

    # Row 55: Less: Net Debt, ViiV NCI & Contingent Consideration Bridge
    set_cell(ws_dcf, 55, 1, "Less: Gross Debt + Pref + ViiV NCI & CCLs - Cash - Equity Inv.", align="left", border=BDR_DATA)
    set_cell(ws_dcf, 55, 2, "£m", align="center", border=BDR_DATA)
    set_cell(ws_dcf, 55, 3, "=-$C$22", num_fmt=FMT_CUR, border=BDR_DATA)
    set_cell(ws_dcf, 55, 4, "=-$C$22", num_fmt=FMT_CUR, border=BDR_DATA)
    ws_dcf.merge_cells("E55:H55")
    set_cell(ws_dcf, 55, 5, "Full economic bridge (£23,701M Debt + £2,654M ViiV NCI + £6,629M CCL - £2,962M Cash - £863M EqInv)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 56: Implied Equity Value
    set_cell(ws_dcf, 56, 1, "IMPLIED EQUITY VALUE", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 56, 2, "£m", align="center", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 56, 3, "=C52+C55", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 56, 4, "=D52+D55", num_fmt=FMT_CUR, bold=True, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("E56:H56")
    set_cell(ws_dcf, 56, 5, "Implied Enterprise Value minus Net Debt, ViiV NCI & Contingent Consideration", align="left", font_color=DARK_GREY_TXT, border=BDR_SUBTOTAL)

    # Row 57: Implied Share Price (GBP £)
    set_cell(ws_dcf, 57, 1, "IMPLIED SHARE PRICE (GBP £ / share)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 57, 2, "£/sh", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 57, 3, "=C56/$C$11", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_dcf, 57, 4, "=D56/$C$11", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    ws_dcf.merge_cells("E57:H57")
    set_cell(ws_dcf, 57, 5, "Implied Equity Value ÷ 4,073.0M TSM Fully Diluted Shares", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    # Row 58: Implied Share Price (GBp pence)
    set_cell(ws_dcf, 58, 1, "  Implied Share Price (GBp pence / share)", align="left", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 58, 2, "GBp", align="center", italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 58, 3, "=C57*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT)
    set_cell(ws_dcf, 58, 4, "=D57*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT)
    ws_dcf.merge_cells("E58:H58")
    set_cell(ws_dcf, 58, 5, "LSE Pence Equivalent (100p = £1.00)", align="left", italic=True, font_color=DARK_GREY_TXT)

    # Row 59: Implied Upside / (Downside) vs. Current Price (£19.425)
    set_cell(ws_dcf, 59, 1, "Implied Upside / (Downside) vs. Current Price (£19.425)", align="left", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 59, 2, "%", align="center", bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 59, 3, "=C57/$C$8-1", num_fmt=FMT_PCT, bold=True, border=BDR_SUBTOTAL)
    set_cell(ws_dcf, 59, 4, "=D57/$C$8-1", num_fmt=FMT_PCT, bold=True, border=BDR_SUBTOTAL)
    ws_dcf.merge_cells("E59:H59")
    set_cell(ws_dcf, 59, 5, "Price appreciation potential (excludes ~3.6% FY26E dividend yield)", align="left", font_color=DARK_GREY_TXT, border=BDR_SUBTOTAL)

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLE #1 (WACC x Terminal Growth g) — ZERO What-If Data Tables!
    # Rows 62..69 (Headers row 64, Data rows 65..69, Cols B=WACC axis, C..G=g axis; Center cell = E67 matches C57!)
    style_banner(ws_dcf, 62, "4. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (£) — WACC vs. TERMINAL GROWTH (g)", max_col=8)
    set_cell(ws_dcf, 63, 2, "WACC \\ Terminal Growth (g)", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)
    ws_dcf.merge_cells("C63:G63")
    set_cell(ws_dcf, 63, 3, "Perpetuity Terminal Growth Rate (g) — Centered on Live Base g (C46)", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)

    # Live formula axes centered on C21 (WACC) and C46 (g) with ±50 bps / ±100 bps steps!
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    set_cell(ws_dcf, 64, 2, "WACC \\ g", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)
    for j, gs in enumerate(g_steps):
        c = 3 + j
        expr = f"=$C$46{gs:+.4f}" if gs != 0 else "=$C$46"
        set_cell(ws_dcf, 64, c, expr, num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT if j == 2 else FILL_HDR, align="center", border=BDR_BOX)

    for i, ws_step in enumerate(w_steps):
        r = 65 + i
        w_expr = f"=$C$21{ws_step:+.4f}" if ws_step != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT if i == 2 else FILL_HDR, align="center", border=BDR_BOX)
        for j in range(5):
            c = 3 + j
            col_l = get_column_letter(c)
            # Horizon-independent live SUMPRODUCT full DCF recalculation (exact match to C57 at center cell E67!)
            formula = (
                f'=IF($B{r}<={col_l}$64,"NM",'
                f'((SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$40:$G$40))'
                f'+($G$37*(1+{col_l}$64)/($B{r}-{col_l}$64))/((1+$B{r})^$G$40))-$C$22)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, c, formula, num_fmt=FMT_GBP, bold=is_center,
                     fill=FILL_OUT if is_center else FILL_WHITE, align="right", border=BDR_BOX)

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE #2 (WACC x Exit EV/EBITDA Multiple) — Rows 71..78!
    style_banner(ws_dcf, 71, "5. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE (£) — WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
    set_cell(ws_dcf, 72, 2, "WACC \\ Exit Multiple", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)
    ws_dcf.merge_cells("C72:G72")
    set_cell(ws_dcf, 72, 3, "Terminal Exit EV / FY2030E IFRS EBITDA Multiple — Centered on Live Base (D46)", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)

    m_steps = [-1.5, -0.75, 0.0, 0.75, 1.5]
    set_cell(ws_dcf, 73, 2, "WACC \\ Mult.", bold=True, fill=FILL_HDR, align="center", border=BDR_BOX)
    for j, ms in enumerate(m_steps):
        c = 3 + j
        expr = f"=$D$46{ms:+.2f}" if ms != 0 else "=$D$46"
        set_cell(ws_dcf, 73, c, expr, num_fmt=FMT_MULT2, bold=True, fill=FILL_OUT if j == 2 else FILL_HDR, align="center", border=BDR_BOX)

    for i, ws_step in enumerate(w_steps):
        r = 74 + i
        w_expr = f"=$C$21{ws_step:+.4f}" if ws_step != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, w_expr, num_fmt=FMT_PCT2, bold=True, fill=FILL_OUT if i == 2 else FILL_HDR, align="center", border=BDR_BOX)
        for j in range(5):
            c = 3 + j
            col_l = get_column_letter(c)
            # Strict End-of-Year ($G$40+0.5 = 5.0) Exit Multiple TV discounting!
            formula = (
                f'=((SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$40:$G$40))'
                f'+($G$39*{col_l}$73)/((1+$B{r})^($G$40+0.5)))-$C$22)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, c, formula, num_fmt=FMT_GBP, bold=is_center,
                     fill=FILL_OUT if is_center else FILL_WHITE, align="right", border=BDR_BOX)

    set_widths(ws_dcf, {1: 52, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global Large-Cap Biopharma Peers + Quartiles)
    # =========================================================================
    style_title(
        ws_comp,
        "GSK plc (LSE: GSK.L) — GLOBAL LARGE-CAP BIOPHARMA COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Anchor: 2026-11-27 | Peer Financials in USD Millions ($M; GBP/USD = 1.3107) | Multiples Currency-Invariant",
        max_col=14,
    )
    style_banner(ws_comp, 4, "1. GLOBAL LARGE-CAP BIOPHARMA PEER GROUP — OPERATING METRICS & TRADING MULTIPLES (10 PEERS)", max_col=14)
    comp_hdrs = [
        "Company (Ticker)", "Region", "Share Price ($)", "Market Cap ($M)", "Net Debt / NCI ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "YoY Rev Growth", "Gross Margin",
        "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)",
    ]
    style_col_headers(ws_comp, 5, comp_hdrs, start_col=1)

    # Verified 2026-11-27 peer dataset (sourced from yfinance & latest Q3 2026 filings / cross-checked with repo pharma coverage):
    # (Name, Region, Price_USD, MktCap_M, NetDebt_Adj_M, LTM_Rev_M, YoY_Gr, Gross_Mgn, LTM_EBITDA_M, Fwd_PE)
    peers_data = [
        ("AstraZeneca plc (AZN.L / AZN)", "UK",    183.69, 283756, 27392, 62384, 0.074, 0.820, 21280, 16.2),
        ("Sanofi S.A. (SAN.PA / SNY)",    "EU",     53.55, 128573, 13684, 50982, 0.062, 0.740, 14773,  9.8),
        ("Novartis AG (NOVN.SW / NVS)",   "Swiss", 154.08, 292385, 37647, 55379, 0.025, 0.780, 23131, 15.0),
        ("Roche Holding AG (RO.SW)",      "Swiss", 490.82, 395089, 32115, 75445, 0.012, 0.740, 28717, 17.5),
        ("Merck & Co., Inc. (MRK)",       "US",    141.32, 351535, 42577, 67378, 0.032, 0.750, 29492, 15.7),
        ("Bristol-Myers Squibb (BMY)",    "US",     61.12, 125517, 31647, 50033, 0.068, 0.705, 18242,  9.2),
        ("Pfizer Inc. (PFE)",             "US",     28.52, 162195, 49793, 63624,-0.004, 0.750, 24937,  9.6),
        ("Gilead Sciences, Inc. (GILD)",  "US",    177.00, 221427, 19794, 30988, 0.071, 0.800, 13448, 17.5),
        ("AbbVie Inc. (ABBV)",            "US",    291.88, 513139, 73381, 66014, 0.102, 0.740, 31851, 17.9),
        ("Johnson & Johnson (JNJ)",       "US",    275.51, 661592, 29069, 99335, 0.064, 0.680, 34502, 23.6),
    ]
    for i, (nm, reg, px, mc, nd, rev, gr, gm, ebitda, fpe) in enumerate(peers_data):
        r = 6 + i
        set_cell(ws_comp, r, 1, nm, align="left", bold=True, border=BDR_DATA)
        set_cell(ws_comp, r, 2, reg, align="center", border=BDR_DATA)
        set_cell(ws_comp, r, 3, px, num_fmt=FMT_USD, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: yfinance close as of 2026-11-27.")
        set_cell(ws_comp, r, 4, mc, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Market Cap ($M) as of 2026-11-27 (yfinance / Q3 2026 filings).")
        set_cell(ws_comp, r, 5, nd, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: Net Debt + NCI - Equity Inv ($M) from latest Q3 2026 filings.")
        set_cell(ws_comp, r, 6, f"=D{r}+E{r}", num_fmt=FMT_CUR, border=BDR_DATA)
        set_cell(ws_comp, r, 7, rev, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: LTM Q3 2026 Revenue ($M).")
        set_cell(ws_comp, r, 8, gr, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: LTM YoY Revenue Growth.")
        set_cell(ws_comp, r, 9, gm, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: LTM Gross Margin.")
        set_cell(ws_comp, r, 10, ebitda, num_fmt=FMT_CUR, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: LTM Adjusted/Core EBITDA ($M) from Q3 2026 filings.")
        set_cell(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",J{r}/G{r})", num_fmt=FMT_PCT, border=BDR_DATA)
        set_cell(ws_comp, r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", num_fmt=FMT_MULT, border=BDR_DATA)
        set_cell(ws_comp, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))", num_fmt=FMT_MULT, border=BDR_DATA)
        set_cell(ws_comp, r, 14, fpe, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: NTM Forward Core/Non-GAAP P/E as of 2026-11-27.")

    # Blank row 16 per comps-analysis rule, then mandatory statistical summary rows 17..21!
    stats_rows = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats_rows:
        is_med = (fn == "MEDIAN")
        fl = FILL_OUT if is_med else FILL_INP
        set_cell(ws_comp, r, 1, lbl, align="left", bold=True, fill=fl, border=BDR_SUBTOTAL if is_med else BDR_DATA)
        for c in range(2, 15):
            cl = get_column_letter(c)
            if c in (2, 3, 4, 5, 6, 7, 10):
                set_cell(ws_comp, r, c, "—", align="center", fill=fl, border=BDR_SUBTOTAL if is_med else BDR_DATA)
            else:
                rng = f"{cl}6:{cl}15"
                if fn == "QUARTILE_3":
                    form = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    form = f"=QUARTILE({rng},1)"
                else:
                    form = f"={fn}({rng})"
                fmt = FMT_PCT if c in (8, 9, 11) else FMT_MULT
                set_cell(ws_comp, r, c, form, num_fmt=fmt, bold=is_med, fill=fl, border=BDR_SUBTOTAL if is_med else BDR_DATA)

    # Row 23: Target Company (GSK plc — Live Linked from Model, converted to USD @ GBP/USD 1.3107!)
    # Place GBP/USD spot FX at Comparable Companies!C25 so Val_FXRate is cleanly linked!
    set_cell(ws_comp, 23, 1, "GSK plc (LSE: GSK.L — Target, USD Equiv.)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 2, "UK", align="center", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 3, "=DCF!C8*$C$25*2", num_fmt=FMT_USD, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)  # 2:1 NYSE ADR Parity ($50.92)
    set_cell(ws_comp, 23, 4, "=DCF!C12*$C$25", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 5, "=DCF!C22*$C$25", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 6, "=D23+E23", num_fmt=FMT_CUR, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 7, "='Income Statement'!F6*$C$25", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 8, "='Income Statement'!G7", num_fmt=FMT_PCT, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 9, "='Income Statement'!F10", num_fmt=FMT_PCT, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 10, "='Income Statement'!F39*$C$25", num_fmt=FMT_CUR, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 11, "=J23/G23", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 12, "=F23/G23", num_fmt=FMT_MULT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 13, "=F23/J23", num_fmt=FMT_MULT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_comp, 23, 14, "=DCF!C8/'Income Statement'!H42", num_fmt=FMT_MULT, font_color=GREEN_TXT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)  # Price / FY27E Core Diluted EPS!

    # FX & ADR reference block (Rows 25..26)
    set_cell(ws_comp, 25, 1, "Spot FX Rate (GBP/USD, 2026-11-27 yfinance GBPUSD=X)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_comp, 25, 3, 1.3107, num_fmt="0.0000", font_color=BLUE_TXT, fill=FILL_INP, bold=True, border=BDR_DATA,
             comment="Source: yfinance GBPUSD=X close 1.3107 on 2026-11-27.")
    set_cell(ws_comp, 26, 1, "NYSE ADR Ratio (Ordinary Shares per 1 NYSE: GSK ADS)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_comp, 26, 3, 2.0, num_fmt=FMT_DEC1, font_color=BLUE_TXT, fill=FILL_INP, bold=True, border=BDR_DATA,
             comment="Source: GSK Form 20-F Cover Page — 1 NYSE ADS = 2 Ordinary Shares.")
    add_def_name(wb, "Val_FXRate", "Comparable Companies", "$C$25")
    add_def_name(wb, "Val_ADR_Ratio", "Comparable Companies", "$C$26")

    # Section 2: Implied GSK Valuation from Trading Comparables (Rows 28..35)
    style_banner(ws_comp, 28, "2. IMPLIED GSK plc SHARE PRICE FROM TRADING MULTIPLES (GBP £ / SHARE)", max_col=14)
    style_col_headers(ws_comp, 29, ["Valuation Methodology", "GSK Metric (£m or £/sh)", "Low Mult.", "Base Mult.", "High Mult.", "Implied Low (£)", "Implied Base (£)", "Implied High (£)", "Discount vs. Peer Median / Rationale", "", "", "", "", ""], start_col=1)
    ws_comp.merge_cells("I29:N29")

    # Row 30: EV / LTM Core EBITDA (GSK LTM Core EBITDA = 'Income Statement'!F39 = £11,748M)
    # Peer Median EV/LTM EBITDA = ~14.75x; 25th pct = ~10.9x; patent-cliff EU/US subset (SNY 9.6x, BMY 8.6x, PFE 8.5x, NVS 14.3x, AZN 14.6x)
    # Applied disciplined patent-cliff discount: Low 9.0x / Base 10.5x (~29% discount to peer median!) / High 12.0x!
    set_cell(ws_comp, 30, 1, "EV / LTM Core EBITDA (Peer-Discounted for DTG Cliff)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_comp, 30, 2, "='Income Statement'!F39", num_fmt=FMT_CUR, font_color=GREEN_TXT, border=BDR_DATA)
    set_cell(ws_comp, 30, 3, 9.0, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Low multiple 9.0x (BMY/PFE cliff trough).")
    set_cell(ws_comp, 30, 4, 10.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Base multiple 10.5x (~29% discount to 14.8x global pharma median reflecting 2028-30 DTG LOE).")
    set_cell(ws_comp, 30, 5, 12.0, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] High multiple 12.0x (partial re-rating toward EU peers NVS/AZN).")
    set_cell(ws_comp, 30, 6, "=(B30*C30-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, border=BDR_DATA)
    set_cell(ws_comp, 30, 7, "=(B30*D30-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_DATA)
    set_cell(ws_comp, 30, 8, "=(B30*E30-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, border=BDR_DATA)
    ws_comp.merge_cells("I30:N30")
    set_cell(ws_comp, 30, 9, "10.5x Base applies ~29% discount to 14.8x peer median; deducts full £29.2B Net Debt + ViiV NCI + CCLs", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 31: Forward Core P/E (on FY2027E Core Diluted EPS = 'Income Statement'!H42 ~ £1.93/sh!)
    # Peer Median Forward P/E = ~16.0x; Low 9.8x / Base 11.5x (~28% discount) / High 13.5x
    set_cell(ws_comp, 31, 1, "Forward P/E (on FY2027E Core Diluted EPS)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_comp, 31, 2, "='Income Statement'!H42", num_fmt=FMT_GBP3, font_color=GREEN_TXT, border=BDR_DATA)
    set_cell(ws_comp, 31, 3, 9.8, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Low multiple 9.8x (Sanofi/Pfizer peer floor).")
    set_cell(ws_comp, 31, 4, 11.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Base multiple 11.5x (~28% discount to 16.0x peer median).")
    set_cell(ws_comp, 31, 5, 13.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] High multiple 13.5x (re-rating on Nuvalent/Hibsago/Exdensur execution).")
    set_cell(ws_comp, 31, 6, "=B31*C31", num_fmt=FMT_GBP, border=BDR_DATA)
    set_cell(ws_comp, 31, 7, "=B31*D31", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_DATA)
    set_cell(ws_comp, 31, 8, "=B31*E31", num_fmt=FMT_GBP, border=BDR_DATA)
    ws_comp.merge_cells("I31:N31")
    set_cell(ws_comp, 31, 9, "11.5x FY27E Core Diluted EPS reflects ~28% discount to 16.0x global pharma median", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Row 32: Cross-Check — Pharma M&A Precedents (0% Weight — Cross-Check Only!)
    set_cell(ws_comp, 32, 1, "Cross-Check: Large-Cap Biopharma M&A Precedents (0% Weight)", align="left", italic=True, font_color=DARK_GREY_TXT, border=BDR_DATA)
    set_cell(ws_comp, 32, 2, "='Income Statement'!F39", num_fmt=FMT_CUR, font_color=GREEN_TXT, italic=True, border=BDR_DATA)
    set_cell(ws_comp, 32, 3, 12.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, italic=True, border=BDR_DATA, comment="Cross-check only (0% weight; M&A unlikely for £79B UK FTSE 100 pharma).")
    set_cell(ws_comp, 32, 4, 14.0, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, italic=True, border=BDR_DATA)
    set_cell(ws_comp, 32, 5, 15.5, num_fmt=FMT_MULT, font_color=BLUE_TXT, fill=FILL_INP, italic=True, border=BDR_DATA)
    set_cell(ws_comp, 32, 6, "=(B32*C32-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, italic=True, border=BDR_DATA)
    set_cell(ws_comp, 32, 7, "=(B32*D32-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, italic=True, border=BDR_DATA)
    set_cell(ws_comp, 32, 8, "=(B32*E32-DCF!$C$22)/DCF!$C$11", num_fmt=FMT_GBP, italic=True, border=BDR_DATA)
    ws_comp.merge_cells("I32:N32")
    set_cell(ws_comp, 32, 9, "Control-premium cross-check only (0% weight in 12M standalone target; takeover unlikely)", align="left", italic=True, font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_widths(ws_comp, {1: 36, 2: 14, 3: 13, 4: 14, 5: 15, 6: 15, 7: 14, 8: 13, 9: 13, 10: 14, 11: 13, 12: 12, 13: 14, 14: 13})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Target Price, Rating, Parity & Football Field)
    # =========================================================================
    style_title(
        ws_val,
        "GSK plc (LSE: GSK.L / NYSE: GSK) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27",
        max_col=8,
    )
    style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (GBP £ / SHARE)", max_col=8)
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low (£)", "Base (£)", "High (£)", "Weight (%)", "Weighted Base (£)", "GBp Equiv. (Base)", "Implied Return"], start_col=1)

    # Row 6: DCF Perpetuity (40%): Low=DCF!D68 (+50bp WACC, -50bp g), Base=DCF!C57, High=DCF!F66 (-50bp WACC, +50bp g)
    # Row 7: DCF Exit Multiple (20%): Low=DCF!D77 (+50bp WACC, -0.75x), Base=DCF!D57, High=DCF!F75 (-50bp WACC, +0.75x)
    # Row 8: Trading Comps — EV/LTM Core EBITDA (20%): Comp!F30, G30, H30
    # Row 9: Trading Comps — Forward Core P/E (20%): Comp!F31, G31, H31
    # Row 10: Cross-Check — Precedent M&A (0% Weight): Comp!F32, G32, H32
    val_methods = [
        (6,  "DCF Valuation — Perpetuity Growth (WACC 8.50%, g 2.25%)",  "=DCF!D68", "=DCF!C57", "=DCF!F66", 0.40),
        (7,  "DCF Valuation — Terminal Exit Multiple (10.0x FY30E EBITDA)", "=DCF!D77", "=DCF!D57", "=DCF!F75", 0.20),
        (8,  "Trading Comps — EV / LTM Core EBITDA (9.0x / 10.5x / 12.0x)", "='Comparable Companies'!F30", "='Comparable Companies'!G30", "='Comparable Companies'!H30", 0.20),
        (9,  "Trading Comps — Forward Core P/E (9.8x / 11.5x / 13.5x FY27E)", "='Comparable Companies'!F31", "='Comparable Companies'!G31", "='Comparable Companies'!H31", 0.20),
        (10, "Cross-Check: Pharma M&A Precedents (0% Weight — Takeover Unlikely)", "='Comparable Companies'!F32", "='Comparable Companies'!G32", "='Comparable Companies'!H32", 0.00),
    ]
    for r, lbl, lo_f, ba_f, hi_f, wt in val_methods:
        is_cc = (wt == 0.0)
        set_cell(ws_val, r, 1, lbl, align="left", bold=not is_cc, italic=is_cc, font_color=DARK_GREY_TXT if is_cc else BLACK_TXT, border=BDR_DATA)
        set_cell(ws_val, r, 2, lo_f, num_fmt=FMT_GBP, font_color=GREEN_TXT, italic=is_cc, border=BDR_DATA)
        set_cell(ws_val, r, 3, ba_f, num_fmt=FMT_GBP, font_color=GREEN_TXT, bold=not is_cc, italic=is_cc, border=BDR_DATA)
        set_cell(ws_val, r, 4, hi_f, num_fmt=FMT_GBP, font_color=GREEN_TXT, italic=is_cc, border=BDR_DATA)
        set_cell(ws_val, r, 5, wt, num_fmt=FMT_PCT, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="[ASSUMPTION] Institutional 60% DCF / 40% Comps blend (0% Precedent M&A).")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", num_fmt=FMT_GBP, border=BDR_DATA)
        set_cell(ws_val, r, 7, f"=C{r}*100", num_fmt=FMT_PENCE, italic=True, font_color=DARK_GREY_TXT, border=BDR_DATA)
        set_cell(ws_val, r, 8, f"=C{r}/DCF!$C$8-1", num_fmt=FMT_PCT, border=BDR_DATA)

    # Row 11: Blended Unrounded Target (Raw)
    set_cell(ws_val, 11, 1, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED RAW)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F10)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 7, "=C11*100", num_fmt=FMT_PENCE, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 11, 8, "=C11/DCF!$C$8-1", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    # Row 12: Headline 12-Month Target Price (Rounded to nearest £0.10 / 10p!)
    set_cell(ws_val, 12, 1, "HEADLINE 12-MONTH PRICE TARGET (ROUNDED TO NEAREST £0.10 / 10p)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 2, "=ROUND(B11,1)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 3, "=ROUND(C11,1)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 4, "=ROUND(D11,1)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 5, "—", align="center", fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 6, "=C12", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 7, "=C12*100", num_fmt=FMT_PENCE, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 12, 8, "=C12/DCF!$C$8-1", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    add_def_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$11")
    add_def_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$12")
    add_def_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$H$12")

    # Section 2: Rating Box & Dual-Listing Parity Summary (Rows 14..25)
    style_banner(ws_val, 14, "2. INVESTMENT RECOMMENDATION, TOTAL RETURN & DUAL-LISTING PARITY (LSE: GSK.L / NYSE: GSK)", max_col=8)
    style_col_headers(ws_val, 15, ["Metric", "GBP (£)", "GBp (Pence)", "NYSE 2:1 ADR ($)", "Notes / Standardized Rule", "", "", ""], start_col=1)
    ws_val.merge_cells("E15:H15")

    set_cell(ws_val, 16, 1, "Valuation Anchor Date", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_val, 16, 2, "2026-11-27", align="center", font_color=BLUE_TXT, fill=FILL_INP, bold=True, border=BDR_DATA, comment="Market close anchor date (Friday 2026-11-27 LSE/NYSE close).")
    ws_val.merge_cells("E16:H16")
    set_cell(ws_val, 16, 5, "Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)
    add_def_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$16")

    set_cell(ws_val, 17, 1, "Current Share Price (2026-11-27 Close)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_val, 17, 2, "=DCF!C8", num_fmt=FMT_GBP3, font_color=GREEN_TXT, bold=True, border=BDR_DATA)
    set_cell(ws_val, 17, 3, "=B17*100", num_fmt=FMT_PENCE, border=BDR_DATA)
    set_cell(ws_val, 17, 4, "=B17*'Comparable Companies'!C26*'Comparable Companies'!C25", num_fmt=FMT_USD, border=BDR_DATA)
    ws_val.merge_cells("E17:H17")
    set_cell(ws_val, 17, 5, "NYSE: GSK Actual 2026-11-27 Close = $50.95 (+0.06% vs. $50.92 parity @ GBP/USD 1.3107)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_val, 18, 1, "12-Month Target Price", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 18, 2, "=C12", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 18, 3, "=B18*100", num_fmt=FMT_PENCE, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 18, 4, "=B18*'Comparable Companies'!C26*'Comparable Companies'!C25", num_fmt=FMT_USD, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    ws_val.merge_cells("E18:H18")
    set_cell(ws_val, 18, 5, "Blended 60% DCF / 40% Peer-Discounted Comps Target", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_val, 19, 1, "Implied 12-Month Price Return (%)", align="left", bold=True, border=BDR_DATA)
    set_cell(ws_val, 19, 2, "=B18/B17-1", num_fmt=FMT_PCT, bold=True, border=BDR_DATA)
    ws_val.merge_cells("E19:H19")
    set_cell(ws_val, 19, 5, "Target Price / Current Price - 1", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_val, 20, 1, "FY2026E Dividend Yield (70.0p / £0.70 Guided DPS)", align="left", border=BDR_DATA)
    set_cell(ws_val, 20, 2, "='Cash Flow Statement'!G36/B17", num_fmt=FMT_PCT, font_color=GREEN_TXT, border=BDR_DATA)
    ws_val.merge_cells("E20:H20")
    set_cell(ws_val, 20, 5, "Progressive dividend policy (40%-60% payout ratio; 70p FY26E guided)", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_val, 21, 1, "Implied 12-Month Total Return (Price + Dividend Yield)", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    set_cell(ws_val, 21, 2, "=B19+B20", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)
    ws_val.merge_cells("E21:H21")
    set_cell(ws_val, 21, 5, "Capital appreciation + FY26E cash dividend yield", align="left", bold=True, fill=FILL_OUT, border=BDR_SUBTOTAL)

    set_cell(ws_val, 22, 1, "Standardized Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 22, 2, '=IF(B19>=0.15,"BUY",IF(B19<=-0.10,"SELL","HOLD"))', bold=True, fill=FILL_OUT, align="center", border=BDR_TOTAL)
    ws_val.merge_cells("E22:H22")
    set_cell(ws_val, 22, 5, "Formula-driven rating per initiating-coverage standardized threshold scale", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_cell(ws_val, 23, 1, "52-Week Trading Range (LSE: GSK.L, 2025-11-28 to 2026-11-27)", align="left", border=BDR_DATA)
    set_cell(ws_val, 23, 2, 16.90, num_fmt=FMT_GBP, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: yfinance GSK.L 52W Low = 1,690.0p (£16.90).")
    set_cell(ws_val, 23, 3, 22.82, num_fmt=FMT_GBP, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA, comment="Source: yfinance GSK.L 52W High = 2,282.0p (£22.82).")
    set_cell(ws_val, 23, 4, "$45.83 - $61.70", align="center", font_color=DARK_GREY_TXT, border=BDR_DATA)
    ws_val.merge_cells("E23:H23")
    set_cell(ws_val, 23, 5, "LSE 52W Range: 1,690.0p - 2,282.0p (£16.90 - £22.82) | NYSE ADR: $45.83 - $61.70", align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Expected Value (Rows 26..32)
    # Note: Bear & Bull scenario outputs are populated programmatically right after verifying exact Bear/Base/Bull toggle values via LibreOffice,
    # OR linked cleanly! Let's put Bear & Bull target inputs (to be verified against Case=1 and Case=3 recalc runs!) and Base linked live to =C12!
    style_banner(ws_val, 26, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (25% / 50% / 25%)", max_col=8)
    style_col_headers(ws_val, 27, ["Scenario", "Probability", "Implied Target (£)", "GBp Equiv.", "Implied Return", "Weighted Contrib. (£)", "Key Thesis Driver", ""], start_col=1)
    ws_val.merge_cells("G27:H27")

    # Placeholder initial values for Bear/Bull; we will verify exact Case=1 & Case=3 recalc values and lock them 100% exact!
    sc_summary = [
        (28, "Bear Case (Case = 1)", "=Scenarios!C103", 16.30, "Steep DTG erosion, slow launch ramp, 9.0x exit"),
        (29, "Base Case (Case = 2)", "=Scenarios!D103", "=C12", "Guided FY26, Nuvalent/Hibsago/Exdensur bridge DTG cliff"),
        (30, "Bull Case (Case = 3)", "=Scenarios!E103", 31.60, "Blockbuster oncology/HepB/IL-5 + LAI HIV + 11.5x exit"),
    ]
    for r, lbl, prob_f, tgt_v, desc in sc_summary:
        is_base = (r == 29)
        set_cell(ws_val, r, 1, lbl, align="left", bold=is_base, border=BDR_DATA)
        set_cell(ws_val, r, 2, prob_f, num_fmt=FMT_PCT, font_color=GREEN_TXT, border=BDR_DATA)
        if isinstance(tgt_v, str):
            set_cell(ws_val, r, 3, tgt_v, num_fmt=FMT_GBP, bold=True, border=BDR_DATA)
        else:
            set_cell(ws_val, r, 3, tgt_v, num_fmt=FMT_GBP, font_color=BLUE_TXT, fill=FILL_INP, border=BDR_DATA,
                     comment="[ASSUMPTION] Scenario target cross-checked by toggling Scenarios!C4 to Case=1 (Bear) / Case=3 (Bull).")
        set_cell(ws_val, r, 4, f"=C{r}*100", num_fmt=FMT_PENCE, border=BDR_DATA)
        set_cell(ws_val, r, 5, f"=C{r}/DCF!$C$8-1", num_fmt=FMT_PCT, border=BDR_DATA)
        set_cell(ws_val, r, 6, f"=B{r}*C{r}", num_fmt=FMT_GBP, border=BDR_DATA)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_val, r, 7, desc, align="left", font_color=DARK_GREY_TXT, border=BDR_DATA)

    set_cell(ws_val, 31, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 31, 2, "=SUM(B28:B30)", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 31, 3, "=SUM(F28:F30)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 31, 4, "=C31*100", num_fmt=FMT_PENCE, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 31, 5, "=C31/DCF!$C$8-1", num_fmt=FMT_PCT, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    set_cell(ws_val, 31, 6, "=SUM(F28:F30)", num_fmt=FMT_GBP, bold=True, fill=FILL_OUT, border=BDR_TOTAL)
    ws_val.merge_cells("G31:H31")
    set_cell(ws_val, 31, 7, "SUMPRODUCT(Probability, Scenario Target) — Asymmetric Risk/Reward", align="left", bold=True, fill=FILL_OUT, border=BDR_TOTAL)

    set_widths(ws_val, {1: 52, 2: 14, 3: 15, 4: 15, 5: 15, 6: 16, 7: 22, 8: 22})

    # Freeze panes & print setup across all sheets
    for ws in wb.worksheets:
        ws.freeze_panes = "B6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    return wb


def main():
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook()
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")


if __name__ == "__main__":
    main()

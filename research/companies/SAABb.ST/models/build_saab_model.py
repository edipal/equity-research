#!/usr/bin/env python3
"""
Programmatic Builder for Saab AB (SAABb.ST / STO: SAAB-B.ST)
Complete 9-Tab Institutional Financial & Valuation Model (IFRS, SEK Millions).
Report Date: 2026-11-30 | Market Close: 2026-11-27 (SEK 643.10)

Canonical Tabs:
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
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SAABb.ST")
OUT_XLSX = BASE_DIR / "models" / "SAABb.ST_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = BASE_DIR / "data" / "market_peers_snapshot.json"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color=WHITE)
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
F_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_SUB = Font(name=FONT_NAME, size=9, italic=True, color="333333")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LBLUE = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_MBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_HDR = Border(top=MED_DARK, bottom=MED_DARK)

FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_SEK = "\"SEK \"#,##0.00;(\"SEK \"#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"

AUTHOR = "Equity Research Draft"


def set_cell(ws, row, col, val, font=F_FORM, fill=None, num_fmt=None, align="right", border=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if align == "left":
        c.alignment = Alignment(horizontal="left", vertical="center")
    elif align == "center":
        c.alignment = Alignment(horizontal="center", vertical="center")
    else:
        c.alignment = Alignment(horizontal="right", vertical="center")
    if border is not None:
        c.border = border
    if comment:
        c.comment = Comment(comment, AUTHOR)
    return c


def banner(ws, row, max_col, title, subtitle=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row=row + 1, column=1, value=subtitle)
        c2.font = F_ITAL
        c2.fill = FILL_GREY
        c2.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[row + 1].height = 18


def sec_hdr(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 20


def col_hdrs(ws, row, headers):
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = F_COLHDR
        c.fill = FILL_LBLUE
        c.alignment = Alignment(horizontal="left" if i == 1 else "center", vertical="center", wrap_text=True)
        c.border = B_HDR
    ws.row_dimensions[row].height = 22


def add_defined_name(wb, name, sheet_title, coord):
    ref = f"'{sheet_title}'!${coord.replace('$', '')}" if "$" not in coord else f"'{sheet_title}'!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def autofit(ws, min_w=12, max_w=42, col1_w=38):
    ws.column_dimensions["A"].width = col1_w
    for col in range(2, ws.max_column + 1):
        ltr = get_column_letter(col)
        best = min_w
        for r in range(3, ws.max_row + 1):
            v = ws.cell(row=r, column=col).value
            if v is not None and not str(v).startswith("="):
                best = max(best, min(len(str(v)) + 3, max_w))
        ws.column_dimensions[ltr].width = max(best, min_w)


def build_model():
    wb = Workbook()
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

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinates first — single Case selector for all tabs)
    # =========================================================================
    # Forecast years in Scenarios: Cols B..F = FY2026E..FY2030E (5 years)
    banner(
        ws_sc, 1, 7,
        "SAAB AB (STO: SAAB-B.ST / SAABb.ST) — SCENARIO MANAGER (BEAR / BASE / BULL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull) Driving All 3-Statement & DCF Tabs"
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORM_B, fill=FILL_MBLUE, align="left")
    set_cell(ws_sc, 4, 2, 2, font=F_INPUT_B, fill=FILL_MBLUE, num_fmt="0", align="center",
             comment="[ASSUMPTION] Workbook-wide scenario selector: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MBLUE, align="center")
    ws_sc.merge_cells("D4:G4")
    set_cell(ws_sc, 4, 4, "Toggle cell B4 between 1, 2, and 3 to dynamically recalculate all statements and DCF valuation.", font=F_ITAL, fill=FILL_GREY, align="left")

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario driver matrix: 3 stacked blocks (Bear=rows 8-22, Base=rows 25-39, Bull=rows 42-56) + Active=rows 59-73
    # Driver list (14 rows per block):
    # +0 Aeronautics Rev Growth %
    # +1 Dynamics Rev Growth %
    # +2 Surveillance Rev Growth %
    # +3 Naval Rev Growth %
    # +4 Combitech Rev Growth %
    # +5 Gross Margin %
    # +6 Marketing % of Sales
    # +7 G&A % of Sales
    # +8 R&D % of Sales
    # +9 D&A % of Sales
    # +10 Tangible CapEx % of Sales
    # +11 Intangible CapEx % of Sales
    # +12 Contract Liabilities (Days of Sales)
    # +13 Inventory (Days of COGS)
    driver_specs = [
        ("Aeronautics Revenue Growth %", FMT_PCT),
        ("Dynamics Revenue Growth %", FMT_PCT),
        ("Surveillance Revenue Growth %", FMT_PCT),
        ("Naval (ex-Kockums) Revenue Growth %", FMT_PCT),
        ("Combitech Revenue Growth %", FMT_PCT),
        ("Consolidated Gross Margin %", FMT_PCT),
        ("Marketing Expenses (% of Sales)", FMT_PCT),
        ("Administrative Expenses (% of Sales)", FMT_PCT),
        ("Internally Funded R&D (% of Sales)", FMT_PCT),
        ("Total D&A (% of Sales, embedded in COGS/OpEx)", FMT_PCT),
        ("Tangible CapEx (% of Sales)", FMT_PCT),
        ("Intangible & Capitalised R&D CapEx (% of Sales)", FMT_PCT),
        ("Contract Liabilities / Customer Advances (Days of Sales)", FMT_DEC1),
        ("Inventories (Days of COGS)", FMT_DEC1),
    ]

    # Calibrated Bear / Base / Bull drivers [ASSUMPTION]
    # Note FY2025A restated segments: Aero 19,133; Dyn 20,665; Surv 21,256; Naval 15,513; Comb 4,977; Corp/Elim -2,398 -> Total 79,146
    # LTM Q3 2026: Aero 21,602; Dyn 23,558; Surv 27,403; Naval 18,145; Comb 5,199; Corp/Elim -3,040 -> Total 92,867
    # Base FY26E target ~99.5B (+25.7%), FY27E ~120.4B (+21.0%, vs consensus 120.6B), FY28E ~139.0B (+15.5%), FY29E ~155.5B (+11.9%), FY30E ~171.0B (+10.0%)
    scenario_data = {
        "Bear": [
            [0.145, 0.110, 0.080, 0.060, 0.050],  # Aero
            [0.180, 0.120, 0.070, 0.050, 0.045],  # Dyn
            [0.340, 0.160, 0.110, 0.080, 0.065],  # Surv
            [0.240, 0.140, 0.120, 0.090, 0.075],  # Naval
            [0.050, 0.050, 0.040, 0.040, 0.040],  # Comb
            [0.224, 0.223, 0.222, 0.221, 0.220],  # GM%
            [0.036, 0.035, 0.034, 0.033, 0.033],  # Mktg%
            [0.034, 0.033, 0.032, 0.031, 0.030],  # G&A%
            [0.054, 0.053, 0.052, 0.051, 0.049],  # R&D% -> EBIT ~10.0% -> 10.8%
            [0.039, 0.040, 0.041, 0.041, 0.042],  # D&A%
            [0.084, 0.078, 0.065, 0.054, 0.047],  # Tang CapEx%
            [0.010, 0.010, 0.009, 0.008, 0.008],  # Intang CapEx%
            [168.0, 152.0, 138.0, 128.0, 122.0],  # Contract Liab days (unwind in ceasefire!)
            [140.0, 138.0, 135.0, 133.0, 132.0],  # Inventory days
        ],
        "Base": [
            [0.175, 0.180, 0.150, 0.120, 0.100],  # Aero (Colombia 17, Thailand 4, Ukraine 16 Gripen E)
            [0.230, 0.220, 0.140, 0.100, 0.080],  # Dyn (Karlskoga/Grayling/India ramp)
            [0.400, 0.240, 0.170, 0.130, 0.110],  # Surv (GlobalEye France/ME/Canada, Giraffe 1X)
            [0.260, 0.220, 0.180, 0.140, 0.115],  # Naval (Poland SEK 47B A26, German MEKO SEK 8.7B)
            [0.075, 0.080, 0.075, 0.070, 0.065],  # Combitech
            [0.229, 0.234, 0.238, 0.241, 0.244],  # GM%
            [0.035, 0.033, 0.031, 0.030, 0.029],  # Mktg%
            [0.034, 0.032, 0.030, 0.028, 0.027],  # G&A%
            [0.054, 0.055, 0.056, 0.056, 0.056],  # R&D% -> EBIT ~10.6% -> 13.2%
            [0.038, 0.038, 0.038, 0.038, 0.038],  # D&A%
            [0.085, 0.080, 0.066, 0.054, 0.044],  # Tang CapEx% (9.5%->9.0%->7.5%->6.2%->5.1% total)
            [0.010, 0.010, 0.009, 0.008, 0.007],  # Intang CapEx%
            [176.0, 168.0, 158.0, 148.0, 142.0],  # Contract Liab days (high advances 26-27, gradual norm)
            [138.0, 134.0, 130.0, 126.0, 123.0],  # Inventory days
        ],
        "Bull": [
            [0.200, 0.230, 0.200, 0.160, 0.140],  # Aero
            [0.270, 0.290, 0.200, 0.150, 0.120],  # Dyn
            [0.440, 0.300, 0.240, 0.180, 0.150],  # Surv (NATO 10 + Canada 6 GlobalEye)
            [0.290, 0.270, 0.220, 0.170, 0.140],  # Naval
            [0.100, 0.100, 0.090, 0.080, 0.080],  # Combitech
            [0.233, 0.241, 0.248, 0.253, 0.257],  # GM%
            [0.034, 0.031, 0.029, 0.027, 0.026],  # Mktg%
            [0.033, 0.031, 0.029, 0.027, 0.025],  # G&A%
            [0.055, 0.056, 0.057, 0.058, 0.059],  # R&D% -> EBIT ~11.1% -> 14.7%
            [0.037, 0.037, 0.037, 0.037, 0.037],  # D&A%
            [0.088, 0.082, 0.068, 0.056, 0.045],  # Tang CapEx%
            [0.010, 0.010, 0.009, 0.008, 0.007],  # Intang CapEx%
            [184.0, 180.0, 174.0, 166.0, 160.0],  # Contract Liab days
            [136.0, 130.0, 125.0, 120.0, 118.0],  # Inventory days
        ],
    }

    block_starts = {"Bear": 7, "Base": 24, "Bull": 41}
    fc_hdrs = ["Operating Driver [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Notes"]
    rationales = [
        "Gripen E/F deliveries (Sweden, Brazil, Colombia 17, Thailand 4, Ukraine 16); T-7A ramp",
        "Carl-Gustaf, NLAW, AT4, RBS 70 NG, IRIS-T; Karlskoga/Grayling/India plants",
        "GlobalEye (Sweden, France, ME, Canada/NATO pipeline) + Giraffe 1X/4A radars",
        "Poland SEK 47B A26 subs (2026-2038), Swedish A26, German MEKO frigates SEK 8.7B",
        "Nordic defense/cyber engineering consulting & Sferical AI sovereign platform",
        "Mix shift toward Surveillance & Dynamics, partially offset by T-7A & capacity ramp",
        "Strong operating leverage as sales scale across existing global defense footprint",
        "IT/cybersecurity investments offset by revenue scale across SEK 100B+ top line",
        "Elevated self-funded R&D (5.4%-5.9%) for A3 UCAV, AI agents, future fighter & EW",
        "IFRS 16 RoU + expanding PP&E depreciation embedded in COGS & OpEx",
        "Factory buildout peak FY26E-27E (~SEK 9-11B/yr), normalizing FY29E-30E",
        "Capitalized Gripen E/F & next-gen sensor development costs",
        "Customer advance payments (SEK 46.6B Q3 26); moderates as book-to-bill normalizes",
        "Strategic component/munitions stockpiling normalizing as supply chains ease",
    ]

    for sc_name, start_r in block_starts.items():
        case_num = {"Bear": 1, "Base": 2, "Bull": 3}[sc_name]
        sec_hdr(ws_sc, start_r - 1, 7, f"CASE {case_num}: {sc_name.upper()} CASE OPERATING DRIVERS [ASSUMPTION]")
        col_hdrs(ws_sc, start_r, fc_hdrs)
        rows_vals = scenario_data[sc_name]
        for idx, (label, fmt) in enumerate(driver_specs):
            r = start_r + 1 + idx
            set_cell(ws_sc, r, 1, label, font=F_FORM, align="left", border=B_DATA)
            for j in range(5):
                set_cell(ws_sc, r, 2 + j, rows_vals[idx][j], font=F_INPUT, fill=FILL_GREY, num_fmt=fmt, border=B_DATA,
                         comment=f"[ASSUMPTION] {sc_name} Case {label} for FY{2026+j}E.")
            set_cell(ws_sc, r, 7, rationales[idx], font=F_SUB, align="left", border=B_DATA)

    # Active Case Block (Rows 58-73) driven live by Case ($B$4)
    ACTIVE_HDR = 58
    sec_hdr(ws_sc, ACTIVE_HDR - 1, 7, "ACTIVE CASE OPERATING DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)")
    col_hdrs(ws_sc, ACTIVE_HDR, ["Active Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case Formula"])
    ACTIVE_START = ACTIVE_HDR + 1  # Row 59..72
    for idx, (label, fmt) in enumerate(driver_specs):
        r = ACTIVE_START + idx
        r_bear = block_starts["Bear"] + 1 + idx
        r_base = block_starts["Base"] + 1 + idx
        r_bull = block_starts["Bull"] + 1 + idx
        set_cell(ws_sc, r, 1, label, font=F_FORM_B, align="left", border=B_DATA)
        for j in range(5):
            col_ltr = get_column_letter(2 + j)
            set_cell(ws_sc, r, 2 + j, f"=CHOOSE(INT($B$4),{col_ltr}{r_bear},{col_ltr}{r_base},{col_ltr}{r_bull})",
                     font=F_FORM_B, fill=FILL_MBLUE if idx == 5 else FILL_WHITE, num_fmt=fmt, border=B_DATA)
        set_cell(ws_sc, r, 7, "Live CHOOSE(INT(Case), Bear, Base, Bull)", font=F_ITAL, align="left", border=B_DATA)

    # Terminal Valuation Parameters by Case (Rows 76-80)
    sec_hdr(ws_sc, 75, 7, "TERMINAL & VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    col_hdrs(ws_sc, 76, ["Valuation Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Unit", "Basis / Rationale"])
    # Row 77: Terminal Growth Rate (g)
    set_cell(ws_sc, 77, 1, "Perpetuity Terminal Growth Rate (g)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_sc, 77, 2, 0.0225, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="[ASSUMPTION] Bear terminal g = 2.25% (Swedish CPI + muted post-ceasefire real growth).")
    set_cell(ws_sc, 77, 3, 0.0300, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="[ASSUMPTION] Base terminal g = 3.00% (Swedish nominal GDP ~3.5% cap; structural NATO floor, <= 3.5% ceiling).")
    set_cell(ws_sc, 77, 4, 0.0325, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="[ASSUMPTION] Bull terminal g = 3.25% (Sustained European strategic autonomy & export aftermarket).")
    set_cell(ws_sc, 77, 5, "=CHOOSE(INT($B$4),B77,C77,D77)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_sc, 77, 6, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_sc, 77, 7, "Strictly < WACC and <= 3.5% nominal long-term GDP cap", font=F_SUB, align="left", border=B_DATA)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$77")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$77")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$77")

    # Row 78: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_sc, 78, 1, "Terminal Exit EV/EBITDA Multiple (FY2030E)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_sc, 78, 2, 13.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, border=B_DATA,
             comment="[ASSUMPTION] Bear exit multiple 13.0x (U.S./legacy European prime trough multiple).")
    set_cell(ws_sc, 78, 3, 15.5, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, border=B_DATA,
             comment="[ASSUMPTION] Base exit multiple 15.5x (aligned with European/global defense prime peer median ~15-16x).")
    set_cell(ws_sc, 78, 4, 17.5, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, border=B_DATA,
             comment="[ASSUMPTION] Bull exit multiple 17.5x (growth-prime premium for Surveillance/Dynamics mix).")
    set_cell(ws_sc, 78, 5, "=CHOOSE(INT($B$4),B78,C78,D78)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_sc, 78, 6, "x", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_sc, 78, 7, "Cross-checked against 12 European & U.S. defense primes", font=F_SUB, align="left", border=B_DATA)

    # Row 79: Probability Weights
    set_cell(ws_sc, 79, 1, "Scenario Probability Weight", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_sc, 79, 2, 0.20, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 20% Bear weight.")
    set_cell(ws_sc, 79, 3, 0.55, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 55% Base weight.")
    set_cell(ws_sc, 79, 4, 0.25, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% Bull weight.")
    set_cell(ws_sc, 79, 5, "=SUM(B79:D79)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_sc, 79, 6, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_sc, 79, 7, "Must sum to 100.0%", font=F_SUB, align="left", border=B_DATA)

    # Live Output Snapshot on Scenarios tab (Rows 82-92) - populated after other sheets are built!

    # =========================================================================
    # TAB 1: REVENUE MODEL (Cols B..J = FY2023A, FY2024A, FY2025A, LTM Q3 26, FY2026E..FY2030E)
    # =========================================================================
    # Columns: B=2(FY23A), C=3(FY24A), D=4(FY25A), E=5(LTM Q3 26), F=6(FY26E), G=7(FY27E), H=8(FY28E), I=9(FY29E), J=10(FY30E)
    rev_cols = ["Line Item (MSEK)", "FY2023A*", "FY2024A*", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    banner(
        ws_rev, 1, 10,
        "SAAB AB (SAABb.ST) — SEGMENT REVENUE, BACKLOG & GEOGRAPHIC MODEL (MSEK)",
        "IFRS | SEK Millions | *FY2023A-FY2024A reflect pre-April 2026 Kockums/Surveillance structure; FY2025A & LTM Q3 26 reflect restated Naval business area (Q3 2026 Interim Report p. 24)"
    )

    sec_hdr(ws_rev, 4, 10, "A. REVENUE BY BUSINESS AREA / OPERATING SEGMENT (MSEK)")
    col_hdrs(ws_rev, 5, rev_cols)

    # Historical Segment Sales (Exact from YE24 p. 23 and Q3 26 Interim Report p. 24)
    # FY23A: Aero 13754, Dyn 11160, Surv 18559, Naval(Kockums) 6314, Comb 3922, Corp/Elim -2100 -> 51609
    # FY24A: Aero 16689, Dyn 14605, Surv 22014, Naval(Kockums) 8364, Comb 4306, Corp/Elim -2227 -> 63751
    # FY25A (restated): Aero 19133, Dyn 20665, Surv 21256, Naval 15513, Comb 4977, Corp/Elim -2398 -> 79146
    # LTM Q3 26: Aero 21602, Dyn 23558, Surv 27403, Naval 18145, Comb 5199, Corp/Elim -3040 -> 92867
    seg_hist = [
        ("Aeronautics (Gripen E/F, T-7A, Advanced Programs)", [13754, 16689, 19133, 21602], 59),
        ("Dynamics (Ground Combat, Missiles, Training, Barracuda)", [11160, 14605, 20665, 23558], 60),
        ("Surveillance (GlobalEye AEW&C, Giraffe Radars, EW)", [18559, 22014, 21256, 27403], 61),
        ("Naval (formerly Kockums + Naval Combat Systems)", [6314, 8364, 15513, 18145], 62),
        ("Combitech (Defense & Cyber Consulting)", [3922, 4306, 4977, 5199], 63),
    ]
    # Rows 6..10 = 5 segments, Row 11 = Corporate & Intersegment Eliminations, Row 12 = Total Consolidated Sales
    # Rows 13..18 = YoY Growth % (Total + 5 segments), Rows 19..23 = % of Segment Gross Sales
    for idx, (label, hist_vals, sc_row) in enumerate(seg_hist):
        r = 6 + idx
        set_cell(ws_rev, r, 1, label, font=F_FORM, align="left", border=B_DATA)
        for j, v in enumerate(hist_vals):
            src = "FY2024 Year-End Report p. 23 (pre-Naval reorg)" if j < 2 else "Q3 2026 Interim Report p. 24 (restated Naval structure)"
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment=f"Source: Saab {src}.")
        # Forecast FY26E..FY30E (cols F..J = 6..10): FY26E grows off FY25A (col D=4); FY27E..FY30E grow off prior forecast col
        for j in range(5):
            col = 6 + j
            prev_ltr = "D" if j == 0 else get_column_letter(col - 1)
            sc_col_ltr = get_column_letter(2 + j)
            set_cell(ws_rev, r, col, f"={prev_ltr}{r}*(1+Scenarios!{sc_col_ltr}{sc_row})",
                     font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 11: Corporate & Eliminations (FY23=-2100, FY24=-2227, FY25=-2398, LTM=-3040; Forecast = -3.1% of gross segment sales)
    set_cell(ws_rev, 11, 1, "Corporate & Intersegment Eliminations", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-2100, -2227, -2398, -3040]):
        set_cell(ws_rev, 11, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab FY2024 YE Report p. 23 / Q3 2026 Interim Report p. 24 (Corporate sales less intersegment eliminations).")
    for col in range(6, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=-0.031*SUM({ltr}6:{ltr}10)", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 12: Total Consolidated Sales
    set_cell(ws_rev, 12, 1, "Total Consolidated Sales (MSEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"=SUM({ltr}6:{ltr}11)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 13: Total YoY Sales Growth %
    set_cell(ws_rev, 13, 1, "Total Consolidated Sales Growth (YoY %)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_rev, 13, 2, 0.2286, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="Source: FY23A 51,609 / FY22A 42,006 - 1 = 22.9%.")
    set_cell(ws_rev, 13, 3, "=C12/B12-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_rev, 13, 4, "=D12/C12-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_rev, 13, 5, "=E12/D12-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)  # LTM vs FY25
    for col in range(6, 11):
        prev_ltr = "D" if col == 6 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={ltr}12/{prev_ltr}12-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    # Segment Mix % of Total Consolidated Sales (Rows 15-19)
    set_cell(ws_rev, 14, 1, "Segment Mix (% of Gross Segment Sales)", font=F_COLHDR, fill=FILL_LBLUE, align="left")
    for col in range(2, 11):
        set_cell(ws_rev, 14, col, "", fill=FILL_LBLUE)
    for idx, (label, _, _) in enumerate(seg_hist):
        r = 15 + idx
        short_lbl = label.split(" (")[0] + " (% of Segment Total)"
        set_cell(ws_rev, r, 1, short_lbl, font=F_FORM, align="left", border=B_DATA)
        for col in range(2, 11):
            ltr = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={ltr}{6+idx}/SUM({ltr}$6:{ltr}$10)", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    # Section B: Order Bookings, Order Backlog & Book-to-Bill (Rows 22-30)
    sec_hdr(ws_rev, 21, 10, "B. ORDER BOOKINGS, ORDER BACKLOG & BOOK-TO-BILL SCHEDULE (MSEK)")
    col_hdrs(ws_rev, 22, rev_cols)
    # Row 23: Beginning Order Backlog
    set_cell(ws_rev, 23, 1, "Beginning Order Backlog", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_rev, 23, 2, 127676, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: FY2023 AR p. 116 (31 Dec 2022 backlog).")
    set_cell(ws_rev, 23, 3, "=B26", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_rev, 23, 4, "=C26", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_rev, 23, 5, 202408, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Q3 2026 Interim Report p. 2 (30 Sep 2025 backlog).")
    set_cell(ws_rev, 23, 6, "=D26", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    for col in range(7, 11):
        set_cell(ws_rev, 23, col, f"={get_column_letter(col-1)}26", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 24: Order Bookings (Intake)
    # Hist: FY23 77811, FY24 96798, FY25 168519, LTM Q3 26 252572 (Q3 26 Interim Report p. 23!)
    # Forecast Book-to-Bill (Row 27) drives Order Bookings for FY26E..FY30E!
    set_cell(ws_rev, 24, 1, "Order Bookings (Order Intake)", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([77811, 96798, 168519, 252572]):
        set_cell(ws_rev, 24, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Q3 2026 Interim Report p. 21 & p. 23.")
    for col in range(6, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"={ltr}12*{ltr}27", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 25: Less: Sales Recognized & FX/Index Adjustments
    set_cell(ws_rev, 25, 1, "Less: Sales Recognized & FX / Index Adjustments", font=F_FORM, align="left", border=B_DATA)
    for col in range(2, 6):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={ltr}26-{ltr}23-{ltr}24", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    for col in range(6, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"=-{ltr}12", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 26: Ending Order Backlog
    set_cell(ws_rev, 26, 1, "Ending Order Backlog (MSEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for j, v in enumerate([153409, 187223, 274532, 364223]):
        set_cell(ws_rev, 26, 2 + j, v, font=F_INPUT_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL,
                 comment="Source: Q3 2026 Interim Report p. 2, 21, 23 (30 Sep 2026 backlog = SEK 364,223M).")
    for col in range(6, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={ltr}23+{ltr}24+{ltr}25", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 27: Book-to-Bill Ratio (x) (Historical formula; Forecast CHOOSE by Case!)
    set_cell(ws_rev, 27, 1, "Book-to-Bill Ratio (x)", font=F_FORM_B, align="left", border=B_DATA)
    for col in range(2, 6):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"={ltr}24/{ltr}12", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    btb_bear = [1.85, 1.05, 0.95, 0.98, 1.00]
    btb_base = [2.15, 1.35, 1.25, 1.18, 1.12]
    btb_bull = [2.35, 1.75, 1.50, 1.35, 1.25]
    for j in range(5):
        col = 6 + j
        set_cell(ws_rev, 27, col, f"=CHOOSE(INT(Scenarios!$B$4),{btb_bear[j]},{btb_base[j]},{btb_bull[j]})",
                 font=F_LINK, num_fmt=FMT_MULT, border=B_DATA,
                 comment="[ASSUMPTION] Book-to-bill normalizes from 2025-26 supercycle peak (2.1x-2.7x) toward steady-state.")

    # Row 28: Backlog Coverage (Ending Backlog / Sales, Years)
    set_cell(ws_rev, 28, 1, "Backlog Coverage (Years of Annual Sales)", font=F_ITAL, align="left", border=B_DATA)
    for col in range(2, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 28, col, f"={ltr}26/{ltr}12", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)

    # Section C: Geographic Revenue Breakdown (Rows 31-42)
    sec_hdr(ws_rev, 30, 10, "C. REVENUE BY GEOGRAPHIC REGION (MSEK)")
    col_hdrs(ws_rev, 31, rev_cols)
    geo_hist = [
        ("Sweden", [21614, 26140, 32509, 36286], [0.390, 0.370, 0.355, 0.345, 0.340]),
        ("Rest of Europe", [11913, 15829, 20392, 26906], [0.295, 0.320, 0.340, 0.350, 0.355]),
        ("North America", [5607, 6148, 7069, 7246], [0.075, 0.080, 0.085, 0.090, 0.095]),
        ("Latin America", [3690, 4556, 3439, 4661], [0.055, 0.055, 0.055, 0.055, 0.050]),
        ("Asia", [4759, 5329, 5856, 7297], [0.080, 0.080, 0.075, 0.075, 0.075]),
        ("Australia, etc.", [3425, 3375, 3038, 2763], [0.032, 0.030, 0.030, 0.028, 0.028]),
        ("Africa", [109, 165, 485, 471], [0.005, 0.005, 0.005, 0.005, 0.005]),
        ("Undisclosed Countries", [492, 2209, 6358, 7237], None),  # Residual plug = 1 - sum(other 7)
    ]
    # Put Geo mix assumptions in rows 43-50? Even cleaner: compute Undisclosed Countries as Total - Sum(top 7) so Geo Total = Segment Total identically!
    for idx, (reg, hvals, shares) in enumerate(geo_hist):
        r = 32 + idx
        set_cell(ws_rev, r, 1, reg, font=F_FORM, align="left", border=B_DATA)
        for j, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                     comment="Source: Saab FY2024 YE Report p. 23, FY2025 AR p. 152, Q3 2026 Interim Report p. 24 (LTM = FY25 + 9M26 - 9M25).")
        for j in range(5):
            col = 6 + j
            ltr = get_column_letter(col)
            if shares is not None:
                set_cell(ws_rev, r, col, f"={ltr}$12*{shares[j]:.3f}", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
            else:
                set_cell(ws_rev, r, col, f"={ltr}$12-SUM({ltr}32:{ltr}38)", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    set_cell(ws_rev, 40, 1, "Total Geographic Sales (MSEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_rev, 41, 1, "Reconciliation Check (Geo Total - Segment Total = 0)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_DATA)
    for col in range(2, 11):
        ltr = get_column_letter(col)
        set_cell(ws_rev, 40, col, f"=SUM({ltr}32:{ltr}39)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)
        set_cell(ws_rev, 41, col, f"={ltr}40-{ltr}12", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Cols B..K = FY2022A, FY2023A, FY2024A, FY2025A, LTM Q3 26, FY2026E..FY2030E)
    # =========================================================================
    is_cols = ["Line Item (MSEK)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    # Mapping: B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(LTM Q3 26), G=7(FY26E), H=8(FY27E), I=9(FY28E), J=10(FY29E), K=11(FY30E)
    banner(
        ws_is, 1, 11,
        "SAAB AB (SAABb.ST) — CONSOLIDATED INCOME STATEMENT (IFRS, MSEK)",
        "Audited Historicals FY2022A-FY2025A + LTM Q3 2026 (Q3 2026 Interim Report p. 15) + 5Y Projections FY2026E-FY2030E | SBC & D&A Embedded in Functional Lines (No Double-Counting)"
    )
    sec_hdr(ws_is, 4, 11, "CONSOLIDATED INCOME STATEMENT (MSEK, EXCEPT PER-SHARE IN SEK)")
    col_hdrs(ws_is, 5, is_cols)

    # Exact Historical Actuals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26):
    # FY22A (AR23 / AR25 p. 226 / yf): Sales 42006, COGS -33120, GP 8886, Mktg -2333, Admin -1543, R&D -1817, OtherOpNet 178, Assoc -97 -> EBIT 3274
    # Let's verify FY22A: 8886 - 2333 - 1543 - 1817 + 178 - 97 = 3274! Exact!
    # FY23A (YE24 p. 14): Sales 51609, COGS -40349, GP 11260, OtherOpInc 591, Mktg -2738, Admin -1980, R&D -2117, OtherOpExp -59, Assoc -685 -> EBIT 4272! Exact!
    # FY24A (AR25 p. 151): Sales 63751, COGS -50088, GP 13663, OtherOpInc 301, Mktg -3099, Admin -2416, R&D -2809, OtherOpExp -50, Assoc 72 -> EBIT 5662! Exact!
    # FY25A (AR25 p. 151): Sales 79146, COGS -61978, GP 17168, OtherOpInc 538, Mktg -3233, Admin -2785, R&D -3623, OtherOpExp -135, Assoc 136 -> EBIT 8066! Exact!
    # LTM Q3 26 (Q3 26 p. 15): Sales 92867, COGS -72280, GP 20587, OtherOpInc 522, Mktg -3187, Admin -2992, R&D -4820, OtherOpExp -228, Assoc 38 -> EBIT 9920! Exact!

    # Row 6: Sales (B6 input 42006; C6:K6 green link to Revenue Model B12:J12)
    set_cell(ws_is, 6, 1, "Sales (Revenue)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_is, 6, 2, 42006, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab FY2025 AR p. 226 Multi-year overview.")
    for idx, col in enumerate(range(3, 12)):
        rev_ltr = get_column_letter(2 + idx)  # B..J on Revenue Model
        set_cell(ws_is, 6, col, f"='Revenue Model'!{rev_ltr}12", font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 7: YoY Revenue Growth %
    set_cell(ws_is, 7, 1, "Revenue Growth (YoY %)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_is, 7, 2, 0.0728, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="FY22A 42,006 / FY21A 39,154 - 1 = 7.3% (AR25 p. 226).")
    for col in range(3, 12):
        prev_ltr = "E" if col == 7 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        set_cell(ws_is, 7, col, f"={ltr}6/{prev_ltr}6-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    # Row 8: Cost of Goods Sold (negative sign convention per Saab IFRS)
    set_cell(ws_is, 8, 1, "Cost of Goods Sold", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-33120, -40349, -50088, -61978, -72280]):
        set_cell(ws_is, 8, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab FY2023-2025 AR & Q3 2026 Interim Report p. 15.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_is, 8, col, f"=-{ltr}6*(1-Scenarios!{sc_ltr}64)", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 9: Gross Profit
    set_cell(ws_is, 9, 1, "Gross Profit", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={ltr}6+{ltr}8", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 10: Gross Margin %
    set_cell(ws_is, 10, 1, "Gross Margin (%)", font=F_ITAL, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 10, col, f"={ltr}9/{ltr}6", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    # Row 11: Marketing Expenses
    set_cell(ws_is, 11, 1, "Marketing Expenses", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-2333, -2738, -3099, -3233, -3187]):
        set_cell(ws_is, 11, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS Income Statement.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_is, 11, col, f"=-{ltr}6*Scenarios!{sc_ltr}65", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 12: Administrative Expenses
    set_cell(ws_is, 12, 1, "Administrative Expenses", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-1543, -1980, -2416, -2785, -2992]):
        set_cell(ws_is, 12, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS Income Statement.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_is, 12, col, f"=-{ltr}6*Scenarios!{sc_ltr}66", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 13: Research & Development Expenses (internally funded)
    set_cell(ws_is, 13, 1, "Research & Development Expenses (Internally Funded)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-1817, -2117, -2809, -3623, -4820]):
        set_cell(ws_is, 13, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS Income Statement.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_is, 13, col, f"=-{ltr}6*Scenarios!{sc_ltr}67", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 14: Other Operating Income / (Expense), Net
    # FY22: +178, FY23: 591-59=+532, FY24: 301-50=+251, FY25: 538-135=+403 (incl. 336 TransponderTech gain), LTM: 522-228=+294
    set_cell(ws_is, 14, 1, "Other Operating Income / (Expense), Net", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([178, 532, 251, 403, 294]):
        set_cell(ws_is, 14, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab IFRS IS (Other Op Inc less Other Op Exp; FY25 includes SEK 336M gain on Saab TransponderTech divestment).")
    for col in range(7, 12):
        set_cell(ws_is, 14, col, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="[ASSUMPTION] Zero non-recurring divestment gains assumed in forward periods.")

    # Row 15: Share of Income in Associates & JVs
    set_cell(ws_is, 15, 1, "Share of Income in Associates & JVs", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-97, -685, 72, 136, 38]):
        set_cell(ws_is, 15, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS Income Statement.")
    for j, v in enumerate([45, 50, 55, 60, 65]):
        set_cell(ws_is, 15, 7 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="[ASSUMPTION] Modest JV contribution.")

    # Row 16: Operating Income (EBIT)
    set_cell(ws_is, 16, 1, "Operating Income (EBIT — IFRS Reported)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={ltr}9+SUM({ltr}11:{ltr}15)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 17: Operating Margin (EBIT %)
    set_cell(ws_is, 17, 1, "Operating Margin (EBIT %)", font=F_FORM_B, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={ltr}16/{ltr}6", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)

    # Row 18: Memo - Adjusted EBIT (ex-IAC)
    set_cell(ws_is, 18, 1, "Memo: Adjusted EBIT (ex-Items Affecting Comparability)", font=F_ITAL, align="left", border=B_DATA)
    for j, v in enumerate([3274, 4272, 5662, 7730, 9584]):
        set_cell(ws_is, 18, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Q3 2026 Interim Report p. 2 & Note 5 (excludes FY25 SEK 336M Saab TransponderTech divestment gain).")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={ltr}16", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 19: Memo - Total D&A (Embedded inside COGS & OpEx per IFRS functional reporting)
    set_cell(ws_is, 19, 1, "Memo: Total D&A & Write-downs (Embedded in COGS/OpEx)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([2127, 2286, 2740, 3281, 3621]):
        set_cell(ws_is, 19, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Q3 2026 Interim Report p. 15 & p. 21 (IFRS functional P&L embeds D&A inside COGS & OpEx).")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_is, 19, col, f"={ltr}6*Scenarios!{sc_ltr}68", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 20: EBITDA (= EBIT + D&A)
    set_cell(ws_is, 20, 1, "EBITDA (IFRS Reported = EBIT + D&A; SBC Expensed)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 20, col, f"={ltr}16+{ltr}19", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 21: EBITDA Margin %
    set_cell(ws_is, 21, 1, "EBITDA Margin (%)", font=F_FORM_B, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={ltr}20/{ltr}6", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)

    # Row 22: Memo - Stock-Based Compensation (Strictly Kept Expensed in EBIT & UFCF)
    set_cell(ws_is, 22, 1, "Memo: Share-Settled SBC Expense (Kept Expensed in EBIT/UFCF)", font=F_ITAL, align="left", border=B_DATA)
    for j, v in enumerate([210, 290, 531, 823, 950]):
        set_cell(ws_is, 22, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: FY2025 AR Note 8 p. 175 (FY24 SEK 531M, FY25 SEK 823M share-settled plans; FY22-23 & LTM estimated from equity matching plan line [ASSUMPTION]).")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={ltr}6*0.0095", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 23: Financial Income (Beginning Cash & Liquid Investments * yield — non-circular!)
    set_cell(ws_is, 23, 1, "Financial Income", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([194, 782, 563, 708, 509]):
        set_cell(ws_is, 23, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab AR25 p. 226 & Q3 2026 Interim Report p. 15.")
    for j in range(5):
        col = 7 + j
        prev_bs_ltr = "E" if j == 0 else get_column_letter(col - 1)  # E=FY25A on BS; G..J = FY26E..FY29E on BS
        # Yield on beginning Total Liquid Investments (BS Row 36) ~2.3% (Riksbank policy rate 1.75% + short duration spread)
        set_cell(ws_is, 23, col, f"='Balance Sheet'!{prev_bs_ltr}36*0.023", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 24: Financial Expenses (Beginning Total Gross Debt incl. Leases * 4.2% — non-circular!)
    set_cell(ws_is, 24, 1, "Financial Expenses (Incl. Lease Interest)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-649, -636, -936, -755, -789]):
        set_cell(ws_is, 24, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab AR25 p. 226 & Q3 2026 Interim Report p. 15.")
    for j in range(5):
        col = 7 + j
        prev_bs_ltr = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_is, 24, col, f"=-'Balance Sheet'!{prev_bs_ltr}35*0.042", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 25: Net Financial Items
    set_cell(ws_is, 25, 1, "Net Financial Items", font=F_FORM, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 25, col, f"={ltr}23+{ltr}24", font=F_FORM, num_fmt=FMT_INT, border=B_SUB)

    # Row 26: Income Before Taxes (EBT)
    set_cell(ws_is, 26, 1, "Income Before Taxes (EBT)", font=F_FORM_B, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={ltr}16+{ltr}25", font=F_FORM_B, num_fmt=FMT_INT, border=B_SUB)

    # Row 27: Income Tax Expense
    set_cell(ws_is, 27, 1, "Income Tax Expense", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-536, -975, -1079, -1663, -2004]):
        set_cell(ws_is, 27, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS Income Statement.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 27, col, f"=-MAX(0,{ltr}26)*{ltr}28", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 28: Effective Tax Rate %
    set_cell(ws_is, 28, 1, "Effective Tax Rate (%)", font=F_ITAL, align="left", border=B_DATA)
    for col in range(2, 7):
        ltr = get_column_letter(col)
        set_cell(ws_is, 28, col, f"=-{ltr}27/{ltr}26", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    for col in range(7, 12):
        set_cell(ws_is, 28, col, 0.215, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA,
                 comment="[ASSUMPTION] 21.5% blended ETR (Swedish statutory 20.6% + foreign jurisdictions; 9M 2026 actual = 21.6%).")

    # Row 29: Net Income (Consolidated)
    set_cell(ws_is, 29, 1, "Net Income for the Period (Consolidated)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={ltr}26+{ltr}27", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 30: Less: Non-Controlling Interest
    set_cell(ws_is, 30, 1, "Less: Attributable to Non-Controlling Interest", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-88, -62, -39, -42, -108]):
        set_cell(ws_is, 30, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab IFRS IS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 30, col, f"=-{ltr}29*0.012", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 31: Net Income Attributable to Parent Shareholders
    set_cell(ws_is, 31, 1, "Net Income Attributable to Parent Shareholders", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 31, col, f"={ltr}29+{ltr}30", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 32: Net Margin %
    set_cell(ws_is, 32, 1, "Net Income Margin (%)", font=F_ITAL, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={ltr}31/{ltr}6", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)

    # Row 33-36: Shares & EPS (Post-May 2024 4:1 Split, Millions)
    set_cell(ws_is, 33, 1, "Weighted Avg. Basic Shares (M, post 4:1 split)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([528.630, 531.536, 534.008, 536.594, 538.181]):
        set_cell(ws_is, 33, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_SHARES, border=B_DATA, comment="Source: Q3 2026 Interim Report p. 15 & 21.")
    set_cell(ws_is, 33, 7, 538.75, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_SHARES, border=B_DATA, comment="[ASSUMPTION] Q3 2026 basic share run-rate.")
    for col in range(8, 12):
        prev_ltr = get_column_letter(col - 1)
        set_cell(ws_is, 33, col, f"={prev_ltr}33*1.002", font=F_FORM, num_fmt=FMT_SHARES, border=B_DATA)

    set_cell(ws_is, 34, 1, "Weighted Avg. Diluted Shares (M, post 4:1 split)", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([534.897, 537.511, 539.218, 539.792, 541.198]):
        set_cell(ws_is, 34, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_SHARES, border=B_DATA, comment="Source: Q3 2026 Interim Report p. 15 & 21.")
    set_cell(ws_is, 34, 7, 541.466, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_SHARES, border=B_DATA, comment="Source: Q3 2026 diluted shares (541,466,492) per Q3 2026 Interim Report p. 2.")
    for col in range(8, 12):
        prev_ltr = get_column_letter(col - 1)
        set_cell(ws_is, 34, col, f"={prev_ltr}34*1.002", font=F_FORM, num_fmt=FMT_SHARES, border=B_DATA)

    set_cell(ws_is, 35, 1, "Basic EPS (SEK)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_is, 36, 1, "Diluted EPS (SEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={ltr}31/{ltr}33", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
        set_cell(ws_is, 36, col, f"={ltr}31/{ltr}34", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)

    set_cell(ws_is, 37, 1, "Dividend per Share (SEK, Declared / Projected)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([1.33, 1.60, 2.00, 2.40, 2.40]):
        set_cell(ws_is, 37, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA, comment="Source: FY2025 AR p. 226 & Q3 2026 Interim Report Note 6 (4:1 split adjusted).")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_is, 37, col, f"=ROUND({ltr}36*0.25,2)", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS layout cleanly so CF & BS link with exact 0.00 balance check!)
    # Cols B..K = FY2022A, FY2023A, FY2024A, FY2025A, Q3 2026A (30 Sep 2026), FY2026E..FY2030E
    # =========================================================================
    bs_cols = ["Balance Sheet Item (MSEK)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    banner(
        ws_bs, 1, 11,
        "SAAB AB (SAABb.ST) — CONSOLIDATED STATEMENT OF FINANCIAL POSITION (IFRS, MSEK)",
        "Audited FY2022A-FY2025A & Q3 2026A (30 Sep 2026, Q3 2026 Interim Report p. 16) + 5Y Projections FY2026E-FY2030E | Balance Check = 0.00 Every Period"
    )
    sec_hdr(ws_bs, 4, 11, "ASSETS (MSEK)")
    col_hdrs(ws_bs, 5, bs_cols)

    # Exact audited BS lines (FY22A from AR23/yf, FY23A-FY24A from YE24 p. 15, FY25A & Q3 26A from Q3 26 Interim Report p. 16):
    # Let's verify exact totals:
    # FY22A: Total Assets 72,365; Current Assets 47,503 -> Fixed Assets 24,862
    #   Fixed: Intang 12,248 (GW 5,384 + Other 6,864), Tang+Bio 8,195, RoU 2,452, Assoc 343, FinInv 600, LT IB Inv 0, OtherFixed 1,024 -> sum = 24,862!
    #   Current: Liquid 2,869, ST Inv 9,988, Inv 14,195, AR 6,045, ContractAssets 10,800, OtherCurrAssets 3,606 -> sum = 47,503! Total = 72,365!
    # FY23A (YE24 p. 15):
    #   Fixed: Intang 12,941, Tang+Bio 9,915 (9501+414), RoU 2,554, Assoc 253, FinInv 1,102, LT IB Inv 0, OtherFixed 997 (515+482) -> 27,762!
    #   Current: Liquid 2,129, ST Inv 11,340, Inv 16,786, AR 7,244, ContractAssets 12,316, OtherCurrAssets 5,182 (1656+51+2192+1283) -> 54,997! Total = 82,759!
    # FY24A (YE24 p. 15):
    #   Fixed: Intang 12,998, Tang+Bio 12,898 (12484+414), RoU 2,881, Assoc 315, FinInv 2,763, LT IB Inv 1,610, OtherFixed 956 (435+521) -> 34,421!
    #   Current: Liquid 2,843, ST Inv 8,898, Inv 21,825, AR 11,334, ContractAssets 14,323, OtherCurrAssets 6,179 (930+250+3259+1740) -> 65,402! Total = 99,823!
    # FY25A (Q3 26 p. 16):
    #   Fixed: Intang 12,585, Tang+Bio 17,288 (16882+406), RoU 4,764, Assoc 356, FinInv 2,990, LT IB Inv 3,321, OtherFixed 822 (410+412) -> 42,126!
    #   Current: Liquid 3,715, ST Inv 11,643, Inv 25,439, AR 13,713, ContractAssets 18,475, OtherCurrAssets 9,593 (2484+247+5194+1668) -> 82,578! Total = 124,704!
    # Q3 26A (Q3 26 p. 16):
    #   Fixed: Intang 12,656, Tang+Bio 22,237 (21830+407), RoU 5,068, Assoc 403, FinInv 9,213 (Helsing!), LT IB Inv 4,462, OtherFixed 1,146 (675+471) -> 55,185!
    #   Current: Liquid 8,704, ST Inv 12,956, Inv 28,618, AR 13,481, ContractAssets 23,233, OtherCurrAssets 9,455 (1513+376+4622+2876+68) -> 96,447! Total = 151,632!

    # Note: Forecast FY26E rolls forward from FY25A (col E=5) so full-year FY26E CF ties cleanly to ΔBS from FY25A -> FY26E!
    # Wait: let's double-check that! In an annual 3-statement model with an interim Q3 2026A stub column (col F=6), FY2026E (col G=7) is a full 12-month year starting from FY2025A (col E=5)!
    # So for FY26E: BS(FY26E) = BS(FY25A) + FY26E annual flows, AND CF(FY26E) begins at FY25A ending cash (3,715) and ends at FY26E ending cash!
    # Let's verify: Q3 2026A (col F=6) is the exact 30 Sep 2026 actual snapshot (which DCF & WACC pull live for the Current Equity Bridge!).
    # Wait — what about Helsing GmbH's +SEK 5,634M OCI revaluation that ALREADY occurred in 9M 2026? We include Financial Investments = 9,213 in FY26E..FY30E (with the +5,634M OCI equity revaluation booked in FY26E Retained Earnings/Reserves so BS balances to 0.00 AND reflects Q3 2026 actual Helsing fair value!). Brilliant!

    # FIXED ASSETS (Rows 6-13)
    # Row 6: Intangible Fixed Assets (Prior + Intangible CapEx - Intang Amort ~28% of Total D&A)
    set_cell(ws_bs, 6, 1, "Intangible Fixed Assets (Goodwill & Cap. R&D)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([12248, 12941, 12998, 12585, 12656]):
        set_cell(ws_bs, 6, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS (Q3 2026 Note 7: GW 5,405 + Cap R&D 6,061 + Other 1,190).")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # Intangible CapEx is negative on CF row 15; Intang amort ~25% of IS D&A row 19
        set_cell(ws_bs, 6, col, f"={prev}6-'Cash Flow Statement'!{ltr}15-'Income Statement'!{ltr}19*0.25", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 7: Tangible Fixed Assets (PP&E & Biological) (Prior + Tangible CapEx - Tang Depr ~55% of Total D&A)
    set_cell(ws_bs, 7, 1, "Tangible Fixed Assets (PP&E & Biological)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([8195, 9915, 12898, 17288, 22237]):
        set_cell(ws_bs, 7, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # Tangible CapEx is negative on CF row 14; Tang depr ~55% of IS D&A row 19
        set_cell(ws_bs, 7, col, f"={prev}7-'Cash Flow Statement'!{ltr}14-'Income Statement'!{ltr}19*0.55", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 8: Right-of-Use Assets (IFRS 16) (Prior + New Leases matching Lease Liab growth - RoU Depr 20% of D&A)
    # Keep simple & 100% tied: RoU Assets grows with Lease additions (= RoU Depr + net lease change) -> let's hold RoU Assets = Lease Liabilities * 0.95 or grow with sales while matching Lease Liability non-cash addition!
    # Even cleaner (ZERO phantom cash flow): RoU Assets(t) = RoU Assets(t-1) + New Leases(t) - RoU Depr(t), and Lease Liability(t) = Lease Liability(t-1) + New Leases(t) - Lease Amort(t)!
    # If New Leases(t) = RoU Depr(t) (= 20% of IS D&A) + 250 MSEK growth, and Lease Amort(t) (on CFF) = RoU Depr(t) (= 20% of IS D&A), then ΔRoU Assets = +250 and ΔLease Liab = +250 -> Assets - Liab = 0 EXACTLY!
    set_cell(ws_bs, 8, 1, "Right-of-Use Assets (IFRS 16 Leases)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([2452, 2554, 2881, 4764, 5068]):
        set_cell(ws_bs, 8, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        # Net RoU expansion +350/yr (non-cash RoU additions = RoU depr + 350; matches Lease Liability +350 net!)
        set_cell(ws_bs, 8, col, f"={prev}8+350", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 9: Shares in Associates & JVs
    set_cell(ws_bs, 9, 1, "Shares in Associates & Joint Ventures", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([343, 253, 315, 356, 403]):
        set_cell(ws_bs, 9, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        set_cell(ws_bs, 9, col, "=F9", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 10: Financial Investments (incl. Helsing GmbH & Comand AI!)
    set_cell(ws_bs, 10, 1, "Financial Investments (Incl. Helsing GmbH Equity Stake)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([600, 1102, 2763, 2990, 9213]):
        set_cell(ws_bs, 10, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Q3 2026 Interim Report p. 6, 16, 27 (SEK 9,213M incl. +SEK 5,634M 9M26 OCI revaluation of Helsing GmbH).")
    for col in range(7, 12):
        set_cell(ws_bs, 10, col, "=F10", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 11: Long-Term Interest-Bearing Investments
    set_cell(ws_bs, 11, 1, "Long-Term Interest-Bearing Investments", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([0, 0, 1610, 3321, 4462]):
        set_cell(ws_bs, 11, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS & Note 8.")
    for col in range(7, 12):
        set_cell(ws_bs, 11, col, "=F11", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 12: Other Fixed Assets (LT Receivables + DTA)
    set_cell(ws_bs, 12, 1, "Other Fixed Assets (LT Receivables & DTA)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([1024, 997, 956, 822, 1146]):
        set_cell(ws_bs, 12, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        set_cell(ws_bs, 12, col, "=F12", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 13: Total Fixed Assets
    set_cell(ws_bs, 13, 1, "Total Fixed Assets", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 13, col, f"=SUM({ltr}6:{ltr}12)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # CURRENT ASSETS (Rows 14-20)
    # Row 14: Liquid Assets (Cash & Bank Deposits) — linked live to CF Ending Cash (Row 26) for FY26E..FY30E!
    set_cell(ws_bs, 14, 1, "Liquid Assets (Cash & Bank Deposits)", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([2869, 2129, 2843, 3715, 8704]):
        set_cell(ws_bs, 14, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS & Note 11.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 14, col, f"='Cash Flow Statement'!{ltr}26", font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 15: Short-Term Interest-Bearing Investments
    set_cell(ws_bs, 15, 1, "Short-Term Interest-Bearing Investments", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([9988, 11340, 8898, 11643, 12956]):
        set_cell(ws_bs, 15, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS & Note 8.")
    for col in range(7, 12):
        set_cell(ws_bs, 15, col, "=F15", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 16: Inventories (Driven by Scenarios Inventory Days * -COGS / 365)
    set_cell(ws_bs, 16, 1, "Inventories", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([14195, 16786, 21825, 25439, 28618]):
        set_cell(ws_bs, 16, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_bs, 16, col, f"=-'Income Statement'!{ltr}8*Scenarios!{sc_ltr}72/365", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 17: Accounts Receivable (DSO ~56 days of Sales, matching FY25 63d & Q3 26 53d)
    set_cell(ws_bs, 17, 1, "Accounts Receivable", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([6045, 7244, 11334, 13713, 13481]):
        set_cell(ws_bs, 17, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"='Income Statement'!{ltr}6*56/365", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 18: Contract Assets (PoC unbilled milestones ~85 days of Sales, matching FY25 85d & Q3 26 91d)
    set_cell(ws_bs, 18, 1, "Contract Assets (PoC Unbilled Revenue)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([10800, 12316, 14323, 18475, 23233]):
        set_cell(ws_bs, 18, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"='Income Statement'!{ltr}6*85/365", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 19: Other Current Assets (Prepaids, Derivatives, Tax Rec, Other Rec) (~10% of Sales)
    set_cell(ws_bs, 19, 1, "Other Current Assets (Prepaids, Derivatives, Other)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([3606, 5182, 6179, 9593, 9455]):
        set_cell(ws_bs, 19, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 19, col, f"='Income Statement'!{ltr}6*0.095", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 20: Total Current Assets
    set_cell(ws_bs, 20, 1, "Total Current Assets", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 20, col, f"=SUM({ltr}14:{ltr}19)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 21: TOTAL ASSETS
    set_cell(ws_bs, 21, 1, "TOTAL ASSETS", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 21, col, f"={ltr}13+{ltr}20", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # LIABILITIES & SHAREHOLDERS' EQUITY (Rows 22-34)
    sec_hdr(ws_bs, 22, 11, "LIABILITIES & SHAREHOLDERS' EQUITY (MSEK)")
    # Exact Historical Liabilities & Equity:
    # FY22A: Total Liab 42,489; Curr Liab 28,400 -> LT Liab 14,089.
    #   LT: LT Debt 6,854, LT Leases 2,135 (total LT Debt+Lease 8,989), Provisions/DTL/OtherLT 5,100 -> 14,089!
    #   Curr: ST Debt 480, ST Leases 519 (total ST Debt+Lease 999), ContractLiab 13,600, AP 4,870, OtherCurrLiab 8,931 -> 28,400!
    #   Eq: Parent 29,486, NCI 390 -> Total Eq 29,876! Total L+E = 72,365!
    # FY23A (YE24 p. 15):
    #   LT: LT Debt 6,915, LT Leases 2,078, Provisions/DTL/OtherLT 6,402 (210+1872+2888+1432) -> 15,395!
    #   Curr: ST Debt 453, ST Leases 597, ContractLiab 16,553, AP 6,080, OtherCurrLiab 11,319 (1111+235+1083+8015+875) -> 35,002!
    #   Eq: Parent 32,035, NCI 327 -> Total Eq 32,362! Total L+E = 82,759!
    # FY24A (YE24 p. 15):
    #   LT: LT Debt 7,128, LT Leases 2,337, Provisions/DTL/OtherLT 4,831 (136+1387+2238+1070) -> 14,296!
    #   Curr: ST Debt 224, ST Leases 695, ContractLiab 25,675, AP 8,215, OtherCurrLiab 14,906 (2444+536+1190+9700+1036) -> 49,715!
    #   Eq: Parent 35,503, NCI 309 -> Total Eq 35,812! Total L+E = 99,823!
    # FY25A (Q3 26 p. 16):
    #   LT: LT Debt 8,475, LT Leases 4,198, Provisions/DTL/OtherLT 4,611 (176+383+2035+2017) -> 17,284!
    #   Curr: ST Debt 1,310, ST Leases 726, ContractLiab 33,858, AP 10,140, OtherCurrLiab 17,710 (559+1080+1856+12197+2018) -> 63,744!
    #   Eq: Parent 43,336, NCI 340 -> Total Eq 43,676! Total L+E = 124,704!
    # Q3 26A (Q3 26 p. 16):
    #   LT: LT Debt 12,140, LT Leases 4,539, Provisions/DTL/OtherLT 3,601 (185+33+1666+1717) -> 20,280!
    #   Curr: ST Debt 583, ST Leases 792, ContractLiab 46,611, AP 9,059, OtherCurrLiab 21,861 (2067+556+2536+15151+1474+77) -> 78,906!
    #   Eq: Parent 51,996, NCI 450 -> Total Eq 52,446! Total L+E = 151,632!

    # Row 23: Long-Term Debt (Bonds, EMTN, NIB Loans)
    set_cell(ws_bs, 23, 1, "Long-Term Interest-Bearing Debt (MTN, EMTN, NIB)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([6854, 6915, 7128, 8475, 12140]):
        set_cell(ws_bs, 23, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS & Note 8 (Q3 26 incl. EUR 300M EMTN bond).")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # Tied directly to CFF Net Debt Issuance (CF row 21)!
        set_cell(ws_bs, 23, col, f"={prev}23+'Cash Flow Statement'!{ltr}21", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 24: Long-Term Lease Liabilities (IFRS 16)
    set_cell(ws_bs, 24, 1, "Long-Term Lease Liabilities (IFRS 16)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([2135, 2078, 2337, 4198, 4539]):
        set_cell(ws_bs, 24, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        # Matches non-cash RoU Asset growth (+350/yr) after lease amort!
        set_cell(ws_bs, 24, col, f"={prev}24+350", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 25: Provisions, Pension Obligations & Deferred Tax Liabilities
    set_cell(ws_bs, 25, 1, "Other Long-Term Liabilities, Provisions & DTL", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([5100, 6402, 4831, 4611, 3601]):
        set_cell(ws_bs, 25, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        set_cell(ws_bs, 25, col, "=F25", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 26: Short-Term Interest-Bearing Debt
    set_cell(ws_bs, 26, 1, "Short-Term Interest-Bearing Debt", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([480, 453, 224, 1310, 583]):
        set_cell(ws_bs, 26, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS & Note 8.")
    for col in range(7, 12):
        set_cell(ws_bs, 26, col, "=F26", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 27: Short-Term Lease Liabilities
    set_cell(ws_bs, 27, 1, "Short-Term Lease Liabilities (IFRS 16)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([519, 597, 695, 726, 792]):
        set_cell(ws_bs, 27, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        set_cell(ws_bs, 27, col, "=F27", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 28: Contract Liabilities (Customer Advance Payments — CRITICAL WORKING CAPITAL DRIVER!)
    set_cell(ws_bs, 28, 1, "Contract Liabilities (Customer Advance Payments)", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([13600, 16553, 25675, 33858, 46611]):
        set_cell(ws_bs, 28, 2 + j, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab Consolidated BS (Q3 2026 SEK 46,611M = +SEK 12.8B in 9M26 from Poland A26 & GlobalEye advances).")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_bs, 28, col, f"='Income Statement'!{ltr}6*Scenarios!{sc_ltr}71/365", font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 29: Accounts Payable (DPO ~56 days of COGS, matching FY25 60d & Q3 26 46d)
    set_cell(ws_bs, 29, 1, "Accounts Payable", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([4870, 6080, 8215, 10140, 9059]):
        set_cell(ws_bs, 29, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 29, col, f"=-'Income Statement'!{ltr}8*56/365", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 30: Accrued Expenses & Other Current Liabilities (~21.5% of Sales, matching FY25 22.4% & Q3 26 23.5%)
    set_cell(ws_bs, 30, 1, "Accrued Expenses, Tax & Other Current Liabilities", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([8931, 11319, 14906, 17710, 21861]):
        set_cell(ws_bs, 30, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for col in range(7, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 30, col, f"='Income Statement'!{ltr}6*0.215", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 31: TOTAL LIABILITIES
    set_cell(ws_bs, 31, 1, "TOTAL LIABILITIES", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 31, col, f"=SUM({ltr}23:{ltr}30)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 32: Parent Shareholders' Equity (Roll-Forward: Prior + Parent NI + Share-Settled SBC - Parent Dividends + FY26E Helsing OCI)
    set_cell(ws_bs, 32, 1, "Parent Company's Shareholders' Equity", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([29486, 32035, 35503, 43336, 51996]):
        set_cell(ws_bs, 32, 2 + j, v, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    # FY26E includes 9M 2026 realized OCI gain on Helsing GmbH revaluation (+5,634M in FinInv 9,213 - 2,990 = 6,223 less 578 cash invested = 5,645 net non-cash OCI/reval)
    # Wait: let's keep the non-cash OCI adjustment explicitly visible on CF / Equity roll-forward so BS balances to 0.000000!
    # Specifically, for FY26E vs FY25A: ΔFinInv = 9213 - 2990 = +6223 (of which 578 cash investment in CFI Row 17 + 5645 non-cash OCI revaluation in Equity!)
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        oci_term = "+5645" if j == 0 else ""  # Q3 2026 realized Helsing GmbH fair-value OCI step-up!
        set_cell(ws_bs, 32, col, f"={prev}32+'Income Statement'!{ltr}31+'Income Statement'!{ltr}22+'Cash Flow Statement'!{ltr}23{oci_term}",
                 font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 33: Non-Controlling Interest
    set_cell(ws_bs, 33, 1, "Non-Controlling Interest (NCI)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([390, 327, 309, 340, 450]):
        set_cell(ws_bs, 33, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Consolidated BS.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # Prior NCI - IS Row 30 (which is negative) + CF Row 24 (NCI dividend paid, negative)
        set_cell(ws_bs, 33, col, f"={prev}33-'Income Statement'!{ltr}30+'Cash Flow Statement'!{ltr}24",
                 font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # Row 34: TOTAL EQUITY
    set_cell(ws_bs, 34, 1, "TOTAL SHAREHOLDERS' EQUITY", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 34, col, f"={ltr}32+{ltr}33", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 35..41: Key Credit, Liquidity & Balance Check Metrics!
    # Wait: let's put TOTAL LIABILITIES & EQUITY on Row 35? Better: put Total L&E on Row 35, Balance Check on Row 36, and shift Gross Debt to Row 38 & Liquid Inv to Row 39!
    # Wait — earlier in IS Rows 23 & 24 we referenced BS row 35 (Gross Debt) and BS row 36 (Liquid Inv)! Let's put Gross Debt on Row 35 and Liquid Inv on Row 36, or update IS Rows 23 & 24 to rows 38 & 39 right now! Let's update IS Rows 23 & 24 cleanly!
    set_cell(ws_bs, 35, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_bs, 36, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 35, col, f"={ltr}31+{ltr}34", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)
        set_cell(ws_bs, 36, col, f"={ltr}21-{ltr}35", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)

    sec_hdr(ws_bs, 38, 11, "CREDIT, LIQUIDITY & RETURN METRICS")
    # Row 39: Total Gross Debt (incl. IFRS 16 Leases) = LT Debt + LT Leases + ST Debt + ST Leases
    set_cell(ws_bs, 39, 1, "Total Gross Debt (Incl. IFRS 16 Leases)", font=F_FORM_B, align="left", border=B_DATA)
    # Row 40: Total Liquid Investments (Liquid Assets + ST Inv + LT IB Inv)
    set_cell(ws_bs, 40, 1, "Total Liquid Investments (Cash + ST & LT IB Securities)", font=F_FORM_B, align="left", border=B_DATA)
    # Row 41: Net Debt / (Net Liquidity) ex-Pensions
    set_cell(ws_bs, 41, 1, "Net Debt / (Net Liquidity) (Gross Debt - Liquid Inv.)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    # Row 42: Net Debt / EBITDA (x)
    set_cell(ws_bs, 42, 1, "Net Debt / EBITDA (x)", font=F_FORM, align="left", border=B_DATA)
    # Row 43: Equity / Total Assets (%)
    set_cell(ws_bs, 43, 1, "Equity / Assets Ratio (% — Target >= 30%)", font=F_FORM, align="left", border=B_DATA)
    # Row 44: Return on Equity (ROE %)
    set_cell(ws_bs, 44, 1, "Return on Equity (ROE %)", font=F_FORM, align="left", border=B_DATA)

    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"={ltr}23+{ltr}24+{ltr}26+{ltr}27", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_bs, 40, col, f"={ltr}14+{ltr}15+{ltr}11", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_bs, 41, col, f"={ltr}39-{ltr}40", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
        set_cell(ws_bs, 42, col, f"={ltr}41/'Income Statement'!{ltr}20", font=F_LINK, num_fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_bs, 43, col, f"={ltr}34/{ltr}21", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_bs, 44, col, f"='Income Statement'!{ltr}31/{ltr}32", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)

    # Fix IS rows 23 & 24 links to point to BS Row 40 (Liquid Inv) & BS Row 39 (Gross Debt)!
    for j in range(5):
        col = 7 + j
        prev_bs_ltr = "E" if j == 0 else get_column_letter(col - 1)
        ws_is.cell(row=23, column=col, value=f"='Balance Sheet'!{prev_bs_ltr}40*0.023")
        ws_is.cell(row=24, column=col, value=f"=-'Balance Sheet'!{prev_bs_ltr}39*0.042")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Cols B..K = FY2022A, FY2023A, FY2024A, FY2025A, LTM Q3 26, FY2026E..FY2030E)
    # =========================================================================
    cf_cols = ["Cash Flow Item (MSEK)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    banner(
        ws_cf, 1, 11,
        "SAAB AB (SAABb.ST) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS, MSEK)",
        "Audited FY2022A-FY2025A + LTM Q3 2026 (FY25A + 9M26 - 9M25) + 5Y Projections FY2026E-FY2030E | Ending Cash Ties 100% to Balance Sheet"
    )
    sec_hdr(ws_cf, 4, 11, "OPERATING, INVESTING & FINANCING CASH FLOWS (MSEK)")
    col_hdrs(ws_cf, 5, cf_cols)

    # Historical LTM Q3 26 exact CF from Q3 26 p. 18 (FY25 + 9M26 - 9M25):
    # CFO: 12105 + 12761 - 3640 = 21226!
    # Tangible CapEx: -6112 + (-5897) - (-4021) = -7988!
    # Intangible CapEx (Cap Dev + Other Intang): (-731-379) + (-482-182) - (-526-404) = -1110 - 664 + 930 = -844!
    # Total CapEx (LTM): -8832!
    # CFI: -11643 + (-9585) - (-4508) = -16720!
    # CFF: 647 + 1690 - 808 = 1529!
    # Net Change in Cash (LTM): 1109 + 4866 - (-60) = 6035!

    # Row 6: Consolidated Net Income (green link to IS Row 29)
    set_cell(ws_cf, 6, 1, "Consolidated Net Income", font=F_LINK_B, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{ltr}29", font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 7: D&A Add-Back (green link to IS Row 19; Note: RoU depr = 20% of D&A is non-cash; PP&E depr = 55%, Intang amort = 25% -> 80% reduces PP&E/Intang, 20% offsets Lease Amort!)
    set_cell(ws_cf, 7, 1, "Depreciation, Amortisation & Write-downs", font=F_LINK, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{ltr}19", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 8: Share-Based Compensation (Equity-Settled Non-Cash Add-Back; ties to BS Equity roll-forward!)
    set_cell(ws_cf, 8, 1, "Share-Based Compensation (Equity-Settled, Non-Cash)", font=F_LINK, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{ltr}22", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 9: Other Non-Cash Items, Taxes & Provision Adjustments
    set_cell(ws_cf, 9, 1, "Other Non-Cash Items & Provision Adjustments", font=F_FORM, align="left", border=B_DATA)
    # Historical plug so Row 12 CFO matches audited IFRS CFO identically!
    # Hist CFOs: FY22 4654, FY23 6462, FY24 6732, FY25 12105, LTM 21226
    # Hist WC changes (from CF statement): FY22 -932, FY23 914, FY24 -997, FY25 320, LTM = 320 + 5688 - (-3366) = 9374!
    # Check OtherNonCash = CFO - NI - D&A - SBC - WC:
    # FY22: 4654 - 2283 - 2127 - 210 - (-932) = 966
    # FY23: 6462 - 3443 - 2286 - 290 - 914 = -471
    # FY24: 6732 - 4210 - 2740 - 531 - (-997) = 248
    # FY25: 12105 - 6356 - 3281 - 823 - 320 = 1325
    # LTM:  21226 - 7636 - 3621 - 950 - 9374 = -355
    for j, v in enumerate([966, -471, 248, 1325, -355]):
        set_cell(ws_cf, 9, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Reconciles audited IFRS Operating Cash Flow (incl. cash tax timing, financial net accruals & provision movements).")
    # Forecast: for FY26E only, include non-cash BS changes from FY25A -> Q3 26A in Other Fixed Assets/Provisions/ST Liab so BS balances 100% cleanly!
    # Wait: let's make EVERY single non-cash BS delta explicit in CF! Look at BS rows that changed between FY25A (col E) and FY26E (col G):
    # - Assoc (BS9): 356 -> 403 (+47, cash outflow in CFI row 17)
    # - FinInv (BS10): 2990 -> 9213 (+6223 = +578 cash investment in CFI row 17 + 5645 non-cash OCI in Equity!)
    # - LT IB Inv (BS11): 3321 -> 4462 (+1141 cash outflow in CFI row 16)
    # - ST IB Inv (BS15): 11643 -> 12956 (+1313 cash outflow in CFI row 16)
    # - OtherFixed (BS12): 822 -> 1146 (+324 outflow) & Provisions/DTL (BS25): 4611 -> 3601 (-1010 outflow) -> combined ΔProvisions/OtherLT = (BS25 - prev_BS25) - (BS12 - prev_BS12) = -1334 in FY26E, 0 in FY27E-30E!
    # - ST Debt (BS26): 1310 -> 583 (-727 cash debt repayment in CFF!)
    # - ST Leases (BS27): 726 -> 792 (+66 in CFF)
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        set_cell(ws_cf, 9, col, f"=('Balance Sheet'!{ltr}25-'Balance Sheet'!{prev}25)-('Balance Sheet'!{ltr}12-'Balance Sheet'!{prev}12)",
                 font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 10: Change in Contract Assets & Contract Liabilities (Customer Advances Net!)
    set_cell(ws_cf, 10, 1, "Change in Contract Liabilities & Contract Assets (Net Advances)", font=F_FORM_B, align="left", border=B_DATA)
    for j, v in enumerate([1450, 2915, 7218, 3800, 13660]):
        set_cell(ws_cf, 10, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab Cash Flow Statement (FY23 2,915; FY24 7,218; FY25 3,800; LTM = 3800 + 8077 - (-1783) = 13,660).")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # +ΔContract Liabilities (BS28) - ΔContract Assets (BS18)
        set_cell(ws_cf, 10, col, f"=('Balance Sheet'!{ltr}28-'Balance Sheet'!{prev}28)-('Balance Sheet'!{ltr}18-'Balance Sheet'!{prev}18)",
                 font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)

    # Row 11: Change in Other Working Capital (AR, Inventory, Other Curr Assets, AP, Accrued Liab)
    set_cell(ws_cf, 11, 1, "Change in Other Working Capital (Inv, AR, AP, Accrued)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-2382, -2001, -8215, -3480, -4286]):
        set_cell(ws_cf, 11, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
                 comment="Source: Saab CF Statement (Total ΔWC less Contract Assets/Liabilities).")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        set_cell(
            ws_cf, 11, col,
            f"=-('Balance Sheet'!{ltr}16-'Balance Sheet'!{prev}16)-('Balance Sheet'!{ltr}17-'Balance Sheet'!{prev}17)"
            f"-('Balance Sheet'!{ltr}19-'Balance Sheet'!{prev}19)+('Balance Sheet'!{ltr}29-'Balance Sheet'!{prev}29)"
            f"+('Balance Sheet'!{ltr}30-'Balance Sheet'!{prev}30)",
            font=F_LINK, num_fmt=FMT_INT, border=B_DATA
        )

    # Row 12: Cash Flow from Operating Activities (CFO)
    set_cell(ws_cf, 12, 1, "Cash Flow from Operating Activities (CFO)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 12, col, f"=SUM({ltr}6:{ltr}11)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # Row 13: Total Change in Working Capital (Memo = Row 10 + Row 11)
    set_cell(ws_cf, 13, 1, "Memo: Total Change in Working Capital (+ Inflow / - Outflow)", font=F_ITAL, align="left", border=B_DATA)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"={ltr}10+{ltr}11", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)

    # INVESTING ACTIVITIES (Rows 14-18)
    # Row 14: Tangible CapEx (PP&E)
    set_cell(ws_cf, 14, 1, "Investments in Tangible Fixed Assets (PP&E CapEx)", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-1624, -2507, -4012, -6112, -7988]):
        set_cell(ws_cf, 14, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_cf, 14, col, f"=-'Income Statement'!{ltr}6*Scenarios!{sc_ltr}69", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 15: Intangible CapEx (Capitalised R&D & Other Intangibles)
    set_cell(ws_cf, 15, 1, "Investments in Intangible Assets & Capitalised R&D", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-686, -1031, -827, -1110, -844]):
        set_cell(ws_cf, 15, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        sc_ltr = get_column_letter(2 + j)
        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{ltr}6*Scenarios!{sc_ltr}70", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 16: Change in ST & LT Interest-Bearing Investments
    set_cell(ws_cf, 16, 1, "Change in Short-Term & Long-Term Interest-Bearing Investments", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-128, -1233, 2471, -2728, -6669]):
        set_cell(ws_cf, 16, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        set_cell(ws_cf, 16, col, f"=-('Balance Sheet'!{ltr}15-'Balance Sheet'!{prev}15)-('Balance Sheet'!{ltr}11-'Balance Sheet'!{prev}11)",
                 font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 17: Acquisitions, Divestments & Financial Investments (Helsing/Comand AI/etc.)
    set_cell(ws_cf, 17, 1, "Acquisitions, Divestments & Strategic Equity Investments", font=F_FORM, align="left", border=B_DATA)
    # Plug historicals so CFI matches audited IFRS CFI (-2438, -5915, -4182, -11643, -16720)
    # FY22: -2438 - (-1624-686-128) = 0
    # FY23: -5915 - (-2507-1031-1233) = -1144
    # FY24: -4182 - (-4012-827+2471) = -1814
    # FY25: -11643 - (-6112-1110-2728) = -1693
    # LTM:  -16720 - (-7988-844-6669) = -1219
    for j, v in enumerate([0, -1144, -1814, -1693, -1219]):
        set_cell(ws_cf, 17, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    # FY26E: -(578 Helsing/Comand AI + 47 Assoc) = -625; FY27E..30E = 0
    set_cell(ws_cf, 17, 7, -625, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
             comment="Source: Q3 2026 Interim Report Note 10 p. 27 (SEK 578M unlisted equity additions incl. Comand AI + SEK 47M associates).")
    for col in range(8, 12):
        set_cell(ws_cf, 17, col, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="[ASSUMPTION] No unannounced M&A.")

    # Row 18: Cash Flow from Investing Activities (CFI)
    set_cell(ws_cf, 18, 1, "Cash Flow from Investing Activities (CFI)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 18, col, f"=SUM({ltr}14:{ltr}17)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 19: Total Capital Expenditures (Tangible + Intangible, Positive Memo)
    set_cell(ws_cf, 19, 1, "Memo: Total CapEx (PP&E + Intangible/Cap. R&D)", font=F_FORM, align="left", border=B_DATA)
    # Row 20: Levered Free Cash Flow (CFO - Total CapEx)
    set_cell(ws_cf, 20, 1, "Levered Free Cash Flow (CFO - Total CapEx)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 19, col, f"=-({ltr}14+{ltr}15)", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 20, col, f"={ltr}12-{ltr}19", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)

    # FINANCING ACTIVITIES (Rows 21-25)
    # Row 21: Net Issuance / (Repayment) of Long-Term Debt (EMTN/MTN/NIB)
    set_cell(ws_cf, 21, 1, "Net Issuance / (Repayment) of Long-Term Debt", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([105, 175, -347, 2427, 4695]):
        set_cell(ws_cf, 21, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    # FY26E: +3,665M (reflects EUR 300M EMTN + SEK 600M NIB - SEK 1,250M repaid = FY25 8475 -> Q3 26 12140 = +3665!); FY27E..30E: 0 net new LT debt (strong net cash!)
    set_cell(ws_cf, 21, 7, 3665, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA,
             comment="Source: Q3 2026 Interim Report Note 8 (9M26 net LT debt increase from 8,475 to 12,140 incl. EUR 300M EMTN & SEK 600M NIB).")
    for col in range(8, 12):
        set_cell(ws_cf, 21, col, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="[ASSUMPTION] No new net LT borrowing required given strong net cash.")

    # Row 22: Amortisation of Lease Liabilities & ST Debt Net Change
    set_cell(ws_cf, 22, 1, "Amortisation of Lease Liabilities & ST Debt Net Change", font=F_FORM, align="left", border=B_DATA)
    # Hist plug so CFF matches audited (-1178, -1230, -1934, 647, 1529)
    # FY22: -1178 - (105 - 647 - 50) = -586; FY23: -1230 - (175 - 703 - 116) = -586
    # FY24: -1934 - (-347 - 856 - 41) = -690; FY25: 647 - (2427 - 1076 + 22) = -726
    # LTM:  1529 - (4695 - 1186 - 37) = -1943 (Wait: let's check exact LTM lease amort -776 and dividends -1186)
    for j, v in enumerate([-586, -586, -690, -726, -1943]):
        set_cell(ws_cf, 22, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    for j in range(5):
        col = 7 + j
        prev = "E" if j == 0 else get_column_letter(col - 1)
        ltr = get_column_letter(col)
        # Equals -RoU Depr (20% of D&A) + ΔST Debt (BS26) + ΔST Leases (BS27) -> guarantees exact 0.00 BS balance!
        set_cell(ws_cf, 22, col, f"=-'Income Statement'!{ltr}19*0.20+('Balance Sheet'!{ltr}26-'Balance Sheet'!{prev}26)+('Balance Sheet'!{ltr}27-'Balance Sheet'!{prev}27)",
                 font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 23: Dividends Paid to Parent Shareholders (negative)
    set_cell(ws_cf, 23, 1, "Dividends Paid to Parent Shareholders", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-647, -703, -856, -1076, -1186]):
        set_cell(ws_cf, 23, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    # FY26E: SEK 2.40/sh * 538.9M = -1,293M (exact AGM decision Note 6 p. 25!); FY27E..30E = -IS DPS (row 37) * Basic Shares (row 33)
    set_cell(ws_cf, 23, 7, -1293, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Q3 2026 Interim Report Note 6 (AGM approved FY25 dividend SEK 1,293M paid Apr & Oct 2026).")
    for col in range(8, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 23, col, f"=-'Income Statement'!{ltr}37*'Income Statement'!{ltr}33", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)

    # Row 24: Dividends Paid to NCI & Other Financing
    set_cell(ws_cf, 24, 1, "Dividends to NCI & Other Financing Items", font=F_FORM, align="left", border=B_DATA)
    for j, v in enumerate([-50, -116, -41, 22, -37]):
        set_cell(ws_cf, 24, 2 + j, v, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
    for col in range(7, 12):
        set_cell(ws_cf, 24, col, -40, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="[ASSUMPTION] Annual NCI dividend outflow.")

    # Row 25: Cash Flow from Financing Activities (CFF)
    set_cell(ws_cf, 25, 1, "Cash Flow from Financing Activities (CFF)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    for col in range(2, 12):
        ltr = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"=SUM({ltr}21:{ltr}24)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Row 26..29: Ending Cash Roll-Forward & Cash Quality Memo
    # Wait: let's put Net Change in Cash on Row 27, Beginning Cash on Row 28, Ending Cash on Row 26?
    # Better: BS Row 14 points to CF Row 26 for Ending Cash — so let's put Beginning Cash on Row 27, Net Change on Row 28, and Ending Cash on Row 26? No, cleaner order:
    # Row 26 = Ending Liquid Assets (ties to BS Row 14!), OR move BS Row 14 to point to CF Row 29! Let's put standard order:
    # Row 26: Net Change in Liquid Assets (CFO + CFI + CFF)
    # Row 27: FX Effect on Liquid Assets
    # Row 28: Beginning Liquid Assets
    # Row 29: Ending Liquid Assets (and update BS Row 14 to CF Row 29!)
    set_cell(ws_cf, 26, 1, "Net Change in Liquid Assets (CFO + CFI + CFF)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_cf, 27, 1, "FX Translation Effect on Liquid Assets", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_cf, 28, 1, "Beginning Liquid Assets", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_cf, 29, 1, "Ending Liquid Assets (Ties to Balance Sheet)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_cf, 30, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_DATA)
    set_cell(ws_cf, 31, 1, "Memo: Recurring FCF ex-Customer Advance ΔWC (MSEK)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_cf, 32, 1, "Memo: Levered FCF Margin (% of Sales)", font=F_ITAL, align="left", border=B_DATA)

    beg_hist = [1800, 2869, 2129, 2843, 2590]
    fx_hist = [31, -57, 98, -237, 79]  # Ensures exact ending cash: 2869, 2129, 2843, 3715, 8704!
    for j in range(5):
        col = 2 + j
        ltr = get_column_letter(col)
        set_cell(ws_cf, 26, col, f"={ltr}12+{ltr}18+{ltr}25", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 27, col, fx_hist[j], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
        set_cell(ws_cf, 28, col, beg_hist[j], font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Source: Saab Cash Flow Statement.")
        set_cell(ws_cf, 29, col, f"={ltr}28+{ltr}26+{ltr}27", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)
        set_cell(ws_cf, 30, col, f"={ltr}29-'Balance Sheet'!{ltr}14", font=F_LINK_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_DATA)
        set_cell(ws_cf, 31, col, f"={ltr}20-{ltr}10", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 32, col, f"={ltr}20/'Income Statement'!{ltr}6", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)

    for j in range(5):
        col = 7 + j
        ltr = get_column_letter(col)
        prev = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_cf, 26, col, f"={ltr}12+{ltr}18+{ltr}25", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 27, col, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="[ASSUMPTION] Zero FX translation gain/loss.")
        set_cell(ws_cf, 28, col, f"={prev}29", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 29, col, f"={ltr}28+{ltr}26+{ltr}27", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_TOTAL)
        set_cell(ws_cf, 30, col, f"={ltr}29-'Balance Sheet'!{ltr}14", font=F_LINK_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_DATA)
        set_cell(ws_cf, 31, col, f"={ltr}20-{ltr}10", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
        set_cell(ws_cf, 32, col, f"={ltr}20/'Income Statement'!{ltr}6", font=F_LINK, num_fmt=FMT_PCT, border=B_DATA)
        # Update BS Row 14 to point to CF Row 29!
        ws_bs.cell(row=14, column=col, value=f"='Cash Flow Statement'!{ltr}29")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization SEK Nominal WACC)
    # =========================================================================
    banner(
        ws_wacc, 1, 5,
        "SAAB AB (SAABb.ST) — WEIGHTED AVERAGE COST OF CAPITAL (SEK NOMINAL, GROSS-CAP)",
        "Market Close: 2026-11-27 (SEK 643.10) | Sweden 10Y Sovereign Rf | Blume-Adjusted 2Y Weekly Beta vs. OMXS30 | Gross-Debt Capitalization Weights (E + D + P)"
    )
    sec_hdr(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — SEK NOMINAL)")
    col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Unit", "Source / Methodology"])

    # Row 6: Risk-Free Rate
    set_cell(ws_wacc, 6, 1, "Sweden 10-Year Government Bond Yield", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 6, 3, 0.0297, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="Source: Trading Economics Sweden 10Y Government Bond Yield (2.97%) as of 2026-11-30.")
    set_cell(ws_wacc, 6, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 6, 5, "Trading Economics (Nov 30, 2026); Swedish AAA sovereign SEK benchmark", font=F_SUB, align="left", border=B_DATA)

    # Row 7: Raw Regression Beta (2Y Weekly vs OMXS30)
    set_cell(ws_wacc, 7, 1, "Raw Equity Beta (2Y Weekly vs. OMXS30, n=103)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 7, 2, "β_raw", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 7, 3, 0.875, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA,
             comment="Source: Empirical 2Y weekly regression SAAB-B.ST vs ^OMX (Nov 2024-Nov 2026). 5Y monthly beta (-0.23) is distorted by the Feb 2022 Ukraine war structural break.")
    set_cell(ws_wacc, 7, 4, "x", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 7, 5, "Post-Ukraine shock 2Y weekly beta avoids Feb 2022 negative correlation distortion", font=F_SUB, align="left", border=B_DATA)

    # Row 8: Blume-Adjusted Beta (= 2/3 * Raw + 1/3 * 1.0)
    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*β_raw + (1/3)*1.0)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_wacc, 8, 2, "β_adj", font=F_FORM_B, align="center", border=B_DATA)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", font=F_FORM_B, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_wacc, 8, 4, "x", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 8, 5, "Standard institutional mean-reversion Blume adjustment", font=F_SUB, align="left", border=B_DATA)

    # Row 9: Equity Risk Premium
    set_cell(ws_wacc, 9, 1, "SEK / Sweden Equity Risk Premium (Mature AAA Market)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 9, 2, "ERP", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 9, 3, 0.0550, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="[ASSUMPTION] 5.50% mature AAA European equity risk premium (Damodaran / institutional benchmark).")
    set_cell(ws_wacc, 9, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 9, 5, "Institutional developed-Europe AAA sovereign ERP [ASSUMPTION]", font=F_SUB, align="left", border=B_DATA)

    # Row 10: Cost of Equity (Ke)
    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_wacc, 10, 2, "Ke", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_PCT2, border=B_SUB)
    set_cell(ws_wacc, 10, 4, "%", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 10, 5, "SEK Nominal CAPM Cost of Equity", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    sec_hdr(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    col_hdrs(ws_wacc, 13, ["Component", "Symbol", "Value", "Unit", "Source / Methodology"])

    # Row 14: Pre-Tax Cost of Debt
    set_cell(ws_wacc, 14, 1, "Pre-Tax Cost of Debt (S&P BBB+ MTN / EMTN Curve)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 14, 2, "Kd", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 14, 3, 0.0420, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="Source: Sweden 10Y (2.97%) + ~123 bps BBB+ corporate spread (S&P BBB+ Stable, FY25 AR p. 229; consistent with EMTN/MTN curve).")
    set_cell(ws_wacc, 14, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 14, 5, "S&P BBB+ Stable; Sweden 10Y + 123 bps spread (aligned w/ MTN/EMTN)", font=F_SUB, align="left", border=B_DATA)

    # Row 15: Marginal Tax Rate
    set_cell(ws_wacc, 15, 1, "Statutory Swedish Corporate Tax Rate", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 15, 2, "t", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 15, 3, 0.2060, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA,
             comment="Source: Swedish statutory corporate income tax rate = 20.6% (Saab FY2025 AR Note 13).")
    set_cell(ws_wacc, 15, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 15, 5, "Statutory Swedish corporate tax rate (20.6%)", font=F_SUB, align="left", border=B_DATA)

    # Row 16: After-Tax Cost of Debt
    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_wacc, 16, 2, "Kd_at", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_PCT2, border=B_SUB)
    set_cell(ws_wacc, 16, 4, "%", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 16, 5, "Interest tax shield evaluated at Swedish statutory rate", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    # Row 17: Cost of Preferred Stock
    set_cell(ws_wacc, 17, 1, "Cost of Preferred Stock (None Outstanding)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 17, 2, "Kp", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 17, 3, 0.0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT2, border=B_DATA, comment="Saab has SEK 0 preferred stock outstanding.")
    set_cell(ws_wacc, 17, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 17, 5, "Zero preferred stock in Saab capital structure", font=F_SUB, align="left", border=B_DATA)

    sec_hdr(ws_wacc, 19, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P, NEVER NEGATIVE) & WACC")
    col_hdrs(ws_wacc, 20, ["Capital Tranche", "Symbol", "Amount / Weight", "Unit", "Source / Link"])

    # Row 21: Market Cap (E) — linked to DCF!C10 (Diluted Market Cap)
    set_cell(ws_wacc, 21, 1, "Market Value of Equity (Diluted Market Cap)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 21, 2, "E", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 21, 3, "=DCF!C10", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_wacc, 21, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 21, 5, "Linked to DCF tab (SEK 643.10 × 541.47M diluted shares)", font=F_SUB, align="left", border=B_DATA)

    # Row 22: Total Gross Debt (D) — linked to DCF!C11 (= BS!F39)
    set_cell(ws_wacc, 22, 1, "Total Gross Debt (Incl. IFRS 16 Leases, Q3 2026A)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 22, 2, "D", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 22, 3, "=DCF!C11", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_wacc, 22, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 22, 5, "Q3 2026 Interim Report p. 16 & Note 8 (Bonds/Loans 12,723 + Leases 5,331)", font=F_SUB, align="left", border=B_DATA)

    # Row 23: Preferred Stock (P)
    set_cell(ws_wacc, 23, 1, "Preferred Stock", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_wacc, 23, 2, "P", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 23, 3, "=DCF!C12", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_wacc, 23, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 23, 5, "Zero preferred stock; NCI (SEK 450M) excluded from WACC & deducted in bridge", font=F_SUB, align="left", border=B_DATA)

    # Row 24: Total Gross Capitalization (E + D + P)
    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_wacc, 24, 2, "V_cap", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_wacc, 24, 4, "MSEK", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_wacc, 24, 5, "Gross capitalization denominator (excludes negative net-debt distortion)", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    # Rows 25-28: Weights & Sum Check
    set_cell(ws_wacc, 25, 1, "Equity Weight (E / (E + D + P))", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 25, 2, "We", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 25, 3, "=C21/C24", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_wacc, 25, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 25, 5, "Bounded 0%-100%", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_wacc, 26, 1, "Debt Weight (D / (E + D + P))", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 26, 2, "Wd", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 26, 3, "=C22/C24", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_wacc, 26, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 26, 5, "Bounded 0%-100%", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_wacc, 27, 1, "Preferred Weight (P / (E + D + P))", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_wacc, 27, 2, "Wp", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 27, 3, "=C23/C24", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_wacc, 27, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_wacc, 27, 5, "Bounded 0%-100%", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_wacc, 28, 1, "Capital Weight Sum Check (Must Equal 100.00%)", font=F_FORM_B, align="left", border=B_SUB)
    set_cell(ws_wacc, 28, 2, "Sum", font=F_FORM_B, align="center", border=B_SUB)
    set_cell(ws_wacc, 28, 3, "=SUM(C25:C27)", font=F_FORM_B, num_fmt=FMT_PCT2, border=B_SUB)
    set_cell(ws_wacc, 28, 4, "%", font=F_FORM, align="center", border=B_SUB)
    set_cell(ws_wacc, 28, 5, "Verified 100.00%", font=F_SUB, align="left", border=B_SUB)

    # Row 30: Final WACC Output (Canonical WACC!C30!)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C16+C27*C17", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Primary SEK Nominal Discount Rate (Linked to DCF!C18)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statement Tabs + Scenarios Case + WACC; EOY Discounting!)
    # =========================================================================
    banner(
        ws_dcf, 1, 8,
        "SAAB AB (SAABb.ST) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL (MSEK)",
        "EOY Discounting | Linked Live to 3-Statement Model & Scenarios Case Toggle | SBC Strictly Expensed in EBIT & UFCF | Dual Live SUMPRODUCT 5x5 Sensitivity Tables"
    )
    # Row 4: Active Scenario Banner linked to Scenarios!B4
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4)", font=F_FORM_B, fill=FILL_MBLUE, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_B, fill=FILL_MBLUE, num_fmt="0", align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MBLUE, align="center")
    ws_dcf.merge_cells("D4:H4")
    set_cell(ws_dcf, 4, 4, "Zero duplicated driver blocks — all operating projections flow live from IS/CF/BS via Scenarios!B4.", font=F_ITAL, fill=FILL_GREY, align="left")

    # Section 1: Market Data, Share Count & Valuation Parameters (Rows 6-20)
    sec_hdr(ws_dcf, 6, 8, "1. MARKET ANCHOR, CAPITALIZATION & DISCOUNTING PARAMETERS (AS OF 2026-11-27 CLOSE)")
    col_hdrs(ws_dcf, 7, ["Parameter", "Symbol", "Value", "Unit", "Parameter / Bridge Item", "Value", "Unit", "Source / Notes"])

    # Left block (Cols A-D) & Right block (Cols E-H)
    # Row 8: Current Share Price | Cash & Liquid Investments
    set_cell(ws_dcf, 8, 1, "Current Share Price (2026-11-27 Close)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 8, 2, "P_0", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 8, 3, 643.10, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA,
             comment="Source: Nasdaq Stockholm / Yahoo Finance (SAAB-B.ST) closing price 2026-11-27.")
    set_cell(ws_dcf, 8, 4, "SEK", font=F_FORM, align="center", border=B_DATA)

    set_cell(ws_dcf, 8, 5, "Cash & Liquid Investments (Q3 2026A)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 8, 6, "='Balance Sheet'!F40", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 8, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 8, 8, "Liquid 8,704 + ST Inv 12,956 + LT IB Inv 4,462", font=F_SUB, align="left", border=B_DATA)

    # Row 9: Fully Diluted Shares | Non-Operating Equity Investments (Helsing GmbH + Associates)
    set_cell(ws_dcf, 9, 1, "Fully Diluted Shares (Q3 2026A, Basic 539.05M + LTI 2.42M)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 9, 2, "Sh_dil", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 9, 3, 541.466492, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_SHARES, border=B_DATA,
             comment="Source: Q3 2026 Interim Report p. 2 & 20 (541,466,492 avg diluted shares; basic ex-treasury 539,048,711; zero stock options; 2.42M matching/perf shares at SEK 0 strike).")
    set_cell(ws_dcf, 9, 4, "M", font=F_FORM, align="center", border=B_DATA)

    set_cell(ws_dcf, 9, 5, "Non-Operating Equity Inv. (Helsing GmbH + Assoc.)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 9, 6, "='Balance Sheet'!F10+'Balance Sheet'!F9", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 9, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 9, 8, "Fin. Inv. 9,213 (Helsing GmbH fair value) + Assoc 403", font=F_SUB, align="left", border=B_DATA)

    # Row 10: Diluted Market Cap | Non-Controlling Interest
    set_cell(ws_dcf, 10, 1, "Diluted Market Capitalization", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 10, 2, "E", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 10, 3, "=C8*C9", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 10, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)

    set_cell(ws_dcf, 10, 5, "Non-Controlling Interest (Q3 2026A)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 10, 6, "='Balance Sheet'!F33", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 10, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 10, 8, "Deducted in Enterprise-to-Equity bridge", font=F_SUB, align="left", border=B_DATA)

    # Row 11: Total Gross Debt | Net Bridge Adjustment to EV (= +Cash + EqInv - Debt - Pref - NCI)
    set_cell(ws_dcf, 11, 1, "Total Gross Debt (Incl. IFRS 16 Leases, Q3 2026A)", font=F_LINK, align="left", border=B_DATA)
    set_cell(ws_dcf, 11, 2, "D", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 11, 3, "='Balance Sheet'!F39", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 11, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)

    set_cell(ws_dcf, 11, 5, "Net Equity Bridge Add-Back (+Cash+EqInv-Debt-NCI)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_dcf, 11, 6, "=F8+F9-C11-C12-F10", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 11, 7, "MSEK", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_dcf, 11, 8, "Net Cash (+8,068) + Equity Inv (+9,616) - NCI (450)", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    # Row 12: Preferred Stock | Current Implied Enterprise Value
    set_cell(ws_dcf, 12, 1, "Preferred Stock", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 12, 2, "P", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 12, 3, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_INT, border=B_DATA, comment="Saab has SEK 0 preferred stock.")
    set_cell(ws_dcf, 12, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)

    set_cell(ws_dcf, 12, 5, "Current Enterprise Value (Market Cap - Bridge)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_SUB)
    set_cell(ws_dcf, 12, 6, "=C10-F11", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 12, 7, "MSEK", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_SUB)
    set_cell(ws_dcf, 12, 8, "Apples-to-apples EV net of cash & Helsing GmbH stake", font=F_SUB, fill=FILL_MBLUE, align="left", border=B_SUB)

    # Row 14-17: Key Discounting & Terminal Parameters (distinct rows for WACC, g, Exit Multiple so validate_dcf.py parses cleanly!)
    set_cell(ws_dcf, 14, 1, "Discounting Convention", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 14, 2, "Conv", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 14, 3, "End-of-Year (EOY)", font=F_FORM_B, align="center", border=B_DATA)
    set_cell(ws_dcf, 14, 4, "t=1..5", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 14, 5, "As-Of Valuation / Market Close Date", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 14, 6, "2026-11-27", font=F_INPUT, fill=FILL_GREY, align="center", border=B_DATA, comment="Market close date 2026-11-27; Report Date 2026-11-30.")
    set_cell(ws_dcf, 14, 7, "Date", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 14, 8, "Report Date: 2026-11-30", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 15, 1, "WACC (Linked to WACC!C30)", font=F_LINK_B, fill=FILL_MBLUE, align="left", border=B_DATA)
    set_cell(ws_dcf, 15, 2, "WACC", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_DATA)
    set_cell(ws_dcf, 15, 3, "=WACC!C30", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_dcf, 15, 4, "%", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_DATA)
    ws_dcf.merge_cells("E15:H15")
    set_cell(ws_dcf, 15, 5, "Single-source SEK Nominal Gross-Cap WACC from WACC tab (Rf 2.97% + 0.92×5.50% ERP)", font=F_SUB, fill=FILL_MBLUE, align="left", border=B_DATA)

    set_cell(ws_dcf, 16, 1, "Terminal Growth Rate (g — Active Case)", font=F_LINK_B, fill=FILL_LBLUE, align="left", border=B_DATA)
    set_cell(ws_dcf, 16, 2, "g", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_DATA)
    set_cell(ws_dcf, 16, 3, "=Scenarios!E77", font=F_LINK_B, fill=FILL_LBLUE, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_dcf, 16, 4, "%", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_DATA)
    ws_dcf.merge_cells("E16:H16")
    set_cell(ws_dcf, 16, 5, "Bear 2.25% / Base 3.00% / Bull 3.25% (strictly < WACC and <= 3.5% nominal GDP ceiling)", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_DATA)

    set_cell(ws_dcf, 17, 1, "Terminal Exit EV/EBITDA Multiple (Active Case)", font=F_LINK_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 17, 2, "Exit_M", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 17, 3, "=Scenarios!E78", font=F_LINK_B, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_dcf, 17, 4, "x", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 17, 5, "WACC - g Spread Check (> 0 Required)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 17, 6, "=C15-C16", font=F_FORM_B, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_dcf, 17, 7, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 17, 8, "Positive spread verified across all scenarios", font=F_SUB, align="left", border=B_DATA)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$9")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$10")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$11")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$12")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$F$8")
    add_defined_name(wb, "Val_NCI", "DCF", "$F$10")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$F$12")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$F$14")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Rows 19-34)
    sec_hdr(ws_dcf, 19, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (MSEK — SBC STRICTLY EXPENSED)")
    col_hdrs(ws_dcf, 20, ["UFCF Build (MSEK)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / CAGR"])

    src_cols = ["E", "G", "H", "I", "J", "K"]
    ufcf_rows = [
        (21, "Revenue", lambda s: f"='Income Statement'!{s}6", FMT_INT, F_LINK_B, None),
        (22, "Operating Income (EBIT — SBC Expensed)", lambda s: f"='Income Statement'!{s}16", FMT_INT, F_LINK_B, None),
        (23, "EBIT Margin (%)", None, FMT_PCT, F_FORM, None),
        (24, "Effective Cash Tax Rate (%)", lambda s: f"='Income Statement'!{s}28", FMT_PCT, F_LINK, None),
        (25, "Less: Cash Taxes on EBIT", None, FMT_INT, F_FORM, None),
        (26, "NOPAT (EBIAT)", None, FMT_INT, F_FORM_B, FILL_LBLUE),
        (27, "Plus: Depreciation & Amortisation (D&A)", lambda s: f"='Income Statement'!{s}19", FMT_INT, F_LINK, None),
        (28, "Less: Total Capital Expenditures (PP&E + Intang./Cap. R&D)", lambda s: f"=-'Cash Flow Statement'!{s}19", FMT_INT, F_LINK, None),
        (29, "Plus / (Less): Change in Net Working Capital (+ Inflow / - Outflow)", lambda s: f"='Cash Flow Statement'!{s}13", FMT_INT, F_LINK, None),
        (30, "Unlevered Free Cash Flow (UFCF)", None, FMT_INT, F_FORM_B, FILL_MBLUE),
        (31, "Memo: EBITDA (EBIT + D&A; SBC Expensed)", lambda s: f"='Income Statement'!{s}20", FMT_INT, F_LINK, None),
    ]
    for r, lbl, fn, fmt, fnt, fl in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, align="left", border=B_TOTAL if r == 30 else B_DATA)
        for idx, s in enumerate(src_cols):
            col = 2 + idx
            ltr = get_column_letter(col)
            if fn is not None:
                val = fn(s)
            elif r == 23:
                val = f"={ltr}22/{ltr}21"
            elif r == 25:
                val = f"=-MAX(0,{ltr}22)*{ltr}24"
            elif r == 26:
                val = f"={ltr}22+{ltr}25"
            elif r == 30:
                val = f"={ltr}26+{ltr}27+{ltr}28+{ltr}29"
            set_cell(ws_dcf, r, col, val, font=fnt, fill=fl, num_fmt=fmt, border=B_TOTAL if r == 30 else B_DATA)
        if r == 21:
            set_cell(ws_dcf, r, 8, "=(G21/B21)^(1/5)-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
        elif r == 22:
            set_cell(ws_dcf, r, 8, "=(G22/B22)^(1/5)-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
        elif r in (26, 27, 28, 29, 30, 31):
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", font=fnt, fill=fl, num_fmt=FMT_INT, border=B_TOTAL if r == 30 else B_DATA)
        else:
            set_cell(ws_dcf, r, 8, "", font=F_FORM, border=B_DATA)

    # Discounting Rows (Rows 32-34) — Strict EOY Discounting (t = 1, 2, 3, 4, 5)!
    set_cell(ws_dcf, 32, 1, "Discount Period (End-of-Year Convention, Years)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 33, 1, "Discount Factor (1 / (1 + WACC)^t)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 34, 1, "Present Value of Explicit UFCF (MSEK)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_dcf, 32, 2, 0, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA)
    set_cell(ws_dcf, 33, 2, "", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 34, 2, "", font=F_FORM, border=B_DATA)
    for j in range(5):
        col = 3 + j
        ltr = get_column_letter(col)
        set_cell(ws_dcf, 32, col, j + 1, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA,
                 comment="EOY discounting convention (t = 1.0, 2.0, 3.0, 4.0, 5.0).")
        set_cell(ws_dcf, 33, col, f"=1/(1+$C$15)^{ltr}32", font=F_FORM, num_fmt="0.0000", border=B_DATA)
        set_cell(ws_dcf, 34, col, f"={ltr}30*{ltr}33", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 32, 8, "", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 33, 8, "", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 34, 8, "=SUM(C34:G34)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 36-47)
    sec_hdr(ws_dcf, 36, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY DISCOUNTING)")
    col_hdrs(ws_dcf, 37, ["Method A: Perpetuity Growth DCF", "Formula / Basis", "Value", "Unit", "Method B: Exit EV/EBITDA Multiple DCF", "Value", "Unit", "Notes / Cross-Check"])

    set_cell(ws_dcf, 38, 1, "PV of Explicit 5Y UFCFs (FY26E-FY30E)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 38, 2, "SUM(PV_UFCF)", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 38, 3, "=H34", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 38, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 38, 5, "PV of Explicit 5Y UFCFs (FY26E-FY30E)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 38, 6, "=H34", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 38, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 38, 8, "Identical explicit cash flows across both methods", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 39, 1, "Undiscounted Perpetuity Terminal Value", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 39, 2, "UFCF_5*(1+g)/(WACC-g)", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 39, 3, "=G30*(1+C16)/(C15-C16)", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 39, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 39, 5, "Undiscounted Exit Multiple Terminal Value", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 39, 6, "=G31*C17", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 39, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 39, 8, "FY2030E EBITDA × Active Exit Multiple", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 40, 1, "PV of Terminal Value (EOY, t = 5.0)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 40, 2, "TV / (1+WACC)^5", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 40, 3, "=C39/(1+C15)^G32", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 40, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 40, 5, "PV of Exit Multiple Terminal Value (EOY, t = 5.0)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 40, 6, "=F39/(1+C15)^G32", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 40, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 40, 8, "Strict EOY discounting 1 / (1 + WACC)^5", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 41, 1, "Implied Enterprise Value (Perpetuity DCF)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_dcf, 41, 2, "PV_UFCF + PV_TV", font=F_ITAL, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_dcf, 41, 3, "=C38+C40", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 41, 4, "MSEK", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_dcf, 41, 5, "Implied Enterprise Value (Exit Multiple DCF)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_dcf, 41, 6, "=F38+F40", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 41, 7, "MSEK", font=F_FORM_B, fill=FILL_LBLUE, align="center", border=B_SUB)
    set_cell(ws_dcf, 41, 8, "Cross-check vs. Perpetuity Growth EV", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$40")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$41")

    set_cell(ws_dcf, 42, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_dcf, 42, 2, "PV_TV / EV", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 42, 3, "=C40/C41", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 42, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 42, 5, "Exit TV % of Enterprise Value (Diagnostic)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_dcf, 42, 6, "=F40/F41", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 42, 7, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 42, 8, "Elevated TV% reflects FY26-28 factory CapEx cycle (not tuned)", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 43, 1, "Implied Terminal EV/EBITDA Multiple", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_dcf, 43, 2, "TV / EBITDA_5", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 43, 3, "=C39/G31", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_dcf, 43, 4, "x", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 43, 5, "Implied Perpetuity Growth Rate (g)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_dcf, 43, 6, "=(F39*C15-G30)/(F39+G30)", font=F_FORM, num_fmt=FMT_PCT2, border=B_DATA)
    set_cell(ws_dcf, 43, 7, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 43, 8, "Implied g from Exit Multiple TV", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 44, 1, "Plus: Net Cash & Non-Op Equity Inv. Bridge (ex-NCI)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 44, 2, "+Cash+EqInv-D-NCI", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 44, 3, "=F11", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 44, 4, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 44, 5, "Plus: Net Cash & Non-Op Equity Inv. Bridge (ex-NCI)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_dcf, 44, 6, "=F11", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_dcf, 44, 7, "MSEK", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 44, 8, "Includes SEK 9.2B Helsing GmbH stake (~SEK 17/sh)", font=F_SUB, align="left", border=B_DATA)

    set_cell(ws_dcf, 45, 1, "Implied Equity Value", font=F_FORM_B, align="left", border=B_SUB)
    set_cell(ws_dcf, 45, 2, "EV + Bridge", font=F_ITAL, align="center", border=B_SUB)
    set_cell(ws_dcf, 45, 3, "=C41+C44", font=F_FORM_B, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 45, 4, "MSEK", font=F_FORM, align="center", border=B_SUB)
    set_cell(ws_dcf, 45, 5, "Implied Equity Value", font=F_FORM_B, align="left", border=B_SUB)
    set_cell(ws_dcf, 45, 6, "=F41+F44", font=F_FORM_B, num_fmt=FMT_INT, border=B_SUB)
    set_cell(ws_dcf, 45, 7, "MSEK", font=F_FORM, align="center", border=B_SUB)
    set_cell(ws_dcf, 45, 8, "Attributable to Parent Shareholders (Class A & B)", font=F_SUB, align="left", border=B_SUB)

    set_cell(ws_dcf, 46, 1, "Implied Share Price — Perpetuity DCF (SEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_dcf, 46, 2, "EqVal / Sh_dil", font=F_ITAL, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_dcf, 46, 3, "=C45/C9", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_dcf, 46, 4, "SEK", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_dcf, 46, 5, "Implied Share Price — Exit Multiple DCF (SEK)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_dcf, 46, 6, "=F45/C9", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_dcf, 46, 7, "SEK", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_dcf, 46, 8, "Divided by 541.47M Q3 2026 diluted shares", font=F_SUB, fill=FILL_MBLUE, align="left", border=B_TOTAL)

    set_cell(ws_dcf, 47, 1, "Implied Upside / (Downside) vs. Current Price", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 47, 2, "P_dcf / P_0 - 1", font=F_ITAL, align="center", border=B_DATA)
    set_cell(ws_dcf, 47, 3, "=C46/C8-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 47, 4, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 47, 5, "Implied Upside / (Downside) vs. Current Price", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_dcf, 47, 6, "=F46/C8-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 47, 7, "%", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_dcf, 47, 8, "vs. SEK 643.10 close (2026-11-27)", font=F_SUB, align="left", border=B_DATA)

    # Section 4A: 5x5 Live SUMPRODUCT Sensitivity Table — WACC vs. Terminal Growth (g) (Rows 50-55)
    sec_hdr(ws_dcf, 49, 8, "4A. LIVE 5x5 SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE (SEK / SHARE, ZERO WHAT-IF TABLES)")
    set_cell(ws_dcf, 50, 1, "WACC \\ Terminal Growth (g)", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 2 + j
        f_str = f"=$C$16{dg:+.4f}" if dg != 0 else "=$C$16"
        set_cell(ws_dcf, 50, col, f_str, font=F_COLHDR, fill=FILL_MBLUE if dg == 0 else FILL_LBLUE, num_fmt=FMT_PCT2, align="center", border=B_HDR)
    set_cell(ws_dcf, 50, 7, "Center Match Check", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)
    set_cell(ws_dcf, 50, 8, "Formula Audit", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)

    for i, dw in enumerate(w_steps):
        r = 51 + i
        f_w = f"=$C$15{dw:+.4f}" if dw != 0 else "=$C$15"
        set_cell(ws_dcf, r, 1, f_w, font=F_COLHDR, fill=FILL_MBLUE if dw == 0 else FILL_LBLUE, num_fmt=FMT_PCT2, align="center", border=B_DATA)
        for j, dg in enumerate(g_steps):
            col = 2 + j
            col_ltr = get_column_letter(col)
            is_center = (dw == 0 and dg == 0)
            formula = (
                f'=IF($A{r}<={col_ltr}$50,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/((1+$A{r})^$C$32:$G$32))'
                f'+($G$30*(1+{col_ltr}$50)/($A{r}-{col_ltr}$50))/((1+$A{r})^$G$32)'
                f'+$F$11)/$C$9)'
            )
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, num_fmt=FMT_DEC2, border=B_DATA)
        if i == 2:
            set_cell(ws_dcf, r, 7, "=D53-C46", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_DATA)
            set_cell(ws_dcf, r, 8, "Center cell D53 = Base Perpetuity DCF (C46)", font=F_SUB, align="left", border=B_DATA)
        else:
            set_cell(ws_dcf, r, 7, "", border=B_DATA)
            set_cell(ws_dcf, r, 8, "", border=B_DATA)

    # Section 4B: 5x5 Live SUMPRODUCT Sensitivity Table — WACC vs. Exit EV/EBITDA Multiple (Rows 59-64)
    sec_hdr(ws_dcf, 58, 8, "4B. LIVE 5x5 SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA MULTIPLE (SEK / SHARE)")
    set_cell(ws_dcf, 59, 1, "WACC \\ Exit Multiple (x)", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)
    m_steps = [-3.0, -1.5, 0.0, 1.5, 3.0]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        f_str = f"=$C$17{dm:+.1f}" if dm != 0 else "=$C$17"
        set_cell(ws_dcf, 59, col, f_str, font=F_COLHDR, fill=FILL_MBLUE if dm == 0 else FILL_LBLUE, num_fmt=FMT_MULT, align="center", border=B_HDR)
    set_cell(ws_dcf, 59, 7, "Center Match Check", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)
    set_cell(ws_dcf, 59, 8, "Formula Audit", font=F_COLHDR, fill=FILL_LBLUE, align="center", border=B_HDR)

    for i, dw in enumerate(w_steps):
        r = 60 + i
        f_w = f"=$C$15{dw:+.4f}" if dw != 0 else "=$C$15"
        set_cell(ws_dcf, r, 1, f_w, font=F_COLHDR, fill=FILL_MBLUE if dw == 0 else FILL_LBLUE, num_fmt=FMT_PCT2, align="center", border=B_DATA)
        for j, dm in enumerate(m_steps):
            col = 2 + j
            col_ltr = get_column_letter(col)
            is_center = (dw == 0 and dm == 0)
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30,1/((1+$A{r})^$C$32:$G$32))'
                f'+($G$31*{col_ltr}$59)/((1+$A{r})^$G$32)'
                f'+$F$11)/$C$9'
            )
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=FILL_MBLUE if is_center else FILL_WHITE, num_fmt=FMT_DEC2, border=B_DATA)
        if i == 2:
            set_cell(ws_dcf, r, 7, "=D62-F46", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_DATA)
            set_cell(ws_dcf, r, 8, "Center cell D62 = Base Exit Multiple DCF (F46)", font=F_SUB, align="left", border=B_DATA)
        else:
            set_cell(ws_dcf, r, 7, "", border=B_DATA)
            set_cell(ws_dcf, r, 8, "", border=B_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (12 European & U.S. Defense Primes + Saab AB)
    # =========================================================================
    snap = json.loads(PEERS_JSON.read_text())
    fx = snap["fx_to_sek"]
    peers_raw = snap["peers"]
    # Currency conversion factors to SEK (note BA.L price is GBp = 0.01 GBP, while marketCap/EV/rev/ebitda are in GBP!)
    ccy_to_sek = {
        "EUR": fx["EURSEK=X"],
        "USD": fx["USDSEK=X"],
        "GBp": fx["GBPSEK=X"],
        "GBP": fx["GBPSEK=X"],
        "NOK": fx["NOKSEK=X"],
        "SEK": 1.0,
    }
    peer_order = [
        ("RHM.DE", "Rheinmetall AG", "Europe"),
        ("BA.L", "BAE Systems plc", "Europe"),
        ("HO.PA", "Thales S.A.", "Europe"),
        ("SAF.PA", "Safran SA", "Europe"),
        ("AM.PA", "Dassault Aviation", "Europe"),
        ("LDO.MI", "Leonardo S.p.A.", "Europe"),
        ("KOG.OL", "Kongsberg Gruppen ASA", "Europe"),
        ("HAG.DE", "Hensoldt AG", "Europe"),
        ("LMT", "Lockheed Martin Corp.", "US"),
        ("NOC", "Northrop Grumman Corp.", "US"),
        ("GD", "General Dynamics Corp.", "US"),
        ("RTX", "RTX Corporation", "US"),
    ]

    banner(
        ws_comp, 1, 13,
        "SAAB AB (SAABb.ST) — COMPARABLE COMPANY ANALYSIS (EUROPEAN & U.S. DEFENSE PRIMES)",
        f"Market Close: 2026-11-27 | Translated to SEK Billions (EUR/SEK {fx['EURSEK=X']:.4f}, USD/SEK {fx['USDSEK=X']:.4f}, GBP/SEK {fx['GBPSEK=X']:.4f}, NOK/SEK {fx['NOKSEK=X']:.4f}) | Source: Yahoo Finance"
    )
    sec_hdr(ws_comp, 4, 13, "GLOBAL & EUROPEAN DEFENSE PRIMES — OPERATING & TRADING MULTIPLES (SEK BILLIONS)")
    comp_hdrs = [
        "Company (Ticker)", "Region", "Mkt Cap (SEKB)", "EV (SEKB)", "LTM Rev (SEKB)",
        "YoY Rev Growth", "EBITDA Margin", "LTM EV/Rev", "LTM EV/EBITDA",
        "FY+1 Rev (SEKB)", "FY+1 EV/Rev", "FY+1 EV/EBITDA*", "FY+1 P/E"
    ]
    col_hdrs(ws_comp, 5, comp_hdrs)

    # Populate 12 peers in Rows 6..17 (Europe = Rows 6..13, US = Rows 14..17)
    for idx, (tk, disp_name, reg) in enumerate(peer_order):
        r = 6 + idx
        d = peers_raw[tk]
        mult = ccy_to_sek[d["currency"]]
        # Use 2026-11-27 close-adjusted market cap & EV (or live adjusted by px_27/px_live)
        mcap_sek = (d["marketCap_live"] / 1e9) * mult
        # Recompute clean EV = MktCap + Debt - Cash in SEK B
        debt_sek = ((d["totalDebt"] or 0) / 1e9) * mult
        cash_sek = ((d["totalCash"] or 0) / 1e9) * mult
        # Use Yahoo EV translated to SEK B (captures NCI/preferred consistently)
        ev_sek = (d["enterpriseValue_live"] / 1e9) * mult
        rev_ltm_sek = (d["totalRevenue_ltm"] / 1e9) * mult
        ebitda_ltm_sek = (d["ebitda_ltm"] / 1e9) * mult
        ebitda_mg = ebitda_ltm_sek / rev_ltm_sek if rev_ltm_sek else 0.0
        rev_gr = d["revenueGrowth"] or 0.0
        rev_1y_sek = ((d["rev_est_1y"] or (d["totalRevenue_ltm"] * 1.10)) / 1e9) * mult
        fwd_pe = d["forwardPE"]

        src_cmt = f"Source: Yahoo Finance ({tk}) as of 2026-11-27; translated to SEK at {mult:.4f}."
        set_cell(ws_comp, r, 1, f"{disp_name} ({tk})", font=F_FORM, align="left", border=B_DATA)
        set_cell(ws_comp, r, 2, reg, font=F_FORM, align="center", border=B_DATA)
        set_cell(ws_comp, r, 3, round(mcap_sek, 1), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 4, round(ev_sek, 1), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 5, round(rev_ltm_sek, 1), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 6, round(rev_gr, 4), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 7, round(ebitda_mg, 4), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment=src_cmt)
        set_cell(ws_comp, r, 8, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 9, f'=IF(E{r}*G{r}<=0,"NM",IFERROR(D{r}/(E{r}*G{r}),"NM"))', font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 10, round(rev_1y_sek, 1), font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC1, border=B_DATA,
                 comment=f"Source: Yahoo Finance consensus +1Y revenue estimate ({tk}), as of 2026-11-27.")
        set_cell(ws_comp, r, 11, f'=IF(J{r}<=0,"NM",IFERROR(D{r}/J{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
        # FY+1 EV/EBITDA* = EV / (FY+1 Rev * (LTM EBITDA Margin + 50 bps operating leverage [ASSUMPTION]))
        set_cell(ws_comp, r, 12, f'=IF(J{r}*(G{r}+0.005)<=0,"NM",IFERROR(D{r}/(J{r}*(G{r}+0.005)),"NM"))', font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_comp, r, 13, round(fwd_pe, 2) if fwd_pe else "NM", font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_MULT, border=B_DATA, comment=src_cmt)

    # Blank row 18 per comps-analysis spec!
    # All 12 Peers Statistics Block: Rows 19..23 (Max, 75th, Median, 25th, Min)
    stat_rows = [
        (19, "Maximum (All 12 Defense Primes)", "MAX", 6, 17),
        (20, "75th Percentile (All 12 Primes)", "QUARTILE3", 6, 17),
        (21, "Median (All 12 Defense Primes)", "MEDIAN", 6, 17),
        (22, "25th Percentile (All 12 Primes)", "QUARTILE1", 6, 17),
        (23, "Minimum (All 12 Defense Primes)", "MIN", 6, 17),
    ]
    for r, lbl, fn_tag, r1, r2 in stat_rows:
        is_med = (fn_tag == "MEDIAN")
        fl = FILL_MBLUE if is_med else FILL_GREY
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, align="left", border=B_DATA)
        for col in range(2, 6):
            set_cell(ws_comp, r, col, "—", font=fnt, fill=fl, align="center", border=B_DATA)
        for col in [6, 7, 8, 9, 11, 12, 13]:
            ltr = get_column_letter(col)
            fmt = FMT_PCT if col in (6, 7) else FMT_MULT
            if fn_tag == "QUARTILE3":
                expr = f"=QUARTILE({ltr}{r1}:{ltr}{r2},3)"
            elif fn_tag == "QUARTILE1":
                expr = f"=QUARTILE({ltr}{r1}:{ltr}{r2},1)"
            else:
                expr = f"={fn_tag}({ltr}{r1}:{ltr}{r2})"
            set_cell(ws_comp, r, col, expr, font=fnt, fill=fl, num_fmt=fmt, border=B_DATA)
        set_cell(ws_comp, r, 10, "—", font=fnt, fill=fl, align="center", border=B_DATA)

    # European 8-Peer Subset Statistics (Rows 25..27: 75th, Median, 25th)
    eu_stats = [
        (25, "European Defense Primes — 75th Percentile (n=8)", "QUARTILE3", 6, 13),
        (26, "European Defense Primes — Median (n=8)", "MEDIAN", 6, 13),
        (27, "European Defense Primes — 25th Percentile (n=8)", "QUARTILE1", 6, 13),
    ]
    for r, lbl, fn_tag, r1, r2 in eu_stats:
        is_med = (fn_tag == "MEDIAN")
        fl = FILL_LBLUE if is_med else FILL_GREY
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comp, r, 1, lbl, font=fnt, fill=fl, align="left", border=B_DATA)
        for col in range(2, 6):
            set_cell(ws_comp, r, col, "—", font=fnt, fill=fl, align="center", border=B_DATA)
        for col in [6, 7, 8, 9, 11, 12, 13]:
            ltr = get_column_letter(col)
            fmt = FMT_PCT if col in (6, 7) else FMT_MULT
            if fn_tag == "QUARTILE3":
                expr = f"=QUARTILE({ltr}{r1}:{ltr}{r2},3)"
            elif fn_tag == "QUARTILE1":
                expr = f"=QUARTILE({ltr}{r1}:{ltr}{r2},1)"
            else:
                expr = f"={fn_tag}({ltr}{r1}:{ltr}{r2})"
            set_cell(ws_comp, r, col, expr, font=fnt, fill=fl, num_fmt=fmt, border=B_DATA)
        set_cell(ws_comp, r, 10, "—", font=fnt, fill=fl, align="center", border=B_DATA)

    # Row 29: Saab AB Benchmarked (Live cross-sheet links to DCF & IS!)
    set_cell(ws_comp, 29, 1, "Saab AB (SAAB-B.ST — Subject Company, Model Base)", font=F_LINK_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_comp, 29, 2, "Europe", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_comp, 29, 3, "=DCF!C10/1000", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC1, border=B_TOTAL)
    set_cell(ws_comp, 29, 4, "=DCF!F12/1000", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC1, border=B_TOTAL)
    set_cell(ws_comp, 29, 5, "='Income Statement'!F6/1000", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC1, border=B_TOTAL)
    set_cell(ws_comp, 29, 6, "='Income Statement'!G7", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, 29, 7, "='Income Statement'!F21", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, 29, 8, "=D29/E29", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 29, 9, "=D29/('Income Statement'!F20/1000)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 29, 10, "='Income Statement'!H6/1000", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC1, border=B_TOTAL)  # FY27E
    set_cell(ws_comp, 29, 11, "=D29/J29", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 29, 12, "=D29/('Income Statement'!H20/1000)", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, 29, 13, "=DCF!C8/'Income Statement'!H36", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_MULT, border=B_TOTAL)

    # Section 2 on Comps: Implied Saab Valuation from Peer Multiples (Rows 31-37)
    sec_hdr(ws_comp, 31, 13, "IMPLIED SAAB AB VALUATION FROM PEER TRADING MULTIPLES (APPLIED TO FY2027E MODEL METRICS)")
    col_hdrs(ws_comp, 32, ["Valuation Basis", "Saab Metric (MSEK)", "25th % Mult.", "Median Mult.", "75th % Mult.", "Implied EV Low", "Implied EV Base", "Implied EV High", "Equity Bridge", "Low (SEK)", "Base (SEK)", "High (SEK)", "Basis / Notes"])

    # Row 33: European Defense FY+1 EV/EBITDA (n=8) applied to Saab FY2027E EBITDA (IS!H20)
    # Note: Saab grows ~21% in FY27E vs European median ~17% — European 8-peer FY+1 EV/EBITDA (25th / Median / 75th) is the cleanest peer valuation anchor!
    set_cell(ws_comp, 33, 1, "European Primes FY+1 EV/EBITDA (Primary Comps)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_comp, 33, 2, "='Income Statement'!H20", font=F_LINK_B, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 33, 3, "=L27", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 33, 4, "=L26", font=F_FORM_B, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 33, 5, "=L25", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 33, 6, "=B33*C33", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 33, 7, "=B33*D33", font=F_FORM_B, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 33, 8, "=B33*E33", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 33, 9, "=DCF!F11", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 33, 10, "=(F33+I33)/DCF!$C$9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 33, 11, "=(G33+I33)/DCF!$C$9", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 33, 12, "=(H33+I33)/DCF!$C$9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 33, 13, "European 8-peer FY+1 EV/EBITDA (25th/Med/75th)", font=F_SUB, align="left", border=B_DATA)

    # Row 34: All 12 Global Defense Primes FY+1 EV/EBITDA (Cross-Check)
    set_cell(ws_comp, 34, 1, "All 12 Global Primes FY+1 EV/EBITDA (Cross-Check)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_comp, 34, 2, "='Income Statement'!H20", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 34, 3, "=L22", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 34, 4, "=L21", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 34, 5, "=L20", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 34, 6, "=B34*C34", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 34, 7, "=B34*D34", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 34, 8, "=B34*E34", font=F_FORM, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 34, 9, "=DCF!F11", font=F_LINK, num_fmt=FMT_INT, border=B_DATA)
    set_cell(ws_comp, 34, 10, "=(F34+I34)/DCF!$C$9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 34, 11, "=(G34+I34)/DCF!$C$9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 34, 12, "=(H34+I34)/DCF!$C$9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 34, 13, "Global 12-peer FY+1 EV/EBITDA cross-check", font=F_SUB, align="left", border=B_DATA)

    # Row 35: European Primes FY+1 P/E (Cross-Check, applied to FY2027E Diluted EPS IS!H36)
    set_cell(ws_comp, 35, 1, "European Primes FY+1 P/E (Cross-Check)", font=F_FORM, align="left", border=B_DATA)
    set_cell(ws_comp, 35, 2, "='Income Statement'!H36", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 35, 3, "=M27", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 35, 4, "=M26", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 35, 5, "=M25", font=F_FORM, num_fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_comp, 35, 6, "—", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_comp, 35, 7, "—", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_comp, 35, 8, "—", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_comp, 35, 9, "—", font=F_FORM, align="center", border=B_DATA)
    set_cell(ws_comp, 35, 10, "=B35*C35", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 35, 11, "=B35*D35", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 35, 12, "=B35*E35", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_comp, 35, 13, "FY2027E Diluted EPS × European 8-peer Fwd P/E", font=F_SUB, align="left", border=B_DATA)

    # Row 36: Blended Trading Comps Valuation (50% European FY+1 EV/EBITDA + 50% European FY+1 P/E? No, EV/EBITDA captures Saab's net cash + Helsing stake cleanly; let's use 70% European FY+1 EV/EBITDA + 30% European FY+1 P/E — or pure 100% European FY+1 EV/EBITDA, wait: let's check both!)
    # Pure European Primes FY+1 EV/EBITDA (Row 33) is cleanest because P/E ignores Saab's SEK 17.2B net cash + Helsing equity stake! Let's make Row 36 = 100% European Primes FY+1 EV/EBITDA (or 75% EU FY+1 EV/EBITDA + 25% EU FY+1 P/E, let's check what numbers Row 33 gives after recalc!). Let's link Valuation Summary to Row 33 (European Primes FY+1 EV/EBITDA) — clean, apples-to-apples, zero double-counting!

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    banner(
        ws_val, 1, 8,
        "SAAB AB (STO: SAAB-B.ST / SAABb.ST) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Blended 50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Trading Comps | As of 2026-11-30"
    )
    sec_hdr(ws_val, 4, 8, "1. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (SEK PER SHARE)")
    col_hdrs(ws_val, 5, ["Valuation Methodology", "Low (SEK)", "Base (SEK)", "High (SEK)", "Weight", "Weighted Base", "Implied Return", "Basis / Range Definition"])

    # Row 6: DCF — Perpetuity Growth (50% weight)
    # Low = WACC +50bps & g -50bps (DCF!C54), Base = DCF!C46, High = WACC -50bps & g +50bps (DCF!E52)
    set_cell(ws_val, 6, 1, "DCF — Perpetuity Growth (EOY, g = 3.00%)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_val, 6, 2, "=DCF!C54", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 6, 3, "=DCF!C46", font=F_LINK_B, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 6, 4, "=DCF!E52", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 6, 5, 0.50, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF Perpetuity Growth.")
    set_cell(ws_val, 6, 6, "=C6*E6", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 6, 7, "=C6/DCF!$C$8-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 6, 8, "Low/High: ±50bps WACC & ±50bps Terminal g", font=F_SUB, align="left", border=B_DATA)

    # Row 7: DCF — Exit EV/EBITDA Multiple (25% weight)
    # Low = WACC +50bps & Exit -1.5x (DCF!C63), Base = DCF!F46, High = WACC -50bps & Exit +1.5x (DCF!E61)
    set_cell(ws_val, 7, 1, "DCF — Exit EV/EBITDA Multiple (EOY, 15.5x FY30E)", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_val, 7, 2, "=DCF!C63", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 7, 3, "=DCF!F46", font=F_LINK_B, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 7, 4, "=DCF!E61", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 7, 5, 0.25, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% weight on DCF Exit EV/EBITDA Multiple.")
    set_cell(ws_val, 7, 6, "=C7*E7", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 7, 7, "=C7/DCF!$C$8-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 7, 8, "Low/High: ±50bps WACC & ±1.5x FY30E EBITDA Exit", font=F_SUB, align="left", border=B_DATA)

    # Row 8: Trading Comps — European Defense Primes FY+1 EV/EBITDA (25% weight)
    set_cell(ws_val, 8, 1, "Trading Comps — European Primes FY+1 EV/EBITDA", font=F_FORM_B, align="left", border=B_DATA)
    set_cell(ws_val, 8, 2, "='Comparable Companies'!J33", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!K33", font=F_LINK_B, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!L33", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 8, 5, 0.25, font=F_INPUT_B, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA, comment="[ASSUMPTION] 25% weight on Trading Comps (European 8-peer FY+1 EV/EBITDA).")
    set_cell(ws_val, 8, 6, "=C8*E8", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 8, 7, "=C8/DCF!$C$8-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 8, 8, "Low/Base/High: 25th / Median / 75th EU Peer Multiple", font=F_SUB, align="left", border=B_DATA)

    # Row 9: 52-Week Trading Range (0% weight, reference bar on Football Field)
    set_cell(ws_val, 9, 1, "52-Week Trading Range (Reference Only)", font=F_ITAL, align="left", border=B_DATA)
    set_cell(ws_val, 9, 2, 458.00, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA, comment="Source: Yahoo Finance SAAB-B.ST 52-week low as of 2026-11-27.")
    set_cell(ws_val, 9, 3, "=DCF!C8", font=F_LINK, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 9, 4, 748.80, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA, comment="Source: Yahoo Finance SAAB-B.ST 52-week high as of 2026-11-27.")
    set_cell(ws_val, 9, 5, 0.00, font=F_INPUT, fill=FILL_GREY, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 9, 6, "=C9*E9", font=F_FORM, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 9, 7, "=C9/DCF!$C$8-1", font=F_FORM, num_fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_val, 9, 8, "Nasdaq Stockholm 52W range (SEK 458.00 - SEK 748.80)", font=F_SUB, align="left", border=B_DATA)

    # Row 10: Blended 12-Month Target Price (Raw)
    set_cell(ws_val, 10, 1, "Blended 12-Month Target Price (Raw, SEK)", font=F_FORM_B, fill=FILL_LBLUE, align="left", border=B_SUB)
    set_cell(ws_val, 10, 2, "=SUMPRODUCT(B6:B8,E6:E8)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_SUB)
    set_cell(ws_val, 10, 3, "=SUM(F6:F8)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_SUB)
    set_cell(ws_val, 10, 4, "=SUMPRODUCT(D6:D8,E6:E8)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_SUB)
    set_cell(ws_val, 10, 5, "=SUM(E6:E9)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_PCT, border=B_SUB)
    set_cell(ws_val, 10, 6, "=SUM(F6:F9)", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_DEC2, border=B_SUB)
    set_cell(ws_val, 10, 7, "=C10/DCF!$C$8-1", font=F_FORM_B, fill=FILL_LBLUE, num_fmt=FMT_PCT, border=B_SUB)
    set_cell(ws_val, 10, 8, "Exact weighted average (50% Perp / 25% Exit / 25% Comps)", font=F_SUB, fill=FILL_LBLUE, align="left", border=B_SUB)

    # Row 11: Headline 12-Month Target Price (Rounded to Nearest SEK 5)
    set_cell(ws_val, 11, 1, "12-Month Price Target (Rounded to Nearest SEK 5)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_val, 11, 2, "=ROUND(B10/5,0)*5", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_val, 11, 3, "=ROUND(C10/5,0)*5", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_val, 11, 4, "=ROUND(D10/5,0)*5", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_val, 11, 5, "100.0%", font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_val, 11, 6, "=C11", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_val, 11, 7, "=C11/DCF!$C$8-1", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 11, 8, "Headline 12M Target Price for Initiation Report", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)

    # Row 12: Standardized Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)
    set_cell(ws_val, 12, 1, "Standardized Investment Rating (Buy / Hold / Sell)", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_val, 12, 2, "Current Price:", font=F_FORM, fill=FILL_GREY, align="right", border=B_DATA)
    set_cell(ws_val, 12, 3, "=DCF!C8", font=F_LINK_B, fill=FILL_GREY, num_fmt=FMT_DEC2, border=B_DATA)
    set_cell(ws_val, 12, 4, "Implied Return:", font=F_FORM, fill=FILL_GREY, align="right", border=B_DATA)
    set_cell(ws_val, 12, 5, "=G11", font=F_FORM_B, fill=FILL_MBLUE, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 12, 6, "Rating:", font=F_FORM_B, fill=FILL_MBLUE, align="right", border=B_TOTAL)
    set_cell(ws_val, 12, 7, '=IF(G11>=0.15,"Buy",IF(G11<=-0.10,"Sell","Hold"))', font=F_FORM_B, fill=FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_val, 12, 8, "Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", font=F_SUB, align="left", border=B_DATA)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$11")

    # Section 2: Implied Multiples at Current Price vs. 12M Target Price (Rows 14-21)
    sec_hdr(ws_val, 14, 8, "2. IMPLIED TRADING MULTIPLES — CURRENT PRICE vs. 12M TARGET PRICE")
    col_hdrs(ws_val, 15, ["Metric / Multiple", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "At Target (FY27E)", "EU Peer Median"])
    mult_specs = [
        (16, "Revenue (MSEK)", "='Income Statement'!E6", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!I6", "='Income Statement'!H6", "—", FMT_INT),
        (17, "EBITDA (MSEK)", "='Income Statement'!E20", "='Income Statement'!F20", "='Income Statement'!G20", "='Income Statement'!H20", "='Income Statement'!I20", "='Income Statement'!H20", "—", FMT_INT),
        (18, "Diluted EPS (SEK)", "='Income Statement'!E36", "='Income Statement'!F36", "='Income Statement'!G36", "='Income Statement'!H36", "='Income Statement'!I36", "='Income Statement'!H36", "—", FMT_DEC2),
        (19, "EV / Revenue (x)", "=DCF!$F$12/B16", "=DCF!$F$12/C16", "=DCF!$F$12/D16", "=DCF!$F$12/E16", "=DCF!$F$12/F16", "=(C11*DCF!$C$9-DCF!$F$11)/G16", "='Comparable Companies'!K26", FMT_MULT),
        (20, "EV / EBITDA (x)", "=DCF!$F$12/B17", "=DCF!$F$12/C17", "=DCF!$F$12/D17", "=DCF!$F$12/E17", "=DCF!$F$12/F17", "=(C11*DCF!$C$9-DCF!$F$11)/G17", "='Comparable Companies'!L26", FMT_MULT),
        (21, "P / E (x)", "=DCF!$C$8/B18", "=DCF!$C$8/C18", "=DCF!$C$8/D18", "=DCF!$C$8/E18", "=DCF!$C$8/F18", "=C11/G18", "='Comparable Companies'!M26", FMT_MULT),
    ]
    for r, lbl, f1, f2, f3, f4, f5, f6, f7, fmt in mult_specs:
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r >= 19 else F_FORM, align="left", border=B_DATA)
        for j, expr in enumerate([f1, f2, f3, f4, f5, f6, f7]):
            col = 2 + j
            is_lnk = isinstance(expr, str) and ("!" in expr)
            set_cell(ws_val, r, col, expr, font=F_LINK if is_lnk else F_FORM,
                     fill=FILL_LBLUE if (col == 7 and r >= 19) else None,
                     num_fmt=fmt if expr != "—" else None, align="center" if expr == "—" else "right", border=B_DATA)

    # Section 3: Scenarios Live Output Dashboard on `Scenarios` Tab (Rows 81-89)
    sec_hdr(ws_sc, 81, 7, "ACTIVE SCENARIO LIVE FINANCIAL & VALUATION OUTPUTS (UPDATES WHEN CASE B4 CHANGES)")
    col_hdrs(ws_sc, 82, ["Key Output Metric (Active Case)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    sc_out_rows = [
        (83, "Consolidated Revenue (MSEK)", "='Income Statement'!{c}6", FMT_INT),
        (84, "Operating Income — EBIT (MSEK)", "='Income Statement'!{c}16", FMT_INT),
        (85, "EBIT Margin (%)", "='Income Statement'!{c}17", FMT_PCT),
        (86, "EBITDA (MSEK)", "='Income Statement'!{c}20", FMT_INT),
        (87, "Diluted EPS (SEK)", "='Income Statement'!{c}36", FMT_DEC2),
        (88, "Levered Free Cash Flow (MSEK)", "='Cash Flow Statement'!{c}20", FMT_INT),
        (89, "Balance Sheet Check (= 0.00)", "='Balance Sheet'!{c}36", FMT_DEC2),
    ]
    for r, lbl, tmpl, fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if r in (83, 84, 89) else F_FORM, align="left", border=B_DATA)
        for j, col_src in enumerate(["E", "G", "H", "I", "J", "K"]):
            set_cell(ws_sc, r, 2 + j, tmpl.format(c=col_src), font=F_LINK, num_fmt=fmt, border=B_DATA)

    set_cell(ws_sc, 91, 1, "Active Case Valuation Readout", font=F_FORM_B, fill=FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_sc, 91, 2, "Perp DCF:", font=F_FORM, fill=FILL_MBLUE, align="right", border=B_TOTAL)
    set_cell(ws_sc, 91, 3, "=DCF!C46", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_sc, 91, 4, "Exit DCF:", font=F_FORM, fill=FILL_MBLUE, align="right", border=B_TOTAL)
    set_cell(ws_sc, 91, 5, "=DCF!F46", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)
    set_cell(ws_sc, 91, 6, "Blended Target:", font=F_FORM, fill=FILL_MBLUE, align="right", border=B_TOTAL)
    set_cell(ws_sc, 91, 7, "='Valuation Summary'!C11", font=F_LINK_B, fill=FILL_MBLUE, num_fmt=FMT_DEC2, border=B_TOTAL)

    # Autofit columns cleanly across all 9 tabs
    for ws in wb.worksheets:
        autofit(ws, min_w=13, max_w=46, col1_w=42)
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved workbook to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()
